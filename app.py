"""Otomatik Cari Hesap Mutabakat Sistemi."""
import calendar
import datetime as dt
import secrets
import threading
import time
from functools import wraps
from html import escape

from flask import (Flask, render_template, request, redirect, url_for, session, flash, send_file, abort, g)
from io import BytesIO

import config as C
import db as D
import excel_io as X
import mailer as M

app = Flask(__name__)
app.secret_key = C.SECRET_KEY
app.config.update(SESSION_COOKIE_SAMESITE="Lax", SESSION_COOKIE_HTTPONLY=True,
                  MAX_CONTENT_LENGTH=20 * 1024 * 1024, PERMANENT_SESSION_LIFETIME=dt.timedelta(hours=12))

MONTHS = ["Ocak", "Şubat", "Mart", "Nisan", "Mayıs", "Haziran", "Temmuz", "Ağustos", "Eylül", "Ekim",
          "Kasım", "Aralık"]
_sending = set()
_sending_lock = threading.Lock()


def now_str():
    return dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def month_title(month):
    y, m = month.split("-")
    return f"{MONTHS[int(m) - 1]} {y}"


@app.template_filter("para")
def para(v, cur="TL"):
    return M.money(v or 0, cur)


@app.template_filter("tarih")
def tarih(s):
    if not s:
        return ""
    try:
        if len(s) > 10:
            return dt.datetime.fromisoformat(s).strftime("%d.%m.%Y %H:%M")
        return dt.date.fromisoformat(s).strftime("%d.%m.%Y")
    except ValueError:
        return s


@app.context_processor
def inject():
    return {"COMPANY": C.COMPANY_NAME, "STATUS_TR": X.STATUS_TR, "TEST_MODE": bool(C.TEST_EMAIL),
            "month_title": month_title}


# ------------------------------------------------------------------ yetki
def login_required(f):
    @wraps(f)
    def inner(*a, **kw):
        if not session.get("admin"):
            return redirect(url_for("login", next=request.path))
        return f(*a, **kw)
    return inner


@app.before_request
def csrf_protect():
    # Panel formları için basit CSRF koruması
    if request.method == "POST" and session.get("admin") and not request.path.startswith("/m/"):
        if request.form.get("_csrf") != session.get("csrf"):
            abort(400, "Oturum doğrulaması başarısız, sayfayı yenileyip tekrar deneyin.")


@app.context_processor
def csrf_token():
    if "csrf" not in session:
        session["csrf"] = secrets.token_urlsafe(16)
    return {"csrf": session["csrf"]}


@app.route("/giris", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        time.sleep(0.5)
        if secrets.compare_digest(request.form.get("sifre", ""), C.ADMIN_PASSWORD):
            session.clear()
            session.permanent = True
            session["admin"] = True
            session["csrf"] = secrets.token_urlsafe(16)
            nxt = request.args.get("next", "/")
            return redirect(nxt if nxt.startswith("/") and not nxt.startswith("//") else "/")
        flash("Şifre hatalı.", "error")
    return render_template("login.html")


@app.route("/cikis")
def logout():
    session.clear()
    return redirect(url_for("login"))


# ------------------------------------------------------------------ panel
def period_stats(db, pid):
    rows = db.execute("SELECT status, COUNT(*) n FROM accounts WHERE period_id=? GROUP BY status", (pid,)).fetchall()
    s = {k: 0 for k in X.STATUS_TR}
    for r in rows:
        s[r["status"]] = r["n"]
    s["toplam"] = sum(s[k] for k in X.STATUS_TR)
    s["cevap"] = s["onaylandi"] + s["itiraz"]
    s["oran"] = round(100 * s["cevap"] / s["toplam"]) if s["toplam"] else 0
    return s


@app.route("/")
@login_required
def dashboard():
    with D.get_db() as db:
        periods = db.execute("SELECT * FROM periods ORDER BY month DESC, id DESC").fetchall()
        data = [(p, period_stats(db, p["id"])) for p in periods]
        recent = db.execute("""SELECT a.*, p.month FROM accounts a JOIN periods p ON p.id=a.period_id
                               WHERE a.response_at IS NOT NULL ORDER BY a.response_at DESC LIMIT 8""").fetchall()
    months = sorted({p["month"] for p in periods}, reverse=True)
    ok, mail_msg = M.mail_configured()
    return render_template("dashboard.html", data=data, recent=recent, months=months,
                           mail_ok=ok, mail_msg=mail_msg, settings=D.get_settings())


def default_month():
    first = dt.date.today().replace(day=1)
    prev = first - dt.timedelta(days=1)
    return prev.strftime("%Y-%m"), prev.isoformat()


def next_send_date(settings):
    today = dt.date.today()
    day = int(settings.get("send_day") or 1)
    day = min(day, calendar.monthrange(today.year, today.month)[1])
    d = today.replace(day=day)
    return (d if d >= today else today).isoformat()


@app.route("/yukle", methods=["GET", "POST"])
@login_required
def upload():
    settings = D.get_settings()
    month, as_of = default_month()
    if request.method == "POST":
        f = request.files.get("dosya")
        if not f or not f.filename:
            flash("Lütfen bir Excel dosyası seçin.", "error")
            return redirect(url_for("upload"))
        if not f.filename.lower().endswith((".xlsx", ".xlsm")):
            flash("Sadece .xlsx dosyası yüklenebilir (Excel'de 'Farklı Kaydet → Excel Çalışma Kitabı').", "error")
            return redirect(url_for("upload"))
        try:
            rows, warnings, file_date = X.parse_upload(f.stream)
        except Exception as e:
            flash(f"Dosya okunamadı: {e}", "error")
            return redirect(url_for("upload"))
        as_of_date = request.form.get("tarih") or file_date or as_of
        month = as_of_date[:7]
        title = request.form.get("baslik", "").strip() or month_title(month)
        mode = request.form.get("mod", "taslak")
        sched = request.form.get("plan_tarih") or next_send_date(settings)
        with D.get_db() as db:
            cur = db.execute("INSERT INTO periods(month, as_of_date, title, status, scheduled_date) VALUES (?,?,?,?,?)",
                             (month, as_of_date, title, "planli" if mode == "planla" else "taslak",
                              sched if mode == "planla" else None))
            pid = cur.lastrowid
            for r in rows:
                db.execute("""INSERT INTO accounts(period_id, company, tax_no, email, debit, credit, currency, token)
                              VALUES (?,?,?,?,?,?,?,?)""",
                           (pid, r["company"], r["tax_no"], r["email"], r["debit"], r["credit"], r["currency"],
                            secrets.token_urlsafe(24)))
        D.log(f"{title}: {len(rows)} cari yüklendi ({f.filename}).")
        flash(f"{len(rows)} cari hesap yüklendi.", "ok")
        for w in warnings[:30]:
            flash(w, "warn")
        if len(warnings) > 30:
            flash(f"... ve {len(warnings) - 30} uyarı daha.", "warn")
        if mode == "simdi":
            start_sending(pid)
            flash("Gönderim başladı. Sayfa kendiliğinden güncellenecek.", "ok")
        elif mode == "planla":
            flash(f"Mailler {tarih(sched)} sabahı otomatik gönderilecek.", "ok")
        return redirect(url_for("period", pid=pid))
    return render_template("upload.html", month=month, as_of=as_of, settings=settings,
                           plan_default=next_send_date(settings))


@app.route("/ornek-sablon.xlsx")
@login_required
def template_download():
    return send_file(BytesIO(X.template_bytes()), download_name="cari_mutabakat_sablonu.xlsx", as_attachment=True)


@app.route("/donem/<int:pid>")
@login_required
def period(pid):
    filt = request.args.get("durum", "")
    q = request.args.get("q", "").strip()
    with D.get_db() as db:
        p = db.execute("SELECT * FROM periods WHERE id=?", (pid,)).fetchone() or abort(404)
        sql, args = "SELECT * FROM accounts WHERE period_id=?", [pid]
        if filt:
            sql += " AND status=?"
            args.append(filt)
        if q:
            sql += " AND (company LIKE ? OR email LIKE ? OR tax_no LIKE ?)"
            args += [f"%{q}%"] * 3
        sql += " ORDER BY CASE status WHEN 'itiraz' THEN 0 WHEN 'hata' THEN 1 WHEN 'gonderildi' THEN 2 " \
               "WHEN 'bekliyor' THEN 3 ELSE 4 END, company"
        accounts = db.execute(sql, args).fetchall()
        stats = period_stats(db, pid)
        totals = db.execute("SELECT SUM(debit) d, SUM(credit) c FROM accounts WHERE period_id=?", (pid,)).fetchone()
    return render_template("period.html", p=p, accounts=accounts, stats=stats, filt=filt, q=q, totals=totals,
                           sending=pid in _sending, mail_ok=M.mail_configured()[0])


@app.post("/donem/<int:pid>/gonder")
@login_required
def period_send(pid):
    ok, msg = M.mail_configured()
    if not ok:
        flash(f"Mail ayarları eksik: {msg}", "error")
    elif start_sending(pid):
        flash("Gönderim başladı.", "ok")
    else:
        flash("Bu dönem için gönderim zaten sürüyor.", "warn")
    return redirect(url_for("period", pid=pid))


@app.post("/donem/<int:pid>/hatirlat")
@login_required
def period_remind(pid):
    with D.get_db() as db:
        ids = [r["id"] for r in db.execute("SELECT id FROM accounts WHERE period_id=? AND status='gonderildi'", (pid,))]
    if not ids:
        flash("Cevap bekleyen firma yok.", "warn")
    elif start_sending(pid, ids, reminder=True):
        flash(f"{len(ids)} firmaya hatırlatma gönderiliyor.", "ok")
    return redirect(url_for("period", pid=pid))


@app.post("/donem/<int:pid>/planla")
@login_required
def period_plan(pid):
    d = request.form.get("plan_tarih")
    with D.get_db() as db:
        if d:
            db.execute("UPDATE periods SET status='planli', scheduled_date=? WHERE id=? AND status IN ('taslak','planli')",
                       (d, pid))
            flash(f"Gönderim {tarih(d)} sabahına planlandı.", "ok")
        else:
            db.execute("UPDATE periods SET status='taslak', scheduled_date=NULL WHERE id=? AND status='planli'", (pid,))
            flash("Plan iptal edildi, dönem taslak durumunda.", "ok")
    return redirect(url_for("period", pid=pid))


@app.post("/donem/<int:pid>/sil")
@login_required
def period_delete(pid):
    with D.get_db() as db:
        db.execute("DELETE FROM periods WHERE id=?", (pid,))
    flash("Dönem silindi.", "ok")
    return redirect(url_for("dashboard"))


@app.route("/donem/<int:pid>/rapor.xlsx")
@login_required
def period_report(pid):
    with D.get_db() as db:
        p = db.execute("SELECT * FROM periods WHERE id=?", (pid,)).fetchone() or abort(404)
        accs = db.execute("SELECT * FROM accounts WHERE period_id=? ORDER BY company", (pid,)).fetchall()
    name = f"mutabakat_{p['month']}_{pid}.xlsx"
    return send_file(BytesIO(X.report_bytes([(p, accs)])), download_name=name, as_attachment=True)


@app.route("/rapor/<month>.xlsx")
@login_required
def month_report(month):
    data = month_data(month_field="month", value=month)
    if not data:
        abort(404)
    return send_file(BytesIO(X.report_bytes(data)), download_name=f"mutabakat_{month}.xlsx", as_attachment=True)


def month_data(month_field, value):
    with D.get_db() as db:
        if month_field == "month":
            ps = db.execute("SELECT * FROM periods WHERE month=? ORDER BY id", (value,)).fetchall()
        else:  # created: bu takvim ayında oluşturulan dönemler
            ps = db.execute("SELECT * FROM periods WHERE substr(created_at,1,7)=? ORDER BY id", (value,)).fetchall()
        return [(p, db.execute("SELECT * FROM accounts WHERE period_id=? ORDER BY company", (p["id"],)).fetchall())
                for p in ps]


@app.post("/hesap/<int:aid>/<action>")
@login_required
def account_action(aid, action):
    with D.get_db() as db:
        a = db.execute("SELECT * FROM accounts WHERE id=?", (aid,)).fetchone() or abort(404)
        pid = a["period_id"]
        if action == "gonder":
            pass
        elif action == "sifirla":
            db.execute("""UPDATE accounts SET status=CASE WHEN sent_at IS NULL THEN 'bekliyor' ELSE 'gonderildi' END,
                          response_at=NULL, responder_name=NULL, responder_title=NULL, their_amount=NULL,
                          their_side=NULL, note=NULL, ip=NULL, user_agent=NULL WHERE id=?""", (aid,))
            flash(f"{a['company']} yanıtı sıfırlandı; firma linkten tekrar yanıt verebilir.", "ok")
        elif action == "sil":
            db.execute("DELETE FROM accounts WHERE id=?", (aid,))
            flash(f"{a['company']} listeden çıkarıldı.", "ok")
        elif action == "eposta":
            new = "; ".join(X.split_emails(request.form.get("email")))
            if new and all(X.EMAIL_RE.match(e) for e in new.split("; ")):
                db.execute("UPDATE accounts SET email=? WHERE id=?", (new, aid))
                flash("E-posta güncellendi.", "ok")
            else:
                flash("Geçersiz e-posta.", "error")
        else:
            abort(404)
    if action == "gonder":
        reminder = a["status"] == "gonderildi"
        if not start_sending(pid, [aid], reminder=reminder):
            flash("Bu dönemde başka bir gönderim sürüyor, biraz sonra tekrar deneyin.", "warn")
        else:
            flash(f"{a['company']} için mail gönderiliyor.", "ok")
    return redirect(url_for("period", pid=pid) + f"#a{aid}")


@app.route("/ayarlar", methods=["GET", "POST"])
@login_required
def settings_page():
    if request.method == "POST":
        if request.form.get("islem") == "test":
            try:
                M.send_mail(C.ADMIN_EMAIL or C.MAIL_SENDER, "Mutabakat sistemi test maili",
                            M.admin_email("Test", "Mail ayarlarınız çalışıyor. ✔"))
                flash(f"Test maili {C.TEST_EMAIL or C.ADMIN_EMAIL or C.MAIL_SENDER} adresine gönderildi.", "ok")
            except Exception as e:
                flash(f"Test maili gönderilemedi: {e}", "error")
        elif request.form.get("islem") == "calistir":
            threading.Thread(target=daily_jobs, daemon=True).start()
            flash("Günlük otomatik işler çalıştırıldı (planlı gönderimler, hatırlatmalar, rapor).", "ok")
        else:
            for k in D.DEFAULT_SETTINGS:
                if k in ("notify_each", "upload_reminder"):
                    D.set_setting(k, "1" if request.form.get(k) else "0")
                elif request.form.get(k) is not None:
                    D.set_setting(k, request.form.get(k).strip())
            flash("Ayarlar kaydedildi.", "ok")
        return redirect(url_for("settings_page"))
    with D.get_db() as db:
        logs = db.execute("SELECT * FROM log ORDER BY id DESC LIMIT 40").fetchall()
    ok, msg = M.mail_configured()
    return render_template("settings.html", s=D.get_settings(), logs=logs, mail_ok=ok, mail_msg=msg, C=C)


# ------------------------------------------------------------------ firmaya açık sayfa
def client_ip():
    fwd = request.headers.get("X-Forwarded-For", "")
    return fwd.split(",")[0].strip() if fwd else request.remote_addr


@app.route("/m/<token>", methods=["GET", "POST"])
def public_form(token):
    with D.get_db() as db:
        a = db.execute("SELECT * FROM accounts WHERE token=?", (token,)).fetchone()
        if not a:
            return render_template("public_message.html", title="Bağlantı geçersiz",
                                   msg="Bu mutabakat bağlantısı bulunamadı ya da iptal edilmiş."), 404
        p = db.execute("SELECT * FROM periods WHERE id=?", (a["period_id"],)).fetchone()
        if a["response_at"]:
            return render_template("public_done.html", a=a, p=p, already=True)
        if request.method == "GET" and not a["opened_at"]:
            db.execute("UPDATE accounts SET opened_at=? WHERE id=?", (now_str(), a["id"]))
    sentence, side = M.balance_sentence(a)
    errors, form = [], request.form
    if request.method == "POST":
        choice = form.get("karar")
        name = form.get("ad", "").strip()
        their_amount, their_side = None, None
        if choice not in ("onay", "itiraz"):
            errors.append("Lütfen mutabık olup olmadığınızı seçin.")
        if len(name) < 3:
            errors.append("Lütfen adınızı ve soyadınızı yazın.")
        if not form.get("beyan"):
            errors.append("Lütfen beyan kutucuğunu işaretleyin.")
        if choice == "itiraz":
            try:
                raw = form.get("tutar", "").strip()
                their_amount = abs(X.parse_number(raw)) if raw else None
            except ValueError:
                errors.append("Kendi kayıtlarınızdaki tutarı sayı olarak yazın (örn. 12.500,00).")
            their_side = form.get("yon") if form.get("yon") in ("borc", "alacak") else None
            if their_amount is not None and not their_side:
                errors.append("Tutarın borç mu alacak mı olduğunu seçin.")
            if their_amount is None and not form.get("aciklama", "").strip():
                errors.append("Mutabık değilseniz lütfen kendi bakiyenizi ya da farkın nedenini yazın.")
        if not errors:
            with D.get_db() as db:
                # Aynı anda iki kez gönderilmesine karşı
                cur = db.execute("""UPDATE accounts SET status=?, response_at=?, responder_name=?, responder_title=?,
                                    their_amount=?, their_side=?, note=?, ip=?, user_agent=?
                                    WHERE id=? AND response_at IS NULL""",
                                 ("onaylandi" if choice == "onay" else "itiraz", now_str(), name[:120],
                                  form.get("unvan", "").strip()[:120] or None, their_amount, their_side,
                                  form.get("aciklama", "").strip()[:2000] or None, client_ip(),
                                  request.headers.get("User-Agent", "")[:300], a["id"]))
                a = db.execute("SELECT * FROM accounts WHERE id=?", (a["id"],)).fetchone()
            if cur.rowcount:
                D.log(f"{a['company']}: {'MUTABIK' if choice == 'onay' else 'MUTABIK DEĞİL'} – {name}")
                threading.Thread(target=notify_admin, args=(a["id"],), daemon=True).start()
            return render_template("public_done.html", a=a, p=p, already=False)
    return render_template("public_form.html", a=a, p=p, sentence=sentence, side=side, errors=errors, form=form)


# ------------------------------------------------------------------ gönderim işleri
def start_sending(pid, ids=None, reminder=False):
    with _sending_lock:
        if pid in _sending:
            return False
        _sending.add(pid)
    threading.Thread(target=_send_worker, args=(pid, ids, reminder), daemon=True).start()
    return True


def _send_worker(pid, ids, reminder):
    sent = failed = 0
    try:
        with D.get_db() as db:
            p = db.execute("SELECT * FROM periods WHERE id=?", (pid,)).fetchone()
            if not p:
                return
            if ids is None:
                accs = db.execute("SELECT * FROM accounts WHERE period_id=? AND status IN ('bekliyor','hata')",
                                  (pid,)).fetchall()
            else:
                qs = ",".join("?" * len(ids))
                accs = db.execute(f"SELECT * FROM accounts WHERE id IN ({qs})", ids).fetchall()
            if ids is None or not reminder:
                db.execute("UPDATE periods SET status='gonderiliyor' WHERE id=? AND status IN ('taslak','planli')", (pid,))
        for a in accs:
            is_rem = reminder and a["status"] == "gonderildi"
            subject, html = M.reconciliation_email(a, p, reminder=is_rem)
            try:
                M.send_mail(a["email"], subject, html, reply_to=C.ADMIN_EMAIL or None)
                with D.get_db() as db:
                    if is_rem:
                        db.execute("UPDATE accounts SET reminder_count=reminder_count+1, last_reminder_at=?, error=NULL "
                                   "WHERE id=?", (now_str(), a["id"]))
                    else:
                        db.execute("UPDATE accounts SET status=CASE WHEN status IN ('onaylandi','itiraz') THEN status "
                                   "ELSE 'gonderildi' END, sent_at=?, error=NULL WHERE id=?", (now_str(), a["id"]))
                sent += 1
            except Exception as e:
                failed += 1
                with D.get_db() as db:
                    if is_rem:
                        db.execute("UPDATE accounts SET error=? WHERE id=?", (str(e)[:500], a["id"]))
                    else:
                        db.execute("UPDATE accounts SET status='hata', error=? WHERE id=?", (str(e)[:500], a["id"]))
            time.sleep(C.SEND_DELAY_SECONDS)
        with D.get_db() as db:
            db.execute("UPDATE periods SET status='gonderildi' WHERE id=? AND status='gonderiliyor'", (pid,))
        kind = "hatırlatma" if reminder else "mutabakat maili"
        D.log(f"{p['title']}: {sent} {kind} gönderildi" + (f", {failed} hata" if failed else "") + ".")
    finally:
        with _sending_lock:
            _sending.discard(pid)


def notify_admin(aid):
    if D.get_settings().get("notify_each") != "1" or not C.ADMIN_EMAIL:
        return
    with D.get_db() as db:
        a = db.execute("SELECT * FROM accounts WHERE id=?", (aid,)).fetchone()
        p = db.execute("SELECT * FROM periods WHERE id=?", (a["period_id"],)).fetchone()
    net = (a["debit"] or 0) - (a["credit"] or 0)
    ours = f"{M.money(net, a['currency'])} {'Borç' if net > 0 else 'Alacak' if net < 0 else ''}"
    if a["status"] == "onaylandi":
        head = f"✅ <b>{escape(a['company'])}</b> bakiyeyi <b>onayladı</b>."
        extra = ""
    else:
        head = f"⚠️ <b>{escape(a['company'])}</b> bakiyeye <b>itiraz etti</b>."
        theirs = (f"{M.money(a['their_amount'], a['currency'])} "
                  f"{'Borç' if a['their_side'] == 'borc' else 'Alacak'}") if a["their_amount"] is not None else "-"
        extra = f"<br>Firmaya göre bakiye: <b>{theirs}</b>"
    if a["note"]:
        extra += f"<br>Açıklama: <i>{escape(a['note'])}</i>"
    body = (f"{head}<br><br>Dönem: {escape(p['title'])}<br>Bizdeki bakiye: {ours}{extra}<br>"
            f"Yanıtlayan: {escape(a['responder_name'])} {('(' + escape(a['responder_title']) + ')') if a['responder_title'] else ''}"
            f"<br>Zaman: {tarih(a['response_at'])}<br><br>"
            f"<a href='{C.BASE_URL}/donem/{p['id']}#a{a['id']}'>Panelde görüntüle</a>")
    subject = f"{'Onay' if a['status'] == 'onaylandi' else 'İTİRAZ'}: {a['company']} – {p['title']} mutabakatı"
    try:
        M.send_mail(C.ADMIN_EMAIL, subject, M.admin_email(subject, body))
    except Exception as e:
        D.log(f"Bildirim maili gönderilemedi: {e}")


# ------------------------------------------------------------------ zamanlanmış işler
def daily_jobs(today=None):
    """Her sabah 09:00'da (ve program açılışında) çalışır. Tekrar çalışması sorun yaratmaz."""
    today = today or dt.date.today()
    s = D.get_settings()
    ym = today.strftime("%Y-%m")
    try:
        # 1) Zamanı gelen planlı gönderimler
        with D.get_db() as db:
            due = db.execute("SELECT id FROM periods WHERE status='planli' AND scheduled_date<=?",
                             (today.isoformat(),)).fetchall()
        for r in due:
            if M.mail_configured()[0]:
                start_sending(r["id"])

        # 2) Gönderim günü geldi ama bu ay liste yüklenmediyse yöneticiye hatırlat
        send_day = int(s.get("send_day") or 1)
        flag = f"upload_reminder_{ym}"
        if s.get("upload_reminder") == "1" and today.day >= send_day and C.ADMIN_EMAIL and not s.get(flag):
            with D.get_db() as db:
                n = db.execute("SELECT COUNT(*) FROM periods WHERE substr(created_at,1,7)=?", (ym,)).fetchone()[0]
            if n == 0:
                prev = (today.replace(day=1) - dt.timedelta(days=1)).strftime("%Y-%m")
                M.send_mail(C.ADMIN_EMAIL, f"Hatırlatma: {month_title(prev)} cari listesini yükleyin",
                            M.admin_email("", f"Bu ayın mutabakat gönderim günü geldi ancak henüz cari listesi "
                                              f"yüklenmedi.<br><br><a href='{C.BASE_URL}/yukle'>Listeyi yükle</a>"))
                D.log("Liste yükleme hatırlatması gönderildi.")
            D.set_setting(flag, "1")

        # 3) Cevap vermeyenlere otomatik hatırlatma
        rdays = int(s.get("reminder_days") or 0)
        maxr = int(s.get("max_reminders") or 0)
        if rdays > 0 and maxr > 0:
            limit = (dt.datetime.now() - dt.timedelta(days=rdays)).strftime("%Y-%m-%d %H:%M:%S")
            with D.get_db() as db:
                rows = db.execute("""SELECT id, period_id FROM accounts WHERE status='gonderildi' AND reminder_count<?
                                     AND COALESCE(last_reminder_at, sent_at) <= ?""", (maxr, limit)).fetchall()
            by_period = {}
            for r in rows:
                by_period.setdefault(r["period_id"], []).append(r["id"])
            for pid, ids in by_period.items():
                start_sending(pid, ids, reminder=True)

        # 4) Aylık Excel raporu
        rd = s.get("report_day", "son")
        last_day = calendar.monthrange(today.year, today.month)[1]
        target = last_day if rd == "son" else min(int(rd or last_day), last_day)
        rflag = f"report_sent_{ym}"
        if today.day >= target and C.ADMIN_EMAIL and not s.get(rflag):
            data = month_data("created", ym)
            if data:
                lines = []
                for p, accs in data:
                    st = {k: sum(1 for a in accs if a["status"] == k) for k in X.STATUS_TR}
                    lines.append(f"<li><b>{escape(p['title'])}</b>: {len(accs)} firma · "
                                 f"{st['onaylandi']} mutabık · {st['itiraz']} itiraz · "
                                 f"{st['gonderildi']} cevap yok · {st['hata'] + st['bekliyor']} gönderilemedi</li>")
                M.send_mail(C.ADMIN_EMAIL, f"{month_title(ym)} cari mutabakat raporu",
                            M.admin_email("", f"{month_title(ym)} ayı mutabakat özeti:<ul>{''.join(lines)}</ul>"
                                              "Ayrıntılar ekteki Excel dosyasındadır."),
                            attachments=[(f"mutabakat_raporu_{ym}.xlsx", X.report_bytes(data))])
                D.log(f"{month_title(ym)} aylık raporu gönderildi.")
            D.set_setting(rflag, "1")
    except Exception as e:
        D.log(f"Otomatik iş hatası: {e}")


def start_scheduler():
    from apscheduler.schedulers.background import BackgroundScheduler
    sch = BackgroundScheduler(timezone="Europe/Istanbul")
    sch.add_job(daily_jobs, "cron", hour=9, minute=0, id="daily", misfire_grace_time=6 * 3600, coalesce=True)
    # Bilgisayar sabah kapalıysa açılışta kaçırılanları yakala
    sch.add_job(daily_jobs, "date", run_date=dt.datetime.now() + dt.timedelta(seconds=15), id="startup")
    sch.start()
    return sch


D.init_db()

if __name__ == "__main__":
    start_scheduler()
    print(f"\n  Mutabakat sistemi çalışıyor →  http://localhost:{C.PORT}\n  Kapatmak için bu pencereyi kapatın.\n")
    try:
        from waitress import serve
        serve(app, host=C.HOST, port=C.PORT, threads=8)
    except ImportError:
        app.run(host=C.HOST, port=C.PORT, debug=False, use_reloader=False)
