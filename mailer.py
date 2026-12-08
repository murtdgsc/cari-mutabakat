"""Mail gönderimi: Microsoft Graph (önerilen) ya da SMTP."""
import base64
import smtplib
import time
import threading
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.application import MIMEApplication
from email.utils import formataddr
from html import escape

import requests
import config as C

_token_cache = {"token": None, "exp": 0}
_lock = threading.Lock()


class MailError(Exception):
    pass


def mail_configured():
    if not C.MAIL_SENDER:
        return False, "GONDEREN_EMAIL ayarlanmamış (.env dosyası)."
    if C.MAIL_METHOD == "graph":
        if not (C.GRAPH_TENANT_ID and C.GRAPH_CLIENT_ID and C.GRAPH_CLIENT_SECRET):
            return False, "Microsoft 365 bağlantı bilgileri (MS_TENANT_ID, MS_CLIENT_ID, MS_CLIENT_SECRET) eksik."
    elif C.MAIL_METHOD == "smtp":
        if not C.SMTP_PASSWORD:
            return False, "SMTP_SIFRE eksik."
    else:
        return False, "MAIL_YONTEMI 'graph' ya da 'smtp' olmalı."
    return True, ""


def _graph_token():
    with _lock:
        if _token_cache["token"] and _token_cache["exp"] > time.time() + 60:
            return _token_cache["token"]
        r = requests.post(
            f"https://login.microsoftonline.com/{C.GRAPH_TENANT_ID}/oauth2/v2.0/token",
            data={"client_id": C.GRAPH_CLIENT_ID, "client_secret": C.GRAPH_CLIENT_SECRET,
                  "scope": "https://graph.microsoft.com/.default", "grant_type": "client_credentials"},
            timeout=30)
        if r.status_code != 200:
            raise MailError(f"Microsoft oturum açma hatası: {r.text[:300]}")
        j = r.json()
        _token_cache.update(token=j["access_token"], exp=time.time() + int(j.get("expires_in", 3600)))
        return _token_cache["token"]


def send_mail(to, subject, html, attachments=None, reply_to=None):
    """to: tek adres ya da ';' ile ayrılmış adresler. attachments: [(dosya_adı, bytes)]"""
    ok, msg = mail_configured()
    if not ok:
        raise MailError(msg)
    recipients = [a.strip() for a in str(to).split(";") if a.strip()]
    if C.TEST_EMAIL:
        subject = f"[TEST → {', '.join(recipients)}] {subject}"
        recipients = [C.TEST_EMAIL]
    attachments = attachments or []

    if C.MAIL_METHOD == "graph":
        msg = {
            "subject": subject,
            "body": {"contentType": "HTML", "content": html},
            "toRecipients": [{"emailAddress": {"address": a}} for a in recipients],
        }
        if reply_to:
            msg["replyTo"] = [{"emailAddress": {"address": reply_to}}]
        if attachments:
            msg["attachments"] = [{
                "@odata.type": "#microsoft.graph.fileAttachment", "name": name,
                "contentBytes": base64.b64encode(data).decode()} for name, data in attachments]
        for attempt in range(3):
            r = requests.post(f"https://graph.microsoft.com/v1.0/users/{C.MAIL_SENDER}/sendMail",
                              headers={"Authorization": f"Bearer {_graph_token()}"},
                              json={"message": msg, "saveToSentItems": True}, timeout=60)
            if r.status_code == 202:
                return
            if r.status_code in (429, 503, 504) and attempt < 2:
                time.sleep(int(r.headers.get("Retry-After", 10)))
                continue
            raise MailError(f"Gönderilemedi ({r.status_code}): {r.text[:300]}")
    else:
        m = MIMEMultipart("mixed")
        m["Subject"] = subject
        m["From"] = formataddr((C.MAIL_SENDER_NAME, C.MAIL_SENDER))
        m["To"] = ", ".join(recipients)
        if reply_to:
            m["Reply-To"] = reply_to
        m.attach(MIMEText(html, "html", "utf-8"))
        for name, data in attachments:
            part = MIMEApplication(data, Name=name)
            part["Content-Disposition"] = f'attachment; filename="{name}"'
            m.attach(part)
        try:
            with smtplib.SMTP(C.SMTP_HOST, C.SMTP_PORT, timeout=60) as s:
                s.starttls()
                s.login(C.SMTP_USER, C.SMTP_PASSWORD)
                s.sendmail(C.MAIL_SENDER, recipients, m.as_string())
        except Exception as e:  # noqa
            raise MailError(f"SMTP hatası: {e}")


# ------------------------------------------------------------------ içerik
def money(v, cur="TL"):
    s = f"{abs(v or 0):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return f"{s} {cur}"


def tr_date(iso):
    y, m, d = iso.split("-")
    return f"{d}.{m}.{y}"


def balance_sentence(a):
    net = round((a["debit"] or 0) - (a["credit"] or 0), 2)
    if net > 0:
        return f"firmanızın bize <b>{money(net, a['currency'])} borcu</b> bulunmaktadır", "BORÇ"
    if net < 0:
        return f"firmanızın bizden <b>{money(net, a['currency'])} alacağı</b> bulunmaktadır", "ALACAK"
    return "hesabınızın bakiyesi <b>sıfırdır</b>", "SIFIR"


WRAP = """<div style="font-family:Segoe UI,Arial,sans-serif;background:#f4f6f9;padding:24px">
<div style="max-width:600px;margin:auto;background:#fff;border-radius:10px;overflow:hidden;border:1px solid #e3e7ee">
<div style="background:#1f3a5f;color:#fff;padding:18px 24px;font-size:18px;font-weight:600">{company}</div>
<div style="padding:24px;color:#1f2937;font-size:15px;line-height:1.6">{body}</div>
<div style="padding:14px 24px;background:#f8fafc;color:#6b7280;font-size:12px;border-top:1px solid #e5e7eb">{footer}</div>
</div></div>"""


def reconciliation_email(a, period, reminder=False):
    sentence, _ = balance_sentence(a)
    link = f"{C.BASE_URL}/m/{a['token']}"
    date = tr_date(period["as_of_date"])
    intro = ("Daha önce ilettiğimiz cari hesap mutabakatı talebimize henüz yanıt alamadık. "
             "Kısa bir süre ayırıp onaylamanızı rica ederiz.<br><br>") if reminder else ""
    body = f"""Sayın <b>{escape(a['company'])}</b> yetkilisi,<br><br>{intro}
Kayıtlarımıza göre <b>{date}</b> tarihi itibarıyla {sentence}.<br><br>
<table style="border-collapse:collapse;width:100%;font-size:14px;margin:6px 0 18px">
<tr><td style="padding:8px;border:1px solid #e5e7eb;background:#f8fafc">Borç</td>
<td style="padding:8px;border:1px solid #e5e7eb;text-align:right">{money(a['debit'], a['currency'])}</td></tr>
<tr><td style="padding:8px;border:1px solid #e5e7eb;background:#f8fafc">Alacak</td>
<td style="padding:8px;border:1px solid #e5e7eb;text-align:right">{money(a['credit'], a['currency'])}</td></tr>
</table>
Bu bakiyeyi onaylamak ya da farklı ise kendi kayıtlarınızdaki tutarı bildirmek için aşağıdaki butona tıklayın.
İşlem bir dakikadan kısa sürer, üyelik gerekmez.<br><br>
<div style="text-align:center;margin:22px 0">
<a href="{link}" style="background:#16a34a;color:#fff;padding:13px 28px;border-radius:8px;text-decoration:none;font-weight:600;display:inline-block">
Mutabakatı Yanıtla</a></div>
<span style="font-size:12px;color:#6b7280">Buton çalışmazsa bu adresi tarayıcınıza yapıştırın:<br>{link}</span>"""
    footer = f"{escape(C.COMPANY_NAME)} {('· ' + escape(C.COMPANY_INFO)) if C.COMPANY_INFO else ''}<br>" \
             "Bu mail cari hesap mutabakatı amacıyla otomatik gönderilmiştir."
    subject = (f"Hatırlatma: " if reminder else "") + f"{C.COMPANY_NAME} – {date} Cari Hesap Mutabakatı"
    return subject, WRAP.format(company=escape(C.COMPANY_NAME), body=body, footer=footer)


def admin_email(title, body_html):
    return WRAP.format(company=escape(C.COMPANY_NAME) + " · Mutabakat Sistemi", body=body_html,
                       footer="Bu bildirim mutabakat sisteminiz tarafından gönderildi.")
