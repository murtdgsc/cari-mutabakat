"""Excel okuma (cari liste), örnek şablon ve aylık rapor üretimi."""
import re
import datetime as dt
from io import BytesIO
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

TR_MAP = str.maketrans("İIıŞşĞğÜüÖöÇç", "iiissgguuoocc")


def norm(text):
    t = str(text or "").translate(TR_MAP).lower()
    return re.sub(r"[^a-z0-9]", "", t)


# Sütun başlığı eşleştirme: normalize edilmiş başlık -> alan
COLUMN_ALIASES = {
    "company": ["firmaadi", "firma", "firmaunvani", "unvan", "unvani", "cari", "cariadi", "cariunvan",
                "cariunvani", "carihesapadi", "musteri", "musteriadi", "tedarikci", "hesapadi", "sirket"],
    "tax_no": ["vergino", "vergino", "vkn", "tckn", "vergitckn", "vkntckn", "verginumarasi", "vergikimlikno"],
    "email": ["eposta", "email", "mail", "epostaadresi", "mailadresi", "emailadresi", "eposta1"],
    "debit": ["borc", "borctutari", "borctoplami", "toplamborc"],
    "credit": ["alacak", "alacaktutari", "alacaktoplami", "toplamalacak"],
    "balance": ["bakiye", "bakiyetutari", "netbakiye"],
    "side": ["ba", "borcalacak", "bakiyeturu", "durum", "bakiyeyonu"],
    "currency": ["dovizcinsi", "doviz", "parabirimi", "pb", "kur"],
    "date": ["tarih", "mutabakattarihi", "bakiyetarihi"],
}


def parse_number(val):
    if val is None or val == "":
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip().replace("TL", "").replace("₺", "").replace(" ", "")
    neg = s.startswith("-") or (s.startswith("(") and s.endswith(")"))
    s = s.strip("-()")
    if "," in s and "." in s:
        # Hangisi sonda ise ondalık ayırıcıdır
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        s = s.replace(",", ".")
    elif s.count(".") > 1:
        s = s.replace(".", "")
    try:
        n = float(s)
    except ValueError:
        raise ValueError(f"'{val}' sayı olarak okunamadı")
    return -n if neg else n


EMAIL_RE = re.compile(r"^[^@\s;,]+@[^@\s;,]+\.[^@\s;,]+$")


def split_emails(raw):
    parts = [p.strip() for p in re.split(r"[;,\s]+", str(raw or "")) if p.strip()]
    return parts


def parse_upload(file_storage):
    """Yüklenen Excel'i okur. Döner: (satırlar, uyarılar, bulunan_tarih)."""
    wb = load_workbook(file_storage, data_only=True, read_only=True)
    ws = wb.worksheets[0]
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        raise ValueError("Excel dosyası boş.")

    # Başlık satırını ilk 15 satırda ara
    header_idx, colmap = None, {}
    for i, row in enumerate(rows[:15]):
        found = {}
        for j, cell in enumerate(row):
            key = norm(cell)
            for field, aliases in COLUMN_ALIASES.items():
                if key in aliases and field not in found:
                    found[field] = j
        if "company" in found and "email" in found:
            header_idx, colmap = i, found
            break
    if header_idx is None:
        raise ValueError("Başlık satırı bulunamadı. En az 'Firma Adı' ve 'E-posta' sütunları olmalı. "
                         "Panelden örnek şablonu indirip ona göre doldurabilirsiniz.")
    if not ({"debit", "credit"} & colmap.keys()) and "balance" not in colmap:
        raise ValueError("'Borç' / 'Alacak' sütunları (ya da 'Bakiye' sütunu) bulunamadı.")

    def cell(row, field):
        j = colmap.get(field)
        return row[j] if j is not None and j < len(row) else None

    out, warnings, found_date = [], [], None
    for n, row in enumerate(rows[header_idx + 1:], start=header_idx + 2):
        if not row or all(c in (None, "") for c in row):
            continue
        company = str(cell(row, "company") or "").strip()
        if not company:
            continue
        if norm(company) in ("toplam", "genelltoplam", "geneltoplam"):
            continue
        emails = split_emails(cell(row, "email"))
        bad = [e for e in emails if not EMAIL_RE.match(e)]
        if not emails or bad:
            warnings.append(f"Satır {n} – {company}: geçerli e-posta yok ({cell(row, 'email') or 'boş'}), atlandı.")
            continue
        try:
            if "debit" in colmap or "credit" in colmap:
                debit = parse_number(cell(row, "debit"))
                credit = parse_number(cell(row, "credit"))
            else:
                bal = parse_number(cell(row, "balance"))
                side = norm(cell(row, "side"))
                if side in ("a", "alacak"):
                    debit, credit = 0.0, abs(bal)
                elif side in ("b", "borc"):
                    debit, credit = abs(bal), 0.0
                else:
                    debit, credit = (bal, 0.0) if bal >= 0 else (0.0, -bal)
        except ValueError as e:
            warnings.append(f"Satır {n} – {company}: {e}, atlandı.")
            continue
        d = cell(row, "date")
        if d and not found_date:
            if isinstance(d, (dt.datetime, dt.date)):
                found_date = d.strftime("%Y-%m-%d")
            else:
                m = re.match(r"(\d{1,2})[./-](\d{1,2})[./-](\d{4})", str(d))
                if m:
                    found_date = f"{m.group(3)}-{int(m.group(2)):02d}-{int(m.group(1)):02d}"
        currency = str(cell(row, "currency") or "TL").strip().upper() or "TL"
        if currency in ("TRY", "TRL", "₺"):
            currency = "TL"
        out.append({
            "company": company,
            "tax_no": str(cell(row, "tax_no") or "").strip().removesuffix(".0"),
            "email": "; ".join(emails),
            "debit": round(debit, 2),
            "credit": round(credit, 2),
            "currency": currency,
        })
    if not out:
        raise ValueError("Dosyada geçerli satır bulunamadı.")
    return out, warnings, found_date


# ---------------------------------------------------------------- şablon
HEAD_FILL = PatternFill("solid", fgColor="1F3A5F")
HEAD_FONT = Font(bold=True, color="FFFFFF")
THIN = Side(style="thin", color="D0D5DD")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def _style_header(ws, ncols):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=1, column=c)
        cell.fill, cell.font, cell.border = HEAD_FILL, HEAD_FONT, BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 28
    ws.freeze_panes = "A2"


def template_bytes():
    wb = Workbook()
    ws = wb.active
    ws.title = "Cari Liste"
    headers = ["Firma", "Mail", "Bakiye", "Borç/Alacak", "Tarih"]
    ws.append(headers)
    today = dt.date.today()
    last = (today.replace(day=1) - dt.timedelta(days=1))
    sample = [
        ["Örnek Tekstil Ltd. Şti.", "muhasebe@ornektekstil.com", 125000.50, "Borç", last],
        ["Deneme Lojistik A.Ş.", "finans@denemelojistik.com; ali@denemelojistik.com", 48250, "Alacak", last],
        ["ABC Gıda San. Tic.", "cari@abcgida.com", 13000, "Borç", last],
    ]
    for r in sample:
        ws.append(r)
    _style_header(ws, len(headers))
    widths = [36, 48, 16, 13, 13]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        for c in row:
            c.border = BORDER
        row[2].number_format = '#,##0.00'
        row[4].number_format = "DD.MM.YYYY"

    info = wb.create_sheet("Açıklama")
    notes = [
        "Nasıl doldurulur?",
        "• Her satır bir cari hesap. İlk satır başlık olarak kalmalı.",
        "• Bakiye: SİZİN kayıtlarınızdaki net bakiye (pozitif sayı).",
        "• Borç/Alacak: 'Borç' = firma size borçlu, 'Alacak' = firmanın sizden alacağı var. 'B' / 'A' da yazılabilir.",
        "• Bir firmaya birden fazla adres yazmak için adresleri ; ile ayırın.",
        "• Tarih: mutabakat tarihi (genelde ay sonu). Boş bırakırsanız yüklerken seçersiniz.",
        "• İsteğe bağlı ek sütunlar: 'Vergi No', 'Döviz' (boşsa TL). Ayrı 'Borç' ve 'Alacak' tutar sütunları da tanınır.",
    ]
    for line in notes:
        info.append([line])
    info["A1"].font = Font(bold=True, size=13)
    info.column_dimensions["A"].width = 110
    bio = BytesIO()
    wb.save(bio)
    return bio.getvalue()


# ---------------------------------------------------------------- rapor
STATUS_TR = {
    "bekliyor": "Gönderilmedi", "gonderildi": "Cevap bekleniyor", "onaylandi": "Mutabık",
    "itiraz": "Mutabık değil", "hata": "Gönderim hatası",
}
STATUS_FILL = {
    "onaylandi": "DCFCE7", "itiraz": "FEE2E2", "gonderildi": "FEF9C3", "hata": "FECACA", "bekliyor": "F3F4F6",
}


def balance_of(a):
    net = round((a["debit"] or 0) - (a["credit"] or 0), 2)
    return abs(net), ("Borç" if net > 0 else "Alacak" if net < 0 else "Sıfır")


def report_bytes(periods_with_accounts):
    """periods_with_accounts: [(period_row, [account_rows])]"""
    wb = Workbook()
    summary = wb.active
    summary.title = "Özet"
    summary.append(["Dönem", "Mutabakat Tarihi", "Toplam", "Mutabık", "Mutabık Değil",
                    "Cevap Yok", "Gönderilmedi/Hata", "Cevap Oranı"])
    _style_header(summary, 8)
    for p, accs in periods_with_accounts:
        c = {k: sum(1 for a in accs if a["status"] == k) for k in STATUS_TR}
        total = len(accs)
        answered = c["onaylandi"] + c["itiraz"]
        summary.append([p["title"] or p["month"], _fmt_date(p["as_of_date"]), total, c["onaylandi"], c["itiraz"],
                        c["gonderildi"], c["bekliyor"] + c["hata"],
                        (answered / total) if total else 0])
        summary.cell(row=summary.max_row, column=8).number_format = "0%"
    for i, w in enumerate([22, 16, 10, 10, 14, 12, 18, 12], 1):
        summary.column_dimensions[get_column_letter(i)].width = w

    for p, accs in periods_with_accounts:
        name = re.sub(r"[\\/*?:\[\]]", "-", (p["title"] or p["month"]))[:31]
        ws = wb.create_sheet(name)
        headers = ["Firma", "Vergi No", "E-posta", "Bizdeki Borç", "Bizdeki Alacak", "Bakiye", "B/A", "Döviz",
                   "Durum", "Onaylayan", "Unvanı", "Firmaya Göre Bakiye", "Firmaya Göre B/A", "Fark", "Açıklama",
                   "Gönderim", "Cevap Tarihi", "Hatırlatma", "IP"]
        ws.append(headers)
        _style_header(ws, len(headers))
        for a in accs:
            bal, side = balance_of(a)
            their = a["their_amount"]
            their_side = {"borc": "Borç", "alacak": "Alacak"}.get(a["their_side"] or "", "")
            diff = None
            if a["status"] == "itiraz" and their is not None:
                ours_signed = (a["debit"] or 0) - (a["credit"] or 0)
                theirs_signed = their if a["their_side"] == "borc" else -their
                diff = round(ours_signed - theirs_signed, 2)
            ws.append([a["company"], a["tax_no"], a["email"], a["debit"], a["credit"], bal, side, a["currency"],
                       STATUS_TR.get(a["status"], a["status"]), a["responder_name"], a["responder_title"],
                       their, their_side, diff, a["note"] or (a["error"] if a["status"] == "hata" else None),
                       a["sent_at"], a["response_at"], a["reminder_count"] or 0, a["ip"]])
            r = ws.max_row
            for col in (4, 5, 6, 12, 14):
                ws.cell(row=r, column=col).number_format = '#,##0.00'
            fill = STATUS_FILL.get(a["status"])
            if fill:
                ws.cell(row=r, column=9).fill = PatternFill("solid", fgColor=fill)
        widths = [32, 13, 32, 14, 14, 14, 8, 7, 16, 20, 16, 16, 10, 13, 36, 17, 17, 10, 15]
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w
        ws.auto_filter.ref = ws.dimensions
    bio = BytesIO()
    wb.save(bio)
    return bio.getvalue()


def _fmt_date(s):
    try:
        return dt.date.fromisoformat(s).strftime("%d.%m.%Y")
    except Exception:
        return s
