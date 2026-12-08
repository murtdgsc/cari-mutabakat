"""Ayarlar .env dosyasından okunur. Örnek için .env.ornek dosyasına bakın."""
import os
from pathlib import Path
from dotenv import load_dotenv

BASE_DIR = Path(__file__).resolve().parent
load_dotenv(BASE_DIR / ".env")


def env(key, default=""):
    return os.getenv(key, default).strip()


# --- Firma bilgileri ---
COMPANY_NAME = env("FIRMA_ADI", "Firmamız")
COMPANY_INFO = env("FIRMA_BILGI", "")          # adres / telefon, mail altına yazılır
ADMIN_EMAIL = env("YONETICI_EMAIL")              # bildirim ve raporlar buraya gider
ADMIN_PASSWORD = env("PANEL_SIFRE", "degistir")  # panel giriş şifresi
SECRET_KEY = env("GIZLI_ANAHTAR", "lutfen-degistirin-uzun-rastgele-bir-metin")

# Firmaların tıklayacağı linklerin başı. Bilgisayarda: http://localhost:5000
BASE_URL = env("SITE_ADRESI", "http://localhost:5000").rstrip("/")
PORT = int(env("PORT", "5000") or 5000)
# IIS arkasında çalışırken 127.0.0.1 yapın (uygulamaya sadece IIS üzerinden erişilsin)
HOST = env("DINLEME_ADRESI", "0.0.0.0")

# --- Mail gönderim yöntemi: graph (Microsoft 365 önerilen) veya smtp ---
MAIL_METHOD = env("MAIL_YONTEMI", "graph").lower()
MAIL_SENDER = env("GONDEREN_EMAIL")              # örn. muhasebe@firmaniz.com
MAIL_SENDER_NAME = env("GONDEREN_AD", COMPANY_NAME)

# Microsoft Graph (Azure uygulama kaydı)
GRAPH_TENANT_ID = env("MS_TENANT_ID")
GRAPH_CLIENT_ID = env("MS_CLIENT_ID")
GRAPH_CLIENT_SECRET = env("MS_CLIENT_SECRET")

# SMTP (yedek yöntem)
SMTP_HOST = env("SMTP_SUNUCU", "smtp.office365.com")
SMTP_PORT = int(env("SMTP_PORT", "587") or 587)
SMTP_USER = env("SMTP_KULLANICI", MAIL_SENDER)
SMTP_PASSWORD = env("SMTP_SIFRE")

# Test modu: doluysa TÜM mailler firmalara değil bu adrese gider
TEST_EMAIL = env("TEST_EMAIL")

# Gönderim hızı (Microsoft 365 sınırı dakikada 30 mail)
SEND_DELAY_SECONDS = float(env("GONDERIM_ARALIGI_SN", "2.2") or 2.2)

DATA_DIR = Path(env("VERI_KLASORU") or (BASE_DIR / "veri"))
DATA_DIR.mkdir(parents=True, exist_ok=True)
DB_PATH = DATA_DIR / "mutabakat.db"
