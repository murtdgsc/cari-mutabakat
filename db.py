import sqlite3
from contextlib import contextmanager
from config import DB_PATH

SCHEMA = """
CREATE TABLE IF NOT EXISTS periods (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    month TEXT NOT NULL,              -- YYYY-AA
    as_of_date TEXT NOT NULL,         -- mutabakat tarihi (YYYY-AA-GG)
    title TEXT,
    status TEXT NOT NULL DEFAULT 'taslak',   -- taslak | planli | gonderiliyor | gonderildi
    scheduled_date TEXT,              -- planlı gönderim günü
    created_at TEXT NOT NULL DEFAULT (datetime('now','localtime')),
    report_sent INTEGER NOT NULL DEFAULT 0
);
CREATE TABLE IF NOT EXISTS accounts (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    period_id INTEGER NOT NULL REFERENCES periods(id) ON DELETE CASCADE,
    company TEXT NOT NULL,
    tax_no TEXT,
    email TEXT NOT NULL,
    debit REAL NOT NULL DEFAULT 0,    -- kayıtlarımızda Borç
    credit REAL NOT NULL DEFAULT 0,   -- kayıtlarımızda Alacak
    currency TEXT NOT NULL DEFAULT 'TL',
    token TEXT NOT NULL UNIQUE,
    status TEXT NOT NULL DEFAULT 'bekliyor', -- bekliyor | gonderildi | onaylandi | itiraz | hata
    sent_at TEXT,
    error TEXT,
    reminder_count INTEGER NOT NULL DEFAULT 0,
    last_reminder_at TEXT,
    opened_at TEXT,
    response_at TEXT,
    responder_name TEXT,
    responder_title TEXT,
    their_amount REAL,
    their_side TEXT,                  -- borc | alacak
    note TEXT,
    ip TEXT,
    user_agent TEXT
);
CREATE INDEX IF NOT EXISTS ix_acc_period ON accounts(period_id);
CREATE TABLE IF NOT EXISTS settings (key TEXT PRIMARY KEY, value TEXT);
CREATE TABLE IF NOT EXISTS log (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    at TEXT NOT NULL DEFAULT (datetime('now','localtime')),
    message TEXT NOT NULL
);
"""

DEFAULT_SETTINGS = {
    "send_day": "3",          # her ayın kaçında otomatik gönderilsin
    "reminder_days": "7",     # cevap gelmezse kaç gün sonra hatırlatma
    "max_reminders": "2",
    "report_day": "son",      # aylık rapor günü: 1-28 ya da 'son'
    "notify_each": "1",       # her cevapta anında bildirim
    "upload_reminder": "1",   # gönderim günü liste yoksa bana hatırlat
}


def connect():
    conn = sqlite3.connect(DB_PATH, timeout=30)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON")
    conn.execute("PRAGMA journal_mode = WAL")
    return conn


@contextmanager
def get_db():
    conn = connect()
    try:
        yield conn
        conn.commit()
    finally:
        conn.close()


def init_db():
    with get_db() as db:
        db.executescript(SCHEMA)
        for k, v in DEFAULT_SETTINGS.items():
            db.execute("INSERT OR IGNORE INTO settings(key, value) VALUES (?, ?)", (k, v))


def get_settings():
    with get_db() as db:
        return {r["key"]: r["value"] for r in db.execute("SELECT key, value FROM settings")}


def set_setting(key, value):
    with get_db() as db:
        db.execute("INSERT OR REPLACE INTO settings(key, value) VALUES (?, ?)", (key, str(value)))


def log(message):
    with get_db() as db:
        db.execute("INSERT INTO log(message) VALUES (?)", (message,))
