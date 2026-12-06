# -*- coding: utf-8 -*-
"""
eMaktab bot (v2): o'quvchi / ota-ona / o'qituvchi bo'limlari, Excel yuklash,
tasodifiy vaqtda kunlik kirish, admin panel (parol bilan) va masofadan boshqaruv.
"""
import asyncio
import csv
import hashlib
import hmac
import html
import io
import logging
import os
import random
import re
import secrets
import shutil
import sqlite3
import sys
import threading
import time
from dataclasses import dataclass
from datetime import date, datetime, timedelta, timezone
from pathlib import Path

try:
    import openpyxl
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
except ImportError:
    print("openpyxl o'rnatilmagan. kur.bat ni qayta ishga tushiring yoki shuni yozing:")
    print("python -m pip install openpyxl")
    input("Chiqish uchun Enter bosing...")
    sys.exit(1)

from aiogram import Bot, Dispatcher, F
from aiogram.client.default import DefaultBotProperties
from aiogram.filters import Command
from aiogram.fsm.context import FSMContext
from aiogram.fsm.state import State, StatesGroup
from aiogram.types import (
    BotCommand,
    BufferedInputFile,
    CallbackQuery,
    InlineKeyboardButton,
    InlineKeyboardMarkup,
    KeyboardButton,
    Message,
    ReplyKeyboardMarkup,
)
from cryptography.fernet import Fernet
from playwright.async_api import async_playwright

# ============================================================
#                         SOZLAMALAR
# ============================================================
# Token KODDA YOZILMAYDI. Render'da BOT_TOKEN o'zgaruvchisi orqali beriladi.
# Noutbukda ishlatsangiz, shu papkadagi token.txt faylga (faqat token) yozing.
BOT_TOKEN = os.getenv("BOT_TOKEN", "").strip()
if not BOT_TOKEN and Path("token.txt").exists():
    BOT_TOKEN = Path("token.txt").read_text(encoding="utf-8").strip()

# Ma'lumotlar (baza, kalit, zaxira) saqlanadigan papka. Render'da DATA_DIR=/data (Disk) qo'yiladi.
DATA_DIR = Path(os.getenv("DATA_DIR", "."))
DATA_DIR.mkdir(parents=True, exist_ok=True)

ADMIN_ID = 6602050462            # asosiy admin (siz)
# Chekni tekshiradigan adminlar. Masalan: [ADMIN_ID, 111111111, 222222222]
# Har bir admin avval botga kirib /start bosgan bo'lishi kerak.
ADMIN_IDS = [ADMIN_ID]
FILE_ADMINS = tuple(ADMIN_IDS)   # fayldagi adminlar (botdan o'chirib bo'lmaydi)
ADMIN_USERNAME = "@axmatov_uz"

CARD_NUMBER = "5614 6885 0193 1470"
CARD_OWNER = "Axmatov Jamshid"

# Bitta login uchun narx (kalit: (nomi, so'm, kun)). Ota-ona uchun har bir login alohida hisoblanadi.
PLANS = {
    "month": ("1 oy", 7000, 30),
    "year": ("1 yil", 100000, 365),
}
# O'qituvchi PREMIUM narxi (sinfda 75 tagacha o'quvchi). DIQQAT: bu narxlarni o'zingiz belgilang!
TEACHER_PLANS = {
    "month": ("1 oy", 25000, 30),
    "year": ("1 yil", 800000, 356),
}

LOGIN_URL = "https://login.emaktab.uz/"
UTC_OFFSET = 5                   # Toshkent vaqti (UTC+5)
HEADLESS = True                  # False qilsangiz Chrome oynasi ko'rinadi (sinash uchun)
WORKERS = 3                      # bir vaqtda nechta kirish (2 GB RAM da 3 tagacha, 4 GB da 5-6)
MAX_CAPTCHA_TRIES = 3
CAPTCHA_WAIT = 120               # captcha javobini kutish (soniya)
CAPTCHA_AUTO = os.getenv("CAPTCHA_AUTO", "1") != "0"   # Avto-Captcha (ddddocr). O'chirish: CAPTCHA_AUTO=0
CAPTCHA_AUTO_TRIES = 2           # OCR necha marta o'zi urinib ko'radi (keyin foydalanuvchidan so'raydi)
CAPTCHA_MIN_LEN = 3              # captcha raqamlari soni (eng kam)
CAPTCHA_MAX_LEN = 8              # captcha raqamlari soni (eng ko'p)
OCR_EASY = os.getenv("OCR_EASY", "0") == "1"           # qo'shimcha easyocr (og'ir, 2 GB RAM da tavsiya etilmaydi)
MAX_UPLOAD_BYTES = 2_000_000
MAX_ROWS = 1000
BACKUP_KEEP = 5

# Botdan turib o'zgartiriladigan standart qiymatlar (/set buyrug'i bilan)
DEFAULTS = {
    "run_from": "13",        # kunlik kirish oynasi boshi (soat)
    "run_to": "7",           # oynaning oxiri (soat). run_to < run_from bo'lsa oyna ertasi kuniga o'tadi
    "free_limit": "0",       # bepul sinfda o'quvchilar soni (0 = bepul yo'q, faqat Premium)
    "premium_limit": "75",   # PREMIUM o'qituvchining har bir sinfida maksimal o'quvchilar soni
    "free_classes": "0",     # bepul o'qituvchi nechta sinf ocha oladi (0 = Premium kerak)
    "every_days": "2",       # necha kunda bir marta kirish (1 = har kuni)
    "stay": "3",             # saytda turish vaqti (soniya)
    "paused": "0",           # 1 bo'lsa, kunlik kirishlar to'xtatilgan
}

# Sayt selektorlari (sayt o'zgarsa shu yerni to'g'rilaymiz)
LOGIN_INPUT = 'input[name="login"]'
PASS_INPUT = 'input[name="password"]'
SUBMIT_BTN = 'input[type="submit"], button[type="submit"]'
CAPTCHA_IMG = 'img[src*="captcha" i], img[alt*="captcha" i], .captcha img, #captcha img'
CAPTCHA_INPUT = 'input[name*="captcha" i], input[id*="captcha" i]'
ERROR_SELECTORS = [
    ".message--error", ".error", ".errors", ".alert-danger", ".validation-summary-errors",
    '[class*="error" i]', '[class*="invalid" i]',
]
# ============================================================

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s %(levelname)s %(message)s",
    handlers=[logging.FileHandler(DATA_DIR / "bot.log", encoding="utf-8"), logging.StreamHandler()],
)
log = logging.getLogger("emaktab")
logging.getLogger("aiogram").setLevel(logging.WARNING)

# =====================================================================
#        AVTO-CAPTCHA (OCR): test_ocr.py (easyocr) + test_ocr2.py (ddddocr)
# =====================================================================
# Kutubxonalar ixtiyoriy: o'rnatilmagan bo'lsa bot ishlayveradi, captcha qo'lda so'raladi.
try:
    import numpy as np
    import cv2
except Exception:  # noqa: BLE001
    np = None
    cv2 = None

try:
    from PIL import Image, ImageFilter, ImageOps
except Exception:  # noqa: BLE001
    Image = ImageFilter = ImageOps = None

try:
    import ddddocr
except Exception:  # noqa: BLE001
    ddddocr = None

_OCR = None            # ddddocr modeli (birinchi kerak bo'lganda 1 marta yuklanadi)
_EASY = None           # easyocr modeli (faqat OCR_EASY=1 bo'lsa)
_ocr_lock = threading.Lock()
_ocr_error = ""

_DIGIT_FIX = str.maketrans({
    "O": "0", "o": "0", "Q": "0", "D": "0",
    "I": "1", "l": "1", "i": "1", "|": "1", "!": "1",
    "Z": "2", "z": "2",
    "S": "5", "s": "5",
    "G": "6", "b": "6",
    "T": "7",
    "B": "8",
    "g": "9", "q": "9",
})


def ocr_available() -> bool:
    return bool(CAPTCHA_AUTO and ddddocr is not None and Image is not None)


def get_ocr():
    """ddddocr modelini 1 marta yuklaydi (test_ocr2.py dagi OCR)."""
    global _OCR, _ocr_error
    if _OCR is None:
        try:
            _OCR = ddddocr.DdddOcr(show_ad=False)
        except TypeError:          # ddddocr ning yangi versiyalarida show_ad yo'q
            _OCR = ddddocr.DdddOcr()
        except Exception as e:     # noqa: BLE001
            _ocr_error = type(e).__name__
            raise
    return _OCR


def get_easy_reader():
    """easyocr modelini 1 marta yuklaydi (test_ocr.py dagi READER). Faqat OCR_EASY=1 bo'lganda."""
    global _EASY
    if _EASY is None:
        import easyocr  # og'ir kutubxona, shuning uchun faqat kerak bo'lganda
        _EASY = easyocr.Reader(["en"], gpu=False)
    return _EASY


# ---------------------- test_ocr.py (easyocr) ----------------------
def preprocess_image(img):
    """Xira yoki aralash fonli rasmlarda harf/raqamni aniqroq ko'rsatish uchun ishlov beradi."""
    gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
    clahe = cv2.createCLAHE(clipLimit=2.0, tileGridSize=(8, 8))
    return clahe.apply(gray)


def read_from_array(img, allowlist: str | None = None) -> dict:
    """
    OpenCV rasm massividan matn/raqam ajratadi.
    allowlist masalan '0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ' ko'rinishida berilishi mumkin.
    """
    enhanced = preprocess_image(img)

    kwargs = {"detail": 0}
    if allowlist:
        kwargs["allowlist"] = allowlist

    texts = get_easy_reader().readtext(enhanced, **kwargs)
    return {"texts": texts, "full_text": " ".join(texts)}


def read_from_file(path: str, allowlist: str | None = None) -> dict:
    """Fayldan rasmni o'qib, matnni ajratadi."""
    file = Path(path)
    if not file.exists():
        raise FileNotFoundError(f"Rasm topilmadi: {file}")

    img = cv2.imread(str(file))
    if img is None:
        raise ValueError(f"Rasmni o'qib bo'lmadi (format noto'g'ri bo'lishi mumkin): {file}")

    return read_from_array(img, allowlist)


# ---------------------- test_ocr2.py (ddddocr) ----------------------
def prepare(path_or_bytes, scale=3) -> bytes:
    """Rasmni kattalashtirib, shovqinni tozalaydi. Fayl yo'li ham, PNG baytlari ham qabul qilinadi."""
    if isinstance(path_or_bytes, (bytes, bytearray)):
        img = Image.open(io.BytesIO(bytes(path_or_bytes))).convert("L")
    else:
        img = Image.open(path_or_bytes).convert("L")
    img = img.resize((img.width * scale, img.height * scale), Image.LANCZOS)
    img = img.filter(ImageFilter.MedianFilter(3))
    img = ImageOps.autocontrast(img)
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue()


def prepare_strong(png: bytes, scale=4) -> bytes:
    """Qayta urinish uchun kuchliroq tozalash: kattalashtirish + shovqin + qora-oq (threshold)."""
    img = Image.open(io.BytesIO(png)).convert("L")
    img = img.resize((img.width * scale, img.height * scale), Image.LANCZOS)
    img = img.filter(ImageFilter.MedianFilter(5))
    img = ImageOps.autocontrast(img, cutoff=2)
    thr = 128
    try:
        hist = img.histogram()
        total = sum(hist)
        acc = 0
        for i, c in enumerate(hist):       # o'rtacha emas, median yorqinlik bo'yicha chegara
            acc += c
            if acc >= total * 0.5:
                thr = max(60, min(190, i - 10))
                break
    except Exception:  # noqa: BLE001
        pass
    img = img.point(lambda p: 255 if p > thr else 0)
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue()


def read_image(path) -> dict:
    """Fayl yoki baytlardan ddddocr bilan o'qiydi: original va tozalangan variantlar."""
    if isinstance(path, (bytes, bytearray)):
        raw = bytes(path)
    else:
        file = Path(path)
        if not file.exists():
            raise FileNotFoundError(f"Rasm topilmadi: {file}")
        raw = file.read_bytes()
    ocr = get_ocr()
    with _ocr_lock:
        return {
            "original": ocr.classification(raw),
            "tozalangan": ocr.classification(prepare(raw)),
        }


# ---------------------- botga ulash ----------------------
def clean_digits(text: str) -> str:
    """OCR javobidan faqat raqamlarni qoldiradi (O->0, l->1, S->5 kabi odatiy adashishlarni to'g'rilaydi)."""
    return re.sub(r"\D", "", (text or "").translate(_DIGIT_FIX))


def _valid(code: str) -> bool:
    return CAPTCHA_MIN_LEN <= len(code) <= CAPTCHA_MAX_LEN


def ocr_captcha(png: bytes, attempt: int = 0) -> str | None:
    """
    Captcha rasmidan raqamlarni ajratadi (alohida oqimda chaqiriladi). O'qiy olmasa None.
    attempt=0: tozalangan + original; attempt>=1: kuchliroq tozalash bilan qayta urinish.
    Bir nechta variant natijasidan eng ko'p takrorlanganini tanlaydi.
    """
    if not ocr_available():
        return None
    ocr = get_ocr()
    variants: list[bytes] = []
    if attempt == 0:
        variants += [prepare(png), png, prepare(png, scale=2)]
    else:
        variants += [prepare_strong(png), prepare(png, scale=4), prepare_strong(png, scale=3), png]

    found: list[str] = []
    with _ocr_lock:
        for v in variants:
            try:
                code = clean_digits(ocr.classification(v))
            except Exception as e:  # noqa: BLE001
                log.warning("ddddocr xato: %s", type(e).__name__)
                continue
            if _valid(code):
                found.append(code)

    # ixtiyoriy: easyocr (faqat OCR_EASY=1 va ddddocr ikki variantda bir xil javob bermagan bo'lsa)
    if OCR_EASY and cv2 is not None and np is not None:
        counts = {c: found.count(c) for c in set(found)}
        if not counts or max(counts.values()) < 2:
            try:
                arr = cv2.imdecode(np.frombuffer(png, np.uint8), cv2.IMREAD_COLOR)
                if arr is not None:
                    with _ocr_lock:
                        res = read_from_array(arr, "0123456789")
                    code = clean_digits(res["full_text"])
                    if _valid(code):
                        found.append(code)
            except Exception as e:  # noqa: BLE001
                log.warning("easyocr xato: %s", type(e).__name__)

    if not found:
        return None
    best = max(dict.fromkeys(found), key=found.count)   # teng bo'lsa — birinchisi
    return best


def ocr_status_line() -> str:
    if not CAPTCHA_AUTO:
        return "ℹ️ Avto-Captcha: o'chirilgan (CAPTCHA_AUTO=0)"
    if ddddocr is None:
        return "⚠️ Avto-Captcha: ddddocr o'rnatilmagan (pip install ddddocr) — captcha qo'lda so'raladi"
    if Image is None:
        return "⚠️ Avto-Captcha: Pillow o'rnatilmagan — captcha qo'lda so'raladi"
    return "✅ Avto-Captcha: ddddocr tayyor" + (" + easyocr" if OCR_EASY else "")


def _ocr_cli() -> None:
    """Terminaldan sinash: python bot.py --ocr rasm.png   |   python bot.py --ocr-easy rasm.jpg [allowlist]"""
    mode = sys.argv[1]
    if len(sys.argv) < 3:
        print("Ishlatish:  python bot.py --ocr rasm.png            (ddddocr, test_ocr2.py)")
        print("            python bot.py --ocr-easy rasm.jpg [allowlist]   (easyocr, test_ocr.py)")
        print("Masalan:    python bot.py --ocr-easy rasm.jpg 0123456789")
        sys.exit(1)
    path = sys.argv[2]
    if mode == "--ocr":
        print("\n--- NATIJA ---")
        for name, text in read_image(path).items():
            print(f"{name}: {text!r}")
        print(f"bot uchun tanlangan: {ocr_captcha(Path(path).read_bytes())!r}")
    else:
        allowlist = sys.argv[3] if len(sys.argv) > 3 else None
        result = read_from_file(path, allowlist)
        print("\n--- NATIJA ---")
        if result["texts"]:
            for i, text in enumerate(result["texts"], start=1):
                print(f"{i}. {text}")
            print("\nTo'liq matn:", result["full_text"])
        else:
            print("Hech narsa topilmadi.")


if len(sys.argv) > 1 and sys.argv[1] in ("--ocr", "--ocr-easy"):
    _ocr_cli()
    sys.exit(0)


TZ = timezone(timedelta(hours=UTC_OFFSET))

# ------------------------- parollarni shifrlash -------------------------
KEY_FILE = DATA_DIR / "secret.key"
if os.getenv("FERNET_KEY"):
    fernet = Fernet(os.environ["FERNET_KEY"].strip().encode())
else:
    if not KEY_FILE.exists():
        KEY_FILE.write_bytes(Fernet.generate_key())
    fernet = Fernet(KEY_FILE.read_bytes())

# ------------------------------ baza ------------------------------------
db = sqlite3.connect(str(DATA_DIR / "bot.db"), check_same_thread=False)
db.row_factory = sqlite3.Row


def dbx(sql, args=()):
    cur = db.execute(sql, args)
    db.commit()
    return cur


def dbq(sql, args=()):
    return db.execute(sql, args).fetchall()


def dbq1(sql, args=()):
    return db.execute(sql, args).fetchone()


db.executescript(
    """
CREATE TABLE IF NOT EXISTS accounts (
    id INTEGER PRIMARY KEY AUTOINCREMENT, tg_id INTEGER, login TEXT, password BLOB, active_until TEXT);
CREATE TABLE IF NOT EXISTS payments (
    id INTEGER PRIMARY KEY AUTOINCREMENT, tg_id INTEGER, account_id INTEGER,
    plan TEXT, amount INTEGER, status TEXT, created TEXT);
CREATE TABLE IF NOT EXISTS payment_msgs (pay_id INTEGER, admin_id INTEGER, message_id INTEGER, caption TEXT);
CREATE TABLE IF NOT EXISTS stickers (kind TEXT PRIMARY KEY, file_id TEXT);
CREATE TABLE IF NOT EXISTS users (
    tg_id INTEGER PRIMARY KEY, name TEXT, username TEXT, consent_at TEXT, joined TEXT, premium_until TEXT);
CREATE TABLE IF NOT EXISTS classes (
    id INTEGER PRIMARY KEY AUTOINCREMENT, tg_id INTEGER, name TEXT, created TEXT);
CREATE TABLE IF NOT EXISTS settings (key TEXT PRIMARY KEY, value TEXT);
CREATE TABLE IF NOT EXISTS payment_effects (pay_id INTEGER, account_id INTEGER);
CREATE TABLE IF NOT EXISTS admin_log (id INTEGER PRIMARY KEY AUTOINCREMENT, at TEXT, admin_id INTEGER, action TEXT, detail TEXT);
CREATE TABLE IF NOT EXISTS runlog (
    id INTEGER PRIMARY KEY AUTOINCREMENT, day TEXT, account_id INTEGER, tg_id INTEGER,
    login TEXT, status TEXT, field TEXT, message TEXT, at TEXT);
"""
)


def add_column(table: str, column: str, decl: str):
    cols = [r["name"] for r in db.execute(f"PRAGMA table_info({table})").fetchall()]
    if column not in cols:
        db.execute(f"ALTER TABLE {table} ADD COLUMN {column} {decl}")
        db.commit()


for _t, _c, _d in [
    ("accounts", "role", "TEXT DEFAULT 'student'"),
    ("accounts", "family_id", "INTEGER"),
    ("accounts", "class_id", "INTEGER"),
    ("accounts", "label", "TEXT"),
    ("accounts", "status", "TEXT DEFAULT 'new'"),
    ("accounts", "last_run", "TEXT"),
    ("accounts", "last_ok", "TEXT"),
    ("accounts", "last_error", "TEXT"),
    ("accounts", "slot", "TEXT"),
    ("accounts", "slot_date", "TEXT"),
    ("users", "blocked", "INTEGER DEFAULT 0"),
    ("payments", "days", "INTEGER"),
    ("payments", "paid", "INTEGER"),
    ("payments", "kind", "TEXT DEFAULT 'account'"),
    ("payments", "cnt", "INTEGER DEFAULT 1"),
]:
    add_column(_t, _c, _d)


def get_set(key: str) -> str:
    row = dbq1("SELECT value FROM settings WHERE key = ?", (key,))
    if row is not None and row["value"] is not None:
        return row["value"]
    return DEFAULTS.get(key, "")


def put_set(key: str, value: str):
    dbx("INSERT OR REPLACE INTO settings (key, value) VALUES (?, ?)", (key, str(value)))


def get_int(key: str) -> int:
    try:
        return int(get_set(key))
    except ValueError:
        return int(DEFAULTS.get(key, "0"))


# ------------------------------ vaqt ------------------------------------
def now_local() -> datetime:
    return datetime.now(TZ)


def today() -> date:
    return now_local().date()


def run_day() -> date:
    """Ish kuni: oynaning boshlanish soatidan boshlanadi (masalan 13:00 dan ertasi 13:00 gacha).
    Shunda 13:00 -> 07:00 oynasi yarim tunda ikkiga bo'linib ketmaydi."""
    a = get_int("run_from")
    return (now_local() - timedelta(hours=a)).date()


def today_s() -> str:
    return run_day().isoformat()


def window_len_hours() -> int:
    a, b = get_int("run_from"), get_int("run_to")
    if a == b:
        return 0
    return (b - a) if b > a else (b + 24 - a)


def window_end(d: date) -> datetime:
    a = get_int("run_from")
    return datetime(d.year, d.month, d.day, a, tzinfo=TZ) + timedelta(hours=window_len_hours())


def in_window() -> bool:
    a, b = get_int("run_from"), get_int("run_to")
    hr = now_local().hour
    if a < b:
        return a <= hr < b
    if a > b:
        return hr >= a or hr < b
    return True


def h(s) -> str:
    # Telegram HTML uchun faqat & < > ni almashtirish kifoya (tirnoq/apostrofga tegmaymiz)
    return html.escape(str(s if s is not None else ""), quote=False)


def money(n: int) -> str:
    return f"{int(n):,}".replace(",", " ")


def is_active_date(until) -> bool:
    return bool(until) and date.fromisoformat(until) >= today()


def extend_date(current, days: int) -> date:
    base = today()
    if current and date.fromisoformat(current) > base:
        base = date.fromisoformat(current)
    return base + timedelta(days=days)


# ---------------------- foydalanuvchi va premium ------------------------
def upsert_user(u):
    exists = dbq1("SELECT tg_id FROM users WHERE tg_id = ?", (u.id,))
    if exists:
        dbx("UPDATE users SET name = ?, username = ? WHERE tg_id = ?", (u.full_name, u.username, u.id))
    else:
        dbx(
            "INSERT INTO users (tg_id, name, username, joined) VALUES (?, ?, ?, ?)",
            (u.id, u.full_name, u.username, now_local().isoformat(timespec="seconds")),
        )


def has_consent(tg_id: int) -> bool:
    row = dbq1("SELECT consent_at FROM users WHERE tg_id = ?", (tg_id,))
    return bool(row and row["consent_at"])


def is_blocked(tg_id: int) -> bool:
    row = dbq1("SELECT blocked FROM users WHERE tg_id = ?", (tg_id,))
    return bool(row and row["blocked"])


def premium_active(tg_id: int) -> bool:
    row = dbq1("SELECT premium_until FROM users WHERE tg_id = ?", (tg_id,))
    return bool(row and is_active_date(row["premium_until"]))


def alog(admin_id: int, action: str, detail: str = ""):
    """Adminlar harakatlari jurnali (kim nima qilgani)."""
    dbx("INSERT INTO admin_log (at, admin_id, action, detail) VALUES (?, ?, ?, ?)",
        (now_local().isoformat(timespec="seconds"), admin_id, action, str(detail)[:300]))
    dbx("DELETE FROM admin_log WHERE id < (SELECT MAX(id) FROM admin_log) - 1000")


def load_extra_admins():
    for part in get_set("extra_admins").split(","):
        part = part.strip()
        if part.lstrip("-").isdigit() and int(part) not in ADMIN_IDS:
            ADMIN_IDS.append(int(part))


def save_extra_admins():
    extra = [a for a in ADMIN_IDS if a not in FILE_ADMINS]
    put_set("extra_admins", ",".join(str(a) for a in extra))


load_extra_admins()


def next_family_id() -> int:
    val = int(get_set("family_seq") or 0) + 1
    put_set("family_seq", str(val))
    return val


# =====================================================================
#                  EXCEL / FAYL O'QISH VA HISOBOT
# =====================================================================
@dataclass
class Entry:
    row: int
    login: str
    password: str
    label: str = ""
    group: int | None = None
    fld: str = ""          # xato joyi: login / parol / both
    msg: str = ""
    status: str = ""       # ok/auth/invalid/dup/limit/captcha/tech/cancel/new


STATUS_UZ = {
    "ok": "✅ Kirdi",
    "auth": "❌ Login yoki parol xato",
    "invalid": "⚠️ Format xato",
    "limit": "🚫 Sinf limitidan oshdi",
    "dup": "♻️ Takrorlangan",
    "captcha": "🔒 Captcha javobi kelmadi",
    "tech": "🛠 Sayt xatosi (keyin qayta uriniladi)",
    "cancel": "⏹ Bekor qilindi",
    "new": "⏳ Hali kirilmagan",
}
FIELD_UZ = {"login": "Login", "parol": "Parol", "both": "Login yoki parol"}

HEADER_WORDS = {
    "login", "логин", "username", "user", "parol", "пароль", "password", "pass",
    "ona_login", "ota_login", "ona_parol", "ota_parol",
}


def _cell(v) -> str:
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()


def read_table(path: Path, filename: str) -> list[tuple[int, list[str]]]:
    """Faylni (xlsx/csv/txt) qatorlar ro'yxatiga o'giradi: [(qator_raqami, [kataklar])]."""
    ext = filename.lower().rsplit(".", 1)[-1] if "." in filename else ""
    rows: list[tuple[int, list[str]]] = []
    if ext in ("xlsx", "xlsm"):
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        try:
            ws = wb.worksheets[0]
            for i, r in enumerate(ws.iter_rows(values_only=True), start=1):
                cells = [_cell(c) for c in r]
                if any(cells):
                    rows.append((i, cells))
        finally:
            wb.close()
    elif ext in ("csv", "txt"):
        text = path.read_bytes().decode("utf-8-sig", errors="replace")
        for i, line in enumerate(text.splitlines(), start=1):
            line = line.strip()
            if not line:
                continue
            for d in ("\t", ";", ",", ":", " "):
                if d in line:
                    cells = [c.strip() for c in line.split(d, 1)]
                    break
            else:
                cells = [line]
            rows.append((i, cells))
    else:
        raise ValueError("Faqat .xlsx, .csv yoki .txt fayl qabul qilinadi")
    return rows


def drop_header(rows):
    if rows and any(c.lower() in HEADER_WORDS for c in rows[0][1]):
        return rows[1:]
    return rows


def validate_cred(login: str, password: str):
    if not login:
        return ("login", "login bo'sh")
    if not password:
        return ("parol", "parol bo'sh")
    if any(ch.isspace() for ch in login):
        return ("login", "loginda bo'sh joy bor")
    if len(login) > 80:
        return ("login", "login juda uzun")
    if len(password) > 100:
        return ("parol", "parol juda uzun")
    return None


def rows_to_entries(rows, role: str) -> list[Entry]:
    """role: 'parent' bo'lsa har qator oila (ona, ota); aks holda har qator bitta login."""
    rows = drop_header(rows)
    entries: list[Entry] = []
    gid = 0
    for row_no, cells in rows:
        cells = list(cells)
        # "login:parol" bitta katakda bo'lsa ajratamiz
        if (len(cells) == 1 or (len(cells) > 1 and not cells[1])) and cells and cells[0].count(":") == 1:
            a, b = cells[0].split(":", 1)
            cells = [a.strip(), b.strip()] + cells[2:]
        if role == "parent":
            gid += 1
            has_father = len(cells) >= 4 and bool(cells[2] or cells[3])
            login = cells[0] if cells else ""
            pw = cells[1] if len(cells) > 1 else ""
            entries.append(Entry(row_no, login, pw, "ona" if has_father else "", gid))
            if has_father:
                entries.append(Entry(row_no, cells[2], cells[3], "ota", gid))
        else:
            login = cells[0] if cells else ""
            pw = cells[1] if len(cells) > 1 else ""
            label = cells[2] if len(cells) > 2 else ""
            entries.append(Entry(row_no, login, pw, label))
    return entries


def build_report(entries: list[Entry], title: str = "Natija") -> bytes:
    """Excel hisobot: har bir qator uchun holat, xato joyi qizil bilan belgilanadi.
    Parollar hisobotda yashirin (******) ko'rsatiladi."""
    GREEN = PatternFill("solid", fgColor="C6EFCE")
    RED = PatternFill("solid", fgColor="FFC7CE")
    YELLOW = PatternFill("solid", fgColor="FFEB9C")
    GRAY = PatternFill("solid", fgColor="E7E6E6")
    BAD = PatternFill("solid", fgColor="FF8080")
    HEAD = PatternFill("solid", fgColor="305496")
    headers = ["№", "Qator", "Login", "Parol", "Holat", "Xato joyi", "Izoh"]

    def fill_for(status):
        return {"ok": GREEN, "auth": RED, "invalid": RED, "limit": RED, "dup": GRAY}.get(status, YELLOW)

    def write_sheet(ws, items):
        ws.append(headers)
        for c in ws[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = HEAD
            c.alignment = Alignment(horizontal="center")
        for i, e in enumerate(items, start=1):
            pw = "******" if e.password else "(bo'sh)"
            ws.append([
                i, e.row, e.login or "(bo'sh)", pw, STATUS_UZ.get(e.status, e.status),
                FIELD_UZ.get(e.fld, ""), e.msg,
            ])
            r = ws.max_row
            f = fill_for(e.status)
            for col in range(1, 8):
                ws.cell(row=r, column=col).fill = f
            if e.fld in ("login", "both"):
                ws.cell(row=r, column=3).fill = BAD
                ws.cell(row=r, column=3).font = Font(bold=True)
            if e.fld in ("parol", "both"):
                ws.cell(row=r, column=4).fill = BAD
                ws.cell(row=r, column=4).font = Font(bold=True)
        widths = [6, 8, 30, 12, 34, 18, 50]
        for idx, w in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(idx)].width = w
        ws.freeze_panes = "A2"

    wb = openpyxl.Workbook()
    ws1 = wb.active
    ws1.title = "Natija"
    write_sheet(ws1, entries)
    ws2 = wb.create_sheet("Xatolar")
    write_sheet(ws2, [e for e in entries if e.status != "ok"])
    ws3 = wb.create_sheet("Xulosa")
    ws3.append([title])
    ws3["A1"].font = Font(bold=True, size=13)
    ws3.append([])
    counts: dict[str, int] = {}
    for e in entries:
        counts[e.status] = counts.get(e.status, 0) + 1
    ws3.append(["Jami", len(entries)])
    for st, n in counts.items():
        ws3.append([STATUS_UZ.get(st, st), n])
    ws3.column_dimensions["A"].width = 40
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def build_template(kind: str) -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    if kind == "par":
        ws.title = "Ota-onalar"
        ws.append(["ona_login", "ona_parol", "ota_login", "ota_parol"])
        ws.append(["misol.ona", "parol123", "misol.ota", "parol456"])
        ws.append(["faqat.ona", "parol789", "", ""])
        for col, w in zip("ABCD", [24, 18, 24, 18]):
            ws.column_dimensions[col].width = w
    else:
        ws.title = "Loginlar"
        ws.append(["login", "parol", "ism (ixtiyoriy)"])
        ws.append(["misol.login", "parol123", "Ali Valiyev"])
        for col, w in zip("ABC", [26, 18, 26]):
            ws.column_dimensions[col].width = w
    for c in ws[1]:
        c.font = Font(bold=True)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def summarize(entries: list[Entry]) -> dict[str, int]:
    out: dict[str, int] = {}
    for e in entries:
        out[e.status] = out.get(e.status, 0) + 1
    return out


# =====================================================================
#                   SAYTGA KIRISH (BRAUZER) MEXANIZMI
# =====================================================================
@dataclass
class LoginResult:
    kind: str            # ok / auth / captcha / tech
    fld: str = ""        # login / parol / both
    msg: str = ""


if ":" not in BOT_TOKEN:
    print("BOT_TOKEN topilmadi! Render'da BOT_TOKEN o'zgaruvchisini qo'shing (yoki token.txt ga yozing).")
    sys.exit(1)

bot = Bot(BOT_TOKEN, default=DefaultBotProperties(parse_mode="HTML"))
dp = Dispatcher()

pending: dict[int, asyncio.Future] = {}      # captcha javobini kutayotganlar
browser_sem = asyncio.Semaphore(WORKERS)
_pw = None
_browser = None
tech_streak = 0


async def get_browser():
    global _pw, _browser
    if _pw is None:
        _pw = await async_playwright().start()
    if _browser is None or not _browser.is_connected():
        _browser = await _pw.chromium.launch(
            headless=HEADLESS,
            args=["--disable-dev-shm-usage", "--disable-gpu", "--no-sandbox"],
        )
    return _browser


async def wait_text(user_id: int, timeout: int):
    loop = asyncio.get_running_loop()
    fut = loop.create_future()
    pending[user_id] = fut
    try:
        return (await asyncio.wait_for(fut, timeout)).strip()
    except asyncio.TimeoutError:
        return None
    finally:
        pending.pop(user_id, None)


async def grab_error_text(page) -> str:
    for sel in ERROR_SELECTORS:
        try:
            loc = page.locator(sel).first
            if await loc.count() and await loc.is_visible():
                t = (await loc.inner_text()).strip()
                if t:
                    return " ".join(t.split())[:200]
        except Exception:
            continue
    return ""


def field_from_text(text: str) -> str:
    t = text.lower()
    has_p = any(w in t for w in ("parol", "пароль", "password"))
    has_l = any(w in t for w in ("login", "логин"))
    if has_p and not has_l:
        return "parol"
    if has_l and not has_p:
        return "login"
    return "both"


def looks_like_captcha_error(text: str) -> bool:
    t = text.lower()
    return any(w in t for w in ("captcha", "kapcha", "капча", "tasdiqlash kodi", "rasmdagi", "проверочн", "код с картинки"))


async def captcha_visible(page):
    """Captcha rasmi hozir sahifada ko'rinib turgan bo'lsa locator qaytaradi, yo'q bo'lsa None."""
    try:
        cap = page.locator(CAPTCHA_IMG).first
        if await cap.count() == 0 or not await cap.is_visible():
            return None
        try:  # rasm to'liq yuklanishini kutamiz
            await cap.evaluate(
                "el => (el.complete && el.naturalWidth > 0) ? true : "
                "new Promise(r => { el.onload = () => r(true); setTimeout(() => r(true), 4000); })"
            )
        except Exception:
            pass
        await page.wait_for_timeout(300)
        return cap
    except Exception:
        return None


async def attempt_login(tg_id: int, login: str, password: str, stay: int) -> LoginResult:
    """Bitta akkauntga kirib-chiqadi. Parol xato bo'lsa QAYTA URINMAYDI (akkaunt bloklanmasligi uchun).

    MUHIM: eMaktab ba'zan captchani darrov emas, birinchi "Kirish" bosilgandan KEYIN chiqaradi.
    Shuning uchun har urinishdan keyin captcha paydo bo'ldimi-yo'qmi tekshiriladi.
    """
    global tech_streak
    async with browser_sem:
        ctx = None
        try:
            browser = await get_browser()
            ctx = await browser.new_context()
            page = await ctx.new_page()
            page.set_default_timeout(20000)
            await page.goto(LOGIN_URL, wait_until="domcontentloaded")
            tries = 0
            auto_tries = 0
            while True:
                tries += 1
                await page.fill(LOGIN_INPUT, login)
                await page.fill(PASS_INPUT, password)
                used_captcha = False
                used_auto = False
                cap = await captcha_visible(page)
                if cap is not None:
                    png = await cap.screenshot()
                    code = None
                    # 1) Avto-Captcha: OCR alohida oqimda ishlaydi (bot qotib qolmaydi)
                    if ocr_available() and auto_tries < CAPTCHA_AUTO_TRIES:
                        try:
                            code = await asyncio.to_thread(ocr_captcha, png, auto_tries)
                        except Exception as e:  # noqa: BLE001
                            log.warning("avto-captcha xatosi: %s", type(e).__name__)
                            code = None
                        if code:
                            auto_tries += 1
                            used_auto = True
                            log.info("avto-captcha o'qidi: login=%s urinish=%s kod=%s", login, auto_tries, code)
                        else:
                            log.info("avto-captcha o'qiy olmadi: login=%s -> foydalanuvchidan so'raladi", login)
                    # 2) Zaxira: foydalanuvchiga rasm yuborib, qo'lda kiritishini so'raymiz
                    if not code:
                        try:
                            await bot.send_photo(
                                tg_id,
                                BufferedInputFile(png, "captcha.png"),
                                caption=f"🔐 <b>{h(login)}</b> akkaunti uchun rasmdagi raqamlarni yozib yuboring:",
                            )
                        except Exception:
                            return LoginResult("tech", "", "captcha rasmini yuborib bo'lmadi")
                        code = await wait_text(tg_id, CAPTCHA_WAIT)
                        if not code:
                            return LoginResult("captcha", "", "captcha kodi kelmadi")
                    await page.fill(CAPTCHA_INPUT, code)
                    used_captcha = True
                await page.click(SUBMIT_BTN)
                await page.wait_for_timeout(1200)
                try:
                    await page.wait_for_load_state("networkidle")
                except Exception:
                    pass
                if await page.locator(PASS_INPUT).count() == 0:
                    tech_streak = 0
                    await asyncio.sleep(stay)
                    try:
                        await page.get_by_text("Chiqish", exact=False).first.click(timeout=4000)
                        await page.wait_for_load_state("networkidle")
                    except Exception:
                        pass
                    return LoginResult("ok")

                err = await grab_error_text(page)
                cap_now = await captcha_visible(page)
                log.info("kirish javobi: login=%s captcha_oldin=%s captcha_hozir=%s xato=%r",
                         login, used_captcha, cap_now is not None, err)

                if tries < MAX_CAPTCHA_TRIES and cap_now is not None:
                    # 1) captcha endi paydo bo'ldi (oldin yo'q edi) -> parol xato DEMAYMIZ, captcha so'raymiz
                    # 2) captcha xato kiritilgan yoki sayt aniq xabar bermagan -> yana so'raymiz
                    if not used_captcha or looks_like_captcha_error(err) or not err:
                        if used_auto:
                            tries -= 1   # avto urinish qo'lda kiritish imkoniyatini yemasin
                        continue

                tech_streak = 0
                if looks_like_captcha_error(err):
                    return LoginResult("captcha", "", "captcha noto'g'ri kiritildi")
                if not err:
                    err = "Login yoki parol noto'g'ri"
                return LoginResult("auth", field_from_text(err), err)
        except Exception as e:
            tech_streak += 1
            log.warning("kirishda texnik xato: %s", type(e).__name__)
            return LoginResult("tech", "", f"{type(e).__name__}")
        finally:
            if ctx is not None:
                try:
                    await ctx.close()
                except Exception:
                    pass


async def alert_admins(text: str):
    for admin_id in ADMIN_IDS:
        try:
            await bot.send_message(admin_id, text)
        except Exception:
            pass


# =====================================================================
#            AKKAUNTLAR: FAOLLIK QOIDALARI VA SAQLASH
# =====================================================================
class _IdSet(set):
    """Bepul limit ichidagi akkaunt id lari; .over_cap — Premium limitidan oshganlar."""
    over_cap: set = set()


def free_class_ids() -> _IdSet:
    """Bepul limit ichidagi sinf o'quvchilari (har sinfda dastlabki N ta).
    .over_cap ichida esa Premium limiti (premium_limit) dan oshib ketganlar bo'ladi."""
    limit = get_int("free_limit")
    prem_limit = get_int("premium_limit")
    ids = _IdSet()
    ids.over_cap = set()
    per_class: dict[int, int] = {}
    for r in dbq("SELECT id, class_id FROM accounts WHERE class_id IS NOT NULL ORDER BY id"):
        n = per_class.get(r["class_id"], 0)
        if n < limit:
            ids.add(r["id"])
        if n >= prem_limit:
            ids.over_cap.add(r["id"])
        per_class[r["class_id"]] = n + 1
    return ids


def account_active(r, free_ids: set[int] | None = None) -> bool:
    if r["class_id"]:
        if free_ids is None:
            free_ids = free_class_ids()
        if premium_active(r["tg_id"]):
            # Premium ham cheksiz emas: har sinfda premium_limit (75) tagacha
            return r["id"] not in getattr(free_ids, "over_cap", set())
        return r["id"] in free_ids
    return is_active_date(r["active_until"])


def eligible_accounts():
    free_ids = free_class_ids()
    out = []
    for r in dbq("SELECT * FROM accounts ORDER BY id"):
        if (r["status"] or "") == "auth_error":
            continue
        if account_active(r, free_ids):
            out.append(r)
    return out


def save_account(tg_id: int, e: Entry, role: str, class_id, family_id, ok: bool) -> int:
    enc = fernet.encrypt(e.password.encode())
    row = dbq1(
        "SELECT id FROM accounts WHERE tg_id = ? AND lower(login) = lower(?) "
        "AND COALESCE(class_id, 0) = COALESCE(?, 0)",
        (tg_id, e.login, class_id),
    )
    status = "ok" if ok else "new"
    last_ok = now_local().isoformat(timespec="seconds") if ok else None
    last_run = today_s() if ok else None
    if row:
        dbx(
            "UPDATE accounts SET password = ?, role = ?, family_id = COALESCE(?, family_id), label = ?, "
            "status = ?, last_error = NULL, last_run = COALESCE(?, last_run), last_ok = COALESCE(?, last_ok) "
            "WHERE id = ?",
            (enc, role, family_id, e.label, status, last_run, last_ok, row["id"]),
        )
        return row["id"]
    cur = dbx(
        "INSERT INTO accounts (tg_id, login, password, role, family_id, class_id, label, status, last_run, last_ok) "
        "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
        (tg_id, e.login, enc, role, family_id, class_id, e.label, status, last_run, last_ok),
    )
    return cur.lastrowid


# =====================================================================
#          YUKLANGAN RO'YXATNI TEKSHIRISH (KETMA-KET KIRISH)
# =====================================================================
cancel_flags: set[int] = set()
uploading: set[int] = set()


def cancel_kb(tg_id: int):
    return InlineKeyboardMarkup(
        inline_keyboard=[[InlineKeyboardButton(text="⏹ To'xtatish", callback_data=f"bcancel:{tg_id}")]]
    )


async def safe_edit(chat_id: int, message_id: int, text: str, markup=None):
    try:
        await bot.edit_message_text(chat_id=chat_id, message_id=message_id, text=text, reply_markup=markup)
    except Exception:
        pass


async def process_entries(chat_id: int, tg_id: int, entries: list[Entry], role: str, class_id=None,
                          show_progress: bool = True) -> list[Entry]:
    """Formatni tekshiradi, sinf limitini qo'llaydi, har birini ketma-ket sinab ko'radi va
    muvaffaqiyatlilarini saqlaydi. Xato (login/parol noto'g'ri) bo'lganlar SAQLANMAYDI."""
    seen: set[str] = set()
    for e in entries:
        problem = validate_cred(e.login, e.password)
        if problem:
            e.status, e.fld, e.msg = "invalid", problem[0], problem[1]
            continue
        key = e.login.lower()
        if key in seen:
            e.status, e.msg = "dup", "faylda takrorlangan"
            continue
        seen.add(key)

    if class_id:
        prem = premium_active(tg_id)
        limit = get_int("premium_limit") if prem else get_int("free_limit")
        existing = {r["login"].lower() for r in dbq("SELECT login FROM accounts WHERE class_id = ?", (class_id,))}
        used = len(existing)
        for e in entries:
            if e.status or e.login.lower() in existing:
                continue
            if used >= limit:
                if prem:
                    e.status, e.msg = "limit", f"sinfda {limit} tagacha o'quvchi mumkin (Premium limiti)"
                else:
                    e.status, e.msg = "limit", "o'quvchi qo'shish uchun Premium kerak"
                continue
            used += 1

    todo = [e for e in entries if not e.status]
    msg_id = None
    if show_progress and len(todo) > 1:
        m = await bot.send_message(chat_id, f"⏳ Tekshirilmoqda: 0/{len(todo)}", reply_markup=cancel_kb(tg_id))
        msg_id = m.message_id
    cancel_flags.discard(tg_id)

    fam: dict[int, int] = {}
    tech_run = 0
    last_edit = 0.0
    for i, e in enumerate(todo, start=1):
        if tg_id in cancel_flags:
            for rest in todo[i - 1:]:
                rest.status, rest.msg = "cancel", "foydalanuvchi to'xtatdi"
            break
        if tech_run >= 3:
            for rest in todo[i - 1:]:
                rest.status, rest.msg = "tech", "sayt javob bermadi, kechqurun qayta uriniladi"
                family_id = None
                if rest.group is not None:
                    family_id = fam.setdefault(rest.group, next_family_id())
                save_account(tg_id, rest, role, class_id, family_id, ok=False)
            await alert_admins("⚠️ Sayt javob bermayapti: ketma-ket 3 ta texnik xato. eMaktab ishlayaptimi?")
            break
        res = await attempt_login(tg_id, e.login, e.password, stay=min(get_int("stay"), 3))
        e.status, e.fld, e.msg = res.kind, res.fld, res.msg
        tech_run = tech_run + 1 if res.kind == "tech" else 0
        if res.kind in ("ok", "tech", "captcha"):
            family_id = fam.setdefault(e.group, next_family_id()) if e.group is not None else None
            save_account(tg_id, e, role, class_id, family_id, ok=(res.kind == "ok"))
        if msg_id and (time.time() - last_edit > 4 or i == len(todo)):
            last_edit = time.time()
            ok_n = sum(1 for x in todo[:i] if x.status == "ok")
            await safe_edit(chat_id, msg_id, f"⏳ Tekshirilmoqda: {i}/{len(todo)} (✅ {ok_n})", cancel_kb(tg_id))
    cancel_flags.discard(tg_id)
    if msg_id:
        try:
            await bot.delete_message(chat_id, msg_id)
        except Exception:
            pass
    return entries


# =====================================================================
#                 KUNLIK JADVAL: TASODIFIY VAQTLAR
# =====================================================================
queue: asyncio.Queue = asyncio.Queue()
queued: set[int] = set()
attempts: dict[tuple[int, str], int] = {}
retry_after: dict[int, datetime] = {}
user_locks: dict[int, asyncio.Lock] = {}
_tasks: list = []


def assign_slot(acc_id: int) -> str:
    a = get_int("run_from")
    length = window_len_hours()
    minute = a * 60 if length == 0 else (a * 60 + random.randint(0, length * 60 - 1)) % 1440
    slot = f"{minute // 60:02d}:{minute % 60:02d}"
    dbx("UPDATE accounts SET slot = ?, slot_date = ? WHERE id = ?", (slot, today_s(), acc_id))
    return slot


def slot_time(slot: str) -> datetime:
    hh, mm = int(slot.split(":")[0]), int(slot.split(":")[1])
    d = run_day()
    dt = datetime(d.year, d.month, d.day, hh, mm, tzinfo=TZ)
    if hh * 60 + mm < get_int("run_from") * 60:   # yarim tundan keyingi vaqt -> ertasi kalendar kuni
        dt += timedelta(days=1)
    return dt


def is_due(r) -> bool:
    """Akkaunt bugun kirishi kerakmi? Har N kunda bir marta; yuk kunlarga teng taqsimlanadi."""
    t = today_s()
    lr = r["last_run"]
    if not lr:
        return True
    if lr == t:
        return False
    n = get_int("every_days")
    if n <= 1:
        return True
    try:
        days = (run_day() - date.fromisoformat(lr)).days
    except ValueError:
        return True
    bucket = (run_day().toordinal() + r["id"]) % n == 0
    return days >= n + 1 or (days >= n - 1 and bucket)


async def schedule_tick():
    if not in_window():
        return
    now = now_local()
    t = today_s()
    for r in eligible_accounts():
        if r["id"] in queued or not is_due(r):
            continue
        if retry_after.get(r["id"], now) > now:
            continue
        slot = r["slot"] if r["slot_date"] == t and r["slot"] else assign_slot(r["id"])
        if now >= slot_time(slot):
            queued.add(r["id"])
            await queue.put(r["id"])


async def force_run_all() -> int:
    n = 0
    for r in eligible_accounts():
        if r["id"] not in queued:
            queued.add(r["id"])
            await queue.put(r["id"])
            n += 1
    return n


async def scheduler_loop():
    while True:
        try:
            if get_set("paused") != "1":
                await schedule_tick()
        except Exception:
            log.exception("scheduler xatosi")
        await asyncio.sleep(30)


def log_result(r, res: LoginResult):
    dbx(
        "INSERT INTO runlog (day, account_id, tg_id, login, status, field, message, at) VALUES (?,?,?,?,?,?,?,?)",
        (today_s(), r["id"], r["tg_id"], r["login"], res.kind, res.fld, res.msg,
         now_local().isoformat(timespec="seconds")),
    )


async def process_account(acc_id: int):
    r = dbq1("SELECT * FROM accounts WHERE id = ?", (acc_id,))
    if not r:
        return
    t = today_s()
    # Bir xil login boshqa egada bugun allaqachon kirgan bo'lsa, qayta kirmaymiz
    twin = dbq1(
        "SELECT id FROM runlog WHERE day = ? AND lower(login) = lower(?) AND status = 'ok' LIMIT 1",
        (t, r["login"]),
    )
    if twin:
        dbx("UPDATE accounts SET status = 'ok', last_run = ?, last_ok = ? WHERE id = ?",
            (t, now_local().isoformat(timespec="seconds"), acc_id))
        log_result(r, LoginResult("ok", "", "boshqa akkaunt orqali bugun kirilgan"))
        return
    lock = user_locks.setdefault(r["tg_id"], asyncio.Lock())
    async with lock:
        pw = fernet.decrypt(r["password"]).decode()
        res = await attempt_login(r["tg_id"], r["login"], pw, stay=get_int("stay"))

    if res.kind == "ok":
        dbx("UPDATE accounts SET status = 'ok', last_run = ?, last_ok = ?, last_error = NULL WHERE id = ?",
            (t, now_local().isoformat(timespec="seconds"), acc_id))
        log_result(r, res)
    elif res.kind == "auth":
        dbx("UPDATE accounts SET status = 'auth_error', last_run = ?, last_error = ? WHERE id = ?",
            (t, res.msg, acc_id))
        log_result(r, res)
        await notify_auth_error(r, res)
    else:  # tech / captcha: bir necha marta qayta urinamiz
        key = (acc_id, t)
        attempts[key] = attempts.get(key, 0) + 1
        limit = 3 if res.kind == "tech" else 2
        if attempts[key] < limit:
            retry_after[acc_id] = now_local() + timedelta(minutes=15 if res.kind == "tech" else 30)
        else:
            dbx("UPDATE accounts SET status = ?, last_run = ?, last_error = ? WHERE id = ?",
                (res.kind, t, res.msg, acc_id))
            log_result(r, res)
    if tech_streak == 5:
        await alert_admins("⚠️ Sayt bilan muammo: ketma-ket 5 ta texnik xato. Selektorlar yoki sayt o'zgargan bo'lishi mumkin.")


async def notify_auth_error(r, res: LoginResult):
    where = FIELD_UZ.get(res.fld, "Login yoki parol")
    kb = InlineKeyboardMarkup(
        inline_keyboard=[[InlineKeyboardButton(text="🔑 Parolni yangilash", callback_data=f"upd:{r['id']}")]]
    )
    try:
        await bot.send_message(
            r["tg_id"],
            f"❗ <b>{h(r['login'])}</b> akkauntiga kirib bo'lmadi.\n"
            f"Sabab: {h(where)} noto'g'ri bo'lishi mumkin ({h(res.msg)}).\n"
            "Akkaunt bloklanib qolmasligi uchun bot qayta urinmaydi. Yangi parolni kiriting:",
            reply_markup=kb,
        )
    except Exception:
        pass


async def worker():
    while True:
        acc_id = await queue.get()
        try:
            await process_account(acc_id)
        except Exception:
            log.exception("worker xatosi")
        finally:
            queued.discard(acc_id)
            queue.task_done()


# =====================================================================
#          KUNLIK XULOSA, ESLATMALAR, ZAXIRA (har kuni)
# =====================================================================
def runlog_entries(rows) -> list[Entry]:
    out = []
    for i, r in enumerate(rows, start=1):
        out.append(Entry(i, r["login"], "*", "", None, r["field"] or "", r["message"] or "", r["status"]))
    return out


def accounts_entries(rows) -> list[Entry]:
    out = []
    for i, r in enumerate(rows, start=1):
        st = r["status"] or "new"
        if st == "auth_error":
            st = "auth"
        msg = r["last_error"] or ""
        if st == "ok" and r["last_ok"]:
            msg = "oxirgi kirish: " + r["last_ok"].replace("T", " ")
        out.append(Entry(i, r["login"], "*", r["label"] or "", None, "", msg, st))
    return out


async def send_daily_summaries():
    t = today_s()
    owners = [r["tg_id"] for r in dbq("SELECT DISTINCT tg_id FROM runlog WHERE day = ?", (t,))]
    total_ok = total_bad = 0
    for tg in owners:
        rows = dbq("SELECT * FROM runlog WHERE day = ? AND tg_id = ? ORDER BY id", (t, tg))
        ok_n = sum(1 for r in rows if r["status"] == "ok")
        bad = len(rows) - ok_n
        total_ok += ok_n
        total_bad += bad
        text = f"📅 <b>Bugungi kirishlar</b>\n✅ Kirdi: <b>{ok_n}</b>\n❌ Xato: <b>{bad}</b>"
        try:
            if bad:
                data = build_report(runlog_entries(rows), f"Kunlik hisobot {t}")
                await bot.send_document(tg, BufferedInputFile(data, f"hisobot_{t}.xlsx"), caption=text)
            else:
                await bot.send_message(tg, text)
        except Exception:
            pass
        await asyncio.sleep(0.05)
    await alert_admins(f"📅 Kun yakuni ({t}): ✅ {total_ok}, ❌ {total_bad}, foydalanuvchilar: {len(owners)}")


async def housekeeping():
    t = today()
    soon = (t + timedelta(days=3)).isoformat()
    gone = (t - timedelta(days=1)).isoformat()
    for r in dbq("SELECT tg_id, login, active_until FROM accounts WHERE class_id IS NULL AND active_until IN (?, ?)", (soon, gone)):
        txt = (f"⏳ <b>{h(r['login'])}</b> obunasi 3 kundan keyin tugaydi. 💳 Obuna to'lovi orqali uzaytiring."
               if r["active_until"] == soon else
               f"❗ <b>{h(r['login'])}</b> obunasi tugadi. Davom etish uchun 💳 Obuna to'lovi ni bosing.")
        try:
            await bot.send_message(r["tg_id"], txt)
        except Exception:
            pass
    for r in dbq("SELECT tg_id, premium_until FROM users WHERE premium_until IN (?, ?)", (soon, gone)):
        txt = ("⏳ Premium 3 kundan keyin tugaydi." if r["premium_until"] == soon else
               "❗ Premium tugadi. Sinf o'quvchilari endi kirmaydi. Davom etish uchun 💎 Premium oling.")
        try:
            await bot.send_message(r["tg_id"], txt)
        except Exception:
            pass
    # kunlik zaxira nusxa
    try:
        (DATA_DIR / "backup").mkdir(exist_ok=True)
        dst = sqlite3.connect(str(DATA_DIR / "backup" / f"bot_{t.isoformat()}.db"))
        db.backup(dst)
        dst.close()
        files = sorted((DATA_DIR / "backup").glob("bot_*.db"))
        for old in files[:-BACKUP_KEEP]:
            old.unlink(missing_ok=True)
    except Exception:
        log.exception("zaxira xatosi")
    dbx("DELETE FROM runlog WHERE day < ?", ((t - timedelta(days=60)).isoformat(),))


upload_buf: dict[str, tuple[float, list]] = {}


async def daily_jobs_loop():
    while True:
        try:
            n = now_local()
            t = today_s()
            cal = today().isoformat()   # zaxira va eslatmalar oddiy kalendar kuni bo'yicha
            if n.hour >= 8 and get_set("hk_day") != cal:
                put_set("hk_day", cal)
                await housekeeping()
            if n >= window_end(run_day()) + timedelta(hours=1) and get_set("summary_day") != t and get_set("paused") != "1":
                put_set("summary_day", t)
                await send_daily_summaries()
            cutoff = time.time() - 1800
            for k in [k for k, v in upload_buf.items() if v[0] < cutoff]:
                upload_buf.pop(k, None)
        except Exception:
            log.exception("kunlik ishlar xatosi")
        await asyncio.sleep(60)


# =====================================================================
#                     MENYU VA MATNLAR
# =====================================================================
BTN_STUDENT = "👨‍🎓 O'quvchi"
BTN_PARENT = "👨‍👩‍👧 Ota-ona"
BTN_TEACHER = "👩‍🏫 O'qituvchi"
BTN_PAY = "💳 Obuna to'lovi"
BTN_LIST = "📋 Akkauntlarim"
BTN_INFO = "ℹ️ Bot haqida"
BTN_PANEL = "🛠 Admin panel"

ROLE_ICON = {"student": "👨‍🎓", "parent": "👨‍👩‍👧", "teacher": "👩‍🏫"}

CONSENT_TEXT = (
    "🔒 <b>Muhim:</b> login va parolni kiritish orqali siz akkaunt egasining (o'zingiz, farzandingiz yoki "
    "o'quvchilaringiz) <b>roziligi borligini tasdiqlaysiz</b>.\n\n"
    "Ma'lumotlar shifrlangan holda saqlanadi, faqat har kuni kirish uchun ishlatiladi va istalgan vaqtda "
    "«📋 Akkauntlarim» bo'limidan o'chirilishi mumkin."
)

STICKER_KINDS = {
    "welcome": "Salomlashish (/start bosilganda)",
    "paid": "Chek qabul qilinganda",
    "success": "Obuna yoqilganda",
}
CONFETTI = "5046509860389126442"
sticker_buf: dict[int, str] = {}


def ikb(*rows) -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(
        inline_keyboard=[[InlineKeyboardButton(text=t, callback_data=d) for t, d in row] for row in rows]
    )


def main_menu(is_admin: bool = False) -> ReplyKeyboardMarkup:
    rows = [
        [KeyboardButton(text=BTN_STUDENT), KeyboardButton(text=BTN_PARENT), KeyboardButton(text=BTN_TEACHER)],
        [KeyboardButton(text=BTN_PAY), KeyboardButton(text=BTN_LIST)],
        [KeyboardButton(text=BTN_INFO)],
    ]
    if is_admin:
        rows.append([KeyboardButton(text=BTN_PANEL)])
    return ReplyKeyboardMarkup(keyboard=rows, resize_keyboard=True)


def prices_text() -> str:
    one = " | ".join(f"{n} — <b>{money(p)}</b>" for n, p, _ in PLANS.values())
    prem = " | ".join(f"{n} — <b>{money(p)}</b>" for n, p, _ in TEACHER_PLANS.values())
    return (
        f"👨‍🎓👨‍👩‍👧 Bitta login uchun (so'm): {one}\n"
        f"👩‍🏫 O'qituvchi Premium (sinfda {get_int('premium_limit')} tagacha o'quvchi, so'm): {prem}"
    )


def info_text() -> str:
    return (
        "👋 <b>Salom!</b>\n\n"
        "🤖 <b>Bot haqida</b>\n"
        "Men eMaktab akkauntlariga <b>har kuni avtomatik kirib chiqaman</b>, shunda akkaunt doim faol ko'rinadi.\n\n"
        "👥 <b>Bo'limlar</b>\n"
        "👨‍🎓 <b>O'quvchi</b> — o'z loginingizni qo'shing.\n"
        "👨‍👩‍👧 <b>Ota-ona</b> — ona va ota loginlari, ikkalasiga ham har kuni, tasodifiy vaqtda kiraman.\n"
        f"👩‍🏫 <b>O'qituvchi</b> — sinf yarating, o'quvchilar ro'yxatini Excel qilib yuboring. "
        f"Faqat 💎 Premium bilan: har sinfda <b>{get_int('premium_limit')} ta</b>gacha o'quvchi.\n\n"
        "📥 <b>Excel yuborish:</b> faylni (login | parol) shu chatga tashlang, men hammasini ketma-ket tekshirib, "
        "xatolarni belgilab, natijani Excel qilib qaytaraman.\n\n"
        f"💰 <b>Narxlar</b>\n{prices_text()}\n\n"
        "💳 To'lovdan keyin chek rasmini yuboring, admin <b>2-3 soat ichida</b> tekshirib obunani yoqadi.\n\n"
        f"Savollar: {ADMIN_USERNAME}"
    )


async def send_sticker_kind(chat_id: int, kind: str):
    row = dbq1("SELECT file_id FROM stickers WHERE kind = ?", (kind,))
    if row:
        try:
            await bot.send_sticker(chat_id, row["file_id"])
        except Exception:
            pass


async def send_fun(chat_id: int, text: str):
    try:
        await bot.send_message(chat_id, text, message_effect_id=CONFETTI)
    except Exception:
        await bot.send_message(chat_id, text)


async def need_consent(chat_id: int, tg_id: int) -> bool:
    """Rozilik berilmagan bo'lsa so'raydi va True qaytaradi."""
    if is_blocked(tg_id):
        await bot.send_message(chat_id, f"Sizga xizmat cheklangan. Savollar uchun {ADMIN_USERNAME} ga yozing.")
        return True
    if has_consent(tg_id):
        return False
    await bot.send_message(chat_id, CONSENT_TEXT, reply_markup=ikb([("✅ Roziman", "consent:ok")]))
    return True


# =====================================================================
#                          HOLATLAR (FSM)
# =====================================================================
class StuAdd(StatesGroup):
    login = State()
    password = State()


class ParAdd(StatesGroup):
    m_login = State()
    m_pass = State()
    f_login = State()
    f_pass = State()


class ClassNew(StatesGroup):
    name = State()


class PassUpd(StatesGroup):
    password = State()


class UploadWait(StatesGroup):
    target = State()


class AdminAuth(StatesGroup):
    password = State()
    newpass = State()


class AdminFind(StatesGroup):
    query = State()


class Bcast(StatesGroup):
    text = State()


class AmountEnter(StatesGroup):
    value = State()


class AdminAdd(StatesGroup):
    tg = State()


class AdminDays(StatesGroup):
    value = State()


# =====================================================================
#              KIRISH, MENYULAR, ROZILIK  (tartib muhim!)
# =====================================================================
@dp.message(F.text, ~F.text.startswith("/"), lambda m: m.from_user.id in pending)
async def captcha_reply(message: Message):
    fut = pending.get(message.from_user.id)
    if fut and not fut.done():
        fut.set_result(message.text)


@dp.message(Command("start"))
@dp.message(Command("help"))
@dp.message(F.text == BTN_INFO)
async def start(message: Message, state: FSMContext):
    await state.clear()
    upsert_user(message.from_user)
    await send_sticker_kind(message.chat.id, "welcome")
    await message.answer(info_text(), reply_markup=main_menu(message.from_user.id in ADMIN_IDS))
    if not has_consent(message.from_user.id):
        await message.answer(CONSENT_TEXT, reply_markup=ikb([("✅ Roziman", "consent:ok")]))


@dp.message(Command("cancel"))
async def cancel_cmd(message: Message, state: FSMContext):
    await state.clear()
    await message.answer("Bekor qilindi.")


@dp.callback_query(F.data == "consent:ok")
async def consent_ok(cb: CallbackQuery):
    upsert_user(cb.from_user)
    dbx("UPDATE users SET consent_at = ? WHERE tg_id = ?", (now_local().isoformat(timespec="seconds"), cb.from_user.id))
    await cb.answer("Rahmat ✅")
    await cb.message.edit_text("✅ Rozilik qabul qilindi. Endi bo'limni tanlang: o'quvchi, ota-ona yoki o'qituvchi.")


@dp.message(F.text == BTN_STUDENT)
async def stu_menu(message: Message, state: FSMContext):
    await state.clear()
    await message.answer(
        "👨‍🎓 <b>O'quvchi bo'limi</b>\n\nO'z eMaktab loginingizni qo'shing. Har bir login uchun alohida obuna kerak.",
        reply_markup=ikb(
            [("➕ Login qo'shish", "stu:add")],
            [("📥 Excel yuklash", "xls:stu"), ("📄 Namuna", "tpl:stu")],
        ),
    )


@dp.message(F.text == BTN_PARENT)
async def par_menu(message: Message, state: FSMContext):
    await state.clear()
    await message.answer(
        "👨‍👩‍👧 <b>Ota-ona bo'limi</b>\n\nOna va ota loginlarini qo'shing. Ikkalasiga ham har kuni, "
        "tasodifiy vaqtda kiraman. Obuna har bir login uchun hisoblanadi.\n\n"
        "Excel ustunlari: <code>ona_login | ona_parol | ota_login | ota_parol</code> (ota bo'lmasa bo'sh qoldiring).",
        reply_markup=ikb(
            [("➕ Oila qo'shish", "par:add")],
            [("📥 Excel yuklash", "xls:par"), ("📄 Namuna", "tpl:par")],
        ),
    )


@dp.message(F.text == BTN_TEACHER)
async def tch_menu(message: Message, state: FSMContext):
    await state.clear()
    await message.answer(
        "👩‍🏫 <b>O'qituvchi bo'limi</b>\n\n"
        f"1. Sinf yarating.\n2. O'quvchilar ro'yxatini Excel (login | parol) qilib yuboring.\n"
        "O'qituvchi bo'limi faqat 💎 Premium uchun. "
        f"💎 Premium olsangiz, har sinfda <b>{get_int('premium_limit')} tagacha</b> o'quvchi qo'sha olasiz.",
        reply_markup=ikb(
            [("🏫 Sinf yaratish", "tch:new"), ("📋 Sinflarim", "tch:list")],
            [("💎 Premium", "payt:t:0"), ("📄 Namuna Excel", "tpl:stu")],
        ),
    )


@dp.callback_query(F.data.startswith("tpl:"))
async def send_template(cb: CallbackQuery):
    kind = cb.data.split(":")[1]
    name = "ota_onalar_namuna.xlsx" if kind == "par" else "loginlar_namuna.xlsx"
    await bot.send_document(
        cb.message.chat.id, BufferedInputFile(build_template(kind), name),
        caption="📄 Namuna. Faqat shu ustunlarni to'ldirib, faylni shu chatga yuboring. "
                "Parol raqamlardan iborat bo'lsa, katakni «matn» formatida qiling (boshidagi 0 yo'qolmasligi uchun).",
    )
    await cb.answer()


# ------------------------------ o'quvchi ------------------------------
@dp.callback_query(F.data == "stu:add")
async def stu_add(cb: CallbackQuery, state: FSMContext):
    await cb.answer()
    if await need_consent(cb.message.chat.id, cb.from_user.id):
        return
    await state.set_state(StuAdd.login)
    await cb.message.answer("Loginingizni yozing (bekor qilish: /cancel):")


@dp.message(StuAdd.login, F.text)
async def stu_login(message: Message, state: FSMContext):
    await state.update_data(login=message.text.strip())
    await state.set_state(StuAdd.password)
    await message.answer("Parolni yozing (yuborgach xabarni o'chirishga urinaman):")


@dp.message(StuAdd.password, F.text)
async def stu_password(message: Message, state: FSMContext):
    data = await state.get_data()
    await state.clear()
    try:
        await message.delete()
    except Exception:
        pass
    entries = [Entry(1, data.get("login", ""), message.text.strip())]
    await single_add(message.chat.id, message.from_user.id, entries, "student")


def entry_line(e: Entry) -> str:
    who = f"<b>{h(e.login)}</b>" + (f" ({h(e.label)})" if e.label in ("ona", "ota") else "")
    if e.status == "ok":
        return f"✅ {who} — kirdi va saqlandi"
    if e.status == "auth":
        return f"❌ {who} — {h(FIELD_UZ.get(e.fld, 'Login yoki parol'))} xato: {h(e.msg)}"
    if e.status == "invalid":
        return f"⚠️ {who} — {h(e.msg)}"
    if e.status == "tech":
        return f"🛠 {who} — sayt javob bermadi, saqlandi, kechqurun qayta uriniladi"
    if e.status == "captcha":
        return f"🔒 {who} — captcha javobi kelmadi, saqlandi, keyinroq qayta uriniladi"
    if e.status == "limit":
        return f"🚫 {who} — {h(e.msg)}"
    return f"• {who} — {h(STATUS_UZ.get(e.status, e.status))}"


async def single_add(chat_id: int, tg_id: int, entries: list[Entry], role: str, class_id=None):
    await bot.send_message(chat_id, "⏳ Tekshirilmoqda, bir oz kuting...")
    entries = await process_entries(chat_id, tg_id, entries, role, class_id, show_progress=False)
    text = "\n".join(entry_line(e) for e in entries)
    saved_ok = any(e.status in ("ok", "tech", "captcha") for e in entries)
    markup = None
    if saved_ok and not class_id:
        text += "\n\n💳 Har kuni kirishi uchun obunani yoqing:"
        markup = ikb([("💳 Obuna to'lovi", "pay:go")])
    elif any(e.status == "auth" for e in entries):
        text += "\n\nTo'g'rilab, qaytadan kiriting."
    await bot.send_message(chat_id, text, reply_markup=markup)


# ------------------------------ ota-ona -------------------------------
@dp.callback_query(F.data == "par:add")
async def par_add(cb: CallbackQuery, state: FSMContext):
    await cb.answer()
    if await need_consent(cb.message.chat.id, cb.from_user.id):
        return
    await state.set_state(ParAdd.m_login)
    await cb.message.answer("👩 <b>Ona</b> loginini yozing (bekor qilish: /cancel):")


@dp.message(ParAdd.m_login, F.text)
async def par_m_login(message: Message, state: FSMContext):
    await state.update_data(m_login=message.text.strip())
    await state.set_state(ParAdd.m_pass)
    await message.answer("👩 Ona parolini yozing:")


@dp.message(ParAdd.m_pass, F.text)
async def par_m_pass(message: Message, state: FSMContext):
    await state.update_data(m_pass=message.text.strip())
    try:
        await message.delete()
    except Exception:
        pass
    await state.set_state(ParAdd.f_login)
    await bot.send_message(
        message.chat.id, "👨 <b>Ota</b> loginini yozing (ota bo'lmasa tugmani bosing):",
        reply_markup=ikb([("⏭ Ota yo'q, o'tkazib yuborish", "par:skip")]),
    )


@dp.message(ParAdd.f_login, F.text)
async def par_f_login(message: Message, state: FSMContext):
    await state.update_data(f_login=message.text.strip())
    await state.set_state(ParAdd.f_pass)
    await message.answer("👨 Ota parolini yozing:")


@dp.message(ParAdd.f_pass, F.text)
async def par_f_pass(message: Message, state: FSMContext):
    data = await state.get_data()
    await state.clear()
    try:
        await message.delete()
    except Exception:
        pass
    entries = [
        Entry(1, data.get("m_login", ""), data.get("m_pass", ""), "ona", 1),
        Entry(1, data.get("f_login", ""), message.text.strip(), "ota", 1),
    ]
    await single_add(message.chat.id, message.from_user.id, entries, "parent")


@dp.callback_query(F.data == "par:skip")
async def par_skip(cb: CallbackQuery, state: FSMContext):
    data = await state.get_data()
    st = await state.get_state()
    await cb.answer()
    if st != ParAdd.f_login.state or "m_login" not in data:
        return
    await state.clear()
    entries = [Entry(1, data["m_login"], data.get("m_pass", ""), "", 1)]
    await single_add(cb.message.chat.id, cb.from_user.id, entries, "parent")


# ----------------------------- parol yangilash ------------------------
@dp.callback_query(F.data.startswith("upd:"))
async def upd_start(cb: CallbackQuery, state: FSMContext):
    acc_id = int(cb.data.split(":")[1])
    r = dbq1("SELECT login FROM accounts WHERE id = ? AND tg_id = ?", (acc_id, cb.from_user.id))
    await cb.answer()
    if not r:
        await cb.message.answer("Akkaunt topilmadi.")
        return
    await state.set_state(PassUpd.password)
    await state.update_data(acc_id=acc_id)
    await cb.message.answer(f"<b>{h(r['login'])}</b> uchun yangi parolni yozing (bekor qilish: /cancel):")


@dp.message(PassUpd.password, F.text)
async def upd_password(message: Message, state: FSMContext):
    data = await state.get_data()
    await state.clear()
    try:
        await message.delete()
    except Exception:
        pass
    r = dbq1("SELECT * FROM accounts WHERE id = ? AND tg_id = ?", (data.get("acc_id"), message.from_user.id))
    if not r:
        await bot.send_message(message.chat.id, "Akkaunt topilmadi.")
        return
    new_pw = message.text.strip()
    await bot.send_message(message.chat.id, "⏳ Tekshirilmoqda...")
    res = await attempt_login(message.from_user.id, r["login"], new_pw, stay=2)
    if res.kind == "ok":
        dbx("UPDATE accounts SET password = ?, status = 'ok', last_error = NULL, last_run = ?, last_ok = ? WHERE id = ?",
            (fernet.encrypt(new_pw.encode()), today_s(), now_local().isoformat(timespec="seconds"), r["id"]))
        await bot.send_message(message.chat.id, f"✅ <b>{h(r['login'])}</b> yangilandi, kirish ishlayapti.")
    elif res.kind == "auth":
        await bot.send_message(
            message.chat.id,
            f"❌ Parol hali ham noto'g'ri ({h(res.msg)}). Qayta urinib ko'ring: akkauntlar ro'yxatidan yangilang.",
        )
    else:
        dbx("UPDATE accounts SET password = ?, status = 'new', last_error = NULL WHERE id = ?",
            (fernet.encrypt(new_pw.encode()), r["id"]))
        await bot.send_message(message.chat.id, "🛠 Sayt hozir javob bermadi. Parol saqlandi, keyinroq qayta uriniladi.")


# ----------------------------- o'qituvchi -----------------------------
@dp.callback_query(F.data == "tch:new")
async def tch_new(cb: CallbackQuery, state: FSMContext):
    await cb.answer()
    if await need_consent(cb.message.chat.id, cb.from_user.id):
        return
    n = dbq1("SELECT COUNT(*) AS n FROM classes WHERE tg_id = ?", (cb.from_user.id,))["n"]
    if n >= get_int("free_classes") and not premium_active(cb.from_user.id):
        await cb.message.answer(
            "Sinf ochish va o'quvchi qo'shish uchun 💎 Premium kerak.",
            reply_markup=ikb([("💎 Premium", "payt:t:0")]),
        )
        return
    await state.set_state(ClassNew.name)
    await cb.message.answer("Sinf nomini yozing (masalan: 5-A) (bekor qilish: /cancel):")


@dp.message(ClassNew.name, F.text)
async def class_name(message: Message, state: FSMContext):
    await state.clear()
    name = message.text.strip()[:40]
    cur = dbx("INSERT INTO classes (tg_id, name, created) VALUES (?, ?, ?)",
              (message.from_user.id, name, now_local().isoformat(timespec="seconds")))
    await message.answer(
        f"🏫 <b>{h(name)}</b> sinfi yaratildi.\nEndi o'quvchilar ro'yxatini Excel (login | parol) qilib yuboring.",
        reply_markup=ikb([("📥 Excel yuklash", f"xls:c{cur.lastrowid}"), ("📄 Namuna", "tpl:stu")]),
    )


def class_stats(class_id: int):
    rows = dbq("SELECT * FROM accounts WHERE class_id = ? ORDER BY id", (class_id,))
    return rows


@dp.callback_query(F.data == "tch:list")
async def tch_list(cb: CallbackQuery):
    await cb.answer()
    await show_classes(cb.message.chat.id, cb.from_user.id)


async def show_classes(chat_id: int, tg_id: int):
    cls = dbq("SELECT * FROM classes WHERE tg_id = ? ORDER BY id", (tg_id,))
    if not cls:
        await bot.send_message(chat_id, "Sinf yo'q. «🏫 Sinf yaratish» ni bosing.", reply_markup=ikb([("🏫 Sinf yaratish", "tch:new")]))
        return
    prem = premium_active(tg_id)
    limit = get_int("free_limit")
    pl = get_int("premium_limit")
    rows = []
    for c in cls:
        n = len(class_stats(c["id"]))
        cap = f"{pl}" if prem else f"{limit}"
        rows.append([(f"🏫 {c['name']} ({n}/{cap})", f"cls:{c['id']}")])
    u = dbq1("SELECT premium_until FROM users WHERE tg_id = ?", (tg_id,))
    status = f"💎 Premium: {u['premium_until']} gacha (sinfda {pl} tagacha o'quvchi)" if prem else "🔒 Premium yo'q (o'quvchilar kirmaydi)"
    await bot.send_message(chat_id, f"📋 <b>Sinflarim</b>\n{status}", reply_markup=ikb(*rows, [("💎 Premium", "payt:t:0")]))


@dp.callback_query(F.data.startswith("cls:"))
async def cls_detail(cb: CallbackQuery):
    cid = int(cb.data.split(":")[1])
    c = dbq1("SELECT * FROM classes WHERE id = ? AND tg_id = ?", (cid, cb.from_user.id))
    await cb.answer()
    if not c:
        return
    rows = class_stats(cid)
    free_ids = free_class_ids()
    active = sum(1 for r in rows if account_active(r, free_ids))
    ok_n = sum(1 for r in rows if r["status"] == "ok")
    bad = sum(1 for r in rows if r["status"] in ("auth_error", "tech", "captcha"))
    await cb.message.answer(
        f"🏫 <b>{h(c['name'])}</b>\nO'quvchilar: <b>{len(rows)}</b>\nFaol: <b>{active}</b>\n"
        f"✅ Oxirgi kirish muvaffaqiyatli: <b>{ok_n}</b>\n❌ Muammo: <b>{bad}</b>",
        reply_markup=ikb(
            [("📥 Excel yuklash", f"xls:c{cid}"), ("📄 Hisobot", f"clsrep:{cid}")],
            [("🗑 Sinfni o'chirish", f"clsdel:{cid}")],
        ),
    )


@dp.callback_query(F.data.startswith("clsrep:"))
async def cls_report(cb: CallbackQuery):
    cid = int(cb.data.split(":")[1])
    c = dbq1("SELECT * FROM classes WHERE id = ? AND tg_id = ?", (cid, cb.from_user.id))
    await cb.answer()
    if not c:
        return
    data = build_report(accounts_entries(class_stats(cid)), f"Sinf: {c['name']}")
    await bot.send_document(cb.message.chat.id, BufferedInputFile(data, f"sinf_{cid}_hisobot.xlsx"), caption="📄 Sinf hisoboti")


@dp.callback_query(F.data.startswith("clsdel:"))
async def cls_del_ask(cb: CallbackQuery):
    cid = cb.data.split(":")[1]
    await cb.answer()
    await cb.message.answer("Sinf va uning barcha o'quvchilari (login/parollari) o'chiriladi. Ishonchingiz komilmi?",
                            reply_markup=ikb([("🗑 Ha, o'chirish", f"clsdely:{cid}"), ("Bekor", "noop")]))


@dp.callback_query(F.data.startswith("clsdely:"))
async def cls_del_yes(cb: CallbackQuery):
    cid = int(cb.data.split(":")[1])
    if dbq1("SELECT id FROM classes WHERE id = ? AND tg_id = ?", (cid, cb.from_user.id)):
        dbx("DELETE FROM accounts WHERE class_id = ?", (cid,))
        dbx("DELETE FROM classes WHERE id = ?", (cid,))
        await cb.message.answer("🗑 Sinf o'chirildi.")
    await cb.answer()


@dp.callback_query(F.data == "noop")
async def noop(cb: CallbackQuery):
    await cb.answer("Bekor qilindi")


# =====================================================================
#                   EXCEL / FAYL YUKLASH
# =====================================================================
FORMAT_HELP = {
    "stu": "Excelda 2 ustun: <code>login | parol</code> (3-ustun ixtiyoriy: ism).",
    "par": "Excelda 4 ustun: <code>ona_login | ona_parol | ota_login | ota_parol</code> (ota bo'lmasa bo'sh).",
    "cls": "Excelda 2 ustun: <code>login | parol</code> (3-ustun ixtiyoriy: ism).",
}


@dp.callback_query(F.data.startswith("xls:"))
async def xls_start(cb: CallbackQuery, state: FSMContext):
    await cb.answer()
    if await need_consent(cb.message.chat.id, cb.from_user.id):
        return
    target = cb.data.split(":")[1]
    if target.startswith("c"):
        cid = int(target[1:])
        if not dbq1("SELECT id FROM classes WHERE id = ? AND tg_id = ?", (cid, cb.from_user.id)):
            return
        await state.update_data(kind="cls", class_id=cid)
        key = "cls"
    else:
        await state.update_data(kind=target, class_id=None)
        key = target
    await state.set_state(UploadWait.target)
    await cb.message.answer(
        f"📥 Faylni shu chatga yuboring (.xlsx, .csv yoki .txt).\n{FORMAT_HELP[key]}\n"
        "Fayldagi xabar xavfsizlik uchun o'chiriladi."
    )


def is_table_doc(m: Message) -> bool:
    d = m.document
    return bool(d and (d.file_name or "").lower().endswith((".xlsx", ".xlsm", ".csv", ".txt")))


@dp.message(F.document, is_table_doc)
async def on_table_doc(message: Message, state: FSMContext):
    uid = message.from_user.id
    if await need_consent(message.chat.id, uid):
        return
    d = message.document
    if d.file_size and d.file_size > MAX_UPLOAD_BYTES:
        await message.answer("Fayl juda katta (2 MB dan oshmasin).")
        return
    (DATA_DIR / "tmp").mkdir(exist_ok=True)
    ext = Path(d.file_name or "file.xlsx").suffix.lower() or ".xlsx"
    path = (DATA_DIR / "tmp") / f"{uid}_{message.message_id}{ext}"
    try:
        await bot.download(d, destination=path)
        rows = read_table(path, d.file_name)
    except Exception as e:
        await message.answer(f"Faylni o'qib bo'lmadi: {h(e)}")
        return
    finally:
        path.unlink(missing_ok=True)
    try:
        await message.delete()
    except Exception:
        pass
    if not rows:
        await bot.send_message(message.chat.id, "Faylda ma'lumot topilmadi.")
        return
    if len(rows) > MAX_ROWS:
        await bot.send_message(message.chat.id, f"Bir faylda {MAX_ROWS} tagacha qator bo'lishi mumkin.")
        return

    data = await state.get_data()
    st = await state.get_state()
    if st == UploadWait.target.state and data.get("kind"):
        await state.clear()
        await process_upload(message.chat.id, uid, rows, data["kind"], data.get("class_id"))
        return

    key = f"{uid}:{message.message_id}"
    upload_buf[key] = (time.time(), rows)
    btns = [[("👨‍🎓 O'quvchi loginlari", f"up:stu:{message.message_id}")],
            [("👨‍👩‍👧 Ota-onalar (ona/ota)", f"up:par:{message.message_id}")]]
    for c in dbq("SELECT id, name FROM classes WHERE tg_id = ? ORDER BY id", (uid,)):
        btns.append([(f"🏫 {c['name']} sinfi", f"up:c{c['id']}:{message.message_id}")])
    await bot.send_message(
        message.chat.id, f"📥 Fayl qabul qilindi: <b>{len(rows)}</b> qator. Qayerga qo'shay?", reply_markup=ikb(*btns)
    )


@dp.callback_query(F.data.startswith("up:"))
async def upload_choose(cb: CallbackQuery):
    _, target, msg_id = cb.data.split(":")
    key = f"{cb.from_user.id}:{msg_id}"
    item = upload_buf.pop(key, None)
    await cb.answer()
    if not item:
        await cb.message.answer("Fayl eskirgan. Qaytadan yuboring.")
        return
    try:
        await cb.message.delete()
    except Exception:
        pass
    class_id = None
    kind = target
    if target.startswith("c"):
        class_id = int(target[1:])
        kind = "cls"
        if not dbq1("SELECT id FROM classes WHERE id = ? AND tg_id = ?", (class_id, cb.from_user.id)):
            return
    await process_upload(cb.message.chat.id, cb.from_user.id, item[1], kind, class_id)


async def process_upload(chat_id: int, tg_id: int, rows, kind: str, class_id=None):
    if tg_id in uploading:
        await bot.send_message(chat_id, "Oldingi fayl hali tekshirilmoqda, tugashini kuting.")
        return
    uploading.add(tg_id)
    try:
        role = "parent" if kind == "par" else "student"
        entries = rows_to_entries(rows, "parent" if kind == "par" else "student")
        if not entries:
            await bot.send_message(chat_id, "Faylda login topilmadi.")
            return
        await bot.send_message(
            chat_id, f"📥 {len(entries)} ta login qabul qilindi. Ketma-ket tekshiruv boshlandi, bu bir necha daqiqa olishi mumkin."
        )
        entries = await process_entries(chat_id, tg_id, entries, role, class_id)
        counts = summarize(entries)
        lines = [f"📊 <b>Natija</b> (jami {len(entries)} ta)"]
        for st in ("ok", "auth", "invalid", "dup", "limit", "captcha", "tech", "cancel"):
            if counts.get(st):
                lines.append(f"{STATUS_UZ[st]}: <b>{counts[st]}</b>")
        if class_id:
            n = len(class_stats(class_id))
            cap = str(get_int("premium_limit")) if premium_active(tg_id) else str(get_int("free_limit"))
            lines.append(f"\n🏫 Sinfda hozir: <b>{n}</b> / {cap}")
            if counts.get("limit"):
                if premium_active(tg_id):
                    lines.append("ℹ️ Sinf limiti to'ldi. Limitdan oshganlari qo'shilmadi — yangi sinf yarating.")
                else:
                    lines.append("💎 Limitdan oshganlarini qo'shish uchun Premium oling.")
        elif counts.get("ok") or counts.get("tech") or counts.get("captcha"):
            lines.append("\n💳 Har kuni kirishi uchun «💳 Obuna to'lovi» ni bosing.")
        if counts.get("auth"):
            lines.append("\n❗ Xato loginlar saqlanmadi. Excelda qizil belgilangan joyni to'g'rilab, faqat xatolarni qayta yuboring.")
        data = build_report(entries, "Yuklash natijasi")
        markup = ikb([("💳 Obuna to'lovi", "pay:go")]) if not class_id and counts.get("ok") else None
        await bot.send_document(chat_id, BufferedInputFile(data, "natija.xlsx"), caption="\n".join(lines), reply_markup=markup)
    except Exception:
        log.exception("yuklashda xato")
        await bot.send_message(chat_id, "Faylni qayta ishlashda xatolik bo'ldi. Qaytadan urinib ko'ring.")
    finally:
        uploading.discard(tg_id)


@dp.callback_query(F.data.startswith("bcancel:"))
async def cb_cancel_batch(cb: CallbackQuery):
    tg = int(cb.data.split(":")[1])
    if cb.from_user.id == tg:
        cancel_flags.add(tg)
        await cb.answer("To'xtatilmoqda...")
    else:
        await cb.answer()


# =====================================================================
#                    AKKAUNTLARIM, O'CHIRISH
# =====================================================================
def user_targets(tg_id: int) -> list[dict]:
    """Shaxsiy akkauntlar va oilalar (sinfga tegishli bo'lmaganlar)."""
    rows = dbq("SELECT * FROM accounts WHERE tg_id = ? AND class_id IS NULL ORDER BY id", (tg_id,))
    targets, seen = [], set()
    for r in rows:
        fid = r["family_id"]
        if fid:
            if fid in seen:
                continue
            seen.add(fid)
            members = [x for x in rows if x["family_id"] == fid]
        else:
            members = [r]
        targets.append({"id": members[0]["id"], "members": members})
    return targets


def family_members(acc_id: int, tg_id: int | None = None) -> list:
    if tg_id is None:
        r = dbq1("SELECT * FROM accounts WHERE id = ? AND class_id IS NULL", (acc_id,))
    else:
        r = dbq1("SELECT * FROM accounts WHERE id = ? AND tg_id = ? AND class_id IS NULL", (acc_id, tg_id))
    if not r:
        return []
    if r["family_id"]:
        return dbq("SELECT * FROM accounts WHERE family_id = ? AND tg_id = ? ORDER BY id", (r["family_id"], r["tg_id"]))
    return [r]


def target_line(t: dict) -> str:
    ms = t["members"]
    names = " + ".join(h(m["login"]) for m in ms)
    icon = ROLE_ICON.get(ms[0]["role"] or "student", "👤")
    until = ms[0]["active_until"]
    sub = f"✅ {until} gacha" if is_active_date(until) else "⏳ obuna yo'q"
    flag = " ❗ parol xato" if any((m["status"] or "") == "auth_error" for m in ms) else ""
    return f"{icon} {names} — {sub}{flag}"


async def show_accounts(chat_id: int, tg_id: int):
    targets = user_targets(tg_id)
    classes = dbq("SELECT * FROM classes WHERE tg_id = ? ORDER BY id", (tg_id,))
    if not targets and not classes:
        await bot.send_message(
            chat_id, "Hali akkaunt yo'q. Bo'limni tanlang: o'quvchi, ota-ona yoki o'qituvchi.",
            reply_markup=main_menu(tg_id in ADMIN_IDS),
        )
        return
    lines = ["📋 <b>Akkauntlarim</b>"]
    if targets:
        lines.append("")
        lines += [target_line(t) for t in targets[:30]]
        if len(targets) > 30:
            lines.append(f"... va yana {len(targets) - 30} ta")
    if classes:
        lines.append("")
        prem = premium_active(tg_id)
        for c in classes:
            n = len(class_stats(c["id"]))
            lines.append(f"🏫 {h(c['name'])} — {n} o'quvchi")
        lines.append("💎 Premium faol" if prem else "🔒 Premium yo'q")
    rows = [[("💳 Obuna to'lovi", "pay:go"), ("📄 Hisobot", "rep:all")]]
    for t in targets[:10]:
        rows.append([(f"🗑 {t['members'][0]['login']}", f"del:{t['id']}")])
    if classes:
        rows.append([("🏫 Sinflarim", "tch:list")])
    rows.append([("🗑 Barcha ma'lumotlarimni o'chirish", "delme:ask")])
    await bot.send_message(chat_id, "\n".join(lines), reply_markup=ikb(*rows))


@dp.message(Command("accounts"))
@dp.message(F.text == BTN_LIST)
async def accounts_cmd(message: Message, state: FSMContext):
    await state.clear()
    await show_accounts(message.chat.id, message.from_user.id)


@dp.callback_query(F.data == "rep:all")
async def rep_all(cb: CallbackQuery):
    await cb.answer()
    rows = dbq("SELECT * FROM accounts WHERE tg_id = ? ORDER BY id", (cb.from_user.id,))
    if not rows:
        await cb.message.answer("Akkaunt yo'q.")
        return
    data = build_report(accounts_entries(rows), "Mening akkauntlarim")
    await bot.send_document(cb.message.chat.id, BufferedInputFile(data, "akkauntlarim.xlsx"), caption="📄 Holat hisoboti")


@dp.callback_query(F.data.startswith("del:"))
async def del_account(cb: CallbackQuery):
    acc_id = int(cb.data.split(":")[1])
    members = family_members(acc_id, cb.from_user.id)
    for m in members:
        dbx("DELETE FROM accounts WHERE id = ?", (m["id"],))
    await cb.answer("O'chirildi" if members else "Topilmadi")
    if members:
        await cb.message.answer("🗑 " + ", ".join(h(m["login"]) for m in members) + " o'chirildi.")


@dp.callback_query(F.data == "delme:ask")
async def delme_ask(cb: CallbackQuery):
    await cb.answer()
    await cb.message.answer(
        "Barcha login/parollaringiz va sinflaringiz o'chiriladi. Ishonchingiz komilmi?",
        reply_markup=ikb([("🗑 Ha, hammasini o'chirish", "delme:yes"), ("Bekor", "noop")]),
    )


@dp.callback_query(F.data == "delme:yes")
async def delme_yes(cb: CallbackQuery):
    tg = cb.from_user.id
    dbx("DELETE FROM accounts WHERE tg_id = ?", (tg,))
    dbx("DELETE FROM classes WHERE tg_id = ?", (tg,))
    dbx("DELETE FROM runlog WHERE tg_id = ?", (tg,))
    await cb.answer("O'chirildi")
    await cb.message.answer("🗑 Hamma login/parol va sinflaringiz o'chirildi.")


# =====================================================================
#                          TO'LOV
# =====================================================================
def plan_markup(kind: str, target: int, cnt: int):
    plans = TEACHER_PLANS if kind == "t" else PLANS
    rows = []
    for key, (name, price, _) in plans.items():
        amount = price if kind == "t" else price * cnt
        suffix = f" ({cnt} ta login)" if kind != "t" and cnt > 1 else ""
        rows.append([(f"{name} — {money(amount)} so'm{suffix}", f"plan:{kind}:{target}:{key}")])
    return ikb(*rows)


async def show_pay_targets(chat_id: int, tg_id: int):
    targets = user_targets(tg_id)
    has_class = bool(dbq1("SELECT id FROM classes WHERE tg_id = ?", (tg_id,)))
    if not targets and not has_class:
        await bot.send_message(
            chat_id, "To'lov uchun avval login qo'shing: «👨‍🎓 O'quvchi», «👨‍👩‍👧 Ota-ona» yoki «👩‍🏫 O'qituvchi» bo'limiga kiring.\n\n"
                     + prices_text(),
        )
        return
    if len(targets) == 1 and not has_class:
        t = targets[0]
        cnt = len(t["members"])
        await bot.send_message(
            chat_id, f"{target_line(t)}\n\nObunani tanlang:", reply_markup=plan_markup("a", t["id"], cnt)
        )
        return
    rows = []
    total = sum(len(t["members"]) for t in targets)
    if len(targets) > 1:
        rows.append([(f"✅ Hammasi uchun ({total} ta login)", "payt:all:0")])
    for t in targets[:12]:
        rows.append([("💳 " + " + ".join(m["login"] for m in t["members"]), f"payt:a:{t['id']}")])
    if has_class:
        rows.append([("💎 O'qituvchi Premium", "payt:t:0")])
    await bot.send_message(chat_id, "Nima uchun to'laysiz?\n\n" + prices_text(), reply_markup=ikb(*rows))


@dp.message(Command("pay"))
@dp.message(F.text == BTN_PAY)
async def pay_cmd(message: Message, state: FSMContext):
    await state.clear()
    await show_pay_targets(message.chat.id, message.from_user.id)


@dp.callback_query(F.data == "pay:go")
async def pay_go(cb: CallbackQuery):
    await cb.answer()
    await show_pay_targets(cb.message.chat.id, cb.from_user.id)


@dp.callback_query(F.data.startswith("payt:"))
async def cb_payt(cb: CallbackQuery):
    _, kind, target = cb.data.split(":")
    tg = cb.from_user.id
    await cb.answer()
    if kind == "t":
        await cb.message.answer(
            f"💎 <b>O'qituvchi Premium</b>\nHar sinfda {get_int('premium_limit')} tagacha o'quvchi qo'shish mumkin bo'ladi.\nMuddatni tanlang:",
            reply_markup=plan_markup("t", 0, 1),
        )
    elif kind == "all":
        n = dbq1("SELECT COUNT(*) AS n FROM accounts WHERE tg_id = ? AND class_id IS NULL", (tg,))["n"]
        if not n:
            await cb.message.answer("Akkaunt yo'q.")
            return
        await cb.message.answer(f"Hamma akkauntlar ({n} ta login) uchun muddatni tanlang:",
                                reply_markup=plan_markup("all", 0, n))
    else:
        members = family_members(int(target), tg)
        if not members:
            await cb.message.answer("Akkaunt topilmadi.")
            return
        await cb.message.answer(
            f"{target_line({'members': members})}\n\nMuddatni tanlang:",
            reply_markup=plan_markup("a", int(target), len(members)),
        )


@dp.callback_query(F.data.startswith("plan:"))
async def cb_plan(cb: CallbackQuery):
    _, kind, target, key = cb.data.split(":")
    tg = cb.from_user.id
    if is_blocked(tg):
        await cb.answer("Sizga xizmat cheklangan", show_alert=True)
        return
    plans = TEACHER_PLANS if kind == "t" else PLANS
    if key not in plans or kind not in ("a", "all", "t"):
        await cb.answer("Xatolik", show_alert=True)
        return
    name, price, _ = plans[key]
    if kind == "t":
        cnt, amount, desc, acc_id = 1, price, "💎 O'qituvchi Premium", 0
    elif kind == "all":
        cnt = dbq1("SELECT COUNT(*) AS n FROM accounts WHERE tg_id = ? AND class_id IS NULL", (tg,))["n"]
        amount, desc, acc_id = price * cnt, f"Hamma akkauntlar ({cnt} ta login)", 0
    else:
        members = family_members(int(target), tg)
        cnt = len(members)
        amount = price * cnt
        desc = "Akkaunt: " + ", ".join(f"<b>{h(m['login'])}</b>" for m in members)
        acc_id = int(target)
    if cnt == 0:
        await cb.answer("Akkaunt topilmadi", show_alert=True)
        return
    kind_db = {"a": "account", "all": "all", "t": "teacher"}[kind]
    dbx("UPDATE payments SET status = 'cancelled' WHERE tg_id = ? AND status = 'waiting'", (tg,))
    dbx(
        "INSERT INTO payments (tg_id, account_id, plan, amount, status, created, kind, cnt) "
        "VALUES (?, ?, ?, ?, 'waiting', ?, ?, ?)",
        (tg, acc_id, key, amount, now_local().isoformat(timespec="seconds"), kind_db, cnt),
    )
    await cb.answer()
    await cb.message.answer(
        f"💳 <b>To'lov</b>\n\n{desc}\nMuddat: {name}\nSumma: <b>{money(amount)}</b> so'm\n\n"
        f"Karta: <code>{CARD_NUMBER}</code>\nKarta egasi: <b>{CARD_OWNER}</b>\n\n"
        "To'lovni qilgach, <b>chekning rasmini (skrinshotini)</b> shu yerga yuboring. "
        "Admin 2-3 soat ichida tekshirib, obunani faollashtiradi, faollashganda sizga xabar keladi."
    )


def describe_payment(kind: str, account_id: int, cnt: int) -> str:
    if kind == "teacher":
        return "💎 O'qituvchi Premium"
    if kind == "all":
        return f"Hamma akkauntlar ({cnt} ta login)"
    ms = family_members(account_id)
    return "Akkaunt: " + (", ".join(h(m["login"]) for m in ms) if ms else "?")


def review_kb(pay_id: int) -> InlineKeyboardMarkup:
    return ikb([("✅ Tasdiqlash", f"ok:{pay_id}"), ("❌ Rad etish", f"no:{pay_id}")],
               [("💵 Summa boshqacha (kam/ko'p)", f"amt:{pay_id}")])


@dp.message(F.photo | F.document)
async def receipt(message: Message):
    if is_blocked(message.from_user.id):
        await message.answer(f"Sizga xizmat cheklangan. Savollar uchun {ADMIN_USERNAME} ga yozing.")
        return
    pay = dbq1(
        "SELECT * FROM payments WHERE tg_id = ? AND status = 'waiting' ORDER BY id DESC LIMIT 1",
        (message.from_user.id,),
    )
    if not pay:
        await message.answer("Avval to'lov qilmoqchi bo'lgan obunangizni tanlang:", reply_markup=ikb([("💳 Obuna to'lovi", "pay:go")]))
        return
    kind = pay["kind"] or "account"
    plans = TEACHER_PLANS if kind == "teacher" else PLANS
    dbx("UPDATE payments SET status = 'review' WHERE id = ?", (pay["id"],))
    u = message.from_user
    caption = (
        f"🧾 <b>Yangi to'lov #{pay['id']}</b>\n"
        f"Foydalanuvchi: {h(u.full_name)}{' @' + u.username if u.username else ''} (<code>{u.id}</code>)\n"
        f"{describe_payment(kind, pay['account_id'], pay['cnt'] or 1)}\n"
        f"Muddat: {plans[pay['plan']][0]}, <b>{money(pay['amount'])}</b> so'm"
    )
    sent = 0
    for admin_id in ADMIN_IDS:
        try:
            m = await message.copy_to(admin_id, caption=caption, reply_markup=review_kb(pay["id"]))
            dbx("INSERT INTO payment_msgs (pay_id, admin_id, message_id, caption) VALUES (?, ?, ?, ?)",
                (pay["id"], admin_id, m.message_id, caption))
            sent += 1
        except Exception as e:
            log.warning("adminga chek yuborib bo'lmadi (%s): %s", admin_id, type(e).__name__)
    if not sent:
        dbx("UPDATE payments SET status = 'waiting' WHERE id = ?", (pay["id"],))
        await message.answer(f"Chekni hozir adminga yetkazib bo'lmadi. Birozdan keyin qayta yuboring yoki {ADMIN_USERNAME} bilan bog'laning.")
        return
    await message.answer(
        "✅ Chek qabul qilindi. Admin 2-3 soat ichida tekshirib, obunani faollashtiradi. Faollashganda sizga xabar keladi."
    )
    await send_sticker_kind(message.chat.id, "paid")


async def close_admin_msgs(pay_id: int, status: str):
    for r in dbq("SELECT admin_id, message_id, caption FROM payment_msgs WHERE pay_id = ?", (pay_id,)):
        try:
            await bot.edit_message_caption(
                chat_id=r["admin_id"], message_id=r["message_id"],
                caption=f"{r['caption']}\n\n{status}", reply_markup=None,
            )
        except Exception:
            try:
                await bot.edit_message_reply_markup(chat_id=r["admin_id"], message_id=r["message_id"], reply_markup=None)
            except Exception:
                pass


def apply_payment(pay, days_override: int | None = None) -> str | None:
    kind = pay["kind"] or "account"
    tg = pay["tg_id"]
    if kind == "teacher":
        days = days_override or TEACHER_PLANS[pay["plan"]][2]
        dbx("UPDATE payments SET days = ? WHERE id = ?", (days, pay["id"]))
        u = dbq1("SELECT premium_until FROM users WHERE tg_id = ?", (tg,))
        if not u:
            dbx("INSERT INTO users (tg_id, joined) VALUES (?, ?)", (tg, now_local().isoformat(timespec="seconds")))
        new = extend_date(u["premium_until"] if u else None, days)
        dbx("UPDATE users SET premium_until = ? WHERE tg_id = ?", (new.isoformat(), tg))
        return f"💎 Premium <b>{new.isoformat()}</b> gacha faol. Har sinfda endi {get_int('premium_limit')} tagacha o'quvchi qo'shish mumkin."
    days = days_override or PLANS[pay["plan"]][2]
    dbx("UPDATE payments SET days = ? WHERE id = ?", (days, pay["id"]))
    if kind == "all":
        rows = dbq("SELECT * FROM accounts WHERE tg_id = ? AND class_id IS NULL", (tg,))
    else:
        rows = family_members(pay["account_id"])
    if not rows:
        return None
    first = None
    for r in rows:
        new = extend_date(r["active_until"], days)
        dbx("UPDATE accounts SET active_until = ? WHERE id = ?", (new.isoformat(), r["id"]))
        dbx("INSERT INTO payment_effects (pay_id, account_id) VALUES (?, ?)", (pay["id"], r["id"]))
        first = first or new
    return f"{len(rows)} ta login uchun obuna <b>{first.isoformat()}</b> gacha faol."


@dp.callback_query(F.data.startswith("ok:"), F.from_user.id.in_(ADMIN_IDS))
async def approve(cb: CallbackQuery):
    pay_id = int(cb.data.split(":")[1])
    pay = dbq1("SELECT * FROM payments WHERE id = ?", (pay_id,))
    if not pay or pay["status"] != "review":
        await cb.answer("Bu to'lov allaqachon ko'rib chiqilgan", show_alert=True)
        return
    text = apply_payment(pay)
    if text is None:
        await cb.answer("Akkaunt o'chirib yuborilgan", show_alert=True)
        return
    dbx("UPDATE payments SET status = 'approved' WHERE id = ?", (pay_id,))
    alog(cb.from_user.id, "to'lov tasdiqlandi", f"#{pay_id} foydalanuvchi {pay['tg_id']}")
    await close_admin_msgs(pay_id, f"✅ Tasdiqladi: {h(cb.from_user.full_name)}")
    await cb.answer("✅ Tasdiqlandi")
    await send_fun(pay["tg_id"], f"🎉 <b>To'lov tasdiqlandi!</b>\n{text}\nHar kuni avtomatik kirib chiqaman 🚀")
    await send_sticker_kind(pay["tg_id"], "success")


@dp.callback_query(F.data.startswith("no:"), F.from_user.id.in_(ADMIN_IDS))
async def reject(cb: CallbackQuery):
    pay_id = int(cb.data.split(":")[1])
    pay = dbq1("SELECT * FROM payments WHERE id = ?", (pay_id,))
    if not pay or pay["status"] != "review":
        await cb.answer("Bu to'lov allaqachon ko'rib chiqilgan", show_alert=True)
        return
    dbx("UPDATE payments SET status = 'waiting' WHERE id = ?", (pay_id,))
    alog(cb.from_user.id, "to'lov rad etildi", f"#{pay_id} foydalanuvchi {pay['tg_id']}")
    await close_admin_msgs(pay_id, f"❌ Rad etdi: {h(cb.from_user.full_name)}")
    await cb.answer("❌ Rad etildi")
    try:
        await bot.send_message(
            pay["tg_id"], f"❌ To'lov tasdiqlanmadi. To'g'ri chekni qayta yuboring yoki {ADMIN_USERNAME} bilan bog'laning."
        )
    except Exception:
        pass


# ------------------- summa kam yoki ko'p to'langanda -------------------
@dp.callback_query(F.data.startswith("amt:"), F.from_user.id.in_(ADMIN_IDS))
async def amt_start(cb: CallbackQuery, state: FSMContext):
    pay_id = int(cb.data.split(":")[1])
    pay = dbq1("SELECT * FROM payments WHERE id = ?", (pay_id,))
    if not pay or pay["status"] != "review":
        await cb.answer("Bu to'lov allaqachon ko'rib chiqilgan", show_alert=True)
        return
    await cb.answer()
    await state.set_state(AmountEnter.value)
    await state.update_data(pay_id=pay_id)
    await bot.send_message(
        cb.from_user.id,
        f"💵 #{pay_id}: kerakli summa <b>{money(pay['amount'])}</b> so'm. Haqiqatda qancha tushdi? "
        "Faqat raqam yozing (bekor qilish: /cancel):",
    )


@dp.message(AmountEnter.value, F.text, F.from_user.id.in_(ADMIN_IDS))
async def amt_value(message: Message, state: FSMContext):
    data = await state.get_data()
    pay = dbq1("SELECT * FROM payments WHERE id = ?", (data.get("pay_id"),))
    digits = "".join(ch for ch in message.text if ch.isdigit())
    if not pay or pay["status"] != "review":
        await state.clear()
        await message.answer("Bu to'lov allaqachon ko'rib chiqilgan.")
        return
    if not digits or int(digits) <= 0:
        await message.answer("Summani raqam bilan yozing (masalan 8000):")
        return
    received = int(digits)
    plans = TEACHER_PLANS if (pay["kind"] or "account") == "teacher" else PLANS
    plan_days = plans[pay["plan"]][2]
    days = max(1, round(received / pay["amount"] * plan_days))
    await state.clear()
    diff = received - pay["amount"]
    note = "kam" if diff < 0 else ("ko'p" if diff > 0 else "aynan to'g'ri")
    await message.answer(
        f"#{pay['id']}: kerakli <b>{money(pay['amount'])}</b> so'm, tushgan <b>{money(received)}</b> so'm ({note}).\n"
        f"Tushgan summaga mos <b>{days} kun</b> beriladi (tarif: {plan_days} kun = {money(pay['amount'])} so'm).",
        reply_markup=ikb([(f"✅ {days} kun berish", f"amtok:{pay['id']}:{received}:{days}")],
                         [("❌ Rad etish (to'g'ri summa so'ralsin)", f"amtno:{pay['id']}:{received}")]),
    )


@dp.callback_query(F.data.startswith("amtok:"), F.from_user.id.in_(ADMIN_IDS))
async def amt_ok(cb: CallbackQuery):
    _, pid, received, days = cb.data.split(":")
    pay = dbq1("SELECT * FROM payments WHERE id = ?", (int(pid),))
    if not pay or pay["status"] != "review":
        await cb.answer("Bu to'lov allaqachon ko'rib chiqilgan", show_alert=True)
        return
    text = apply_payment(pay, days_override=int(days))
    if text is None:
        await cb.answer("Akkaunt o'chirib yuborilgan", show_alert=True)
        return
    dbx("UPDATE payments SET status = 'approved', paid = ? WHERE id = ?", (int(received), pay["id"]))
    alog(cb.from_user.id, "summa bo'yicha tasdiqlandi", f"#{pay['id']}: {received} so'm -> {days} kun")
    await close_admin_msgs(pay["id"], f"💵 {h(cb.from_user.full_name)}: {money(int(received))} so'm qabul qilindi ({days} kun)")
    await cb.answer("✅ Tasdiqlandi")
    await send_fun(
        pay["tg_id"],
        f"🎉 <b>To'lov tasdiqlandi!</b>\nTushgan summa: {money(int(received))} so'm ({days} kun).\n{text}",
    )
    await send_sticker_kind(pay["tg_id"], "success")


@dp.callback_query(F.data.startswith("amtno:"), F.from_user.id.in_(ADMIN_IDS))
async def amt_no(cb: CallbackQuery):
    _, pid, received = cb.data.split(":")
    pay = dbq1("SELECT * FROM payments WHERE id = ?", (int(pid),))
    if not pay or pay["status"] != "review":
        await cb.answer("Bu to'lov allaqachon ko'rib chiqilgan", show_alert=True)
        return
    dbx("UPDATE payments SET status = 'waiting' WHERE id = ?", (pay["id"],))
    alog(cb.from_user.id, "summa noto'g'ri, rad etildi", f"#{pay['id']}: tushgan {received}, kerak {pay['amount']}")
    await close_admin_msgs(pay["id"], f"❌ {h(cb.from_user.full_name)}: summa noto'g'ri ({money(int(received))} so'm)")
    await cb.answer("Rad etildi")
    try:
        await bot.send_message(
            pay["tg_id"],
            f"❌ To'lov summasi mos kelmadi: siz <b>{money(int(received))}</b> so'm yubordingiz, kerakli summa "
            f"<b>{money(pay['amount'])}</b> so'm. To'g'ri summani o'tkazib, chekni qayta yuboring "
            f"yoki {ADMIN_USERNAME} bilan bog'laning.",
        )
    except Exception:
        pass


# ------------------------------ stikerlar ------------------------------
@dp.message(F.sticker, F.from_user.id.in_(ADMIN_IDS))
async def got_sticker(message: Message):
    sticker_buf[message.message_id] = message.sticker.file_id
    kb = ikb(*[[(label, f"stk:{kind}:{message.message_id}")] for kind, label in STICKER_KINDS.items()])
    await message.answer("Bu stikerni qayerda ishlatay?", reply_markup=kb)


@dp.callback_query(F.data.startswith("stk:"), F.from_user.id.in_(ADMIN_IDS))
async def save_sticker(cb: CallbackQuery):
    _, kind, mid = cb.data.split(":")
    file_id = sticker_buf.get(int(mid))
    if not file_id or kind not in STICKER_KINDS:
        await cb.answer("Stikerni qaytadan yuboring", show_alert=True)
        return
    dbx("INSERT OR REPLACE INTO stickers (kind, file_id) VALUES (?, ?)", (kind, file_id))
    await cb.answer("Saqlandi ✅")
    await cb.message.edit_text(f"✅ Saqlandi: {STICKER_KINDS[kind]}")


# =====================================================================
#                ADMIN PANEL (PAROL BILAN) VA BOSHQARUV
# =====================================================================
admin_sessions: dict[int, float] = {}
admin_fails: dict[int, tuple[int, float]] = {}
SESSION_SECONDS = 2 * 3600


def pw_hash(password: str, salt: bytes) -> str:
    return hashlib.pbkdf2_hmac("sha256", password.encode(), salt, 200_000).hex()


def admin_pw_is_set() -> bool:
    return bool(get_set("admin_pw_hash"))


def set_admin_password(pw: str):
    salt = secrets.token_bytes(16)
    put_set("admin_pw_salt", salt.hex())
    put_set("admin_pw_hash", pw_hash(pw, salt))


def check_admin_password(pw: str) -> bool:
    try:
        salt = bytes.fromhex(get_set("admin_pw_salt"))
    except ValueError:
        return False
    return hmac.compare_digest(pw_hash(pw, salt), get_set("admin_pw_hash"))


def admin_authed(uid: int) -> bool:
    exp = admin_sessions.get(uid)
    return bool(exp and exp > time.time())


def is_locked(uid: int) -> bool:
    f = admin_fails.get(uid)
    return bool(f and f[0] >= 5 and f[1] > time.time())


def panel_kb() -> InlineKeyboardMarkup:
    paused = get_set("paused") == "1"
    return ikb(
        [("📊 Statistika", "adm:stats"), ("🧾 Cheklar", "adm:pending")],
        [("📅 Bugungi holat", "adm:today"), ("❗ Xatolar", "adm:errors")],
        [("👥 Foydalanuvchilar", "adm:users"), ("🔍 Ism/ID bo'yicha qidirish", "adm:find")],
        [("💳 To'lovlar (bekor qilish)", "adm:paid"), ("🏫 Sinflar", "adm:classes")],
        [("📤 Hisobot (Excel)", "adm:export"), ("🩺 Diagnostika", "adm:diag")],
        [("▶️ Hozir kirish", "adm:runnow"), ("▶️ Jadvalni yoqish" if paused else "⏸ Jadvalni to'xtatish", "adm:toggle")],
        [("📢 Xabar yuborish", "adm:bcast"), ("🎭 Stikerlar", "adm:stickers")],
        [("👑 Adminlar", "adm:admins"), ("📜 Jurnal", "adm:log")],
        [("⚙️ Sozlamalar", "adm:settings"), ("🚪 Chiqish", "adm:logout")],
    )


@dp.message(Command("panel"), F.from_user.id.in_(ADMIN_IDS))
@dp.message(F.text == BTN_PANEL, F.from_user.id.in_(ADMIN_IDS))
async def panel(message: Message, state: FSMContext):
    await state.clear()
    uid = message.from_user.id
    if admin_authed(uid):
        await message.answer("🛠 <b>Admin panel</b>", reply_markup=panel_kb())
    elif not admin_pw_is_set():
        if uid == ADMIN_ID:
            await state.set_state(AdminAuth.newpass)
            await message.answer("🔐 Admin panel uchun yangi parol o'rnating (kamida 6 belgi). Yuborgach xabar o'chiriladi:")
        else:
            await message.answer("Admin panel paroli hali o'rnatilmagan. Avval asosiy admin o'rnatishi kerak.")
    elif is_locked(uid):
        await message.answer("Juda ko'p xato urinish. 10 daqiqadan keyin qayta urinib ko'ring.")
    else:
        await state.set_state(AdminAuth.password)
        await message.answer("🔐 Admin panel parolini kiriting:")


@dp.message(Command("setpass"), F.from_user.id == ADMIN_ID)
async def setpass_cmd(message: Message, state: FSMContext):
    if admin_pw_is_set() and not admin_authed(message.from_user.id):
        await message.answer("Avval /panel orqali kiring.")
        return
    await state.set_state(AdminAuth.newpass)
    await message.answer("Yangi admin parolini yozing (kamida 6 belgi):")


@dp.message(AdminAuth.newpass, F.text, F.from_user.id == ADMIN_ID)
async def admin_newpass(message: Message, state: FSMContext):
    pw = message.text.strip()
    try:
        await message.delete()
    except Exception:
        pass
    if len(pw) < 6:
        await bot.send_message(message.chat.id, "Parol juda qisqa. Kamida 6 belgi yozing:")
        return
    set_admin_password(pw)
    await state.clear()
    admin_sessions[message.from_user.id] = time.time() + SESSION_SECONDS
    alog(message.from_user.id, "panel paroli o'rnatildi")
    await bot.send_message(message.chat.id, "✅ Parol o'rnatildi.", reply_markup=panel_kb())


@dp.message(AdminAuth.password, F.text, F.from_user.id.in_(ADMIN_IDS))
async def admin_password(message: Message, state: FSMContext):
    uid = message.from_user.id
    pw = message.text.strip()
    try:
        await message.delete()
    except Exception:
        pass
    if is_locked(uid):
        await state.clear()
        await bot.send_message(message.chat.id, "Juda ko'p xato urinish. 10 daqiqadan keyin urinib ko'ring.")
        return
    if check_admin_password(pw):
        admin_fails.pop(uid, None)
        admin_sessions[uid] = time.time() + SESSION_SECONDS
        alog(uid, "panelga kirdi")
        await state.clear()
        await bot.send_message(message.chat.id, "✅ Xush kelibsiz!", reply_markup=panel_kb())
        return
    n = admin_fails.get(uid, (0, 0))[0] + 1
    admin_fails[uid] = (n, time.time() + 600)
    if n >= 5:
        await state.clear()
        await alert_admins(f"⚠️ Admin panelga {uid} 5 marta noto'g'ri parol kiritdi. 10 daqiqaga bloklandi.")
        await bot.send_message(message.chat.id, "Juda ko'p xato. 10 daqiqaga bloklandi.")
    else:
        await bot.send_message(message.chat.id, f"❌ Parol noto'g'ri ({n}/5). Qayta kiriting:")


def stats_text() -> str:
    t = today()
    accs = dbq("SELECT * FROM accounts")
    free_ids = free_class_ids()
    active = sum(1 for r in accs if account_active(r, free_ids))
    by_role = {"student": 0, "parent": 0}
    for r in accs:
        by_role[r["role"] or "student"] = by_role.get(r["role"] or "student", 0) + 1
    soon = sum(
        1 for r in accs
        if not r["class_id"] and r["active_until"] and t <= date.fromisoformat(r["active_until"]) <= t + timedelta(days=3)
    )
    users = dbq1("SELECT COUNT(*) AS n FROM users")["n"]
    teachers = dbq1("SELECT COUNT(DISTINCT tg_id) AS n FROM classes")["n"]
    prem = dbq1("SELECT COUNT(*) AS n FROM users WHERE premium_until >= ?", (t.isoformat(),))["n"]
    classes = dbq1("SELECT COUNT(*) AS n FROM classes")["n"]
    pending = dbq1("SELECT COUNT(*) AS n FROM payments WHERE status = 'review'")["n"]
    cnt = dbq1("SELECT COUNT(*) AS n, COALESCE(SUM(COALESCE(paid, amount)), 0) AS s FROM payments WHERE status = 'approved'")
    return (
        "📊 <b>Statistika</b>\n\n"
        f"👥 Foydalanuvchilar: <b>{users}</b>\n"
        f"🔑 Akkauntlar: <b>{len(accs)}</b> (👨‍🎓 {by_role.get('student', 0)}, 👨‍👩‍👧 {by_role.get('parent', 0)})\n"
        f"✅ Faol (kirilayotgan): <b>{active}</b>\n"
        f"⏳ 3 kunda tugaydi: <b>{soon}</b>\n"
        f"👩‍🏫 O'qituvchilar: <b>{teachers}</b>, sinflar: <b>{classes}</b>, 💎 premium: <b>{prem}</b>\n"
        f"🧾 Kutilayotgan cheklar: <b>{pending}</b>\n"
        f"💰 Tasdiqlangan to'lovlar: <b>{cnt['n']}</b> ta, jami <b>{money(cnt['s'])}</b> so'm"
    )


def today_text() -> str:
    t = today_s()
    elig = eligible_accounts()
    done = dbq("SELECT status, COUNT(*) AS n FROM runlog WHERE day = ? GROUP BY status", (t,))
    d = {r["status"]: r["n"] for r in done}
    waiting = sum(1 for r in elig if is_due(r))
    paused = "⏸ TO'XTATILGAN" if get_set("paused") == "1" else "▶️ ishlayapti"
    return (
        f"📅 <b>Bugungi holat ({t})</b>\nJadval: {paused}\n"
        f"Kirish oynasi: {get_int('run_from'):02d}:00 – {get_int('run_to'):02d}:00\n\n"
        f"Faol akkauntlar: <b>{len(elig)}</b> (har {get_int('every_days')} kunda bir kirish)\n"
        f"Bugun kirishi kerak (kutmoqda): <b>{waiting}</b>\n"
        f"✅ Kirdi: <b>{d.get('ok', 0)}</b>\n"
        f"❌ Parol xato: <b>{d.get('auth', 0)}</b>\n"
        f"🔒 Captcha: <b>{d.get('captcha', 0)}</b>\n"
        f"🛠 Texnik: <b>{d.get('tech', 0)}</b>\n"
        f"⏳ Hali kirmagan: <b>{waiting}</b> (navbatda: {queue.qsize()})"
    )


@dp.callback_query(F.data.startswith("adm:"))
async def adm_router(cb: CallbackQuery, state: FSMContext):
    uid = cb.from_user.id
    if uid not in ADMIN_IDS:
        await cb.answer()
        return
    if not admin_authed(uid):
        await cb.answer("Avval parol kiriting: /panel", show_alert=True)
        return
    action = cb.data.split(":")[1]
    chat = cb.message.chat.id
    owner = uid == ADMIN_ID
    await cb.answer()
    if action == "stats":
        await bot.send_message(chat, stats_text())
    elif action == "today":
        await bot.send_message(chat, today_text())
    elif action == "errors":
        rows = dbq("SELECT * FROM runlog WHERE day = ? AND status != 'ok' ORDER BY id DESC LIMIT 40", (today_s(),))
        if not rows:
            await bot.send_message(chat, "Bugun xato yo'q ✅")
        else:
            lines = [f"❗ <b>Bugungi xatolar</b> (oxirgi {len(rows)} ta)"]
            for r in rows:
                lines.append(f"• <b>{h(r['login'])}</b> (egasi <code>{r['tg_id']}</code>) — {h(STATUS_UZ.get(r['status'], r['status']))}: {h(r['message'])}")
            await bot.send_message(chat, "\n".join(lines))
    elif action == "export":
        rows = dbq("SELECT * FROM accounts ORDER BY id")
        entries = []
        for i, r in enumerate(rows, start=1):
            st = r["status"] or "new"
            st = "auth" if st == "auth_error" else st
            msg = f"egasi {r['tg_id']} | {r['role'] or 'student'}" + (f" | {r['last_error']}" if r["last_error"] else "")
            entries.append(Entry(i, r["login"], "*", "", None, "", msg, st))
        data = build_report(entries, "Barcha akkauntlar (parollarsiz)")
        await bot.send_document(chat, BufferedInputFile(data, f"barcha_akkauntlar_{today_s()}.xlsx"),
                                caption="📤 Parollar hisobotga kiritilmagan.")
    elif action == "pending":
        await show_pending(chat, uid)
    elif action == "runnow":
        if not owner:
            await bot.send_message(chat, "Bu faqat asosiy admin uchun.")
        else:
            n = await force_run_all()
            alog(uid, "hammasi navbatga qo'yildi", str(n))
            await bot.send_message(chat, f"▶️ {n} ta akkaunt navbatga qo'yildi.")
    elif action == "toggle":
        if not owner:
            await bot.send_message(chat, "Bu faqat asosiy admin uchun.")
        else:
            put_set("paused", "0" if get_set("paused") == "1" else "1")
            alog(uid, "jadval holati", "to'xtatildi" if get_set("paused") == "1" else "yoqildi")
            await bot.send_message(chat, "⏸ Jadval to'xtatildi." if get_set("paused") == "1" else "▶️ Jadval yoqildi.",
                                   reply_markup=panel_kb())
    elif action == "find":
        await state.set_state(AdminFind.query)
        await bot.send_message(chat, "Foydalanuvchi Telegram ID si, @username yoki login yozing (bekor: /cancel):")
    elif action == "bcast":
        await state.set_state(Bcast.text)
        await bot.send_message(chat, "📢 Hamma foydalanuvchilarga yuboriladigan xabar matnini yozing (bekor: /cancel):")
    elif action == "stickers":
        have = {r["kind"] for r in dbq("SELECT kind FROM stickers")}
        lines = [f"{'✅' if k in have else '▫️'} {label}" for k, label in STICKER_KINDS.items()]
        await bot.send_message(
            chat, "🎭 <b>Stikerlar</b>\n\n" + "\n".join(lines) +
                  "\n\nQo'yish yoki almashtirish uchun botga istalgan stikerni yuboring va qayerda ishlatilishini tanlang.")
    elif action == "settings":
        await bot.send_message(
            chat,
            "⚙️ <b>Sozlamalar</b>\n\n"
            f"run_from = <b>{get_int('run_from')}</b> (kirish oynasi boshi, soat)\n"
            f"run_to = <b>{get_int('run_to')}</b> (oynaning oxiri, soat)\n"
            f"every_days = <b>{get_int('every_days')}</b> (necha kunda bir kirish)\n"
            f"free_limit = <b>{get_int('free_limit')}</b> (bepul sinfda o'quvchilar)\n"
            f"premium_limit = <b>{get_int('premium_limit')}</b> (Premium sinfda maksimal o'quvchilar)\n"
            f"free_classes = <b>{get_int('free_classes')}</b> (bepul o'qituvchi sinflari)\n"
            f"stay = <b>{get_int('stay')}</b> (saytda turish, soniya)\n\n"
            "O'zgartirish: <code>/set run_from 14</code>\nParolni o'zgartirish: /setpass (asosiy admin)",
        )
    elif action == "paid":
        rows = dbq("SELECT * FROM payments WHERE status = 'approved' ORDER BY id DESC LIMIT 15")
        if not rows:
            await bot.send_message(chat, "Tasdiqlangan to'lov yo'q.")
        else:
            lines = ["💳 <b>Oxirgi tasdiqlangan to'lovlar</b>\nFake chek bo'lsa, ↩️ tugmasi bilan bekor qiling:"]
            btns = []
            for p in rows:
                u = dbq1("SELECT name, username FROM users WHERE tg_id = ?", (p["tg_id"],))
                nm = h(u["name"]) if u and u["name"] else str(p["tg_id"])
                plans = TEACHER_PLANS if (p["kind"] or "account") == "teacher" else PLANS
                lines.append(f"#{p['id']} {nm} (<code>{p['tg_id']}</code>) — {describe_payment(p['kind'] or 'account', p['account_id'], p['cnt'] or 1)}, "
                             f"{plans[p['plan']][0]}, {money(p['amount'])} so'm")
                btns.append([(f"↩️ #{p['id']} {nm}"[:40], f"adx:rev:{p['id']}")])
            await bot.send_message(chat, "\n".join(lines), reply_markup=ikb(*btns))
    elif action == "classes":
        rows = dbq("SELECT * FROM classes ORDER BY id DESC LIMIT 30")
        if not rows:
            await bot.send_message(chat, "Sinf yo'q.")
        else:
            lines = ["🏫 <b>Sinflar</b> (oxirgi 30 ta):"]
            btns = []
            for c in rows:
                n = dbq1("SELECT COUNT(*) AS n FROM accounts WHERE class_id = ?", (c["id"],))["n"]
                u = dbq1("SELECT name FROM users WHERE tg_id = ?", (c["tg_id"],))
                lines.append(f"• {h(c['name'])} — {n} o'quvchi, egasi {h(u['name']) if u else '?'} (<code>{c['tg_id']}</code>)")
                btns.append([(f"🗑 {c['name']} ({n})"[:40], f"adx:cls:{c['id']}")])
            await bot.send_message(chat, "\n".join(lines), reply_markup=ikb(*btns))
    elif action == "users":
        await send_users_page(chat, 0)
    elif action == "admins":
        lines = ["👑 <b>Adminlar</b>"]
        btns = []
        for aid in ADMIN_IDS:
            u = dbq1("SELECT name FROM users WHERE tg_id = ?", (aid,))
            nm = h(u["name"]) if u and u["name"] else "?"
            tag = "asosiy" if aid == ADMIN_ID else ("faylda" if aid in FILE_ADMINS else "botdan qo'shilgan")
            lines.append(f"• {nm} (<code>{aid}</code>) — {tag}")
            if owner and aid not in FILE_ADMINS:
                btns.append([(f"➖ {u['name'] if u and u['name'] else aid}"[:40], f"adx:rmadm:{aid}")])
        if owner:
            btns.append([("➕ Admin qo'shish", "adx:addadm:0")])
        lines.append("\nAdmin botga /start bosgan bo'lishi va /panel orqali umumiy parolni kiritishi kerak.")
        await bot.send_message(chat, "\n".join(lines), reply_markup=ikb(*btns) if btns else None)
    elif action == "log":
        rows = dbq("SELECT * FROM admin_log ORDER BY id DESC LIMIT 25")
        if not rows:
            await bot.send_message(chat, "Jurnal bo'sh.")
        else:
            lines = ["📜 <b>Adminlar jurnali</b> (oxirgi 25 ta)"]
            for r in rows:
                u = dbq1("SELECT name FROM users WHERE tg_id = ?", (r["admin_id"],))
                who = h(u["name"]) if u and u["name"] else str(r["admin_id"])
                lines.append(f"{r['at'][5:16].replace('T', ' ')} {who}: {h(r['action'])}" + (f" ({h(r['detail'])})" if r["detail"] else ""))
            await bot.send_message(chat, "\n".join(lines))
    elif action == "diag":
        await bot.send_message(chat, "🩺 Tekshirilmoqda, bir oz kuting...")
        await bot.send_message(chat, await run_diagnostics())
    elif action == "logout":
        admin_sessions.pop(uid, None)
        await bot.send_message(chat, "🚪 Panel yopildi.")


@dp.message(Command("set"), F.from_user.id.in_(ADMIN_IDS))
async def set_cmd(message: Message):
    uid = message.from_user.id
    if not admin_authed(uid):
        await message.answer("Avval /panel orqali parol bilan kiring.")
        return
    if uid != ADMIN_ID:
        await message.answer("Sozlamalarni faqat asosiy admin o'zgartiradi.")
        return
    parts = message.text.split()
    ranges = {"run_from": (0, 23), "run_to": (1, 24), "free_limit": (0, 100000), "premium_limit": (1, 100000), "free_classes": (0, 1000), "stay": (1, 30), "every_days": (1, 30)}
    if len(parts) != 3 or parts[1].lower() not in ranges or not parts[2].isdigit():
        await message.answer("Foydalanish: <code>/set kalit son</code>\nKalitlar: " + ", ".join(ranges))
        return
    key, val = parts[1].lower(), int(parts[2])
    lo, hi = ranges[key]
    if not lo <= val <= hi:
        await message.answer(f"{key} uchun qiymat {lo}–{hi} oralig'ida bo'lishi kerak.")
        return
    put_set(key, str(val))
    alog(uid, "sozlama o'zgardi", f"{key} = {val}")
    await message.answer(f"✅ {key} = {val}")


async def show_pending(chat_id: int, admin_id: int):
    rows = dbq("SELECT * FROM payments WHERE status = 'review' ORDER BY id")
    if not rows:
        await bot.send_message(chat_id, "🧾 Kutilayotgan cheklar yo'q ✅")
        return
    for pay in rows[:10]:
        m = dbq1("SELECT message_id FROM payment_msgs WHERE pay_id = ? AND admin_id = ?", (pay["id"], admin_id))
        if m:
            try:
                await bot.copy_message(chat_id=admin_id, from_chat_id=admin_id, message_id=m["message_id"],
                                       reply_markup=review_kb(pay["id"]))
                continue
            except Exception:
                pass
        plans = TEACHER_PLANS if (pay["kind"] or "account") == "teacher" else PLANS
        await bot.send_message(
            chat_id,
            f"🧾 <b>To'lov #{pay['id']}</b> (chek rasmi topilmadi)\nFoydalanuvchi: <code>{pay['tg_id']}</code>\n"
            f"{describe_payment(pay['kind'] or 'account', pay['account_id'], pay['cnt'] or 1)}\n"
            f"Muddat: {plans[pay['plan']][0]}, {money(pay['amount'])} so'm",
            reply_markup=review_kb(pay["id"]),
        )
    if len(rows) > 10:
        await bot.send_message(chat_id, f"... va yana {len(rows) - 10} ta chek bor.")


# --------------------------- foydalanuvchini topish ---------------------------
def user_card(tg_id: int) -> str:
    u = dbq1("SELECT * FROM users WHERE tg_id = ?", (tg_id,))
    accs = dbq("SELECT * FROM accounts WHERE tg_id = ? ORDER BY id", (tg_id,))
    free_ids = free_class_ids()
    lines = [f"👤 <b>{h(u['name']) if u else '?'}</b>" + (f" @{h(u['username'])}" if u and u["username"] else "") +
             f" (<code>{tg_id}</code>)"]
    if u:
        lines.append(f"💎 Premium: {u['premium_until'] or 'yo`q'}")
        if u["blocked"]:
            lines.append("🚫 <b>Bloklangan</b>")
    lines.append(f"🔑 Akkauntlar: {len(accs)}")
    for r in accs[:12]:
        act = "faol" if account_active(r, free_ids) else "nofaol"
        cls = f" 🏫{r['class_id']}" if r["class_id"] else ""
        lines.append(f"• {h(r['login'])} ({r['role'] or 'student'}{cls}) — {act}, {r['status'] or 'new'}, obuna: {r['active_until'] or '-'}")
    if len(accs) > 12:
        lines.append(f"... va yana {len(accs) - 12} ta")
    return "\n".join(lines)


def find_users(q: str) -> list[int]:
    """ID, @username, ismning bir qismi yoki login bo'yicha foydalanuvchilarni topadi."""
    q = q.strip()
    if not q:
        return []
    if q.lstrip("-").isdigit():
        tg = int(q)
        has = dbq1("SELECT 1 FROM users WHERE tg_id = ?", (tg,)) or dbq1("SELECT 1 FROM accounts WHERE tg_id = ?", (tg,))
        return [tg] if has else []
    if q.startswith("@"):
        return [r["tg_id"] for r in dbq("SELECT tg_id FROM users WHERE lower(username) = lower(?)", (q[1:],))]
    cf = q.casefold()
    out: list[int] = []
    for u in dbq("SELECT tg_id, name, username FROM users"):
        if cf in (u["name"] or "").casefold() or cf == (u["username"] or "").casefold():
            out.append(u["tg_id"])
    for r in dbq("SELECT DISTINCT tg_id FROM accounts WHERE lower(login) = lower(?)", (q,)):
        if r["tg_id"] not in out:
            out.append(r["tg_id"])
    return out


def kick_user(tg: int) -> int:
    """Foydalanuvchini botdan chiqaradi: ma'lumotlari o'chadi, bloklanadi."""
    n = dbq1("SELECT COUNT(*) AS n FROM accounts WHERE tg_id = ?", (tg,))["n"]
    dbx("DELETE FROM accounts WHERE tg_id = ?", (tg,))
    dbx("DELETE FROM classes WHERE tg_id = ?", (tg,))
    dbx("DELETE FROM runlog WHERE tg_id = ?", (tg,))
    dbx("UPDATE payments SET status = 'cancelled' WHERE tg_id = ? AND status IN ('waiting', 'review')", (tg,))
    if dbq1("SELECT 1 FROM users WHERE tg_id = ?", (tg,)):
        dbx("UPDATE users SET blocked = 1, premium_until = NULL WHERE tg_id = ?", (tg,))
    else:
        dbx("INSERT INTO users (tg_id, name, joined, blocked) VALUES (?, '', ?, 1)",
            (tg, now_local().isoformat(timespec="seconds")))
    return n


async def send_users_page(chat_id: int, page: int):
    per = 8
    total = dbq1("SELECT COUNT(*) AS n FROM users")["n"]
    page = max(0, min(page, max(0, (total - 1) // per)))
    rows = dbq(
        "SELECT u.*, (SELECT COUNT(*) FROM accounts a WHERE a.tg_id = u.tg_id) AS n FROM users u "
        "ORDER BY u.joined DESC LIMIT ? OFFSET ?", (per, page * per),
    )
    if not rows:
        await bot.send_message(chat_id, "Foydalanuvchi yo'q.")
        return
    btns = []
    for u in rows:
        mark = "🚫" if u["blocked"] else "👤"
        btns.append([(f"{mark} {u['name'] or u['tg_id']} ({u['n']} akk.)"[:60], f"adx:u:{u['tg_id']}")])
    nav = []
    if page > 0:
        nav.append(("◀️ Oldingi", f"adx:upg:{page - 1}"))
    if (page + 1) * per < total:
        nav.append(("Keyingi ▶️", f"adx:upg:{page + 1}"))
    if nav:
        btns.append(nav)
    await bot.send_message(
        chat_id, f"👥 <b>Foydalanuvchilar</b> (jami {total}), sahifa {page + 1}. Tanlang yoki «🔍 qidirish» dan foydalaning:",
        reply_markup=ikb(*btns),
    )


async def run_diagnostics() -> str:
    lines = ["🩺 <b>Diagnostika</b>", ""]
    try:
        integrity = dbq1("PRAGMA integrity_check")[0]
        lines.append(("✅" if integrity == "ok" else "❌") + f" Baza: {integrity}")
    except Exception as e:
        lines.append(f"❌ Baza xatosi: {type(e).__name__}")
    lines.append(("✅" if KEY_FILE.exists() else "❌") + " Shifrlash kaliti (secret.key)")
    backups = sorted((DATA_DIR / "backup").glob("bot_*.db")) if (DATA_DIR / "backup").exists() else []
    lines.append(f"{'✅' if backups else '⚠️'} Zaxira nusxa: " + (backups[-1].name if backups else "hali yo'q"))
    lines.append(f"ℹ️ Jadval: {'⏸ to`xtatilgan' if get_set('paused') == '1' else '▶️ ishlayapti'}, "
                 f"ishchilar: {WORKERS}, navbatda: {queue.qsize()}, ketma-ket texnik xato: {tech_streak}")
    lines.append(f"ℹ️ Kirish oynasi: {get_int('run_from'):02d}:00–{get_int('run_to'):02d}:00 (UTC+{UTC_OFFSET})")
    lines.append(ocr_status_line())
    t0 = time.time()
    async with browser_sem:
        ctx = None
        try:
            browser = await get_browser()
            ctx = await browser.new_context()
            page = await ctx.new_page()
            page.set_default_timeout(20000)
            await page.goto(LOGIN_URL, wait_until="domcontentloaded")
            for name, sel in [("Login maydoni", LOGIN_INPUT), ("Parol maydoni", PASS_INPUT), ("Kirish tugmasi", SUBMIT_BTN)]:
                n = await page.locator(sel).count()
                lines.append(("✅" if n else "❌") + f" {name}: {n} ta topildi")
            cap = await page.locator(CAPTCHA_IMG).count()
            lines.append(f"ℹ️ Captcha rasmi hozir sahifada: {'bor' if cap else 'yo`q (ba`zan chiqadi)'}")
            lines.append(f"⏱ Sayt ochilish vaqti: {time.time() - t0:.1f} soniya")
        except Exception as e:
            lines.append(f"❌ Saytni ochib bo'lmadi: {type(e).__name__}")
        finally:
            if ctx is not None:
                try:
                    await ctx.close()
                except Exception:
                    pass
    if any(l.startswith("❌") for l in lines):
        lines.append("\n❗ Qizil belgilar bor: selektorlar o'zgargan yoki sayt/internet bilan muammo bo'lishi mumkin.")
    else:
        lines.append("\n✅ Hammasi joyida.")
    return "\n".join(lines)


@dp.message(AdminAdd.tg, F.text, F.from_user.id == ADMIN_ID)
async def admin_add_id(message: Message, state: FSMContext):
    q = message.text.strip()
    await state.clear()
    if not q.isdigit():
        await message.answer("ID faqat raqamlardan iborat bo'lishi kerak. Qaytadan: Adminlar → Admin qo'shish.")
        return
    new = int(q)
    if new in ADMIN_IDS:
        await message.answer("Bu foydalanuvchi allaqachon admin.")
        return
    ADMIN_IDS.append(new)
    save_extra_admins()
    alog(message.from_user.id, "admin qo'shildi", str(new))
    await message.answer(f"✅ <code>{new}</code> admin qilindi. U botga /start bosib, /panel orqali umumiy parolni kiritadi.")


@dp.message(AdminDays.value, F.text, F.from_user.id.in_(ADMIN_IDS))
async def admin_days(message: Message, state: FSMContext):
    uid = message.from_user.id
    data = await state.get_data()
    tg = data.get("tg")
    if not admin_authed(uid) or tg is None:
        await state.clear()
        return
    try:
        n = int(message.text.strip().replace(" ", ""))
    except ValueError:
        await message.answer("Masalan: <code>+15</code> yoki <code>-10</code> yozing:")
        return
    if n == 0 or abs(n) > 3650:
        await message.answer("Kun soni 1 dan 3650 gacha bo'lsin (+ yoki - bilan):")
        return
    await state.clear()
    rows = dbq("SELECT id, active_until FROM accounts WHERE tg_id = ? AND class_id IS NULL", (tg,))
    t = today()
    for r in rows:
        if n > 0:
            new = extend_date(r["active_until"], n).isoformat()
        else:
            if not r["active_until"]:
                continue
            d = date.fromisoformat(r["active_until"]) + timedelta(days=n)
            new = d.isoformat() if d > t else None
        dbx("UPDATE accounts SET active_until = ? WHERE id = ?", (new, r["id"]))
    alog(uid, "kun o'zgartirildi", f"{tg}: {n:+d} kun ({len(rows)} ta akkaunt)")
    await message.answer(f"📅 {len(rows)} ta akkauntning obunasi {n:+d} kunga o'zgartirildi.", reply_markup=user_card_kb(tg))
    try:
        await bot.send_message(tg, f"ℹ️ Admin obuna muddatingizni {n:+d} kunga o'zgartirdi.")
    except Exception:
        pass


def user_card_kb(tg: int) -> InlineKeyboardMarkup:
    blocked = is_blocked(tg)
    return ikb(
        [("➕ 30 kun obuna", f"adx:sub:{tg}"), ("💎 +30 kun premium", f"adx:prem:{tg}")],
        [("⛔ Obunalarni bekor qilish", f"adx:nosub:{tg}"), ("💎❌ Premiumni olib tashlash", f"adx:noprem:{tg}")],
        [("📅 Kunni o'zgartirish (±)", f"adx:days:{tg}")],
        [("✅ Blokdan chiqarish" if blocked else "🚫 Bloklash (fake chek)", f"adx:{'unblock' if blocked else 'block'}:{tg}")],
        [("🚫 Botdan chiqarib tashlash", f"adx:kick:{tg}"), ("🗑 Ma'lumotlarini o'chirish", f"adx:del:{tg}")],
    )


def revoke_payment(pay_id: int):
    """Tasdiqlangan to'lovni bekor qiladi: berilgan kunlarni qaytarib oladi. (ok, matn)"""
    pay = dbq1("SELECT * FROM payments WHERE id = ?", (pay_id,))
    if not pay or pay["status"] != "approved":
        return False, "Bu to'lov tasdiqlangan holatda emas (allaqachon bekor qilingan bo'lishi mumkin)."
    kind = pay["kind"] or "account"
    t = today()
    if kind == "teacher":
        days = pay["days"] or TEACHER_PLANS[pay["plan"]][2]
        u = dbq1("SELECT premium_until FROM users WHERE tg_id = ?", (pay["tg_id"],))
        cur = u["premium_until"] if u else None
        new = None
        if cur:
            d = date.fromisoformat(cur) - timedelta(days=days)
            new = d.isoformat() if d > t else None
        dbx("UPDATE users SET premium_until = ? WHERE tg_id = ?", (new, pay["tg_id"]))
        text = f"💎 Premium bekor qilindi (yangi muddat: {new or 'yo`q'})."
    else:
        days = pay["days"] or PLANS[pay["plan"]][2]
        ids = [r["account_id"] for r in dbq("SELECT account_id FROM payment_effects WHERE pay_id = ?", (pay_id,))]
        if not ids:  # eski to'lovlar: taxminiy
            if kind == "all":
                ids = [r["id"] for r in dbq("SELECT id FROM accounts WHERE tg_id = ? AND class_id IS NULL", (pay["tg_id"],))]
            else:
                ids = [r["id"] for r in family_members(pay["account_id"])]
        n = 0
        for aid in ids:
            r = dbq1("SELECT active_until FROM accounts WHERE id = ?", (aid,))
            if not r or not r["active_until"]:
                continue
            d = date.fromisoformat(r["active_until"]) - timedelta(days=days)
            dbx("UPDATE accounts SET active_until = ? WHERE id = ?", (d.isoformat() if d > t else None, aid))
            n += 1
        text = f"{n} ta akkauntdan {days} kun qaytarib olindi."
    dbx("UPDATE payments SET status = 'revoked' WHERE id = ?", (pay_id,))
    dbx("DELETE FROM payment_effects WHERE pay_id = ?", (pay_id,))
    return True, text


@dp.message(AdminFind.query, F.text, F.from_user.id.in_(ADMIN_IDS))
async def admin_find(message: Message, state: FSMContext):
    if not admin_authed(message.from_user.id):
        await state.clear()
        return
    q = message.text.strip()
    await state.clear()
    found = find_users(q)
    if not found:
        await message.answer("Topilmadi. Ismning bir qismini, @username, ID yoki loginni yozing.")
    elif len(found) == 1:
        await message.answer(user_card(found[0]), reply_markup=user_card_kb(found[0]))
    else:
        btns = []
        for tg in found[:10]:
            u = dbq1("SELECT name, username FROM users WHERE tg_id = ?", (tg,))
            label = (u["name"] if u and u["name"] else str(tg)) + (f" @{u['username']}" if u and u["username"] else "")
            btns.append([(f"👤 {label} ({tg})"[:60], f"adx:u:{tg}")])
        await message.answer(f"{len(found)} ta topildi" + (" (dastlabki 10 tasi)" if len(found) > 10 else "") + ", tanlang:",
                             reply_markup=ikb(*btns))


@dp.callback_query(F.data.startswith("adx:"))
async def adx_router(cb: CallbackQuery, state: FSMContext = None):
    uid = cb.from_user.id
    if uid not in ADMIN_IDS or not admin_authed(uid):
        await cb.answer("Avval /panel orqali kiring", show_alert=True)
        return
    _, action, tg_s = cb.data.split(":")
    tg = int(tg_s)
    await cb.answer()
    if action == "sub":
        rows = dbq("SELECT id, active_until FROM accounts WHERE tg_id = ? AND class_id IS NULL", (tg,))
        for r in rows:
            dbx("UPDATE accounts SET active_until = ? WHERE id = ?", (extend_date(r["active_until"], 30).isoformat(), r["id"]))
        alog(uid, "+30 kun obuna", f"{tg}")
        await cb.message.answer(f"✅ {len(rows)} ta akkauntga +30 kun berildi.")
        try:
            await bot.send_message(tg, "🎁 Admin obunangizni 30 kunga uzaytirdi.")
        except Exception:
            pass
    elif action == "prem":
        u = dbq1("SELECT premium_until FROM users WHERE tg_id = ?", (tg,))
        if not u:
            dbx("INSERT INTO users (tg_id, joined) VALUES (?, ?)", (tg, now_local().isoformat(timespec="seconds")))
        new = extend_date(u["premium_until"] if u else None, 30)
        dbx("UPDATE users SET premium_until = ? WHERE tg_id = ?", (new.isoformat(), tg))
        alog(uid, "+30 kun premium", f"{tg}")
        await cb.message.answer(f"✅ Premium {new.isoformat()} gacha.")
        try:
            await bot.send_message(tg, "🎁 Admin sizga 30 kunlik Premium berdi.")
        except Exception:
            pass
    elif action == "u":
        if find_users(str(tg)):
            await cb.message.answer(user_card(tg), reply_markup=user_card_kb(tg))
        else:
            await cb.message.answer("Foydalanuvchi topilmadi.")
    elif action == "upg":
        await send_users_page(cb.message.chat.id, tg)   # bu yerda tg = sahifa raqami
    elif action == "kick":
        if tg in ADMIN_IDS:
            await cb.message.answer("Adminni chiqarib bo'lmaydi.")
        else:
            await cb.message.answer(
                f"🚫 <code>{tg}</code> botdan chiqarib tashlanadi: hamma akkaunt, sinf va premium o'chiriladi, "
                "foydalanuvchi bloklanadi. Ishonchingiz komilmi?",
                reply_markup=ikb([("🚫 Ha, chiqarib tashlash", f"adx:kickyes:{tg}"), ("Bekor", "noop")]),
            )
    elif action == "kickyes":
        if tg in ADMIN_IDS:
            await cb.message.answer("Adminni chiqarib bo'lmaydi.")
        else:
            n = kick_user(tg)
            alog(uid, "botdan chiqarib tashlandi", f"{tg} ({n} ta akkaunt)")
            await cb.message.answer(f"🚫 Chiqarib tashlandi (o'chirilgan akkauntlar: {n}).", reply_markup=user_card_kb(tg))
            try:
                await bot.send_message(tg, f"ℹ️ Sizga xizmat to'xtatildi. Savollar uchun {ADMIN_USERNAME} ga yozing.")
            except Exception:
                pass
    elif action == "days":
        if state is not None:
            await state.set_state(AdminDays.value)
            await state.update_data(tg=tg)
        await cb.message.answer("📅 Obuna kunini necha kunga o'zgartiray? Qo'shish uchun <code>+15</code>, "
                                "ayirish uchun <code>-10</code> yozing (bekor qilish: /cancel):")
    elif action == "addadm":
        if uid != ADMIN_ID:
            await cb.message.answer("Adminlarni faqat asosiy admin qo'sha oladi.")
        elif state is not None:
            await state.set_state(AdminAdd.tg)
            await cb.message.answer("Yangi adminning Telegram ID sini yozing (u @userinfobot dan oladi) (bekor: /cancel):")
    elif action == "rmadm":
        if uid != ADMIN_ID:
            await cb.message.answer("Adminlarni faqat asosiy admin o'chira oladi.")
        elif tg in FILE_ADMINS:
            await cb.message.answer("Bu admin faylda yozilgan, uni fayldan o'chirish kerak.")
        elif tg in ADMIN_IDS:
            ADMIN_IDS.remove(tg)
            admin_sessions.pop(tg, None)
            save_extra_admins()
            alog(uid, "admin o'chirildi", str(tg))
            await cb.message.answer(f"➖ <code>{tg}</code> adminlikdan olindi.")
    elif action == "nosub":
        rows = dbq("SELECT id FROM accounts WHERE tg_id = ? AND class_id IS NULL", (tg,))
        dbx("UPDATE accounts SET active_until = NULL WHERE tg_id = ? AND class_id IS NULL", (tg,))
        alog(uid, "obuna bekor qilindi", f"{tg}")
        await cb.message.answer(f"⛔ {len(rows)} ta akkauntning obunasi bekor qilindi.")
    elif action == "noprem":
        dbx("UPDATE users SET premium_until = NULL WHERE tg_id = ?", (tg,))
        alog(uid, "premium olib tashlandi", f"{tg}")
        await cb.message.answer("💎❌ Premium olib tashlandi. Sinf o'quvchilari endi kirmaydi.")
    elif action == "block":
        dbx("UPDATE users SET blocked = 1 WHERE tg_id = ?", (tg,))
        alog(uid, "bloklandi", f"{tg}")
        await cb.message.answer("🚫 Foydalanuvchi bloklandi (chek yubora olmaydi, to'lov qila olmaydi).", reply_markup=user_card_kb(tg))
    elif action == "unblock":
        dbx("UPDATE users SET blocked = 0 WHERE tg_id = ?", (tg,))
        alog(uid, "blokdan chiqarildi", f"{tg}")
        await cb.message.answer("✅ Blokdan chiqarildi.", reply_markup=user_card_kb(tg))
    elif action == "rev":  # tg_s bu yerda to'lov raqami
        p = dbq1("SELECT * FROM payments WHERE id = ?", (tg,))
        if not p or p["status"] != "approved":
            await cb.message.answer("Bu to'lov tasdiqlangan holatda emas.")
        else:
            await cb.message.answer(
                f"#{tg} to'lovni bekor qilasizmi? Berilgan kunlar qaytarib olinadi.",
                reply_markup=ikb([("↩️ Bekor qilish", f"adx:revyes:{tg}")],
                                 [("↩️🚫 Bekor qilish va bloklash", f"adx:revblock:{tg}")],
                                 [("Yo'q", "noop")]),
            )
    elif action in ("revyes", "revblock"):
        p = dbq1("SELECT tg_id FROM payments WHERE id = ?", (tg,))
        ok, text = revoke_payment(tg)
        if ok:
            alog(uid, "to'lov bekor qilindi", f"#{tg}")
        await cb.message.answer(("↩️ " if ok else "⚠️ ") + text)
        if ok and p:
            if action == "revblock":
                dbx("UPDATE users SET blocked = 1 WHERE tg_id = ?", (p["tg_id"],))
                await cb.message.answer("🚫 Foydalanuvchi bloklandi.")
            try:
                await bot.send_message(p["tg_id"], f"❗ To'lovingiz bekor qilindi (chek tasdiqlanmadi). Savollar uchun {ADMIN_USERNAME} ga yozing.")
            except Exception:
                pass
    elif action == "cls":  # tg_s bu yerda sinf raqami
        c = dbq1("SELECT * FROM classes WHERE id = ?", (tg,))
        if not c:
            await cb.message.answer("Sinf topilmadi.")
        else:
            n = dbq1("SELECT COUNT(*) AS n FROM accounts WHERE class_id = ?", (tg,))["n"]
            await cb.message.answer(f"🏫 <b>{h(c['name'])}</b> sinfi va uning {n} ta o'quvchisi o'chiriladi. Ishonchingiz komilmi?",
                                    reply_markup=ikb([("🗑 Ha, o'chirish", f"adx:clsyes:{tg}"), ("Bekor", "noop")]))
    elif action == "clsyes":
        c = dbq1("SELECT * FROM classes WHERE id = ?", (tg,))
        if c:
            dbx("DELETE FROM accounts WHERE class_id = ?", (tg,))
            dbx("DELETE FROM classes WHERE id = ?", (tg,))
            alog(uid, "sinf o'chirildi", f"{c['name']} (egasi {c['tg_id']})")
            await cb.message.answer(f"🗑 {h(c['name'])} sinfi o'chirildi.")
            try:
                await bot.send_message(c["tg_id"], f"ℹ️ <b>{h(c['name'])}</b> sinfingiz admin tomonidan o'chirildi. Savollar uchun {ADMIN_USERNAME} ga yozing.")
            except Exception:
                pass
    elif action == "del":
        await cb.message.answer("Bu foydalanuvchining hamma akkaunt va sinflari o'chiriladi. Ishonchingiz komilmi?",
                                reply_markup=ikb([("🗑 Ha", f"adx:delyes:{tg}"), ("Bekor", "noop")]))
    elif action == "delyes":
        dbx("DELETE FROM accounts WHERE tg_id = ?", (tg,))
        dbx("DELETE FROM classes WHERE tg_id = ?", (tg,))
        dbx("DELETE FROM runlog WHERE tg_id = ?", (tg,))
        await cb.message.answer("🗑 O'chirildi.")


# ------------------------------- xabar yuborish ------------------------------
@dp.message(Bcast.text, F.text, F.from_user.id.in_(ADMIN_IDS))
async def bcast_text(message: Message, state: FSMContext):
    if not admin_authed(message.from_user.id):
        await state.clear()
        return
    await state.update_data(text=message.text)
    n = dbq1("SELECT COUNT(*) AS n FROM users")["n"]
    await message.answer(
        f"Quyidagi xabar <b>{n}</b> ta foydalanuvchiga yuboriladi:\n\n{h(message.text)}",
        reply_markup=ikb([("✅ Yuborish", "bc:yes"), ("❌ Bekor qilish", "bc:no")]),
    )


@dp.callback_query(F.data.in_({"bc:yes", "bc:no"}), F.from_user.id.in_(ADMIN_IDS))
async def bcast_confirm(cb: CallbackQuery, state: FSMContext):
    data = await state.get_data()
    text = data.get("text")
    await state.clear()
    await cb.answer()
    if cb.data == "bc:no" or not text or not admin_authed(cb.from_user.id):
        await cb.message.edit_text("Bekor qilindi.")
        return
    ids = [r["tg_id"] for r in dbq("SELECT tg_id FROM users")]
    await cb.message.edit_text(f"Yuborilmoqda: {len(ids)} ta foydalanuvchi...")
    ok = 0
    for uid in ids:
        try:
            await bot.send_message(uid, h(text))
            ok += 1
        except Exception:
            pass
        await asyncio.sleep(0.05)
    await cb.message.answer(f"✅ Yuborildi: {ok}/{len(ids)}")


# ----------------------- noma'lum matn (eng oxirida!) ------------------------
@dp.message(F.text)
async def fallback(message: Message):
    await message.answer("Menyudan bo'limni tanlang 👇", reply_markup=main_menu(message.from_user.id in ADMIN_IDS))


# =====================================================================
#                              ISHGA TUSHIRISH
# =====================================================================
async def setup_bot_profile():
    try:
        await bot.set_my_commands([
            BotCommand(command="start", description="Bot haqida va menyu"),
            BotCommand(command="pay", description="Obuna to'lovi"),
            BotCommand(command="accounts", description="Akkauntlarim"),
            BotCommand(command="cancel", description="Bekor qilish"),
        ])
        await bot.set_my_description(
            "Men eMaktab akkauntlariga har kuni avtomatik kirib chiqaman: o'quvchi, ota-ona va o'qituvchi (sinf) uchun.\n\n"
            "Boshlash uchun START tugmasini bosing."
        )
        await bot.set_my_short_description("eMaktab akkauntlariga har kuni avtomatik kiradi.")
    except Exception as e:
        log.warning("Bot profilini yangilab bo'lmadi: %s", type(e).__name__)


async def main():
    await setup_bot_profile()
    for _ in range(WORKERS):
        _tasks.append(asyncio.create_task(worker()))
    _tasks.append(asyncio.create_task(scheduler_loop()))
    _tasks.append(asyncio.create_task(daily_jobs_loop()))
    try:
        await bot.send_message(
            ADMIN_ID,
            f"🤖 Bot yoqildi. Kirish oynasi: {get_int('run_from'):02d}:00–{get_int('run_to'):02d}:00. "
            "Admin panel: /panel" + ("" if admin_pw_is_set() else " (birinchi kirishda parol o'rnatasiz)"),
        )
    except Exception:
        pass
    await dp.start_polling(bot)


if __name__ == "__main__":
    asyncio.run(main())
