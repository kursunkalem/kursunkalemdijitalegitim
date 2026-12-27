import base64
import html
import io
import json
import os
import re
import time
import urllib.parse
import uuid
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import iyzipay
import streamlit as st
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt, RGBColor
from google import genai
from google.genai import types

import hashlib
import hmac
import secrets
import smtplib
import sqlite3
import ssl
import string
import threading
from email.message import EmailMessage
from decimal import Decimal
from types import SimpleNamespace
from typing import Iterable, Sequence
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_BREAK


# ==============================================================================
# VERİ KATMANI: kullanıcılar, sınıflar, ödevler, sonuçlar, ödemeler (SQLite)
# ==============================================================================
DB_PATH = Path(os.environ.get("KK_DB_PATH", "kursun_kalem.db"))
PG_URL: Optional[str] = os.environ.get("KK_DATABASE_URL") or None
ROLES = ("ogrenci", "veli", "ogretmen")
ROLE_LABELS = {"ogrenci": "Öğrenci", "veli": "Veli", "ogretmen": "Öğretmen"}

_lock = threading.Lock()

_SCHEMA_SQLITE = """
CREATE TABLE IF NOT EXISTS users (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    email TEXT NOT NULL UNIQUE,
    name TEXT NOT NULL,
    role TEXT NOT NULL,
    pw_hash TEXT NOT NULL,
    grade TEXT,
    link_code TEXT UNIQUE,
    parent_of INTEGER REFERENCES users(id),
    daily_goal INTEGER NOT NULL DEFAULT 20,
    created_at TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS user_state (
    user_id INTEGER PRIMARY KEY REFERENCES users(id) ON DELETE CASCADE,
    payload TEXT NOT NULL,
    updated_at TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS activity_days (
    user_id INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
    day TEXT NOT NULL,
    solved INTEGER NOT NULL DEFAULT 0,
    correct INTEGER NOT NULL DEFAULT 0,
    wrong INTEGER NOT NULL DEFAULT 0,
    blank INTEGER NOT NULL DEFAULT 0,
    PRIMARY KEY (user_id, day)
);
CREATE TABLE IF NOT EXISTS exam_results (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    user_id INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
    created_at TEXT NOT NULL,
    source TEXT NOT NULL,
    correct INTEGER NOT NULL,
    wrong INTEGER NOT NULL,
    blank INTEGER NOT NULL,
    accuracy REAL NOT NULL,
    assignment_id INTEGER
);
CREATE TABLE IF NOT EXISTS badges (
    user_id INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
    code TEXT NOT NULL,
    earned_at TEXT NOT NULL,
    PRIMARY KEY (user_id, code)
);
CREATE TABLE IF NOT EXISTS classes (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    name TEXT NOT NULL,
    code TEXT NOT NULL UNIQUE,
    teacher_id INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
    grade TEXT,
    created_at TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS class_members (
    class_id INTEGER NOT NULL REFERENCES classes(id) ON DELETE CASCADE,
    user_id INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
    joined_at TEXT NOT NULL,
    PRIMARY KEY (class_id, user_id)
);
CREATE TABLE IF NOT EXISTS assignments (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    class_id INTEGER NOT NULL REFERENCES classes(id) ON DELETE CASCADE,
    title TEXT NOT NULL,
    grade TEXT,
    branch TEXT,
    outcome TEXT,
    content TEXT NOT NULL,
    due_date TEXT,
    created_at TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS submissions (
    assignment_id INTEGER NOT NULL REFERENCES assignments(id) ON DELETE CASCADE,
    user_id INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
    correct INTEGER NOT NULL,
    wrong INTEGER NOT NULL,
    blank INTEGER NOT NULL,
    net REAL NOT NULL,
    accuracy REAL NOT NULL,
    submitted_at TEXT NOT NULL,
    PRIMARY KEY (assignment_id, user_id)
);
CREATE TABLE IF NOT EXISTS payments (
    token TEXT PRIMARY KEY,
    user_id INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
    amount INTEGER NOT NULL,
    billing_cycle TEXT NOT NULL,
    plan_json TEXT NOT NULL,
    status TEXT NOT NULL,
    created_at TEXT NOT NULL,
    verified_at TEXT
);
CREATE TABLE IF NOT EXISTS bank_questions (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    teacher_id INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
    grade TEXT,
    branch TEXT,
    outcome TEXT,
    difficulty TEXT,
    stem TEXT NOT NULL,
    options_json TEXT NOT NULL,
    correct TEXT,
    explanation TEXT,
    status TEXT NOT NULL DEFAULT 'taslak',
    created_at TEXT NOT NULL,
    updated_at TEXT NOT NULL
);
CREATE INDEX IF NOT EXISTS idx_bank_teacher ON bank_questions (teacher_id, status);
CREATE TABLE IF NOT EXISTS password_resets (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    user_id INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
    code_hash TEXT NOT NULL,
    created_at TEXT NOT NULL,
    expires_at TEXT NOT NULL,
    attempts INTEGER NOT NULL DEFAULT 0,
    used_at TEXT
);
CREATE TABLE IF NOT EXISTS help_requests (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    student_id INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
    grade TEXT,
    branch TEXT,
    note TEXT,
    status TEXT NOT NULL DEFAULT 'bekliyor',
    created_at TEXT NOT NULL,
    claimed_by INTEGER REFERENCES users(id) ON DELETE SET NULL,
    claimed_at TEXT,
    answered_by INTEGER REFERENCES users(id) ON DELETE SET NULL,
    answered_at TEXT,
    answer_text TEXT,
    rating INTEGER
);
CREATE INDEX IF NOT EXISTS idx_help_status ON help_requests (status, created_at);
CREATE INDEX IF NOT EXISTS idx_help_student ON help_requests (student_id, created_at);
CREATE TABLE IF NOT EXISTS help_images (
    request_id INTEGER NOT NULL REFERENCES help_requests(id) ON DELETE CASCADE,
    kind TEXT NOT NULL,
    mime TEXT NOT NULL,
    data_b64 TEXT NOT NULL,
    PRIMARY KEY (request_id, kind)
);
CREATE TABLE IF NOT EXISTS help_credit_ledger (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    user_id INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
    delta INTEGER NOT NULL,
    reason TEXT NOT NULL,
    ref TEXT,
    created_at TEXT NOT NULL
);
CREATE INDEX IF NOT EXISTS idx_credit_user ON help_credit_ledger (user_id);
CREATE TABLE IF NOT EXISTS user_prefs (
    user_id INTEGER PRIMARY KEY REFERENCES users(id) ON DELETE CASCADE,
    theme TEXT NOT NULL DEFAULT 'acik',
    font_size TEXT NOT NULL DEFAULT 'normal',
    updated_at TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS teacher_profiles (
    user_id INTEGER PRIMARY KEY REFERENCES users(id) ON DELETE CASCADE,
    org_name TEXT,
    signature TEXT,
    updated_at TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS report_log (
    user_id INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
    week TEXT NOT NULL,
    sent_at TEXT NOT NULL,
    PRIMARY KEY (user_id, week)
);
CREATE TABLE IF NOT EXISTS lessons (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    owner_id INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
    title TEXT NOT NULL,
    grade TEXT,
    branch TEXT,
    outcome TEXT,
    scenes_json TEXT NOT NULL,
    status TEXT NOT NULL DEFAULT 'taslak',
    created_at TEXT NOT NULL,
    approved_at TEXT
);
CREATE TABLE IF NOT EXISTS lesson_videos (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    owner_id INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
    title TEXT NOT NULL,
    grade TEXT,
    branch TEXT,
    outcome TEXT,
    url TEXT NOT NULL,
    created_at TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS topic_levels (
    user_id INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
    branch TEXT NOT NULL,
    outcome TEXT NOT NULL,
    grade TEXT,
    level TEXT NOT NULL,
    accuracy REAL NOT NULL,
    n INTEGER NOT NULL DEFAULT 0,
    updated_at TEXT NOT NULL,
    PRIMARY KEY (user_id, branch, outcome)
);
CREATE TABLE IF NOT EXISTS remember_tokens (
    token_hash TEXT PRIMARY KEY,
    user_id INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
    created_at TEXT NOT NULL,
    expires_at TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS level_history (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    user_id INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
    branch TEXT NOT NULL,
    outcome TEXT NOT NULL,
    level TEXT NOT NULL,
    accuracy REAL NOT NULL,
    at TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS student_items (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    student_id INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
    from_id INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
    kind TEXT NOT NULL,
    item_id INTEGER NOT NULL,
    note TEXT,
    created_at TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS coach_profiles (
    user_id INTEGER PRIMARY KEY REFERENCES users(id) ON DELETE CASCADE,
    branches TEXT,
    grades TEXT,
    capacity INTEGER NOT NULL DEFAULT 20,
    active INTEGER NOT NULL DEFAULT 1,
    bio TEXT,
    updated_at TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS coach_assignments (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    student_id INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
    coach_id INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
    started_at TEXT NOT NULL,
    ends_at TEXT NOT NULL,
    active INTEGER NOT NULL DEFAULT 1
);
CREATE TABLE IF NOT EXISTS coach_notes (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    student_id INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
    coach_id INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
    week TEXT NOT NULL,
    note TEXT NOT NULL,
    created_at TEXT NOT NULL,
    UNIQUE (student_id, coach_id, week)
);
CREATE TABLE IF NOT EXISTS class_lessons (
    class_id INTEGER NOT NULL REFERENCES classes(id) ON DELETE CASCADE,
    kind TEXT NOT NULL,
    item_id INTEGER NOT NULL,
    shared_at TEXT NOT NULL,
    PRIMARY KEY (class_id, kind, item_id)
);
CREATE TABLE IF NOT EXISTS leads (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    name TEXT NOT NULL,
    phone TEXT NOT NULL,
    who TEXT NOT NULL,
    note TEXT,
    status TEXT NOT NULL DEFAULT 'yeni',
    created_at TEXT NOT NULL,
    handled_at TEXT
);
CREATE TABLE IF NOT EXISTS coach_week_winners (
    week TEXT PRIMARY KEY,
    coach_id INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
    student_id INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
    active_days INTEGER NOT NULL,
    weekly_solved INTEGER NOT NULL,
    decided_at TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS museum_items (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    user_id INTEGER REFERENCES users(id) ON DELETE SET NULL,
    grade TEXT,
    subject TEXT,
    topic TEXT,
    wrong TEXT NOT NULL,
    correct TEXT,
    rule TEXT,
    note TEXT,
    status TEXT NOT NULL DEFAULT 'bekliyor',
    featured INTEGER NOT NULL DEFAULT 0,
    created_at TEXT NOT NULL,
    published_at TEXT
);
CREATE TABLE IF NOT EXISTS museum_votes (
    item_key TEXT NOT NULL,
    user_id INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
    created_at TEXT NOT NULL,
    PRIMARY KEY (item_key, user_id)
);
CREATE TABLE IF NOT EXISTS package_grants (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    user_id INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
    plan TEXT NOT NULL,
    ends_at TEXT NOT NULL,
    status TEXT NOT NULL DEFAULT 'acik',
    granted_by INTEGER,
    created_at TEXT NOT NULL
);
"""


def _now() -> str:
    return datetime.now().isoformat(timespec="seconds")


_TABLES = ["users", "user_state", "activity_days", "exam_results", "badges", "classes",
           "class_members", "assignments", "submissions", "payments", "report_log",
           "bank_questions", "teacher_profiles", "password_resets", "help_requests", "help_images",
           "help_credit_ledger", "user_prefs", "lessons", "lesson_videos", "class_lessons",
           "topic_levels", "level_history", "remember_tokens", "student_items", "coach_profiles", "coach_assignments", "coach_notes",
           "coach_week_winners", "leads", "museum_items", "museum_votes", "package_grants"]

# Var olan veritabanlarına sonradan eklenen sütunlar: (tablo, sütun, tür)
_MIGRATIONS = [("assignments", "video_url", "TEXT"),
               ("help_requests", "source", "TEXT"),
               ("help_requests", "reject_reason", "TEXT"),
               ("classes", "stars_public", "INTEGER"),
               ("lessons", "seviye", "TEXT"),
               ("lesson_videos", "seviye", "TEXT"),
               ("student_items", "group_level", "TEXT"),
               ("users", "title", "TEXT"),
               ("coach_notes", "etut_at", "TEXT"),
               ("coach_notes", "etut_link", "TEXT")]

# Şema her değiştiğinde bu değer değişir; uygulama bunu görünce tabloları yeniden kontrol eder
SCHEMA_VERSION = hashlib.sha1((_SCHEMA_SQLITE + repr(_MIGRATIONS)).encode("utf-8")).hexdigest()[:12]

# Postgres şeması SQLite şemasından türetilir (tek kaynak, iki lehçe)
_SCHEMA_PG = (
    _SCHEMA_SQLITE.replace("INTEGER PRIMARY KEY AUTOINCREMENT", "BIGINT GENERATED BY DEFAULT AS IDENTITY PRIMARY KEY")
    .replace(" INTEGER", " BIGINT")
    .replace(" REAL", " DOUBLE PRECISION")
)
# Supabase'in herkese açık REST API'si bu tablolara erişemesin: RLS açık, politika yok.
# (Uygulama veritabanı sahibi olarak bağlandığı için kendisi etkilenmez.)
_SCHEMA_PG += "\n".join(f"ALTER TABLE {t} ENABLE ROW LEVEL SECURITY;" for t in _TABLES)

_pg_conn: Any = None


def configure(url: Optional[str]) -> None:
    """Postgres/Supabase bağlantı adresini ayarlar. Boşsa SQLite kullanılır."""
    global PG_URL, _pg_conn
    url = (url or "").strip() or None
    if url != PG_URL:
        PG_URL = url
        _pg_conn = None


def backend() -> str:
    return "postgres" if PG_URL else "sqlite"


def _pg() -> Any:
    """Tek, paylaşılan Postgres bağlantısı (kopmuşsa yeniden kurulur)."""
    global _pg_conn
    import psycopg2  # sadece Postgres kullanılırken gerekir
    import psycopg2.extras

    if _pg_conn is None or getattr(_pg_conn, "closed", 1):
        _pg_conn = psycopg2.connect(PG_URL, connect_timeout=10, cursor_factory=psycopg2.extras.RealDictCursor)
        _pg_conn.autocommit = True
    return _pg_conn


def _sqlite() -> sqlite3.Connection:
    conn = sqlite3.connect(DB_PATH, check_same_thread=False)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON")
    return conn


def _clean(row: Any) -> Dict[str, Any]:
    out = dict(row)
    for k, v in out.items():
        if isinstance(v, Decimal):
            out[k] = float(v)
    return out


def _run(sql: str, params: tuple, fetch: str) -> Any:
    """fetch: 'rows' | 'id' | 'count'. SQL'ler '?' yer tutucusuyla yazılır."""
    with _lock:
        if PG_URL:
            pg_sql = sql.replace("?", "%s")
            if fetch == "id":
                pg_sql += " RETURNING id"
            for attempt in range(2):
                try:
                    with _pg().cursor() as cur:
                        cur.execute(pg_sql, params)
                        if fetch == "rows":
                            return [_clean(r) for r in cur.fetchall()]
                        if fetch == "id":
                            return int(cur.fetchone()["id"])
                        return cur.rowcount
                except Exception as exc:
                    # Bağlantı koptuysa bir kez yeniden dene
                    if attempt == 0 and exc.__class__.__name__ in ("OperationalError", "InterfaceError"):
                        global _pg_conn
                        _pg_conn = None
                        continue
                    raise
        conn = _sqlite()
        try:
            cur = conn.execute(sql, params)
            if fetch == "rows":
                return [_clean(r) for r in cur.fetchall()]
            conn.commit()
            return cur.lastrowid if fetch == "id" else cur.rowcount
        finally:
            conn.close()


def _cleanup_invalid_coaches() -> None:
    """Öğretmen olmayan hesaplara yanlışlıkla açılmış koç profillerini ve atamalarını kaldırır."""
    try:
        bad = _q("SELECT p.user_id FROM coach_profiles p JOIN users u ON u.id = p.user_id WHERE u.role <> 'ogretmen'")
        for r in bad:
            _x("UPDATE coach_assignments SET active = 0 WHERE coach_id = ?", (r["user_id"],))
            _x("DELETE FROM coach_profiles WHERE user_id = ?", (r["user_id"],))
    except Exception:
        pass


def init_db() -> None:
    with _lock:
        if PG_URL:
            with _pg().cursor() as cur:
                cur.execute(_SCHEMA_PG)
                for table, col, typ in _MIGRATIONS:
                    cur.execute(f"ALTER TABLE {table} ADD COLUMN IF NOT EXISTS {col} {typ}")
            return
        conn = _sqlite()
        try:
            conn.executescript(_SCHEMA_SQLITE)
            for table, col, typ in _MIGRATIONS:
                cols = {r[1] for r in conn.execute(f"PRAGMA table_info({table})").fetchall()}
                if col not in cols:
                    conn.execute(f"ALTER TABLE {table} ADD COLUMN {col} {typ}")
            conn.commit()
        finally:
            conn.close()


# Bir sayfa çiziminde aynı okuma sorgusu tekrar tekrar veritabanına gitmesin (veritabanı uzakta: her gidiş ~100 ms).
# Önbellek her çizimin başında (begin_run) ve her yazmada boşaltılır; böylece hiçbir zaman eski veri gösterilmez.
_run_cache = threading.local()


def begin_run() -> None:
    _run_cache.rows = {}


def _q(sql: str, params: tuple = (), one: bool = False) -> Any:
    cache = getattr(_run_cache, "rows", None)
    key = (sql, tuple(params))
    if cache is not None and key in cache:
        rows = cache[key]
    else:
        rows = _run(sql, params, "rows")
        if cache is not None:
            cache[key] = rows
    rows = [dict(r) for r in rows]  # çağıran sonucu değiştirse de önbellek bozulmasın
    if one:
        return rows[0] if rows else None
    return rows


def _x(sql: str, params: tuple = ()) -> int:
    """Yazma sorgusu; etkilenen satır sayısını döner."""
    begin_run()
    return _run(sql, params, "count")


def _insert_id(sql: str, params: tuple = ()) -> int:
    """INSERT; yeni satırın id'sini döner."""
    begin_run()
    return _run(sql, params, "id")


# ------------------------------------------------------------------------------
# Şifreleme ve giriş
# ------------------------------------------------------------------------------
_PBKDF2_ITER = 200_000


def hash_password(password: str) -> str:
    salt = secrets.token_hex(16)
    digest = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), bytes.fromhex(salt), _PBKDF2_ITER).hex()
    return f"pbkdf2${_PBKDF2_ITER}${salt}${digest}"


def verify_password(password: str, stored: str) -> bool:
    try:
        _algo, iters, salt, digest = stored.split("$")
        calc = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), bytes.fromhex(salt), int(iters)).hex()
        return hmac.compare_digest(calc, digest)
    except Exception:
        return False


def _new_code(length: int = 6) -> str:
    alphabet = string.ascii_uppercase.replace("O", "").replace("I", "") + "23456789"
    return "".join(secrets.choice(alphabet) for _ in range(length))


def create_user(email: str, name: str, password: str, role: str, grade: Optional[str] = None) -> Dict[str, Any]:
    email = email.strip().lower()
    if role not in ROLES:
        raise ValueError("Geçersiz rol.")
    if "@" not in email or "." not in email.split("@")[-1]:
        raise ValueError("Geçerli bir e-posta adresi girin.")
    if len(password) < 8:
        raise ValueError("Şifre en az 8 karakter olmalı.")
    if not name.strip():
        raise ValueError("Ad soyad boş olamaz.")
    if get_user_by_email(email):
        raise ValueError("Bu e-posta ile kayıtlı bir hesap zaten var.")
    link_code = _new_code() if role == "ogrenci" else None
    uid = _insert_id(
        "INSERT INTO users (email, name, role, pw_hash, grade, link_code, created_at) VALUES (?,?,?,?,?,?,?)",
        (email, name.strip(), role, hash_password(password), grade, link_code, _now()),
    )
    return get_user(uid)


def authenticate(email: str, password: str) -> Optional[Dict[str, Any]]:
    row = _q("SELECT * FROM users WHERE email = ?", (email.strip().lower(),), one=True)
    if row and verify_password(password, row["pw_hash"]):
        return _public(row)
    return None


def _set_password(user_id: int, new_password: str) -> None:
    if len(new_password) < 8:
        raise ValueError("Şifre en az 8 karakter olmalı.")
    _x("UPDATE users SET pw_hash = ? WHERE id = ?", (hash_password(new_password), user_id))
    # Şifre değişince "beni hatırla" anahtarları geçersiz olur (başka cihazlardaki oturumlar kapanır)
    _x("DELETE FROM remember_tokens WHERE user_id = ?", (user_id,))


def change_password(user_id: int, old_password: str, new_password: str) -> None:
    row = _q("SELECT pw_hash FROM users WHERE id = ?", (user_id,), one=True)
    if not row or not verify_password(old_password, row["pw_hash"]):
        raise ValueError("Mevcut şifre hatalı.")
    _set_password(user_id, new_password)


def _code_hash(code: str) -> str:
    return hashlib.sha256(code.strip().upper().encode("utf-8")).hexdigest()


RESET_TTL_MIN = 30
RESET_MAX_ATTEMPTS = 5
GENERATED_EMAIL_DOMAIN = "@ogrenci.kursunkalem"


def create_reset_code(email: str) -> Optional[Tuple[Dict[str, Any], str]]:
    """Kayıtlı e-posta için 8 haneli kod üretir; kayıt yoksa None (ekranda bunu belli etme)."""
    user = get_user_by_email(email)
    if not user or user["email"].endswith(GENERATED_EMAIL_DOMAIN):
        return None
    last = _q("SELECT created_at FROM password_resets WHERE user_id = ? ORDER BY id DESC LIMIT 1",
              (user["id"],), one=True)
    if last and last["created_at"] > (datetime.now() - timedelta(seconds=60)).isoformat(timespec="seconds"):
        raise ValueError("Yeni kod istemek için bir dakika bekleyin.")
    _x("UPDATE password_resets SET used_at = ? WHERE user_id = ? AND used_at IS NULL", (_now(), user["id"]))
    code = _new_code(8)
    _insert_id(
        "INSERT INTO password_resets (user_id, code_hash, created_at, expires_at) VALUES (?,?,?,?)",
        (user["id"], _code_hash(code), _now(),
         (datetime.now() + timedelta(minutes=RESET_TTL_MIN)).isoformat(timespec="seconds")),
    )
    return user, code


def reset_password_with_code(email: str, code: str, new_password: str) -> None:
    generic = "Kod hatalı ya da süresi dolmuş. Yeni kod isteyin."
    user = get_user_by_email(email)
    if not user:
        raise ValueError(generic)
    row = _q("SELECT * FROM password_resets WHERE user_id = ? AND used_at IS NULL ORDER BY id DESC LIMIT 1",
             (user["id"],), one=True)
    if not row or row["expires_at"] < _now() or int(row["attempts"]) >= RESET_MAX_ATTEMPTS:
        raise ValueError(generic)
    if not hmac.compare_digest(row["code_hash"], _code_hash(code)):
        _x("UPDATE password_resets SET attempts = attempts + 1 WHERE id = ?", (row["id"],))
        raise ValueError(generic)
    _set_password(user["id"], new_password)
    _x("UPDATE password_resets SET used_at = ? WHERE id = ?", (_now(), row["id"]))


def teacher_reset_student_password(teacher_id: int, student_id: int) -> str:
    """Öğretmen, kendi sınıfındaki ve e-postası olmayan (toplu açılmış) öğrencinin şifresini sıfırlar."""
    row = _q(
        "SELECT u.id, u.email FROM users u JOIN class_members m ON m.user_id = u.id "
        "JOIN classes c ON c.id = m.class_id WHERE u.id = ? AND u.role = 'ogrenci' AND c.teacher_id = ?",
        (student_id, teacher_id), one=True,
    )
    if not row:
        raise ValueError("Bu öğrenci sınıflarınızda değil.")
    if not row["email"].endswith(GENERATED_EMAIL_DOMAIN):
        raise ValueError("Bu öğrencinin kendi e-postası var; girişte 'Şifremi unuttum' ile sıfırlamalı.")
    password = "".join(secrets.choice("abcdefghjkmnpqrstuvwxyz23456789") for _ in range(8))
    _set_password(student_id, password)
    return password


def _public(row: Optional[Dict[str, Any]]) -> Optional[Dict[str, Any]]:
    if not row:
        return None
    row = dict(row)
    row.pop("pw_hash", None)
    return row


def get_user(user_id: int) -> Optional[Dict[str, Any]]:
    return _public(_q("SELECT * FROM users WHERE id = ?", (user_id,), one=True))


def get_user_by_email(email: str) -> Optional[Dict[str, Any]]:
    return _public(_q("SELECT * FROM users WHERE email = ?", (email.strip().lower(),), one=True))


def link_parent(parent_id: int, link_code: str) -> Dict[str, Any]:
    student = _q("SELECT * FROM users WHERE link_code = ? AND role = 'ogrenci'", (link_code.strip().upper(),), one=True)
    if not student:
        raise ValueError("Bu koda ait bir öğrenci bulunamadı.")
    _x("UPDATE users SET parent_of = ? WHERE id = ?", (student["id"], parent_id))
    return _public(student)


def set_daily_goal(user_id: int, goal: int) -> None:
    _x("UPDATE users SET daily_goal = ? WHERE id = ?", (max(5, min(200, int(goal))), user_id))


def update_name(user_id: int, name: str) -> None:
    clean = re.sub(r"\s+", " ", str(name or "")).strip()
    if len(clean) < 2:
        raise ValueError("Ad soyad boş olamaz.")
    if len(clean) > 80:
        raise ValueError("Ad soyad en fazla 80 karakter olabilir.")
    _x("UPDATE users SET name = ? WHERE id = ?", (clean, user_id))


REMEMBER_DAYS = 30


def _token_hash(raw: str) -> str:
    return hashlib.sha256(str(raw or "").encode("utf-8")).hexdigest()


def create_remember_token(user_id: int, days: int = REMEMBER_DAYS) -> str:
    """'Beni hatırla' anahtarı üretir. Tarayıcıya yalnızca rastgele anahtar gider; burada özeti saklanır."""
    raw = secrets.token_urlsafe(32)
    _x("DELETE FROM remember_tokens WHERE expires_at < ?", (_now(),))
    _x("INSERT INTO remember_tokens (token_hash, user_id, created_at, expires_at) VALUES (?,?,?,?)",
       (_token_hash(raw), user_id, _now(), (datetime.now() + timedelta(days=days)).isoformat(timespec="seconds")))
    return raw


def user_from_remember_token(raw: str) -> Optional[Dict[str, Any]]:
    if not raw or len(raw) > 200:
        return None
    row = _q("SELECT user_id FROM remember_tokens WHERE token_hash = ? AND expires_at >= ?", (_token_hash(raw), _now()), one=True)
    return get_user(int(row["user_id"])) if row else None


def revoke_remember_token(raw: str) -> None:
    if raw:
        _x("DELETE FROM remember_tokens WHERE token_hash = ?", (_token_hash(raw),))


def revoke_all_remember_tokens(user_id: int) -> None:
    _x("DELETE FROM remember_tokens WHERE user_id = ?", (user_id,))


def set_user_title(user_id: int, title: str) -> None:
    """Hesapta rolün yerine gösterilecek ünvan (ör. 'Kurucu - Kurum Avukatı'); boş metin ünvanı kaldırır."""
    clean = re.sub(r"\s+", " ", str(title or "")).strip()
    if len(clean) > 60:
        raise ValueError("Ünvan en fazla 60 karakter olabilir.")
    _x("UPDATE users SET title = ? WHERE id = ?", (clean or None, user_id))


def update_grade(user_id: int, grade: str) -> None:
    _x("UPDATE users SET grade = ? WHERE id = ?", (grade, user_id))


def list_parents_with_students() -> List[Dict[str, Any]]:
    return _q(
        "SELECT p.id AS parent_id, p.name AS parent_name, p.email AS parent_email, "
        "s.id AS student_id, s.name AS student_name, s.grade AS student_grade "
        "FROM users p JOIN users s ON s.id = p.parent_of WHERE p.role = 'veli'"
    )


# ------------------------------------------------------------------------------
# Kişiye özel uygulama durumu (eski ortak JSON dosyasının yerini alır)
# ------------------------------------------------------------------------------
def load_state(user_id: int) -> Dict[str, Any]:
    row = _q("SELECT payload FROM user_state WHERE user_id = ?", (user_id,), one=True)
    if not row:
        return {}
    try:
        data = json.loads(row["payload"])
        return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def save_state(user_id: int, payload: Dict[str, Any]) -> None:
    _x(
        "INSERT INTO user_state (user_id, payload, updated_at) VALUES (?,?,?) "
        "ON CONFLICT(user_id) DO UPDATE SET payload = excluded.payload, updated_at = excluded.updated_at",
        (user_id, json.dumps(payload, ensure_ascii=False), _now()),
    )


def delete_state(user_id: int) -> None:
    _x("DELETE FROM user_state WHERE user_id = ?", (user_id,))


# ------------------------------------------------------------------------------
# Aktivite, deneme sonuçları, rozetler
# ------------------------------------------------------------------------------
def record_practice(user_id: int, correct: int, wrong: int, blank: int, day: Optional[date] = None) -> None:
    d = (day or date.today()).isoformat()
    solved = correct + wrong + blank
    _x(
        "INSERT INTO activity_days (user_id, day, solved, correct, wrong, blank) VALUES (?,?,?,?,?,?) "
        "ON CONFLICT(user_id, day) DO UPDATE SET solved = activity_days.solved + excluded.solved, "
        "correct = activity_days.correct + excluded.correct, wrong = activity_days.wrong + excluded.wrong, "
        "blank = activity_days.blank + excluded.blank",
        (user_id, d, solved, correct, wrong, blank),
    )


def activity_days(user_id: int, since: Optional[date] = None) -> List[Dict[str, Any]]:
    if since:
        return _q("SELECT * FROM activity_days WHERE user_id = ? AND day >= ? ORDER BY day", (user_id, since.isoformat()))
    return _q("SELECT * FROM activity_days WHERE user_id = ? ORDER BY day", (user_id,))


def add_exam_result(user_id: int, source: str, correct: int, wrong: int, blank: int,
                    assignment_id: Optional[int] = None) -> None:
    graded = correct + wrong
    acc = round(100.0 * correct / graded, 1) if graded else 0.0
    _x(
        "INSERT INTO exam_results (user_id, created_at, source, correct, wrong, blank, accuracy, assignment_id) "
        "VALUES (?,?,?,?,?,?,?,?)",
        (user_id, _now(), source, correct, wrong, blank, acc, assignment_id),
    )


def recent_exam_results(user_id: int, limit: int = 10) -> List[Dict[str, Any]]:
    return _q("SELECT * FROM exam_results WHERE user_id = ? ORDER BY id DESC LIMIT ?", (user_id, limit))


def exam_count(user_id: int) -> int:
    row = _q("SELECT COUNT(*) AS n FROM exam_results WHERE user_id = ?", (user_id,), one=True)
    return int(row["n"]) if row else 0


def award_badge(user_id: int, code: str) -> bool:
    """Rozeti verir. Yeni kazanıldıysa True döner."""
    n = _x(
        "INSERT INTO badges (user_id, code, earned_at) VALUES (?,?,?) ON CONFLICT DO NOTHING",
        (user_id, code, _now()),
    )
    return n > 0


def user_badges(user_id: int) -> Dict[str, str]:
    return {r["code"]: r["earned_at"] for r in _q("SELECT code, earned_at FROM badges WHERE user_id = ?", (user_id,))}


def _month_bounds(year: int, month: int) -> Tuple[date, date]:
    start = date(year, month, 1)
    nxt = date(year + (month == 12), (month % 12) + 1, 1)
    return start, nxt - timedelta(days=1)


def _month_activity(user_id: int, start: date, end: date) -> Dict[str, Any]:
    rows = _q("SELECT day, solved, correct, wrong, blank FROM activity_days WHERE user_id = ? AND day >= ? AND day <= ? ORDER BY day",
              (user_id, start.isoformat(), end.isoformat()))
    solved = sum(int(r["solved"] or 0) for r in rows)
    correct = sum(int(r["correct"] or 0) for r in rows)
    wrong = sum(int(r["wrong"] or 0) for r in rows)
    blank = sum(int(r["blank"] or 0) for r in rows)
    active = sorted({str(r["day"])[:10] for r in rows if int(r["solved"] or 0) > 0})
    best = run = 0
    prev: Optional[date] = None
    for d in active:
        cur = date.fromisoformat(d)
        run = run + 1 if prev and (cur - prev).days == 1 else 1
        best = max(best, run)
        prev = cur
    graded = correct + wrong
    return {"rows": rows, "solved": solved, "correct": correct, "wrong": wrong, "blank": blank,
            "accuracy": round(100.0 * correct / graded, 1) if graded else 0.0, "active_days": len(active),
            "active_set": set(active), "best_streak": best}


def success_report_data(user_id: int, year: int, month: int) -> Dict[str, Any]:
    """Öğrencinin aylık başarı raporu için gerçek verileri toplar (uydurma ya da tahmini değer içermez)."""
    start, end = _month_bounds(year, month)
    p_start, p_end = _month_bounds(year - (month == 1), 12 if month == 1 else month - 1)
    user = _q("SELECT id, name, grade, role FROM users WHERE id = ?", (user_id,), one=True) or {}
    cur = _month_activity(user_id, start, end)
    prev = _month_activity(user_id, p_start, p_end)
    lo, hi = start.isoformat(), end.isoformat() + "T23:59:59"
    levels = _q("SELECT branch, outcome, level, accuracy, n, updated_at FROM topic_levels WHERE user_id = ? ORDER BY branch, outcome",
                (user_id,))
    hist = _q("SELECT branch, outcome, level, accuracy, at FROM level_history WHERE user_id = ? AND at >= ? AND at <= ? ORDER BY at",
              (user_id, lo, hi))
    before = _q("SELECT branch, outcome, level, at FROM level_history WHERE user_id = ? AND at < ? ORDER BY at", (user_id, lo))
    last_before = {(h["branch"], h["outcome"]): h["level"] for h in before}
    first_in, last_in = {}, {}
    for h in hist:
        k = (h["branch"], h["outcome"])
        first_in.setdefault(k, h["level"])
        last_in[k] = (h["level"], h["accuracy"])
    rank = {"temel": 0, "orta": 1, "ileri": 2}
    changes = []
    for k, (lvl, acc) in last_in.items():
        frm = last_before.get(k)
        if frm is None and first_in.get(k) != lvl:
            frm = first_in.get(k)
        changes.append({"branch": k[0], "outcome": k[1], "from": frm, "to": lvl, "accuracy": acc,
                        "dir": (rank.get(lvl, 0) - rank.get(frm, 0)) if frm else 0, "new": frm is None})
    subs = _q("SELECT a.title, a.branch, s.correct, s.wrong, s.blank, s.net, s.accuracy, s.submitted_at FROM submissions s "
              "JOIN assignments a ON a.id = s.assignment_id WHERE s.user_id = ? AND s.submitted_at >= ? AND s.submitted_at <= ? "
              "ORDER BY s.submitted_at", (user_id, lo, hi))
    exams = _q("SELECT source, correct, wrong, blank, accuracy, created_at FROM exam_results WHERE user_id = ? AND created_at >= ? "
               "AND created_at <= ? ORDER BY created_at", (user_id, lo, hi))
    badges = _q("SELECT code, earned_at FROM badges WHERE user_id = ? AND earned_at >= ? AND earned_at <= ? ORDER BY earned_at",
                (user_id, lo, hi))
    weeks = sorted({week_key(start + timedelta(days=i)) for i in range((end - start).days + 1)})
    marks = ",".join("?" for _ in weeks)
    notes = _q(f"SELECT n.week, n.note, u.name AS coach_name FROM coach_notes n JOIN users u ON u.id = n.coach_id "
               f"WHERE n.student_id = ? AND n.week IN ({marks}) ORDER BY n.week", (user_id, *weeks))
    return {"user": user, "start": start, "end": end, "cur": cur, "prev": prev, "levels": levels, "changes": changes,
            "subs": subs, "exams": exams, "badges": badges, "notes": notes}


def weekly_stats(user_id: int, today: Optional[date] = None) -> Dict[str, Any]:
    today = today or date.today()
    since = today - timedelta(days=6)
    rows = activity_days(user_id, since)
    solved = sum(r["solved"] for r in rows)
    correct = sum(r["correct"] for r in rows)
    wrong = sum(r["wrong"] for r in rows)
    blank = sum(r["blank"] for r in rows)
    graded = correct + wrong
    return {
        "weekly_solved": solved,
        "correct": correct,
        "wrong": wrong,
        "blank": blank,
        "accuracy": round(100.0 * correct / graded, 1) if graded else 0.0,
        "active_days": len([r for r in rows if r["solved"] > 0]),
        "by_day": {r["day"]: r["solved"] for r in rows},
    }


# ------------------------------------------------------------------------------
# Sınıflar, ödevler, teslimler
# ------------------------------------------------------------------------------
def create_class(teacher_id: int, name: str, grade: Optional[str]) -> Dict[str, Any]:
    if not name.strip():
        raise ValueError("Sınıf adı boş olamaz.")
    for _ in range(10):
        code = _new_code()
        if not _q("SELECT 1 FROM classes WHERE code = ?", (code,), one=True):
            break
    cid = _insert_id(
        "INSERT INTO classes (name, code, teacher_id, grade, created_at) VALUES (?,?,?,?,?)",
        (name.strip(), code, teacher_id, grade, _now()),
    )
    return _q("SELECT * FROM classes WHERE id = ?", (cid,), one=True)


def teacher_classes(teacher_id: int) -> List[Dict[str, Any]]:
    return _q(
        "SELECT c.*, (SELECT COUNT(*) FROM class_members m WHERE m.class_id = c.id) AS member_count "
        "FROM classes c WHERE teacher_id = ? ORDER BY c.id DESC",
        (teacher_id,),
    )


def join_class(user_id: int, code: str) -> Dict[str, Any]:
    cls = _q("SELECT * FROM classes WHERE code = ?", (code.strip().upper(),), one=True)
    if not cls:
        raise ValueError("Bu koda ait bir sınıf bulunamadı.")
    _x(
        "INSERT INTO class_members (class_id, user_id, joined_at) VALUES (?,?,?) ON CONFLICT DO NOTHING",
        (cls["id"], user_id, _now()),
    )
    return cls


def student_classes(user_id: int) -> List[Dict[str, Any]]:
    return _q(
        "SELECT c.*, u.name AS teacher_name FROM classes c JOIN class_members m ON m.class_id = c.id "
        "JOIN users u ON u.id = c.teacher_id WHERE m.user_id = ? ORDER BY c.name",
        (user_id,),
    )


# ------------------------------------------------------------------------------
# Animasyonlu dersler ve video kütüphanesi
# lessons.status: 'kisisel' (öğrencinin kendi ürettiği), 'taslak' (öğretmen, onay bekliyor), 'onayli'
# class_lessons: öğretmenin onaylı dersini ya da videosunu sınıfıyla paylaşması (kind: 'ders' | 'video')
# ------------------------------------------------------------------------------
def save_lesson(owner_id: int, title: str, scenes: List[Dict[str, Any]], grade: str = "", branch: str = "",
                outcome: str = "", status: str = "taslak", seviye: str = "") -> int:
    if status not in ("kisisel", "taslak", "onayli"):
        raise ValueError("Geçersiz ders durumu.")
    return _insert_id(
        "INSERT INTO lessons (owner_id, title, grade, branch, outcome, scenes_json, status, created_at, approved_at, seviye) "
        "VALUES (?,?,?,?,?,?,?,?,?,?)",
        (owner_id, (title or "Ders").strip()[:160], grade, branch, outcome, json.dumps(scenes, ensure_ascii=False),
         status, _now(), _now() if status == "onayli" else None, seviye if seviye in LEVELS else None),
    )


def _lesson_row(row: Optional[Dict[str, Any]]) -> Optional[Dict[str, Any]]:
    if not row:
        return None
    out = dict(row)
    try:
        out["scenes"] = json.loads(out.get("scenes_json") or "[]")
    except Exception:
        out["scenes"] = []
    return out


def get_lesson(lesson_id: int) -> Optional[Dict[str, Any]]:
    return _lesson_row(_q("SELECT * FROM lessons WHERE id = ?", (lesson_id,), one=True))


def owner_lessons(owner_id: int) -> List[Dict[str, Any]]:
    return [_lesson_row(r) for r in _q("SELECT * FROM lessons WHERE owner_id = ? ORDER BY id DESC", (owner_id,))]


def update_lesson(owner_id: int, lesson_id: int, title: str, scenes: List[Dict[str, Any]]) -> None:
    _x("UPDATE lessons SET title = ?, scenes_json = ? WHERE id = ? AND owner_id = ?",
       ((title or "Ders").strip()[:160], json.dumps(scenes, ensure_ascii=False), lesson_id, owner_id))


def approve_lesson(owner_id: int, lesson_id: int) -> None:
    _x("UPDATE lessons SET status = 'onayli', approved_at = ? WHERE id = ? AND owner_id = ? AND status = 'taslak'",
       (_now(), lesson_id, owner_id))


def delete_lesson(owner_id: int, lesson_id: int) -> None:
    if _x("DELETE FROM lessons WHERE id = ? AND owner_id = ?", (lesson_id, owner_id)):
        _x("DELETE FROM class_lessons WHERE kind = 'ders' AND item_id = ?", (lesson_id,))


def add_lesson_video(owner_id: int, title: str, url: str, grade: str = "", branch: str = "", outcome: str = "",
                     seviye: str = "") -> int:
    if not (title or "").strip():
        raise ValueError("Videoya bir başlık yazın.")
    clean = clean_video_url(url)
    if not clean:
        raise ValueError("Video bağlantısını yazın.")
    return _insert_id(
        "INSERT INTO lesson_videos (owner_id, title, grade, branch, outcome, url, created_at, seviye) VALUES (?,?,?,?,?,?,?,?)",
        (owner_id, title.strip()[:160], grade, branch, outcome, clean, _now(), seviye if seviye in LEVELS else None),
    )


def owner_videos(owner_id: int) -> List[Dict[str, Any]]:
    return _q("SELECT * FROM lesson_videos WHERE owner_id = ? ORDER BY id DESC", (owner_id,))


def delete_lesson_video(owner_id: int, video_id: int) -> None:
    if _x("DELETE FROM lesson_videos WHERE id = ? AND owner_id = ?", (video_id, owner_id)):
        _x("DELETE FROM class_lessons WHERE kind = 'video' AND item_id = ?", (video_id,))


def share_with_class(teacher_id: int, class_id: int, kind: str, item_id: int, share: bool = True) -> None:
    """Öğretmen yalnızca kendi sınıfıyla, yalnızca kendi onaylı dersini ya da videosunu paylaşabilir."""
    if kind not in ("ders", "video"):
        raise ValueError("Geçersiz içerik türü.")
    if not _q("SELECT id FROM classes WHERE id = ? AND teacher_id = ?", (class_id, teacher_id), one=True):
        raise ValueError("Bu sınıf size ait değil.")
    if kind == "ders":
        ok = _q("SELECT id FROM lessons WHERE id = ? AND owner_id = ? AND status = 'onayli'", (item_id, teacher_id), one=True)
    else:
        ok = _q("SELECT id FROM lesson_videos WHERE id = ? AND owner_id = ?", (item_id, teacher_id), one=True)
    if not ok:
        raise ValueError("Yalnızca onayladığınız dersleri ve kendi videolarınızı paylaşabilirsiniz.")
    if share:
        _x("INSERT INTO class_lessons (class_id, kind, item_id, shared_at) VALUES (?,?,?,?) ON CONFLICT DO NOTHING",
           (class_id, kind, item_id, _now()))
    else:
        _x("DELETE FROM class_lessons WHERE class_id = ? AND kind = ? AND item_id = ?", (class_id, kind, item_id))


def item_shared_classes(teacher_id: int, kind: str, item_id: int) -> List[int]:
    rows = _q("SELECT cl.class_id FROM class_lessons cl JOIN classes c ON c.id = cl.class_id "
              "WHERE c.teacher_id = ? AND cl.kind = ? AND cl.item_id = ?", (teacher_id, kind, item_id))
    return [int(r["class_id"]) for r in rows]


def student_shared_lessons(student_id: int) -> List[Dict[str, Any]]:
    """Öğrencinin üye olduğu sınıflarla paylaşılmış, öğretmen onaylı dersler."""
    rows = _q(
        "SELECT DISTINCT l.*, c.name AS class_name, u.name AS teacher_name FROM class_lessons cl "
        "JOIN class_members m ON m.class_id = cl.class_id JOIN classes c ON c.id = cl.class_id "
        "JOIN lessons l ON l.id = cl.item_id JOIN users u ON u.id = l.owner_id "
        "WHERE cl.kind = 'ders' AND m.user_id = ? AND l.status = 'onayli' AND l.owner_id = c.teacher_id "
        "ORDER BY l.id DESC",
        (student_id,),
    )
    return [_lesson_row(r) for r in rows]


def student_shared_videos(student_id: int) -> List[Dict[str, Any]]:
    return _q(
        "SELECT DISTINCT v.*, c.name AS class_name, u.name AS teacher_name FROM class_lessons cl "
        "JOIN class_members m ON m.class_id = cl.class_id JOIN classes c ON c.id = cl.class_id "
        "JOIN lesson_videos v ON v.id = cl.item_id JOIN users u ON u.id = v.owner_id "
        "WHERE cl.kind = 'video' AND m.user_id = ? AND v.owner_id = c.teacher_id ORDER BY v.id DESC",
        (student_id,),
    )


def can_view_lesson(user_id: int, lesson: Optional[Dict[str, Any]]) -> bool:
    if not lesson:
        return False
    if int(lesson["owner_id"]) == int(user_id):
        return True
    if _q("SELECT id FROM student_items WHERE student_id = ? AND kind = 'ders' AND item_id = ?", (user_id, lesson["id"]), one=True):
        return True
    return any(int(l["id"]) == int(lesson["id"]) for l in student_shared_lessons(user_id))


# ------------------------------------------------------------------------------
# Seviye: konu bazında Temel / Orta / İleri (çocuğa değil konuya verilir)
# ------------------------------------------------------------------------------
LEVELS = ("temel", "orta", "ileri")
LEVEL_LABELS = {"temel": "Temel", "orta": "Orta", "ileri": "İleri"}
LEVEL_COLORS = {"temel": "#F97316", "orta": "#2563EB", "ileri": "#16A34A"}


def level_for(accuracy: float) -> str:
    acc = float(accuracy or 0)
    return "temel" if acc < 50 else "orta" if acc < 80 else "ileri"


def save_topic_level(user_id: int, grade: str, branch: str, outcome: str, accuracy: float, n: int) -> str:
    lvl = level_for(accuracy)
    _x(
        "INSERT INTO topic_levels (user_id, branch, outcome, grade, level, accuracy, n, updated_at) VALUES (?,?,?,?,?,?,?,?) "
        "ON CONFLICT(user_id, branch, outcome) DO UPDATE SET grade = excluded.grade, level = excluded.level, "
        "accuracy = excluded.accuracy, n = excluded.n, updated_at = excluded.updated_at",
        (user_id, (branch or "").strip(), (outcome or "").strip()[:300], grade, lvl, round(float(accuracy), 1), int(n), _now()),
    )
    _x("INSERT INTO level_history (user_id, branch, outcome, level, accuracy, at) VALUES (?,?,?,?,?,?)",
       (user_id, (branch or "").strip(), (outcome or "").strip()[:300], lvl, round(float(accuracy), 1), _now()))
    return lvl


def student_levels(student_id: int) -> List[Dict[str, Any]]:
    """Seviye testleri ve öğretmen ödevlerinden birleşik konu seviyeleri; en zayıftan güçlüye."""
    merged: Dict[Tuple[str, str], Dict[str, Any]] = {}
    for r in _q("SELECT branch, outcome, accuracy, n, updated_at FROM topic_levels WHERE user_id = ?", (student_id,)):
        merged[(r["branch"], r["outcome"])] = {"branch": r["branch"], "outcome": r["outcome"], "acc_sum": float(r["accuracy"]) * max(1, int(r["n"])),
                                               "n": max(1, int(r["n"])), "source": "Seviye testi"}
    for o in student_xray(student_id)["outcomes"]:
        key = (o["branch"], o["outcome"])
        weight = max(1, int(o["n"])) * 5  # bir ödev ~5 soru sayılır
        if key in merged:
            merged[key]["acc_sum"] += float(o["acc"]) * weight
            merged[key]["n"] += weight
            merged[key]["source"] = "Seviye testi ve ödevler"
        else:
            merged[key] = {"branch": o["branch"], "outcome": o["outcome"], "acc_sum": float(o["acc"]) * weight,
                           "n": weight, "source": "Ödevler"}
    out = []
    for m in merged.values():
        acc = round(m["acc_sum"] / m["n"], 1)
        out.append({"branch": m["branch"], "outcome": m["outcome"], "accuracy": acc, "level": level_for(acc),
                    "n": m["n"], "source": m["source"]})
    out.sort(key=lambda x: (x["accuracy"], x["outcome"]))
    return out


def class_outcome_levels(class_id: int, outcome: str) -> Dict[str, List[Dict[str, Any]]]:
    """Bir kazanımda sınıftaki öğrencileri ödev sonuçlarına göre seviye gruplarına ayırır."""
    rows = _q(
        "SELECT u.id, u.name, AVG(s.accuracy) AS acc FROM submissions s JOIN assignments a ON a.id = s.assignment_id "
        "JOIN users u ON u.id = s.user_id WHERE a.class_id = ? AND COALESCE(NULLIF(a.outcome, ''), a.title) = ? "
        "GROUP BY u.id, u.name ORDER BY acc",
        (class_id, outcome),
    )
    groups: Dict[str, List[Dict[str, Any]]] = {lv: [] for lv in LEVELS}
    for r in rows:
        acc = round(float(r["acc"]), 1)
        groups[level_for(acc)].append({"id": r["id"], "name": r["name"], "accuracy": acc})
    return groups


# ------------------------------------------------------------------------------
# Öğrenciye özel gönderilen ders/video (sınıf öğretmeni seviye grubuna ya da koç öğrencisine)
# ------------------------------------------------------------------------------
def _owns_item(owner_id: int, kind: str, item_id: int) -> bool:
    if kind == "ders":
        return bool(_q("SELECT id FROM lessons WHERE id = ? AND owner_id = ? AND status = 'onayli'", (item_id, owner_id), one=True))
    if kind == "video":
        return bool(_q("SELECT id FROM lesson_videos WHERE id = ? AND owner_id = ?", (item_id, owner_id), one=True))
    return False


def _can_reach_student(from_id: int, student_id: int) -> bool:
    if active_coach_assignment(student_id, coach_id=from_id):
        return True
    return bool(_q("SELECT 1 AS ok FROM class_members m JOIN classes c ON c.id = m.class_id "
                   "WHERE m.user_id = ? AND c.teacher_id = ?", (student_id, from_id), one=True))


def send_item_to_students(from_id: int, student_ids: List[int], kind: str, item_id: int, note: str = "",
                          group_level: str = "") -> int:
    if not _owns_item(from_id, kind, item_id):
        raise ValueError("Yalnızca onayladığınız dersleri ve kendi videolarınızı gönderebilirsiniz.")
    sent = 0
    for sid in dict.fromkeys(int(x) for x in student_ids):
        if not _can_reach_student(from_id, sid):
            continue
        if _q("SELECT id FROM student_items WHERE student_id = ? AND kind = ? AND item_id = ?", (sid, kind, item_id), one=True):
            continue
        _x("INSERT INTO student_items (student_id, from_id, kind, item_id, note, created_at, group_level) VALUES (?,?,?,?,?,?,?)",
           (sid, from_id, kind, item_id, (note or "").strip()[:300], _now(), group_level if group_level in LEVELS else None))
        sent += 1
    return sent


def student_received_items(student_id: int) -> List[Dict[str, Any]]:
    rows = _q(
        "SELECT si.*, u.name AS from_name, COALESCE(l.title, v.title) AS title, COALESCE(l.seviye, v.seviye) AS seviye, "
        "COALESCE(l.outcome, v.outcome) AS outcome, v.url AS url FROM student_items si JOIN users u ON u.id = si.from_id "
        "LEFT JOIN lessons l ON si.kind = 'ders' AND l.id = si.item_id "
        "LEFT JOIN lesson_videos v ON si.kind = 'video' AND v.id = si.item_id "
        "WHERE si.student_id = ? ORDER BY si.id DESC",
        (student_id,),
    )
    return [r for r in rows if r.get("title")]


# ------------------------------------------------------------------------------
# Koç öğretmen: haftalık takip; her koç en fazla 'capacity' öğrenciye bakar
# ------------------------------------------------------------------------------
COACH_DEFAULT_CAPACITY = 20


def _split_list(text: Optional[str]) -> List[str]:
    return [x.strip() for x in str(text or "").split("|") if x.strip()]


def coach_profile(user_id: int) -> Optional[Dict[str, Any]]:
    row = _q("SELECT * FROM coach_profiles WHERE user_id = ?", (user_id,), one=True)
    if row:
        row["branch_list"] = _split_list(row.get("branches"))
        row["grade_list"] = _split_list(row.get("grades"))
    return row


def save_coach_profile(user_id: int, branches: List[str], grades: List[str], capacity: int, active: bool, bio: str) -> None:
    u = get_user(user_id)
    if not u or u["role"] != "ogretmen":
        raise ValueError("Koç profili yalnızca öğretmen hesaplarında oluşturulabilir.")
    cap = max(1, min(int(capacity or COACH_DEFAULT_CAPACITY), 60))
    _x(
        "INSERT INTO coach_profiles (user_id, branches, grades, capacity, active, bio, updated_at) VALUES (?,?,?,?,?,?,?) "
        "ON CONFLICT(user_id) DO UPDATE SET branches = excluded.branches, grades = excluded.grades, capacity = excluded.capacity, "
        "active = excluded.active, bio = excluded.bio, updated_at = excluded.updated_at",
        (user_id, "|".join(branches), "|".join(grades), cap, 1 if active else 0, (bio or "").strip()[:400], _now()),
    )


def coach_load(coach_id: int) -> int:
    row = _q("SELECT COUNT(*) AS n FROM coach_assignments WHERE coach_id = ? AND active = 1 AND ends_at >= ?",
             (coach_id, _now()), one=True)
    return int(row["n"]) if row else 0


def active_coach_assignment(student_id: int, coach_id: Optional[int] = None) -> Optional[Dict[str, Any]]:
    extra, params = ("", ()) if coach_id is None else (" AND a.coach_id = ?", (coach_id,))
    return _q(
        "SELECT a.*, u.name AS coach_name, p.bio AS coach_bio, p.branches AS coach_branches FROM coach_assignments a "
        "JOIN users u ON u.id = a.coach_id LEFT JOIN coach_profiles p ON p.user_id = a.coach_id "
        "WHERE a.student_id = ? AND a.active = 1 AND a.ends_at >= ?" + extra + " ORDER BY a.id DESC",
        (student_id, _now(), *params), one=True,
    )


def pick_coach(branch: str = "", grade: str = "") -> Optional[int]:
    """Branşı ve sınıf düzeyi uyan, kapasitesi dolmamış en az yüklü koç."""
    best: Optional[Tuple[int, int, int]] = None
    for p in _q("SELECT p.* FROM coach_profiles p JOIN users u ON u.id = p.user_id "
                "WHERE p.active = 1 AND u.role = 'ogretmen'"):
        branches, grades = _split_list(p.get("branches")), _split_list(p.get("grades"))
        if branch and branches and branch not in branches:
            continue
        if grade and grades and grade not in grades:
            continue
        load = coach_load(int(p["user_id"]))
        if load >= int(p["capacity"]):
            continue
        cand = (load, -int(p["capacity"]), int(p["user_id"]))
        if best is None or cand < best:
            best = cand
    return best[2] if best else None


def assign_coach(student_id: int, ends_at: str, branch: str = "", grade: str = "", coach_id: Optional[int] = None) -> Dict[str, Any]:
    """Öğrenciye koç atar; zaten koçu varsa süresini uzatır. Uygun koç yoksa ValueError."""
    current = active_coach_assignment(student_id)
    if current and (coach_id is None or int(current["coach_id"]) == int(coach_id)):
        if ends_at > current["ends_at"]:
            _x("UPDATE coach_assignments SET ends_at = ? WHERE id = ?", (ends_at, current["id"]))
        return active_coach_assignment(student_id)
    if coach_id is None:
        coach_id = pick_coach(branch, grade) or pick_coach("", grade) or pick_coach("", "")
    if coach_id is None:
        raise ValueError("Şu an boşta koç öğretmen yok; ilk boşalan koç atanacak.")
    prof = coach_profile(int(coach_id))
    coach_user = get_user(int(coach_id))
    if not prof or not coach_user or coach_user["role"] != "ogretmen":
        raise ValueError("Bu kişi koç olarak atanamaz (koç profili olan bir öğretmen hesabı olmalı).")
    if coach_load(int(coach_id)) >= int(prof["capacity"]):
        raise ValueError("Bu koçun kapasitesi dolu.")
    if current:
        _x("UPDATE coach_assignments SET active = 0 WHERE id = ?", (current["id"],))
    _x("INSERT INTO coach_assignments (student_id, coach_id, started_at, ends_at, active) VALUES (?,?,?,?,1)",
       (student_id, int(coach_id), _now(), ends_at))
    return active_coach_assignment(student_id)


def end_coaching(student_id: int) -> None:
    _x("UPDATE coach_assignments SET active = 0 WHERE student_id = ? AND active = 1", (student_id,))


def coach_students(coach_id: int) -> List[Dict[str, Any]]:
    return _q(
        "SELECT a.id AS assignment_id, a.started_at, a.ends_at, u.id, u.name, u.grade FROM coach_assignments a "
        "JOIN users u ON u.id = a.student_id WHERE a.coach_id = ? AND a.active = 1 AND a.ends_at >= ? ORDER BY u.name",
        (coach_id, _now()),
    )


def save_coach_note(coach_id: int, student_id: int, week: str, note: str,
                    etut_at: Optional[str] = None, etut_link: Optional[str] = None) -> None:
    if not active_coach_assignment(student_id, coach_id=coach_id):
        raise ValueError("Bu öğrencinin koçu değilsiniz.")
    text = (note or "").strip()
    if len(text) < 10:
        raise ValueError("Not en az birkaç cümle olmalı.")
    link = (etut_link or "").strip() or None
    if etut_at and not link:
        raise ValueError("Etüt için görüşme bağlantısını (Google Meet, Zoom vb.) yazın.")
    if link and not link.lower().startswith("https://"):
        raise ValueError("Görüşme bağlantısı https:// ile başlamalı.")
    if link and not etut_at:
        raise ValueError("Etüt bağlantısı için gün ve saat seçin.")
    _x(
        "INSERT INTO coach_notes (student_id, coach_id, week, note, created_at, etut_at, etut_link) VALUES (?,?,?,?,?,?,?) "
        "ON CONFLICT(student_id, coach_id, week) DO UPDATE SET note = excluded.note, created_at = excluded.created_at, "
        "etut_at = excluded.etut_at, etut_link = excluded.etut_link",
        (student_id, coach_id, week, text[:2000], _now(), etut_at, link[:500] if link else None),
    )


def coach_notes_for_student(student_id: int, limit: int = 12) -> List[Dict[str, Any]]:
    return _q("SELECT n.*, u.name AS coach_name FROM coach_notes n JOIN users u ON u.id = n.coach_id "
              "WHERE n.student_id = ? ORDER BY n.week DESC, n.id DESC LIMIT ?", (student_id, limit))


# ------------------------------------------------------------------------------
# "Sizi Arayalım" talepleri (tanıtım sayfasındaki form)
# ------------------------------------------------------------------------------
LEAD_WHO = ["Veli", "Öğretmen", "Öğrenci", "Kurum / Okul"]


def normalize_tr_phone(phone: str) -> str:
    """'0 (532) 123 45 67' / '+90 532…' -> '0532 123 45 67'; geçersizse boş metin."""
    d = "".join(ch for ch in str(phone or "") if ch.isdigit())
    if d.startswith("90") and len(d) == 12:
        d = "0" + d[2:]
    if len(d) == 10 and d.startswith("5"):
        d = "0" + d
    if len(d) != 11 or not d.startswith("05"):
        return ""
    return f"{d[:4]} {d[4:7]} {d[7:9]} {d[9:]}"


def save_lead(name: str, phone: str, who: str, note: str = "") -> int:
    name = " ".join(str(name or "").split())[:80]
    tel = normalize_tr_phone(phone)
    if len(name) < 2:
        raise ValueError("Lütfen adınızı yazın.")
    if not tel:
        raise ValueError("Lütfen geçerli bir cep telefonu numarası yazın (örn. 0532 123 45 67).")
    recent = _q("SELECT COUNT(*) AS n FROM leads WHERE phone = ? AND created_at >= ?",
                (tel, (datetime.now() - timedelta(days=1)).isoformat(timespec="seconds")), one=True)
    if recent and int(recent["n"]) > 0:
        raise ValueError("Bu numara için talebiniz zaten bize ulaştı; en kısa sürede arayacağız.")
    return _insert_id("INSERT INTO leads (name, phone, who, note, status, created_at) VALUES (?,?,?,?,'yeni',?)",
                      (name, tel, who if who in LEAD_WHO else "Veli", str(note or "").strip()[:500], _now()))


def list_leads(status: Optional[str] = None, limit: int = 300) -> List[Dict[str, Any]]:
    if status:
        return _q("SELECT * FROM leads WHERE status = ? ORDER BY id DESC LIMIT ?", (status, limit))
    return _q("SELECT * FROM leads ORDER BY id DESC LIMIT ?", (limit,))


def set_lead_status(lead_id: int, status: str) -> None:
    _x("UPDATE leads SET status = ?, handled_at = ? WHERE id = ?", (status, _now() if status != "yeni" else None, lead_id))


def delete_lead(lead_id: int) -> None:
    _x("DELETE FROM leads WHERE id = ?", (lead_id,))


# ---------------- Yanlış Müzesi ----------------
MUSEUM_DAILY_LIMIT = 5


def museum_submit(user_id: int, grade: str, subject: str, wrong: str, note: str = "") -> int:
    wrong = str(wrong or "").strip()
    if len(wrong) < 5:
        raise ValueError("Lütfen soruyu ve yaptığın yanlışı birkaç kelimeyle yaz.")
    since = (datetime.now() - timedelta(days=1)).isoformat(timespec="seconds")
    n = _q("SELECT COUNT(*) AS n FROM museum_items WHERE user_id = ? AND created_at >= ?", (user_id, since), one=True)
    if n and int(n["n"]) >= MUSEUM_DAILY_LIMIT:
        raise ValueError(f"Bugün en fazla {MUSEUM_DAILY_LIMIT} yanlış gönderebilirsin. Yarın yine bekleriz!")
    return _insert_id(
        "INSERT INTO museum_items (user_id, grade, subject, wrong, note, status, featured, created_at) "
        "VALUES (?,?,?,?,?,'bekliyor',0,?)",
        (user_id, str(grade or "")[:40], str(subject or "")[:40], wrong[:600], str(note or "").strip()[:400], _now()))


def museum_add_direct(grade: str, subject: str, topic: str, wrong: str, correct: str, rule: str) -> int:
    if not str(wrong or "").strip() or not str(correct or "").strip():
        raise ValueError("Yanlış ve doğrusu boş olamaz.")
    now = _now()
    return _insert_id(
        "INSERT INTO museum_items (user_id, grade, subject, topic, wrong, correct, rule, status, featured, created_at, published_at) "
        "VALUES (NULL,?,?,?,?,?,?,'sergide',0,?,?)",
        (str(grade or "")[:40], str(subject or "")[:40], str(topic or "")[:60], str(wrong).strip()[:600],
         str(correct).strip()[:600], str(rule or "").strip()[:800], now, now))


def museum_list(status: Optional[str] = None, limit: int = 200) -> List[Dict[str, Any]]:
    if status:
        return _q("SELECT * FROM museum_items WHERE status = ? ORDER BY COALESCE(published_at, created_at) DESC LIMIT ?", (status, limit))
    return _q("SELECT * FROM museum_items ORDER BY id DESC LIMIT ?", (limit,))


def museum_user_items(user_id: int) -> List[Dict[str, Any]]:
    return _q("SELECT * FROM museum_items WHERE user_id = ? ORDER BY id DESC LIMIT 50", (user_id,))


def museum_publish(item_id: int, correct: str, rule: str, topic: str, subject: str, grade: str, wrong: str,
                   featured: bool = False) -> None:
    if not str(correct or "").strip():
        raise ValueError("Doğrusunu yazmadan müzeye eklenemez.")
    if featured:
        _x("UPDATE museum_items SET featured = 0 WHERE featured = 1")
    _x("UPDATE museum_items SET correct = ?, rule = ?, topic = ?, subject = ?, grade = ?, wrong = ?, status = 'sergide', "
       "featured = ?, published_at = COALESCE(published_at, ?) WHERE id = ?",
       (str(correct).strip()[:600], str(rule or "").strip()[:800], str(topic or "")[:60], str(subject or "")[:40],
        str(grade or "")[:40], str(wrong or "").strip()[:600], 1 if featured else 0, _now(), item_id))


def museum_set_featured(item_id: int) -> None:
    _x("UPDATE museum_items SET featured = 0 WHERE featured = 1")
    _x("UPDATE museum_items SET featured = 1 WHERE id = ? AND status = 'sergide'", (item_id,))


def museum_set_status(item_id: int, status: str) -> None:
    _x("UPDATE museum_items SET status = ?, featured = CASE WHEN ? = 'sergide' THEN featured ELSE 0 END WHERE id = ?",
       (status, status, item_id))


def museum_toggle_vote(item_key: str, user_id: int) -> bool:
    """'Ben de yaptım' oyunu açar/kapatır; oy verilmiş durumdaysa True döner."""
    have = _q("SELECT 1 AS v FROM museum_votes WHERE item_key = ? AND user_id = ?", (item_key, user_id), one=True)
    if have:
        _x("DELETE FROM museum_votes WHERE item_key = ? AND user_id = ?", (item_key, user_id))
        return False
    _x("INSERT INTO museum_votes (item_key, user_id, created_at) VALUES (?,?,?)", (item_key, user_id, _now()))
    return True


def museum_vote_counts() -> Dict[str, int]:
    return {r["item_key"]: int(r["n"]) for r in _q("SELECT item_key, COUNT(*) AS n FROM museum_votes GROUP BY item_key")}


def museum_user_votes(user_id: int) -> set:
    return {r["item_key"] for r in _q("SELECT item_key FROM museum_votes WHERE user_id = ?", (user_id,))}


def _winner_row(week: str) -> Optional[Dict[str, Any]]:
    return _q("SELECT w.*, c.name AS coach_name, s.name AS student_name FROM coach_week_winners w "
              "JOIN users c ON c.id = w.coach_id JOIN users s ON s.id = w.student_id WHERE w.week = ?", (week,), one=True)


def coach_of_week(today: Optional[date] = None) -> Optional[Dict[str, Any]]:
    """Haftanın Koçu: geçen hafta (pazartesi–pazar) platformda en iyi derece yapan koçluk öğrencisinin koçu.
    Derece, Haftanın Yıldızları ile aynı ölçüye göre: çalışılan gün > çözülen soru. Sonuç bir kez yazılır, hafta boyunca sabit kalır."""
    today = today or date.today()
    start = today - timedelta(days=today.weekday() + 7)
    end = start + timedelta(days=6)
    week = week_key(start)
    row = _winner_row(week)
    if row:
        return row
    assigns = _q(
        "SELECT a.student_id, a.coach_id, a.started_at FROM coach_assignments a JOIN users c ON c.id = a.coach_id "
        "JOIN users s ON s.id = a.student_id WHERE c.role = 'ogretmen' AND s.role = 'ogrenci' AND s.email NOT LIKE ? "
        "AND a.started_at <= ? AND a.ends_at >= ?",
        ("%" + DELETED_EMAIL_DOMAIN, end.isoformat() + "T23:59:59", start.isoformat()),
    )
    if not assigns:
        return None
    coach_of: Dict[int, Tuple[str, int]] = {}
    for a in assigns:  # haftada koç değiştiyse en son atanan koç sayılır
        sid = int(a["student_id"])
        if sid not in coach_of or str(a["started_at"]) > coach_of[sid][0]:
            coach_of[sid] = (str(a["started_at"]), int(a["coach_id"]))
    ids = list(coach_of)
    marks = ",".join("?" for _ in ids)
    act = _q(f"SELECT user_id, day, solved FROM activity_days WHERE user_id IN ({marks}) AND day >= ? AND day <= ?",
             tuple(ids) + (start.isoformat(), end.isoformat()))
    score: Dict[int, List[Any]] = {}
    for a in act:
        n = int(a["solved"] or 0)
        if n <= 0:
            continue
        sc = score.setdefault(int(a["user_id"]), [set(), 0])
        sc[0].add(str(a["day"])[:10])
        sc[1] += n
    if not score:
        return None
    best = min(score, key=lambda sid: (-len(score[sid][0]), -score[sid][1], sid))
    _x("INSERT INTO coach_week_winners (week, coach_id, student_id, active_days, weekly_solved, decided_at) "
       "VALUES (?,?,?,?,?,?) ON CONFLICT(week) DO NOTHING",
       (week, coach_of[best][1], best, len(score[best][0]), score[best][1], _now()))
    return _winner_row(week)


def recent_coach_winners(limit: int = 8) -> List[Dict[str, Any]]:
    return _q("SELECT w.*, c.name AS coach_name, s.name AS student_name FROM coach_week_winners w "
              "JOIN users c ON c.id = w.coach_id JOIN users s ON s.id = w.student_id ORDER BY w.week DESC LIMIT ?", (limit,))


def coach_overview() -> List[Dict[str, Any]]:
    rows = _q("SELECT p.*, u.name, u.email FROM coach_profiles p JOIN users u ON u.id = p.user_id "
              "WHERE u.role = 'ogretmen' ORDER BY u.name")
    for r in rows:
        r["load"] = coach_load(int(r["user_id"]))
    return rows


# ------------------------------------------------------------------------------
# Öğretmen rozetleri: miktarı değil, işe yarayanı ödüllendirir (öğrencinin çözdüğü soru,
# düzenli takip, öğrencinin ilerlemesi). Kazanılanlar 'badges' tablosuna 't_' önekiyle yazılır.
# ------------------------------------------------------------------------------
TEACHER_SOLVED_TARGET = 500
TEACHER_WEEK_TARGET = 4


def _week_monday(week: str) -> Optional[date]:
    try:
        y, w = week.split("-W")
        return date.fromisocalendar(int(y), int(w), 1)
    except Exception:
        return None


def _longest_week_run(weeks: Iterable[str]) -> int:
    days = sorted({d for d in (_week_monday(w) for w in weeks) if d})
    best = run = 0
    prev: Optional[date] = None
    for d in days:
        run = run + 1 if prev and (d - prev).days == 7 else 1
        best, prev = max(best, run), d
    return best


def teacher_badge_status(teacher_id: int, today: Optional[date] = None) -> Dict[str, Dict[str, Any]]:
    today = today or date.today()
    out: Dict[str, Dict[str, Any]] = {}

    shared = _q("SELECT COUNT(*) AS n FROM class_lessons cl JOIN lessons l ON l.id = cl.item_id "
                "WHERE cl.kind = 'ders' AND l.owner_id = ?", (teacher_id,), one=True)
    n_shared = int(shared["n"]) if shared else 0
    out["t_ilk_ders"] = {"earned": n_shared >= 1, "progress": "Henüz paylaşılan ders yok" if not n_shared else f"{n_shared} paylaşım"}

    per_class: Dict[int, set] = {}
    for r in _q("SELECT a.class_id, a.created_at FROM assignments a JOIN classes c ON c.id = a.class_id WHERE c.teacher_id = ?",
                (teacher_id,)):
        try:
            per_class.setdefault(int(r["class_id"]), set()).add(week_key(date.fromisoformat(str(r["created_at"])[:10])))
        except Exception:
            continue
    best_run = max([_longest_week_run(ws) for ws in per_class.values()] or [0])
    out["t_rehber"] = {"earned": best_run >= TEACHER_WEEK_TARGET, "progress": f"{min(best_run, TEACHER_WEEK_TARGET)} / {TEACHER_WEEK_TARGET} hafta"}

    solved = _q("SELECT COALESCE(SUM(s.correct + s.wrong), 0) AS n FROM submissions s JOIN assignments a ON a.id = s.assignment_id "
                "JOIN classes c ON c.id = a.class_id WHERE c.teacher_id = ?", (teacher_id,), one=True)
    n_solved = int(solved["n"]) if solved else 0
    out["t_soru_yazari"] = {"earned": n_solved >= TEACHER_SOLVED_TARGET,
                            "progress": f"{min(n_solved, TEACHER_SOLVED_TARGET)} / {TEACHER_SOLVED_TARGET} soru"}

    # Zamanında koç: o hafta koçluğu süren her öğrenciye not yazılan hafta "tam" sayılır
    assigns = _q("SELECT student_id, started_at, ends_at FROM coach_assignments WHERE coach_id = ?", (teacher_id,))
    notes = {(int(n["student_id"]), n["week"]) for n in _q("SELECT student_id, week FROM coach_notes WHERE coach_id = ?", (teacher_id,))}
    full_weeks: List[str] = []
    if assigns:
        first = min(date.fromisoformat(str(a["started_at"])[:10]) for a in assigns)
        wk = first - timedelta(days=first.weekday())
        cur_monday = today - timedelta(days=today.weekday())
        while wk <= cur_monday:
            key = week_key(wk)
            due = {int(a["student_id"]) for a in assigns
                   if str(a["started_at"])[:10] <= (wk + timedelta(days=4)).isoformat() and str(a["ends_at"])[:10] >= wk.isoformat()}
            if due and all((sid, key) in notes for sid in due):
                full_weeks.append(key)
            wk += timedelta(days=7)
    # Süren hafta henüz bitmediği için seriyi bozmaz
    coach_run = _longest_week_run(full_weeks)
    out["t_zamaninda_koc"] = {"earned": coach_run >= TEACHER_WEEK_TARGET,
                              "progress": "Koçluk öğrencisi yok" if not assigns else f"{min(coach_run, TEACHER_WEEK_TARGET)} / {TEACHER_WEEK_TARGET} hafta"}

    # Gelişim: koçluk süresinde öğrencinin bir konudaki seviyesi yükseldi
    rank = {"temel": 0, "orta": 1, "ileri": 2}
    improved = 0
    for a in assigns:
        hist = _q("SELECT branch, outcome, level, at FROM level_history WHERE user_id = ? AND at <= ? ORDER BY at, id",
                  (a["student_id"], a["ends_at"]))
        low: Dict[Tuple[str, str], int] = {}
        hit = False
        for h in hist:
            k, r = (h["branch"], h["outcome"]), rank.get(h["level"], 0)
            if k in low and h["at"] >= a["started_at"] and r > low[k]:
                hit = True
                break
            low[k] = min(low.get(k, r), r)
        improved += 1 if hit else 0
    out["t_gelisim"] = {"earned": improved >= 1, "progress": f"{improved} öğrenci bir üst seviyeye çıktı" if improved else "Henüz yok"}

    lv_rows = _q("SELECT DISTINCT group_level FROM student_items WHERE from_id = ? AND group_level IS NOT NULL", (teacher_id,))
    n_lv = len(lv_rows)
    out["t_seviye"] = {"earned": n_lv >= 2, "progress": f"{min(n_lv, 2)} / 2 seviye grubu"}

    wins = _q("SELECT COUNT(*) AS n FROM coach_week_winners WHERE coach_id = ?", (teacher_id,), one=True)
    n_wins = int(wins["n"]) if wins else 0
    out["t_haftanin_kocu"] = {"earned": n_wins >= 1, "progress": f"{n_wins} kez Haftanın Koçu" if n_wins else "Henüz yok"}
    return out


def award_teacher_badges(teacher_id: int) -> List[str]:
    """Hak edilen öğretmen rozetlerini verir; yeni kazanılanların kodlarını döner."""
    return [code for code, st_ in teacher_badge_status(teacher_id).items() if st_["earned"] and award_badge(teacher_id, code)]


# ------------------------------------------------------------------------------
# Yönetici: kayıtlı kullanıcılar (şifre özeti hiçbir zaman dışarı verilmez)
# ------------------------------------------------------------------------------
def list_users(role: Optional[str] = None, query: str = "", since: Optional[str] = None, limit: int = 2000) -> List[Dict[str, Any]]:
    where, params = ["u.email NOT LIKE ?"], ["%" + DELETED_EMAIL_DOMAIN]
    if role in ROLES:
        where.append("u.role = ?")
        params.append(role)
    if query.strip():
        where.append("(LOWER(u.name) LIKE ? OR LOWER(u.email) LIKE ?)")
        like = f"%{query.strip().lower()}%"
        params += [like, like]
    if since:
        where.append("u.created_at >= ?")
        params.append(since)
    return _q(
        "SELECT u.id, u.name, u.email, u.role, u.grade, u.title, u.created_at, c.name AS child_name, "
        "(SELECT MAX(a.day) FROM activity_days a WHERE a.user_id = u.id) AS last_active, "
        "(SELECT COUNT(*) FROM classes k WHERE k.teacher_id = u.id) AS class_count, "
        "(SELECT COUNT(*) FROM class_members m WHERE m.user_id = u.id) AS joined_classes "
        "FROM users u LEFT JOIN users c ON c.id = u.parent_of WHERE " + " AND ".join(where) +
        " ORDER BY u.created_at DESC LIMIT ?",
        (*params, int(limit)),
    )


def user_signup_stats(today: Optional[date] = None) -> Dict[str, Any]:
    today = today or date.today()
    by_role = {r: 0 for r in ROLES}
    for r in _q("SELECT role, COUNT(*) AS n FROM users WHERE email NOT LIKE ? GROUP BY role", ("%" + DELETED_EMAIL_DOMAIN,)):
        by_role[r["role"]] = int(r["n"])
    since30 = (today - timedelta(days=29)).isoformat()
    daily = {(today - timedelta(days=k)).isoformat(): 0 for k in range(29, -1, -1)}
    for r in _q("SELECT SUBSTR(created_at, 1, 10) AS d, COUNT(*) AS n FROM users WHERE created_at >= ? AND email NOT LIKE ? "
                "GROUP BY SUBSTR(created_at, 1, 10)", (since30, "%" + DELETED_EMAIL_DOMAIN)):
        if r["d"] in daily:
            daily[r["d"]] = int(r["n"])
    last7 = sum(v for d, v in daily.items() if d >= (today - timedelta(days=6)).isoformat())
    return {"total": sum(by_role.values()), "by_role": by_role, "last7": last7, "last30": sum(daily.values()), "daily": daily}


# ------------------------------------------------------------------------------
# Yönetici: hesap silme. Ödeme kaydı olan hesap tamamen silinmez, anonimleştirilir:
# kişisel veriler silinir, ödeme kayıtları vergi mevzuatı gereği isimsiz olarak kalır.
# ------------------------------------------------------------------------------
DELETED_EMAIL_DOMAIN = "@silinmis.kursunkalem"


def account_impact(user_id: int) -> Dict[str, Any]:
    u = get_user(user_id)
    if not u:
        raise ValueError("Kullanıcı bulunamadı.")
    one = lambda sql, *p: int((_q(sql, p, one=True) or {"n": 0})["n"])
    classes = _q("SELECT c.id, c.name, (SELECT COUNT(*) FROM class_members m WHERE m.class_id = c.id) AS members "
                 "FROM classes c WHERE c.teacher_id = ?", (user_id,))
    return {
        "user": u,
        "payments": one("SELECT COUNT(*) AS n FROM payments WHERE user_id = ?", user_id),
        "classes": classes,
        "class_students": sum(int(c["members"]) for c in classes),
        "linked_parents": one("SELECT COUNT(*) AS n FROM users WHERE parent_of = ?", user_id),
        "coach_students": one("SELECT COUNT(*) AS n FROM coach_assignments WHERE coach_id = ? AND active = 1 AND ends_at >= ?", user_id, _now()),
        "lessons": one("SELECT COUNT(*) AS n FROM lessons WHERE owner_id = ?", user_id),
    }


def delete_account(user_id: int, by_admin_id: int) -> str:
    """Hesabı siler. Ödeme kaydı varsa anonimleştirir. 'silindi' ya da 'anonimlestirildi' döner."""
    if int(user_id) == int(by_admin_id):
        raise ValueError("Kendi hesabınızı buradan silemezsiniz.")
    imp = account_impact(user_id)
    _x("UPDATE users SET parent_of = NULL WHERE parent_of = ?", (user_id,))          # bağlı velilerin bağı kopar
    _x("UPDATE coach_assignments SET active = 0 WHERE coach_id = ?", (user_id,))      # koçsa öğrencileri yeniden atanabilir
    _x("UPDATE help_requests SET claimed_by = NULL, status = 'bekliyor' WHERE claimed_by = ? AND status = 'alindi'", (user_id,))
    if imp["payments"] == 0:
        _x("DELETE FROM users WHERE id = ?", (user_id,))  # bağlı kayıtlar ON DELETE CASCADE ile silinir
        return "silindi"
    for table, col in (("user_state", "user_id"), ("activity_days", "user_id"), ("exam_results", "user_id"), ("badges", "user_id"),
                       ("class_members", "user_id"), ("submissions", "user_id"), ("password_resets", "user_id"),
                       ("help_requests", "student_id"), ("user_prefs", "user_id"), ("teacher_profiles", "user_id"),
                       ("report_log", "user_id"), ("lessons", "owner_id"), ("lesson_videos", "owner_id"), ("topic_levels", "user_id"),
                       ("level_history", "user_id"), ("student_items", "student_id"), ("student_items", "from_id"),
                       ("coach_profiles", "user_id"), ("coach_assignments", "student_id"), ("coach_notes", "student_id"),
                       ("coach_notes", "coach_id"), ("classes", "teacher_id"), ("bank_questions", "teacher_id"),
                       ("remember_tokens", "user_id"), ("coach_week_winners", "coach_id"), ("coach_week_winners", "student_id"),
                       ("package_grants", "user_id")):
        _x(f"DELETE FROM {table} WHERE {col} = ?", (user_id,))
    _x("UPDATE users SET name = ?, email = ?, pw_hash = ?, grade = NULL, link_code = NULL, parent_of = NULL WHERE id = ?",
       ("Silinmiş kullanıcı", f"silindi-{user_id}{DELETED_EMAIL_DOMAIN}", "silindi$" + secrets.token_hex(16), user_id))
    return "anonimlestirildi"


def short_student_name(full_name: str) -> str:
    """'Ayşe Nur Kaya' -> 'Ayşe K.' (öğrencilere gösterilen sıralamada soyadı açık yazılmaz)."""
    parts = [p for p in str(full_name or "").split() if p]
    if not parts:
        return "Öğrenci"
    if len(parts) == 1:
        return parts[0]
    return f"{parts[0]} {parts[-1][0].upper()}."


def class_stars(class_id: int, today: Optional[date] = None) -> List[Dict[str, Any]]:
    """Haftanın Yıldızları: son 7 günde en düzenli çalışan öğrenciler.
    Sıralama: çalışılan gün sayısı > çözülen soru > güncel seri."""
    today = today or date.today()
    members = _q(
        "SELECT u.id, u.name FROM class_members m JOIN users u ON u.id = m.user_id "
        "WHERE m.class_id = ? AND u.role = 'ogrenci'",
        (class_id,),
    )
    if not members:
        return []
    ids = [m["id"] for m in members]
    marks = ",".join("?" for _ in ids)
    week_start = today - timedelta(days=6)
    act = _q(
        f"SELECT user_id, day, solved FROM activity_days WHERE user_id IN ({marks}) AND day >= ?",
        tuple(ids) + ((today - timedelta(days=60)).isoformat(),),
    )
    bdg = _q(f"SELECT user_id, code FROM badges WHERE user_id IN ({marks})", tuple(ids))
    rows = []
    for m in members:
        mine = [a for a in act if a["user_id"] == m["id"] and int(a["solved"] or 0) > 0]
        week = [a for a in mine if a["day"] >= week_start.isoformat()]
        rows.append({
            "user_id": m["id"],
            "name": m["name"],
            "short": short_student_name(m["name"]),
            "active_days": len({a["day"] for a in week}),
            "weekly_solved": sum(int(a["solved"] or 0) for a in week),
            "streak": streak([a["day"] for a in mine], today),
            "badges": [b["code"] for b in bdg if b["user_id"] == m["id"]],
        })
    rows = [r for r in rows if r["weekly_solved"] > 0]
    rows.sort(key=lambda r: (-r["active_days"], -r["weekly_solved"], -r["streak"], r["name"]))
    for i, r in enumerate(rows):
        r["rank"] = i + 1
    return rows


def set_class_stars_public(teacher_id: int, class_id: int, public: bool) -> None:
    _x("UPDATE classes SET stars_public = ? WHERE id = ? AND teacher_id = ?", (1 if public else 0, class_id, teacher_id))


def class_members(class_id: int) -> List[Dict[str, Any]]:
    return _q(
        "SELECT u.id, u.name, u.email, u.grade FROM users u JOIN class_members m ON m.user_id = u.id "
        "WHERE m.class_id = ? ORDER BY u.name",
        (class_id,),
    )


def clean_video_url(url: str) -> str:
    """Yalnızca http(s) bağlantılarını kabul eder; boşsa boş döner."""
    url = (url or "").strip()
    if not url:
        return ""
    if not re.match(r"^https?://[^\s<>\"']+$", url, flags=re.IGNORECASE):
        raise ValueError("Video bağlantısı https:// ile başlayan geçerli bir adres olmalı.")
    return url


def create_assignment(class_id: int, title: str, content: str, grade: str = "", branch: str = "",
                      outcome: str = "", due_date: Optional[str] = None, video_url: str = "") -> int:
    if not content.strip():
        raise ValueError("Ödev içeriği boş olamaz.")
    return _insert_id(
        "INSERT INTO assignments (class_id, title, grade, branch, outcome, content, due_date, created_at, video_url) "
        "VALUES (?,?,?,?,?,?,?,?,?)",
        (class_id, title.strip() or "Ödev", grade, branch, outcome, content, due_date, _now(),
         clean_video_url(video_url) or None),
    )


def class_assignments(class_id: int) -> List[Dict[str, Any]]:
    return _q(
        "SELECT a.*, (SELECT COUNT(*) FROM submissions s WHERE s.assignment_id = a.id) AS submission_count "
        "FROM assignments a WHERE class_id = ? ORDER BY a.id DESC",
        (class_id,),
    )


def student_assignments(user_id: int) -> List[Dict[str, Any]]:
    return _q(
        "SELECT a.*, c.name AS class_name, s.accuracy AS my_accuracy, s.net AS my_net, s.submitted_at "
        "FROM assignments a JOIN class_members m ON m.class_id = a.class_id "
        "JOIN classes c ON c.id = a.class_id "
        "LEFT JOIN submissions s ON s.assignment_id = a.id AND s.user_id = m.user_id "
        "WHERE m.user_id = ? ORDER BY (s.submitted_at IS NOT NULL), a.id DESC",
        (user_id,),
    )


def get_assignment(assignment_id: int) -> Optional[Dict[str, Any]]:
    return _q("SELECT * FROM assignments WHERE id = ?", (assignment_id,), one=True)


def submit_assignment(assignment_id: int, user_id: int, correct: int, wrong: int, blank: int) -> None:
    graded = correct + wrong
    acc = round(100.0 * correct / graded, 1) if graded else 0.0
    net = round(max(0.0, correct - wrong / 3.0), 2)
    _x(
        "INSERT INTO submissions (assignment_id, user_id, correct, wrong, blank, net, accuracy, submitted_at) "
        "VALUES (?,?,?,?,?,?,?,?) ON CONFLICT(assignment_id, user_id) DO UPDATE SET "
        "correct = excluded.correct, wrong = excluded.wrong, blank = excluded.blank, net = excluded.net, "
        "accuracy = excluded.accuracy, submitted_at = excluded.submitted_at",
        (assignment_id, user_id, correct, wrong, blank, net, acc, _now()),
    )


def assignment_results(assignment_id: int) -> List[Dict[str, Any]]:
    """Sınıftaki her öğrenci için teslim durumu (teslim etmeyenler de listelenir)."""
    return _q(
        "SELECT u.id AS user_id, u.name, s.correct, s.wrong, s.blank, s.net, s.accuracy, s.submitted_at "
        "FROM assignments a JOIN class_members m ON m.class_id = a.class_id JOIN users u ON u.id = m.user_id "
        "LEFT JOIN submissions s ON s.assignment_id = a.id AND s.user_id = u.id "
        "WHERE a.id = ? ORDER BY u.name",
        (assignment_id,),
    )


def remove_member(teacher_id: int, class_id: int, user_id: int) -> int:
    """Öğrenciyi sınıftan çıkarır (yalnızca sınıfın öğretmeni)."""
    return _x(
        "DELETE FROM class_members WHERE class_id = ? AND user_id = ? "
        "AND class_id IN (SELECT id FROM classes WHERE teacher_id = ?)",
        (class_id, user_id, teacher_id),
    )


def _slug(text: str) -> str:
    tr = str.maketrans("çğıöşüÇĞİÖŞÜ", "cgiosuCGIOSU")
    out = re.sub(r"[^a-z0-9]+", ".", text.translate(tr).lower()).strip(".")
    return out[:24] or "ogrenci"


def bulk_create_students(teacher_id: int, class_id: int, rows: List[Dict[str, str]],
                         grade: Optional[str] = None) -> List[Dict[str, str]]:
    """rows: [{"name": ..., "email": opsiyonel}]. Hesap açar, sınıfa ekler, geçici şifreleri döner.
    E-postası olmayan öğrenciye giriş için okunabilir bir kullanıcı adresi üretilir."""
    cls = _q("SELECT * FROM classes WHERE id = ? AND teacher_id = ?", (class_id, teacher_id), one=True)
    if not cls:
        raise ValueError("Sınıf bulunamadı.")
    results: List[Dict[str, str]] = []
    pw_alphabet = "abcdefghjkmnpqrstuvwxyz23456789"
    for row in rows:
        name = (row.get("name") or "").strip()
        if not name:
            continue
        email = (row.get("email") or "").strip().lower()
        existing = get_user_by_email(email) if email else None
        if existing:
            if existing["role"] != "ogrenci":
                results.append({"name": name, "email": email, "password": "", "status": "Atlandı: öğrenci hesabı değil"})
                continue
            join_class(existing["id"], cls["code"])
            results.append({"name": name, "email": email, "password": "", "status": "Var olan hesap sınıfa eklendi"})
            continue
        if not email:
            for _ in range(20):
                email = f"{_slug(name)}.{secrets.randbelow(9000) + 1000}{GENERATED_EMAIL_DOMAIN}"
                if not get_user_by_email(email):
                    break
        password = "".join(secrets.choice(pw_alphabet) for _ in range(8))
        try:
            user = create_user(email, name, password, "ogrenci", grade or cls.get("grade"))
        except ValueError as exc:
            results.append({"name": name, "email": email, "password": "", "status": f"Hata: {exc}"})
            continue
        join_class(user["id"], cls["code"])
        results.append({"name": name, "email": email, "password": password, "status": "Oluşturuldu"})
    return results


def class_parents(class_id: int) -> List[Dict[str, Any]]:
    """Sınıftaki öğrencilere bağlı veli hesapları."""
    return _q(
        "SELECT p.id AS parent_id, p.name AS parent_name, p.email AS parent_email, "
        "s.id AS student_id, s.name AS student_name "
        "FROM class_members m JOIN users s ON s.id = m.user_id JOIN users p ON p.parent_of = s.id "
        "WHERE m.class_id = ? AND p.role = 'veli' ORDER BY s.name",
        (class_id,),
    )


UI_THEMES = ("acik", "gece", "kagit")
UI_FONTS = ("normal", "buyuk")


def get_prefs(user_id: int) -> Dict[str, str]:
    row = _q("SELECT theme, font_size FROM user_prefs WHERE user_id = ?", (user_id,), one=True)
    return {"theme": (row or {}).get("theme") or "acik", "font_size": (row or {}).get("font_size") or "normal"}


def save_prefs(user_id: int, theme: str, font_size: str) -> None:
    if theme not in UI_THEMES or font_size not in UI_FONTS:
        raise ValueError("Geçersiz görünüm ayarı.")
    _x(
        "INSERT INTO user_prefs (user_id, theme, font_size, updated_at) VALUES (?,?,?,?) "
        "ON CONFLICT(user_id) DO UPDATE SET theme = excluded.theme, font_size = excluded.font_size, "
        "updated_at = excluded.updated_at",
        (user_id, theme, font_size, _now()),
    )


def get_teacher_profile(user_id: int) -> Dict[str, Any]:
    row = _q("SELECT * FROM teacher_profiles WHERE user_id = ?", (user_id,), one=True)
    return row or {"user_id": user_id, "org_name": "", "signature": ""}


def save_teacher_profile(user_id: int, org_name: str, signature: str) -> None:
    _x(
        "INSERT INTO teacher_profiles (user_id, org_name, signature, updated_at) VALUES (?,?,?,?) "
        "ON CONFLICT(user_id) DO UPDATE SET org_name = excluded.org_name, signature = excluded.signature, "
        "updated_at = excluded.updated_at",
        (user_id, org_name.strip(), signature.strip(), _now()),
    )


def student_teachers(student_id: int) -> List[Dict[str, Any]]:
    """Öğrencinin öğretmenleri (veli raporunda imza için)."""
    return _q(
        "SELECT DISTINCT u.id, u.name, c.name AS class_name, tp.org_name, tp.signature "
        "FROM class_members m JOIN classes c ON c.id = m.class_id JOIN users u ON u.id = c.teacher_id "
        "LEFT JOIN teacher_profiles tp ON tp.user_id = u.id WHERE m.user_id = ? ORDER BY c.name",
        (student_id,),
    )


# ------------------------------------------------------------------------------
# Öğretmen soru bankası (taslak → onaylı)
# ------------------------------------------------------------------------------
BANK_STATUSES = ("taslak", "onayli")


def _bank_row(row: Optional[Dict[str, Any]]) -> Optional[Dict[str, Any]]:
    if not row:
        return None
    try:
        row["options"] = json.loads(row.get("options_json") or "{}")
    except ValueError:
        row["options"] = {}
    return row


def add_bank_questions(teacher_id: int, questions: List[Dict[str, Any]], grade: str = "", branch: str = "",
                       outcome: str = "", difficulty: str = "", status: str = "taslak") -> List[int]:
    if status not in BANK_STATUSES:
        raise ValueError("Geçersiz durum.")
    ids: List[int] = []
    now = _now()
    for q in questions:
        stem = (q.get("stem") or "").strip()
        options = {k: str(v).strip() for k, v in (q.get("options") or {}).items() if str(v).strip()}
        if not stem or len(options) < 2:
            continue
        correct = (q.get("correct") or "").strip().upper() or None
        ids.append(_insert_id(
            "INSERT INTO bank_questions (teacher_id, grade, branch, outcome, difficulty, stem, options_json, "
            "correct, explanation, status, created_at, updated_at) VALUES (?,?,?,?,?,?,?,?,?,?,?,?)",
            (teacher_id, grade, branch, q.get("outcome") or outcome, difficulty, stem,
             json.dumps(options, ensure_ascii=False), correct, (q.get("explanation") or "").strip(),
             status, now, now),
        ))
    return ids


def list_bank_questions(teacher_id: int, status: Optional[str] = None, grade: Optional[str] = None,
                        branch: Optional[str] = None, search: str = "") -> List[Dict[str, Any]]:
    sql = "SELECT * FROM bank_questions WHERE teacher_id = ?"
    params: List[Any] = [teacher_id]
    if status:
        sql += " AND status = ?"
        params.append(status)
    if grade:
        sql += " AND grade = ?"
        params.append(grade)
    if branch:
        sql += " AND branch = ?"
        params.append(branch)
    if search.strip():
        sql += " AND (LOWER(stem) LIKE ? OR LOWER(outcome) LIKE ?)"
        like = f"%{search.strip().lower()}%"
        params += [like, like]
    sql += " ORDER BY id DESC"
    return [_bank_row(r) for r in _q(sql, tuple(params))]


def get_bank_questions(teacher_id: int, ids: List[int]) -> List[Dict[str, Any]]:
    if not ids:
        return []
    marks = ",".join("?" for _ in ids)
    rows = _q(f"SELECT * FROM bank_questions WHERE teacher_id = ? AND id IN ({marks})", (teacher_id, *ids))
    by_id = {r["id"]: _bank_row(r) for r in rows}
    return [by_id[i] for i in ids if i in by_id]


def update_bank_question(teacher_id: int, qid: int, stem: str, options: Dict[str, str], correct: Optional[str],
                         explanation: str = "", outcome: Optional[str] = None) -> int:
    options = {k: v.strip() for k, v in options.items() if v and v.strip()}
    if not stem.strip():
        raise ValueError("Soru kökü boş olamaz.")
    if len(options) < 2:
        raise ValueError("En az iki şık gerekli.")
    if correct and correct not in options:
        raise ValueError("Doğru cevap şıklardan biri olmalı.")
    sql = "UPDATE bank_questions SET stem = ?, options_json = ?, correct = ?, explanation = ?, updated_at = ?"
    params: List[Any] = [stem.strip(), json.dumps(options, ensure_ascii=False), correct or None, explanation.strip(), _now()]
    if outcome is not None:
        sql += ", outcome = ?"
        params.append(outcome.strip())
    sql += " WHERE id = ? AND teacher_id = ?"
    params += [qid, teacher_id]
    return _x(sql, tuple(params))


def set_bank_status(teacher_id: int, qids: List[int], status: str) -> int:
    if status not in BANK_STATUSES:
        raise ValueError("Geçersiz durum.")
    if not qids:
        return 0
    if status == "onayli":
        # Cevabı belirsiz soru onaylanamaz
        marks = ",".join("?" for _ in qids)
        bad = _q(f"SELECT id FROM bank_questions WHERE teacher_id = ? AND id IN ({marks}) "
                 "AND (correct IS NULL OR correct = '')", (teacher_id, *qids))
        if bad:
            raise ValueError(f"{len(bad)} sorunun doğru cevabı seçilmemiş; önce cevabı işaretleyin.")
    marks = ",".join("?" for _ in qids)
    return _x(f"UPDATE bank_questions SET status = ?, updated_at = ? WHERE teacher_id = ? AND id IN ({marks})",
              (status, _now(), teacher_id, *qids))


def delete_bank_questions(teacher_id: int, qids: List[int]) -> int:
    if not qids:
        return 0
    marks = ",".join("?" for _ in qids)
    return _x(f"DELETE FROM bank_questions WHERE teacher_id = ? AND id IN ({marks})", (teacher_id, *qids))


def bank_counts(teacher_id: int) -> Dict[str, int]:
    rows = _q("SELECT status, COUNT(*) AS n FROM bank_questions WHERE teacher_id = ? GROUP BY status", (teacher_id,))
    out = {s: 0 for s in BANK_STATUSES}
    for r in rows:
        out[r["status"]] = int(r["n"])
    return out


def bank_filters(teacher_id: int) -> Dict[str, List[str]]:
    grades = [r["grade"] for r in _q("SELECT DISTINCT grade FROM bank_questions WHERE teacher_id = ? AND grade <> '' ORDER BY grade", (teacher_id,))]
    branches = [r["branch"] for r in _q("SELECT DISTINCT branch FROM bank_questions WHERE teacher_id = ? AND branch <> '' ORDER BY branch", (teacher_id,))]
    return {"grades": grades, "branches": branches}


def questions_to_text(questions: List[Dict[str, Any]]) -> str:
    """Bankadaki soruları portalın çözebildiği metin biçimine çevirir (Soru N / A) ... / Cevap Anahtarı)."""
    blocks: List[str] = []
    key: List[str] = []
    for i, q in enumerate(questions, start=1):
        opts = "\n".join(f"{k}) {v}" for k, v in q["options"].items())
        blocks.append(f"Soru {i}\n{q['stem']}\n{opts}")
        if q.get("correct"):
            key.append(f"{i}-{q['correct']}")
    text = "\n\n".join(blocks)
    if key:
        text += "\n\nCevap Anahtarı\n" + "\n".join(key)
    return text


def teacher_has_student(teacher_id: int, student_id: int) -> bool:
    return bool(_q(
        "SELECT 1 AS ok FROM class_members m JOIN classes c ON c.id = m.class_id "
        "WHERE m.user_id = ? AND c.teacher_id = ? LIMIT 1", (student_id, teacher_id), one=True))


def student_xray(student_id: int, teacher_id: Optional[int] = None) -> Dict[str, Any]:
    """Gerçek ödev/deneme kayıtlarından öğrenci röntgeni.
    teacher_id verilirse yalnızca o öğretmenin sınıflarındaki ödevler sayılır."""
    t_filter = " AND c.teacher_id = ?" if teacher_id else ""
    t_param: tuple = (teacher_id,) if teacher_id else ()
    mine = _q(
        "SELECT a.id, a.class_id, a.title, COALESCE(NULLIF(a.outcome, ''), a.title) AS outcome, "
        "COALESCE(a.branch, '') AS branch, a.due_date, a.created_at, s.accuracy, s.net, s.submitted_at "
        "FROM assignments a JOIN classes c ON c.id = a.class_id "
        "JOIN class_members m ON m.class_id = a.class_id AND m.user_id = ? "
        "LEFT JOIN submissions s ON s.assignment_id = a.id AND s.user_id = ? "
        "WHERE 1 = 1" + t_filter + " ORDER BY a.id",
        (student_id, student_id, *t_param),
    )
    done = [r for r in mine if r.get("submitted_at")]
    # Sınıf ortalaması: aynı ödevlerde tüm sınıfın doğruluğu
    class_avg: Dict[int, float] = {}
    ids = [r["id"] for r in done]
    if ids:
        marks = ",".join("?" for _ in ids)
        for row in _q(f"SELECT assignment_id, AVG(accuracy) AS acc FROM submissions WHERE assignment_id IN ({marks}) "
                      "GROUP BY assignment_id", tuple(ids)):
            class_avg[int(row["assignment_id"])] = float(row["acc"])
    groups: Dict[Tuple[str, str], Dict[str, Any]] = {}
    for r in done:
        g = groups.setdefault((r["outcome"], r["branch"]), {"outcome": r["outcome"], "branch": r["branch"],
                                                             "n": 0, "acc": 0.0, "class_acc": 0.0, "net": 0.0})
        g["n"] += 1
        g["acc"] += float(r["accuracy"])
        g["net"] += float(r["net"])
        g["class_acc"] += class_avg.get(int(r["id"]), float(r["accuracy"]))
    outcomes = []
    for g in groups.values():
        n = g["n"]
        outcomes.append({"outcome": g["outcome"], "branch": g["branch"], "n": n,
                         "acc": round(g["acc"] / n, 1), "class_acc": round(g["class_acc"] / n, 1),
                         "net": round(g["net"] / n, 2)})
    outcomes.sort(key=lambda x: (x["acc"], -x["n"]))
    today = datetime.now().date().isoformat()
    missing = [r for r in mine if not r.get("submitted_at")]
    overdue = [r for r in missing if r.get("due_date") and str(r["due_date"])[:10] < today]
    exams = list(reversed(_q("SELECT created_at, source, accuracy, correct, wrong, blank FROM exam_results "
                             "WHERE user_id = ? ORDER BY id DESC LIMIT 20", (student_id,))))
    avg_acc = round(sum(float(r["accuracy"]) for r in done) / len(done), 1) if done else None
    avg_class = round(sum(class_avg.get(int(r["id"]), float(r["accuracy"])) for r in done) / len(done), 1) if done else None
    return {"outcomes": outcomes, "assigned": len(mine), "done": len(done), "missing": missing,
            "overdue": overdue, "exams": exams, "avg_acc": avg_acc, "avg_class": avg_class}


# ------------------------------------------------------------------------------
# Öğretmene Sor: öğrenci soru fotoğrafı gönderir, çözüm ekibi cevaplar
# ------------------------------------------------------------------------------
HELP_CLAIM_MINUTES = 30  # Üstlenilen soru bu süre içinde cevaplanmazsa havuza geri döner
HELP_COLS = ("id, student_id, grade, branch, note, status, created_at, claimed_by, claimed_at, "
             "answered_by, answered_at, answer_text, rating, source, reject_reason")


class NoHelpCredits(ValueError):
    """Öğrencinin ücretsiz hakkı ve kredisi kalmadı."""


def help_credit_balance(user_id: int) -> int:
    row = _q("SELECT COALESCE(SUM(delta), 0) AS n FROM help_credit_ledger WHERE user_id = ?", (user_id,), one=True)
    return int(row["n"]) if row else 0


def add_help_credits(user_id: int, credits: int, reason: str, ref: str) -> bool:
    """Kredi ekler; aynı ref (ör. ödeme token'ı) ikinci kez eklenmez. Eklendiyse True."""
    if _q("SELECT 1 AS ok FROM help_credit_ledger WHERE user_id = ? AND reason = ? AND ref = ?",
          (user_id, reason, ref), one=True):
        return False
    _insert_id("INSERT INTO help_credit_ledger (user_id, delta, reason, ref, created_at) VALUES (?,?,?,?,?)",
               (user_id, int(credits), reason, ref, _now()))
    return True


def help_free_left(user_id: int, free_trial: int, free_monthly: int) -> int:
    """Kalan ücretsiz soru: tek seferlik deneme hakkı ile aylık hak arasından büyük olanı."""
    used_total = _q("SELECT COUNT(*) AS n FROM help_requests WHERE student_id = ? AND source = 'ucretsiz' "
                    "AND status <> 'iade'", (user_id,), one=True)["n"]
    used_month = _q("SELECT COUNT(*) AS n FROM help_requests WHERE student_id = ? AND source = 'ucretsiz' "
                    "AND status <> 'iade' AND created_at >= ?",
                    (user_id, datetime.now().date().replace(day=1).isoformat()), one=True)["n"]
    return max(free_trial - int(used_total), free_monthly - int(used_month), 0)


def _claim_cutoff() -> str:
    return (datetime.now() - timedelta(minutes=HELP_CLAIM_MINUTES)).isoformat(timespec="seconds")


def help_count_today(student_id: int) -> int:
    row = _q("SELECT COUNT(*) AS n FROM help_requests WHERE student_id = ? AND created_at >= ?",
             (student_id, datetime.now().date().isoformat()), one=True)
    return int(row["n"]) if row else 0


def create_help_request(student_id: int, grade: str, branch: str, note: str, image_b64: str, mime: str,
                        daily_limit: int, free_trial: int = 0, free_monthly: int = 0) -> int:
    """Önce ücretsiz hak, yoksa 1 kredi kullanılır; ikisi de yoksa NoHelpCredits."""
    if not image_b64:
        raise ValueError("Sorunun fotoğrafını ekleyin.")
    if help_count_today(student_id) >= daily_limit:
        raise ValueError(f"Bugünkü soru hakkın doldu ({daily_limit}). Yarın yeniden sorabilirsin.")
    if help_free_left(student_id, free_trial, free_monthly) > 0:
        source = "ucretsiz"
    elif help_credit_balance(student_id) > 0:
        source = "kredi"
    else:
        raise NoHelpCredits("Soru hakkın kalmadı. Aşağıdan bir soru paketi alarak devam edebilirsin.")
    rid = _insert_id(
        "INSERT INTO help_requests (student_id, grade, branch, note, status, created_at, source) VALUES (?,?,?,?,?,?,?)",
        (student_id, grade or "", branch or "", (note or "").strip()[:500], "bekliyor", _now(), source),
    )
    if source == "kredi":
        _insert_id("INSERT INTO help_credit_ledger (user_id, delta, reason, ref, created_at) VALUES (?,?,?,?,?)",
                   (student_id, -1, "soru", str(rid), _now()))
    _x("INSERT INTO help_images (request_id, kind, mime, data_b64) VALUES (?,?,?,?)", (rid, "soru", mime, image_b64))
    return rid


def help_requests_for_student(student_id: int, limit: int = 30) -> List[Dict[str, Any]]:
    return _q(f"SELECT {HELP_COLS} FROM help_requests WHERE student_id = ? ORDER BY id DESC LIMIT ?",
              (student_id, limit))


def help_unseen_answers(student_id: int) -> int:
    row = _q("SELECT COUNT(*) AS n FROM help_requests WHERE student_id = ? AND status = 'cevaplandi' "
             "AND rating IS NULL", (student_id,), one=True)
    return int(row["n"]) if row else 0


def help_pool(branch: Optional[str] = None, limit: int = 50) -> List[Dict[str, Any]]:
    """Bekleyen ya da üstlenme süresi dolmuş sorular, en eskisi önce."""
    sql = (f"SELECT {HELP_COLS} FROM help_requests WHERE (status = 'bekliyor' "
           "OR (status = 'alindi' AND claimed_at < ?))")
    params: List[Any] = [_claim_cutoff()]
    if branch:
        sql += " AND branch = ?"
        params.append(branch)
    sql += " ORDER BY id ASC LIMIT ?"
    params.append(limit)
    return _q(sql, tuple(params))


def help_pool_count() -> int:
    row = _q("SELECT COUNT(*) AS n FROM help_requests WHERE status = 'bekliyor' "
             "OR (status = 'alindi' AND claimed_at < ?)", (_claim_cutoff(),), one=True)
    return int(row["n"]) if row else 0


def claim_help(request_id: int, solver_id: int) -> bool:
    """Soruyu üstlenir; başka biri aynı anda aldıysa False döner."""
    n = _x(
        "UPDATE help_requests SET status = 'alindi', claimed_by = ?, claimed_at = ? WHERE id = ? AND "
        "(status = 'bekliyor' OR (status = 'alindi' AND claimed_at < ?))",
        (solver_id, _now(), request_id, _claim_cutoff()),
    )
    return n == 1


def release_help(request_id: int, solver_id: int) -> int:
    return _x("UPDATE help_requests SET status = 'bekliyor', claimed_by = NULL, claimed_at = NULL "
              "WHERE id = ? AND claimed_by = ? AND status = 'alindi'", (request_id, solver_id))


def help_claimed_by(solver_id: int) -> List[Dict[str, Any]]:
    return _q(f"SELECT {HELP_COLS} FROM help_requests WHERE status = 'alindi' AND claimed_by = ? "
              "AND claimed_at >= ? ORDER BY claimed_at", (solver_id, _claim_cutoff()))


def answer_help(request_id: int, solver_id: int, text: str, image_b64: str = "", mime: str = "") -> None:
    if not (text or "").strip() and not image_b64:
        raise ValueError("Cevap için açıklama yazın ya da çözüm fotoğrafı ekleyin.")
    n = _x(
        "UPDATE help_requests SET status = 'cevaplandi', answered_by = ?, answered_at = ?, answer_text = ? "
        "WHERE id = ? AND claimed_by = ? AND status = 'alindi'",
        (solver_id, _now(), (text or "").strip(), request_id, solver_id),
    )
    if n != 1:
        raise ValueError("Bu soru artık sizde değil (süre dolmuş ya da başkası cevaplamış olabilir).")
    if image_b64:
        _x("INSERT INTO help_images (request_id, kind, mime, data_b64) VALUES (?,?,?,?) "
           "ON CONFLICT(request_id, kind) DO UPDATE SET mime = excluded.mime, data_b64 = excluded.data_b64",
           (request_id, "cevap", mime, image_b64))


def reject_help(request_id: int, solver_id: int, reason: str) -> None:
    """Cevaplanamayan soru (okunmuyor, eksik vb.): öğrenciye hakkı iade edilir."""
    if not (reason or "").strip():
        raise ValueError("Öğrenciye iade nedenini yazın.")
    row = _q(f"SELECT {HELP_COLS} FROM help_requests WHERE id = ? AND claimed_by = ? AND status = 'alindi'",
             (request_id, solver_id), one=True)
    if not row:
        raise ValueError("Bu soru artık sizde değil.")
    _x("UPDATE help_requests SET status = 'iade', reject_reason = ?, answered_at = ? WHERE id = ?",
       (reason.strip()[:300], _now(), request_id))
    if row.get("source") == "kredi":
        add_help_credits(row["student_id"], 1, "iade", str(request_id))


def get_help_request(request_id: int) -> Optional[Dict[str, Any]]:
    return _q(f"SELECT {HELP_COLS} FROM help_requests WHERE id = ?", (request_id,), one=True)


def get_help_image(request_id: int, kind: str) -> Optional[Dict[str, Any]]:
    return _q("SELECT mime, data_b64 FROM help_images WHERE request_id = ? AND kind = ?", (request_id, kind), one=True)


def rate_help(request_id: int, student_id: int, rating: int) -> int:
    return _x("UPDATE help_requests SET rating = ? WHERE id = ? AND student_id = ? AND status = 'cevaplandi'",
              (1 if rating > 0 else -1, request_id, student_id))


def help_team_stats(since: str, until: str) -> List[Dict[str, Any]]:
    """Ödeme ve kalite takibi: dönem içinde her çözümcünün cevap sayısı, süresi ve puanı."""
    rows = _q(
        "SELECT h.answered_by AS uid, u.name, u.email, h.created_at, h.answered_at, h.rating "
        "FROM help_requests h JOIN users u ON u.id = h.answered_by "
        "WHERE h.status = 'cevaplandi' AND h.answered_at >= ? AND h.answered_at < ?",
        (since, until),
    )
    out: Dict[int, Dict[str, Any]] = {}
    for r in rows:
        g = out.setdefault(r["uid"], {"name": r["name"], "email": r["email"], "answered": 0,
                                      "minutes": [], "up": 0, "down": 0})
        g["answered"] += 1
        try:
            g["minutes"].append((datetime.fromisoformat(r["answered_at"]) - datetime.fromisoformat(r["created_at"])).total_seconds() / 60)
        except (TypeError, ValueError):
            pass
        if r["rating"] is not None:
            g["up" if int(r["rating"]) > 0 else "down"] += 1
    result = []
    for g in out.values():
        mins = sorted(g.pop("minutes"))
        g["median_minutes"] = round(mins[len(mins) // 2]) if mins else None
        result.append(g)
    return sorted(result, key=lambda x: -x["answered"])


def class_overview(class_id: int) -> Dict[str, Any]:
    """Sınıf karşılaştırma paneli için kazanım ve öğrenci bazlı özet."""
    by_outcome = _q(
        "SELECT COALESCE(NULLIF(a.outcome, ''), a.title) AS outcome, a.branch, "
        "ROUND(CAST(AVG(s.accuracy) AS NUMERIC), 1) AS avg_accuracy, COUNT(s.user_id) AS submissions "
        "FROM assignments a JOIN submissions s ON s.assignment_id = a.id "
        "WHERE a.class_id = ? GROUP BY 1, 2 ORDER BY avg_accuracy ASC NULLS LAST",
        (class_id,),
    )
    by_student = _q(
        "SELECT u.name, COUNT(s.assignment_id) AS done, ROUND(CAST(AVG(s.accuracy) AS NUMERIC), 1) AS avg_accuracy, "
        "ROUND(CAST(AVG(s.net) AS NUMERIC), 2) AS avg_net "
        "FROM class_members m JOIN users u ON u.id = m.user_id "
        "LEFT JOIN submissions s ON s.user_id = u.id AND s.assignment_id IN "
        "(SELECT id FROM assignments WHERE class_id = ?) "
        "WHERE m.class_id = ? GROUP BY u.id, u.name ORDER BY avg_accuracy DESC NULLS LAST, u.name",
        (class_id, class_id),
    )
    total_assignments = _q("SELECT COUNT(*) AS n FROM assignments WHERE class_id = ?", (class_id,), one=True)["n"]
    return {"by_outcome": by_outcome, "by_student": by_student, "total_assignments": total_assignments}


# ------------------------------------------------------------------------------
# Ödemeler
# ------------------------------------------------------------------------------
def create_payment(token: str, user_id: int, amount: int, billing_cycle: str, plan: Dict[str, Any]) -> None:
    _x(
        "INSERT INTO payments (token, user_id, amount, billing_cycle, plan_json, status, created_at) "
        "VALUES (?,?,?,?,?,?,?) ON CONFLICT(token) DO UPDATE SET user_id = excluded.user_id, "
        "amount = excluded.amount, billing_cycle = excluded.billing_cycle, plan_json = excluded.plan_json, "
        "status = excluded.status, created_at = excluded.created_at",
        (token, user_id, int(amount), billing_cycle, json.dumps(plan, ensure_ascii=False), "pending", _now()),
    )


def get_payment(token: str) -> Optional[Dict[str, Any]]:
    row = _q("SELECT * FROM payments WHERE token = ?", (token,), one=True)
    if row:
        row["plan"] = json.loads(row.pop("plan_json"))
    return row


def latest_pending_payment(user_id: int) -> Optional[Dict[str, Any]]:
    row = _q(
        "SELECT * FROM payments WHERE user_id = ? AND status = 'pending' ORDER BY created_at DESC LIMIT 1",
        (user_id,), one=True,
    )
    if row:
        row["plan"] = json.loads(row.pop("plan_json"))
    return row


def payments_between(since: str, until: str, status: str = "success") -> List[Dict[str, Any]]:
    rows = _q("SELECT * FROM payments WHERE status = ? AND COALESCE(verified_at, created_at) >= ? "
              "AND COALESCE(verified_at, created_at) < ?", (status, since, until))
    for r in rows:
        r["plan"] = json.loads(r.pop("plan_json"))
    return rows


def mark_payment(token: str, status: str) -> bool:
    """Bekleyen ödemenin durumunu değiştirir. Yalnızca ilk değiştiren True alır; böylece aynı ödeme iki kez işlenmez."""
    return _x("UPDATE payments SET status = ?, verified_at = ? WHERE token = ? AND status = 'pending'",
              (status, _now(), token)) > 0


def recent_payments(limit: int = 200) -> List[Dict[str, Any]]:
    rows = _q("SELECT p.token, p.user_id, p.amount, p.billing_cycle, p.plan_json, p.status, p.created_at, p.verified_at, "
              "u.name AS user_name, u.email AS user_email FROM payments p LEFT JOIN users u ON u.id = p.user_id "
              "ORDER BY p.created_at DESC LIMIT ?", (limit,))
    for r in rows:
        try:
            r["plan"] = json.loads(r.pop("plan_json"))
        except Exception:
            r["plan"] = {}
    return rows


# ------------------------------------------------------------------------------
# Haftalık rapor kaydı
# ------------------------------------------------------------------------------
def week_key(d: Optional[date] = None) -> str:
    y, w, _ = (d or date.today()).isocalendar()
    return f"{y}-W{w:02d}"


def report_already_sent(user_id: int, week: str) -> bool:
    return _q("SELECT 1 FROM report_log WHERE user_id = ? AND week = ?", (user_id, week), one=True) is not None


def grant_package(user_id: int, plan: Dict[str, Any], ends_at: str, by_id: int) -> int:
    """Yöneticinin elle açtığı paket (ör. havale ile ödeme). Öğrencinin oturumu bunu kendiliğinden alır."""
    return _insert_id("INSERT INTO package_grants (user_id, plan, ends_at, status, granted_by, created_at) VALUES (?,?,?,'acik',?,?)",
                      (user_id, json.dumps(plan, ensure_ascii=False), ends_at, by_id, _now()))


def open_grants(user_id: int) -> List[Dict[str, Any]]:
    """Açık ve süresi dolmamış paketler, en yenisi önce."""
    rows = _q("SELECT id, plan, ends_at, created_at FROM package_grants WHERE user_id = ? AND status = 'acik' AND ends_at >= ? "
              "ORDER BY id DESC", (user_id, _now()))
    return [{**x, "plan": json.loads(x["plan"])} for x in rows]


def close_grant(grant_id: int) -> None:
    _x("UPDATE package_grants SET status = 'kapali' WHERE id = ?", (grant_id,))


def linked_parent_count(student_id: int) -> int:
    row = _q("SELECT COUNT(*) AS n FROM users WHERE role = 'veli' AND parent_of = ?", (student_id,), one=True)
    return int(row["n"]) if row else 0


def log_report_sent(user_id: int, week: str) -> None:
    _x("INSERT INTO report_log (user_id, week, sent_at) VALUES (?,?,?) ON CONFLICT DO NOTHING", (user_id, week, _now()))


db = SimpleNamespace(
    linked_parent_count=linked_parent_count,
    grant_package=grant_package,
    open_grants=open_grants,
    close_grant=close_grant,
    BANK_STATUSES=BANK_STATUSES,
    DB_PATH=DB_PATH,
    GENERATED_EMAIL_DOMAIN=GENERATED_EMAIL_DOMAIN,
    HELP_CLAIM_MINUTES=HELP_CLAIM_MINUTES,
    HELP_COLS=HELP_COLS,
    NoHelpCredits=NoHelpCredits,
    PG_URL=PG_URL,
    RESET_MAX_ATTEMPTS=RESET_MAX_ATTEMPTS,
    RESET_TTL_MIN=RESET_TTL_MIN,
    ROLES=ROLES,
    ROLE_LABELS=ROLE_LABELS,
    SCHEMA_VERSION=SCHEMA_VERSION,
    UI_FONTS=UI_FONTS,
    UI_THEMES=UI_THEMES,
    activity_days=activity_days,
    add_bank_questions=add_bank_questions,
    add_exam_result=add_exam_result,
    add_help_credits=add_help_credits,
    answer_help=answer_help,
    assignment_results=assignment_results,
    authenticate=authenticate,
    award_badge=award_badge,
    backend=backend,
    bank_counts=bank_counts,
    bank_filters=bank_filters,
    bulk_create_students=bulk_create_students,
    change_password=change_password,
    claim_help=claim_help,
    class_assignments=class_assignments,
    class_members=class_members,
    class_overview=class_overview,
    class_stars=class_stars,
    list_users=list_users,
    account_impact=account_impact,
    delete_account=delete_account,
    DELETED_EMAIL_DOMAIN=DELETED_EMAIL_DOMAIN,
    user_signup_stats=user_signup_stats,
    teacher_badge_status=teacher_badge_status,
    award_teacher_badges=award_teacher_badges,
    LEVELS=LEVELS,
    LEVEL_LABELS=LEVEL_LABELS,
    LEVEL_COLORS=LEVEL_COLORS,
    COACH_DEFAULT_CAPACITY=COACH_DEFAULT_CAPACITY,
    level_for=level_for,
    save_topic_level=save_topic_level,
    student_levels=student_levels,
    class_outcome_levels=class_outcome_levels,
    send_item_to_students=send_item_to_students,
    student_received_items=student_received_items,
    coach_profile=coach_profile,
    save_coach_profile=save_coach_profile,
    coach_load=coach_load,
    active_coach_assignment=active_coach_assignment,
    pick_coach=pick_coach,
    assign_coach=assign_coach,
    end_coaching=end_coaching,
    coach_students=coach_students,
    save_coach_note=save_coach_note,
    coach_notes_for_student=coach_notes_for_student,
    coach_overview=coach_overview,
    coach_of_week=coach_of_week,
    success_report_data=success_report_data,
    LEAD_WHO=LEAD_WHO,
    save_lead=save_lead,
    normalize_tr_phone=normalize_tr_phone,
    list_leads=list_leads,
    set_lead_status=set_lead_status,
    delete_lead=delete_lead,
    museum_submit=museum_submit,
    museum_add_direct=museum_add_direct,
    museum_list=museum_list,
    museum_user_items=museum_user_items,
    museum_publish=museum_publish,
    museum_set_featured=museum_set_featured,
    museum_set_status=museum_set_status,
    museum_toggle_vote=museum_toggle_vote,
    museum_vote_counts=museum_vote_counts,
    museum_user_votes=museum_user_votes,
    recent_coach_winners=recent_coach_winners,
    save_lesson=save_lesson,
    get_lesson=get_lesson,
    owner_lessons=owner_lessons,
    update_lesson=update_lesson,
    approve_lesson=approve_lesson,
    delete_lesson=delete_lesson,
    add_lesson_video=add_lesson_video,
    owner_videos=owner_videos,
    delete_lesson_video=delete_lesson_video,
    share_with_class=share_with_class,
    item_shared_classes=item_shared_classes,
    student_shared_lessons=student_shared_lessons,
    student_shared_videos=student_shared_videos,
    can_view_lesson=can_view_lesson,
    set_class_stars_public=set_class_stars_public,
    short_student_name=short_student_name,
    class_parents=class_parents,
    clean_video_url=clean_video_url,
    configure=configure,
    create_assignment=create_assignment,
    create_class=create_class,
    create_help_request=create_help_request,
    create_payment=create_payment,
    create_reset_code=create_reset_code,
    create_user=create_user,
    delete_bank_questions=delete_bank_questions,
    delete_state=delete_state,
    exam_count=exam_count,
    get_assignment=get_assignment,
    get_bank_questions=get_bank_questions,
    get_help_image=get_help_image,
    get_help_request=get_help_request,
    get_payment=get_payment,
    get_prefs=get_prefs,
    get_teacher_profile=get_teacher_profile,
    get_user=get_user,
    get_user_by_email=get_user_by_email,
    hash_password=hash_password,
    help_claimed_by=help_claimed_by,
    help_count_today=help_count_today,
    help_credit_balance=help_credit_balance,
    help_free_left=help_free_left,
    help_pool=help_pool,
    help_pool_count=help_pool_count,
    help_requests_for_student=help_requests_for_student,
    help_team_stats=help_team_stats,
    help_unseen_answers=help_unseen_answers,
    init_db=init_db,
    begin_run=begin_run,
    cleanup_invalid_coaches=_cleanup_invalid_coaches,
    join_class=join_class,
    latest_pending_payment=latest_pending_payment,
    link_parent=link_parent,
    list_bank_questions=list_bank_questions,
    list_parents_with_students=list_parents_with_students,
    load_state=load_state,
    log_report_sent=log_report_sent,
    mark_payment=mark_payment,
    payments_between=payments_between,
    recent_payments=recent_payments,
    questions_to_text=questions_to_text,
    rate_help=rate_help,
    recent_exam_results=recent_exam_results,
    record_practice=record_practice,
    reject_help=reject_help,
    release_help=release_help,
    remove_member=remove_member,
    report_already_sent=report_already_sent,
    reset_password_with_code=reset_password_with_code,
    save_prefs=save_prefs,
    save_state=save_state,
    save_teacher_profile=save_teacher_profile,
    set_bank_status=set_bank_status,
    set_daily_goal=set_daily_goal,
    student_assignments=student_assignments,
    student_classes=student_classes,
    student_teachers=student_teachers,
    student_xray=student_xray,
    submit_assignment=submit_assignment,
    teacher_classes=teacher_classes,
    teacher_has_student=teacher_has_student,
    teacher_reset_student_password=teacher_reset_student_password,
    update_bank_question=update_bank_question,
    update_grade=update_grade,
    update_name=update_name,
    set_user_title=set_user_title,
    REMEMBER_DAYS=REMEMBER_DAYS,
    create_remember_token=create_remember_token,
    user_from_remember_token=user_from_remember_token,
    revoke_remember_token=revoke_remember_token,
    revoke_all_remember_tokens=revoke_all_remember_tokens,
    user_badges=user_badges,
    verify_password=verify_password,
    week_key=week_key,
    weekly_stats=weekly_stats,
)
db.begin_run()  # her çizim baştan çalıştığı için okuma önbelleği burada sıfırlanır


# ==============================================================================
# OYUNLAŞTIRMA: seri, rozetler, aralıklı tekrar, zorluk önerisi
# ==============================================================================
DIFFICULTY_LEVELS = ["Kolay", "Orta", "Orta-Zor", "Zor (LGS/ÖSYM)"]

# ------------------------------------------------------------------------------
# Seri
# ------------------------------------------------------------------------------
def streak(active_days: Iterable[str], today: Optional[date] = None) -> int:
    """Üst üste çalışılan gün sayısı. Bugün henüz çalışılmadıysa dünden geriye sayar
    (böylece seri gün içinde 'kopmuş' görünmez)."""
    today = today or date.today()
    days = {date.fromisoformat(d) for d in active_days}
    cursor = today if today in days else today - timedelta(days=1)
    count = 0
    while cursor in days:
        count += 1
        cursor -= timedelta(days=1)
    return count


# ------------------------------------------------------------------------------
# Rozetler
# ------------------------------------------------------------------------------
# kod: (ad, nasıl kazanılır, renk)
BADGES: Dict[str, Tuple[str, str, str]] = {
    "ilk_deneme": ("İlk Adım", "İlk mini denemeni bitir", "#1D4ED8"),
    "seri_3": ("Isınıyoruz", "3 gün üst üste çalış", "#F97316"),
    "seri_7": ("Haftanın Yıldızı", "7 gün üst üste çalış", "#DC2626"),
    "seri_30": ("Durdurulamaz", "30 gün üst üste çalış", "#7C3AED"),
    "soru_100": ("Yüzlük", "Toplam 100 soru çöz", "#059669"),
    "soru_500": ("Soru Canavarı", "Toplam 500 soru çöz", "#0D9488"),
    "isabet_90": ("Keskin Nişancı", "En az 5 soruluk denemede %90 doğruluk", "#DB2777"),
    "tekrar_10": ("Hata Avcısı", "Hata defterinden 10 soruyu tekrarla tamamla", "#CA8A04"),
    "foto_cozum": ("Fotoğrafçı", "Fotoğrafla ilk sorunu çözdür", "#2563EB"),
    "odev_5": ("Ödev Kahramanı", "5 ödev teslim et", "#9333EA"),
}


# Öğretmen rozetleri: (ad, nasıl kazanılır, renk). Koçlukla ilgili olanlar öğrenci ve veliye de gösterilir.
TEACHER_BADGES: Dict[str, Tuple[str, str, str]] = {
    "t_ilk_ders": ("İlk Ders", "İlk animasyonlu dersini bir sınıfla paylaş", "#CA8A04"),
    "t_rehber": ("Sınıfın Rehberi", "Bir sınıfa 4 hafta üst üste ödev ver", "#0D9488"),
    "t_soru_yazari": ("Güvenilir Soru Yazarı", "Öğrencilerin, ödevlerindeki onaylı sorulardan 500'ünü çözsün", "#1D4ED8"),
    "t_zamaninda_koc": ("Zamanında Koç", "4 hafta üst üste tüm koçluk öğrencilerine not yaz", "#7C3AED"),
    "t_gelisim": ("Gelişim Rozeti", "Koçluk öğrencin bir konuda bir üst seviyeye çıksın", "#16A34A"),
    "t_seviye": ("Seviyeye Göre Öğreten", "Bir kazanımda iki farklı seviye grubuna ayrı içerik gönder", "#DB2777"),
    "t_haftanin_kocu": ("Haftanın Koçu", "Koçluk öğrencin haftayı platformun zirvesinde bitirsin", "#EA580C"),
}
COACH_BADGE_CODES = ("t_zamaninda_koc", "t_gelisim", "t_haftanin_kocu")

# Her rozetin kendi simgesi (24x24 alan, beyaz çizim; {c} rozetin rengi)
BADGE_GLYPHS: Dict[str, str] = {
    # İlk Ders: oynatılan ekran
    "t_ilk_ders": '<rect x="3.5" y="5" width="17" height="12" rx="2.5" fill="#FFF"/><path d="M10.2 8.2v5.6l4.8-2.8z" fill="{c}"/>'
                  '<path d="M8.5 20.3h7" stroke="#FFF" stroke-width="2" stroke-linecap="round"/>',
    # Sınıfın Rehberi: pusula
    "t_rehber": '<circle cx="12" cy="12" r="8.4" fill="none" stroke="#FFF" stroke-width="2"/>'
                '<path d="M15.8 8.2 13.4 13.4 8.2 15.8 10.6 10.6z" fill="#FFF"/><circle cx="12" cy="12" r="1.3" fill="{c}"/>',
    # Güvenilir Soru Yazarı: tikli kâğıt
    "t_soru_yazari": '<path d="M6 3h8.6L18.5 7v14H6z" fill="#FFF"/><path d="M14.6 3v4h3.9" fill="none" stroke="{c}" stroke-width="1.3"/>'
                     '<path d="M8.8 13.4l2.3 2.3 4.4-4.7" stroke="{c}" stroke-width="2.1" fill="none" stroke-linecap="round" stroke-linejoin="round"/>',
    # Zamanında Koç: saat
    "t_zamaninda_koc": '<circle cx="12" cy="13" r="8" fill="#FFF"/><path d="M12 8.6v4.6l3 1.9" stroke="{c}" stroke-width="2.1" fill="none" stroke-linecap="round"/>'
                       '<path d="M9 2.8h6" stroke="#FFF" stroke-width="2.2" stroke-linecap="round"/>',
    # Gelişim: yükselen çubuklar ve ok
    "t_gelisim": '<path d="M5.5 20v-3.5M10 20v-6M14.5 20v-4.5M19 20v-8" stroke="#FFF" stroke-width="2.6" stroke-linecap="round"/>'
                 '<path d="M4.5 11.5 9.5 7l3.4 2.8 5.6-5" stroke="#FFF" stroke-width="1.9" fill="none" stroke-linecap="round" stroke-linejoin="round"/>'
                 '<path d="M15.8 4.6h3v3" stroke="#FFF" stroke-width="1.9" fill="none" stroke-linecap="round" stroke-linejoin="round"/>',
    # Seviyeye Göre Öğreten: üç basamak
    "t_seviye": '<path d="M3.5 20h5v-5h5v-5h5V5h2" stroke="#FFF" stroke-width="2.4" fill="none" stroke-linejoin="round" stroke-linecap="round"/>'
                '<circle cx="6" cy="11.5" r="1.7" fill="#FFF"/>',
    # Haftanın Koçu: yıldızlı kupa
    "t_haftanin_kocu": '<path d="M7.5 3.8h9v5.4a4.5 4.5 0 0 1-9 0z" fill="#FFF"/>'
                       '<path d="M7.5 5.8H4.9a2.7 2.7 0 0 0 3 3.8M16.5 5.8h2.6a2.7 2.7 0 0 1-3 3.8" stroke="#FFF" stroke-width="1.8" fill="none" stroke-linecap="round"/>'
                       '<path d="M12 13.8v3.4M8.4 20.2h7.2" stroke="#FFF" stroke-width="2.3" stroke-linecap="round"/>'
                       '<path d="M12 5.4l.95 1.9 2.1.3-1.5 1.45.35 2.1L12 10.15l-1.9 1 .35-2.1-1.5-1.45 2.1-.3z" fill="{c}"/>',
    # İlk Adım: bayrak
    "ilk_deneme": '<path d="M7.5 20.5V3.8" stroke="#FFF" stroke-width="2" stroke-linecap="round"/>'
                  '<path d="M7.5 4.5h10.2l-2.6 3.7 2.6 3.8H7.5z" fill="#FFF"/>',
    # Isınıyoruz: alev
    "seri_3": '<path d="M12 2.8c.9 3.6 5.4 5.6 5.4 10.4a5.4 5.4 0 0 1-10.8 0c0-2.6 1.5-4.1 2.6-5.4.3 1.8 1.2 2.9 2.4 2.9-.9-2.6-.5-5 .4-7.9z" fill="#FFF"/>'
              '<path d="M12 12.6c.5 1.5 2.2 2.3 2.2 4a2.2 2.2 0 0 1-4.4 0c0-1.2.9-1.9 1.4-2.5.2.7.5 1 .8 1-.2-.9-.2-1.6 0-2.5z" fill="{c}"/>',
    # Haftanın Yıldızı: yıldız
    "seri_7": '<path d="M12 2.6l2.8 5.7 6.2.9-4.5 4.4 1.1 6.2L12 16.9l-5.6 2.9 1.1-6.2L3 9.2l6.2-.9z" fill="#FFF"/>',
    # Durdurulamaz: roket
    "seri_30": '<path d="M12 2.6c3.2 2.1 4.7 5.8 4.2 10.4l-2 2.3H9.8l-2-2.3C7.3 8.4 8.8 4.7 12 2.6z" fill="#FFF"/>'
               '<circle cx="12" cy="8.8" r="1.7" fill="{c}"/>'
               '<path d="M7.9 12.4 5.2 15.6l.6 2.2 3.1-2.2zM16.1 12.4l2.7 3.2-.6 2.2-3.1-2.2z" fill="#FFF"/>'
               '<path d="M10.6 16.6 12 21l1.4-4.4" stroke="#FFF" stroke-width="1.6" fill="none" stroke-linejoin="round"/>',
    # Yüzlük: 100
    "soru_100": '<text x="12" y="15.6" text-anchor="middle" font-family="Arial, sans-serif" font-size="9.5" '
                'font-weight="900" fill="#FFF" letter-spacing="-0.4">100</text>',
    # Soru Canavarı: sevimli canavar
    "soru_500": '<path d="M7.2 6.6 5.6 3.4M16.8 6.6l1.6-3.2" stroke="#FFF" stroke-width="1.8" stroke-linecap="round"/>'
                '<path d="M5 20v-8.3a7 7 0 0 1 14 0V20l-2.3-1.6-2.4 1.6-2.3-1.6-2.3 1.6-2.4-1.6z" fill="#FFF"/>'
                '<circle cx="9.4" cy="11.2" r="1.7" fill="{c}"/><circle cx="14.6" cy="11.2" r="1.7" fill="{c}"/>'
                '<path d="M10 15.2h4l-.9 1.3-1.1-1-1.1 1z" fill="{c}"/>',
    # Keskin Nişancı: hedef tahtası ve ok
    "isabet_90": '<circle cx="11" cy="13" r="7.6" fill="none" stroke="#FFF" stroke-width="1.8"/>'
                 '<circle cx="11" cy="13" r="4.3" fill="none" stroke="#FFF" stroke-width="1.8"/>'
                 '<circle cx="11" cy="13" r="1.5" fill="#FFF"/>'
                 '<path d="M11 13 19.6 4.4" stroke="#FFF" stroke-width="1.8" stroke-linecap="round"/>'
                 '<path d="M17 3.6h3.4V7" stroke="#FFF" stroke-width="1.8" fill="none" stroke-linecap="round" stroke-linejoin="round"/>',
    # Hata Avcısı: büyüteç
    "tekrar_10": '<circle cx="10.3" cy="10.3" r="5.8" fill="none" stroke="#FFF" stroke-width="2.2"/>'
                 '<path d="M14.6 14.6 20 20" stroke="#FFF" stroke-width="3" stroke-linecap="round"/>'
                 '<path d="M8.2 8.2l4.2 4.2M12.4 8.2l-4.2 4.2" stroke="#FFF" stroke-width="1.7" stroke-linecap="round"/>',
    # Fotoğrafçı: fotoğraf makinesi
    "foto_cozum": '<path d="M8.4 7.4 9.9 5h4.2l1.5 2.4z" fill="#FFF"/>'
                  '<rect x="3.2" y="7.2" width="17.6" height="12.2" rx="2.6" fill="#FFF"/>'
                  '<circle cx="12" cy="13.3" r="3.9" fill="{c}"/><circle cx="12" cy="13.3" r="1.7" fill="#FFF"/>'
                  '<circle cx="17.6" cy="9.7" r="0.9" fill="{c}"/>',
    # Ödev Kahramanı: tikli kalkan
    "odev_5": '<path d="M12 2.8l7.4 3v5.6c0 4.6-3.1 7.9-7.4 9.6-4.3-1.7-7.4-5-7.4-9.6V5.8z" fill="#FFF"/>'
              '<path d="M8.5 12.1l2.5 2.5 4.6-4.9" stroke="{c}" stroke-width="2.2" fill="none" stroke-linecap="round" stroke-linejoin="round"/>',
}


def badge_glyph(code: str, color: str) -> str:
    """Rozetin simgesi (24x24 koordinatında, yalnızca iç çizim)."""
    return BADGE_GLYPHS.get(code, BADGE_GLYPHS["seri_7"]).replace("{c}", color)


def badge_icon(code: str, color: str, size: int = 38) -> str:
    """Renkli daire üzerinde rozet simgesi (tanıtım sayfası ve yıldız panosu için)."""
    return (f'<svg aria-hidden="true" width="{size}" height="{size}" viewBox="0 0 24 24">'
            f'<circle cx="12" cy="12" r="12" fill="{color}"/>'
            f'<g transform="translate(12 12) scale(0.68) translate(-12 -12)">{badge_glyph(code, color)}</g></svg>')


def earned_badges(ctx: Dict[str, Any]) -> List[str]:
    """ctx: streak, total_solved, exams, last_exam_size, last_exam_accuracy,
    reviews_completed, photo_solves, assignments_done"""
    out: List[str] = []
    s = int(ctx.get("streak", 0))
    total = int(ctx.get("total_solved", 0))
    if int(ctx.get("exams", 0)) >= 1:
        out.append("ilk_deneme")
    for need, code in ((3, "seri_3"), (7, "seri_7"), (30, "seri_30")):
        if s >= need:
            out.append(code)
    if total >= 100:
        out.append("soru_100")
    if total >= 500:
        out.append("soru_500")
    if int(ctx.get("last_exam_size", 0)) >= 5 and float(ctx.get("last_exam_accuracy", 0)) >= 90:
        out.append("isabet_90")
    if int(ctx.get("reviews_completed", 0)) >= 10:
        out.append("tekrar_10")
    if int(ctx.get("photo_solves", 0)) >= 1:
        out.append("foto_cozum")
    if int(ctx.get("assignments_done", 0)) >= 5:
        out.append("odev_5")
    return out


# ------------------------------------------------------------------------------
# Aralıklı tekrar (1. gün -> 3. gün -> 7. gün)
# ------------------------------------------------------------------------------
REVIEW_GAPS = [1, 3, 7]


def _parse_tr_date(s: str) -> Optional[date]:
    try:
        return datetime.strptime(s, "%d.%m.%Y").date()
    except Exception:
        return None


def next_review_date(item: Dict[str, Any]) -> Optional[date]:
    stage = int(item.get("stage", 0))
    if stage >= len(REVIEW_GAPS):
        return None
    key = f"review_{REVIEW_GAPS[stage]}d"
    return _parse_tr_date(str(item.get(key, "")))


def due_reviews(notebook: List[Dict[str, Any]], today: Optional[date] = None) -> List[Dict[str, Any]]:
    today = today or date.today()
    out = []
    for item in notebook:
        if item.get("done"):
            continue
        d = next_review_date(item)
        if d is not None and d <= today:
            out.append(item)
    return out


def advance_review(item: Dict[str, Any], answered_correctly: bool, today: Optional[date] = None) -> None:
    """Doğru: bir sonraki aşamaya geçer, 3 aşama bitince 'done'.
    Yanlış: takvim bugünden itibaren yeniden başlar."""
    today = today or date.today()
    if answered_correctly:
        item["stage"] = int(item.get("stage", 0)) + 1
        if item["stage"] >= len(REVIEW_GAPS):
            item["done"] = True
    else:
        item["stage"] = 0
        item["done"] = False
        for g in REVIEW_GAPS:
            item[f"review_{g}d"] = (today + timedelta(days=g)).strftime("%d.%m.%Y")


_LEADING_NUM = re.compile(r"^\s*(?:#{1,6}\s*)?(?:\*\*)?\s*(?:Soru\s*)?\d+\s*[\.\)\:\-]?\s*(?:\*\*)?", re.IGNORECASE)


def build_review_exam(items: List[Dict[str, Any]]) -> Tuple[str, Dict[int, str]]:
    """Hata defteri kayıtlarından yeniden numaralandırılmış bir mini deneme metni üretir.
    Dönen sözlük: yeni soru numarası -> hata defteri kayıt id'si."""
    parts: List[str] = []
    key_lines: List[str] = []
    mapping: Dict[int, str] = {}
    for i, item in enumerate(items, start=1):
        body = _LEADING_NUM.sub("", str(item.get("question_text", "")).strip(), count=1).strip()
        parts.append(f"Soru {i}\n{body}")
        key_lines.append(f"{i}-{item.get('correct_ans', '')}")
        mapping[i] = str(item.get("id"))
    text = "\n\n".join(parts) + "\n\nCevap Anahtarı\n" + "\n".join(key_lines)
    return text, mapping


# ------------------------------------------------------------------------------
# Uyarlanabilir zorluk
# ------------------------------------------------------------------------------
def suggest_difficulty(recent_accuracies: List[float], current: str = "Orta-Zor") -> Tuple[str, str]:
    """Son (en fazla) 3 denemenin ortalamasına göre bir üst/alt seviyeyi önerir."""
    if current not in DIFFICULTY_LEVELS:
        current = "Orta-Zor"
    vals = [float(a) for a in recent_accuracies[:3]]
    if not vals:
        return current, "Henüz deneme sonucun yok; varsayılan seviye kullanılıyor."
    avg = sum(vals) / len(vals)
    idx = DIFFICULTY_LEVELS.index(current)
    if avg >= 85 and idx < len(DIFFICULTY_LEVELS) - 1:
        return DIFFICULTY_LEVELS[idx + 1], f"Son denemelerinde ortalama %{avg:.0f} doğruluk: bir üst seviye önerilir."
    if avg < 55 and idx > 0:
        return DIFFICULTY_LEVELS[idx - 1], f"Son denemelerinde ortalama %{avg:.0f} doğruluk: bir alt seviyeyle pekiştir."
    return current, f"Son denemelerinde ortalama %{avg:.0f} doğruluk: seviye sana uygun."


gamify = SimpleNamespace(
    BADGES=BADGES,
    TEACHER_BADGES=TEACHER_BADGES,
    COACH_BADGE_CODES=COACH_BADGE_CODES,
    badge_icon=badge_icon,
    badge_glyph=badge_glyph,
    DIFFICULTY_LEVELS=DIFFICULTY_LEVELS,
    REVIEW_GAPS=REVIEW_GAPS,
    advance_review=advance_review,
    build_review_exam=build_review_exam,
    due_reviews=due_reviews,
    earned_badges=earned_badges,
    next_review_date=next_review_date,
    streak=streak,
    suggest_difficulty=suggest_difficulty,
)


# ==============================================================================
# RAPORLAR: veli raporu, e-posta, optik formlu deneme kitapçığı
# ==============================================================================
INK = RGBColor(15, 23, 42)
MUTED = RGBColor(100, 116, 139)


# ------------------------------------------------------------------------------
# E-posta
# ------------------------------------------------------------------------------
def smtp_ready(cfg: Optional[Dict[str, Any]]) -> bool:
    return bool(cfg and cfg.get("host") and cfg.get("user") and cfg.get("password"))


def send_email(cfg: Dict[str, Any], to: str, subject: str, body: str,
               attachments: Sequence[Tuple[str, bytes, str]] = ()) -> None:
    """cfg: host, port (587), user, password, sender (isteğe bağlı).
    attachments: (dosya adı, içerik, 'ana/alt' mime türü)"""
    msg = EmailMessage()
    msg["From"] = cfg.get("sender") or cfg["user"]
    msg["To"] = to
    msg["Subject"] = subject
    msg.set_content(body)
    for filename, data, mime in attachments:
        maintype, subtype = mime.split("/", 1)
        msg.add_attachment(data, maintype=maintype, subtype=subtype, filename=filename)
    port = int(cfg.get("port", 587))
    ctx = ssl.create_default_context()
    if port == 465:
        with smtplib.SMTP_SSL(cfg["host"], port, context=ctx, timeout=20) as s:
            s.login(cfg["user"], cfg["password"])
            s.send_message(msg)
    else:
        with smtplib.SMTP(cfg["host"], port, timeout=20) as s:
            s.starttls(context=ctx)
            s.login(cfg["user"], cfg["password"])
            s.send_message(msg)


def weekly_report_text(brand: str, parent_name: str, student_name: str, stats: Dict[str, Any],
                       streak_days: int, new_badges: List[str], weak_topic: str = "",
                       teacher_line: str = "") -> str:
    lines = [
        f"Sayın {parent_name},",
        "",
        f"{student_name} için bu haftanın özeti:",
        "",
        f"• Çözülen soru: {stats.get('weekly_solved', 0)}",
        f"• Doğru / Yanlış / Boş: {stats.get('correct', 0)} / {stats.get('wrong', 0)} / {stats.get('blank', 0)}",
        f"• Doğruluk oranı: %{stats.get('accuracy', 0)}",
        f"• Çalıştığı gün sayısı: {stats.get('active_days', 0)} / 7",
        f"• Güncel çalışma serisi: {streak_days} gün",
    ]
    if new_badges:
        lines.append(f"• Kazandığı rozetler: {', '.join(new_badges)}")
    if weak_topic:
        lines += ["", f"Pekiştirilmesi önerilen konu: {weak_topic}"]
    if int(stats.get("weekly_solved", 0)) == 0:
        lines += ["", "Bu hafta platformda çalışma kaydı görünmüyor. Kısa da olsa günlük bir rutin önerilir."]
    lines += ["", "Ayrıntılar için Veli Takip Paneli'ne göz atabilirsiniz.", ""]
    if teacher_line:
        lines.append(f"Öğretmen: {teacher_line}")
    lines.append(brand)
    return "\n".join(lines)


# ------------------------------------------------------------------------------
# Basılabilir deneme kitapçığı + optik form
# ------------------------------------------------------------------------------
def _margins(doc: Document, inch: float = 0.7) -> None:
    for s in doc.sections:
        s.top_margin = s.bottom_margin = s.left_margin = s.right_margin = Inches(inch)


def _p(doc: Document, text: str, size: float = 11, bold: bool = False, color: RGBColor = INK,
       align: Optional[int] = None, space_after: float = 4) -> None:
    p = doc.add_paragraph()
    if align is not None:
        p.alignment = align
    p.paragraph_format.space_after = Pt(space_after)
    r = p.add_run(text)
    r.font.size = Pt(size)
    r.bold = bold
    r.font.color.rgb = color


def build_exam_booklet_docx(questions: List[Dict[str, Any]], title: str, meta: str,
                            logo_png: Optional[bytes] = None, include_key: bool = True) -> bytes:
    """questions: app'teki parse_quiz_questions çıktısı (num, stem, options, correct)."""
    doc = Document()
    _margins(doc)
    if logo_png:
        try:
            lp = doc.add_paragraph()
            lp.alignment = WD_ALIGN_PARAGRAPH.CENTER
            lp.add_run().add_picture(io.BytesIO(logo_png), width=Inches(0.9))
        except Exception:
            pass
    _p(doc, title.upper(), 15, True, align=WD_ALIGN_PARAGRAPH.CENTER)
    _p(doc, meta, 10, color=MUTED, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=10)
    _p(doc, "Ad Soyad: ______________________   Sınıf/No: __________   Tarih: ____________", 10.5, space_after=14)

    letters = sorted({k for q in questions for k in q.get("options", {})}) or ["A", "B", "C", "D"]

    for i, q in enumerate(questions, start=1):
        _p(doc, f"{i}. {q.get('stem', '').strip()}", 11, bold=False, space_after=3)
        for letter, text in q.get("options", {}).items():
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Inches(0.3)
            p.paragraph_format.space_after = Pt(1)
            r = p.add_run(f"{letter}) {text}")
            r.font.size = Pt(10.5)
        doc.add_paragraph().paragraph_format.space_after = Pt(4)

    # Optik form
    doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
    _p(doc, "CEVAP KÂĞIDI (OPTİK FORM)", 14, True, align=WD_ALIGN_PARAGRAPH.CENTER)
    _p(doc, "Doğru seçeneğin dairesini tamamen doldurun. Silinti bırakmayın.", 9.5, color=MUTED,
       align=WD_ALIGN_PARAGRAPH.CENTER, space_after=10)
    _p(doc, "Ad Soyad: ______________________   Sınıf/No: __________", 10.5, space_after=10)

    n = len(questions)
    half = (n + 1) // 2
    cols_per_block = 1 + len(letters)
    table = doc.add_table(rows=half + 1, cols=cols_per_block * 2 + 1)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = "Table Grid"
    header = ["No"] + letters
    for block in range(2):
        for j, h in enumerate(header):
            cell = table.cell(0, block * (cols_per_block + 1) + j)
            cell.text = h
            cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            cell.paragraphs[0].runs[0].bold = True
    for i in range(n):
        block, row = (0, i + 1) if i < half else (1, i - half + 1)
        base = block * (cols_per_block + 1)
        table.cell(row, base).text = str(i + 1)
        for j in range(len(letters)):
            c = table.cell(row, base + 1 + j)
            c.text = "◯"
            c.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
    # ortadaki boşluk sütunu
    for r in range(half + 1):
        table.cell(r, cols_per_block).text = ""

    if include_key and any(q.get("correct") for q in questions):
        doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
        _p(doc, "CEVAP ANAHTARI (öğretmen nüshası)", 13, True, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=8)
        key = "   ".join(f"{i}-{q.get('correct') or '?'}" for i, q in enumerate(questions, start=1))
        _p(doc, key, 11)

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


reports = SimpleNamespace(
    INK=INK,
    MUTED=MUTED,
    build_exam_booklet_docx=build_exam_booklet_docx,
    send_email=send_email,
    smtp_ready=smtp_ready,
    weekly_report_text=weekly_report_text,
)


# ==============================================================================
# SAYFA YAPILANDIRMASI VE KURUMSAL SABİTLER (2027 KURGUSU)
# ==============================================================================
# Streamlit'in kendi bileşenlerinin (sekme, kaydırıcı, onay kutusu) rengi: kırmızı yerine marka mavisi.
# Kalıcı ve kesin yol .streamlit/config.toml'dur; bu satır o dosya yoksa da çalışmayı dener.
try:
    from streamlit import config as _st_config

    if not os.path.exists(".streamlit/config.toml"):
        _st_config.set_option("theme.primaryColor", "#1D4ED8")
        # Bilgisayarı koyu modda olan ziyaretçide yarım yamalak koyu görünüm olmasın; koyu tema kendi seçeneğimiz
        _st_config.set_option("theme.base", "light")
        # Ziyaretçiye geliştirici menüsü ve hata ayrıntısı gösterilmez (asıl ayar config.toml'da)
        _st_config.set_option("client.toolbarMode", "minimal")
        _st_config.set_option("client.showErrorDetails", "none")
except Exception:
    pass

# Logo (gülen kalem) için hazır PNG: favicon ve Word belgeleri, ek kütüphane gerektirmez
LOGO_PNG_B64 = (
    "iVBORw0KGgoAAAANSUhEUgAAAQAAAAEACAYAAABccqhmAABEHUlEQVR42u1dZ3gc1dV+78xs35VWdSXZsrSSbDVsTDHFdEIPvZOE"
    "FiAkpFA+QgiEhISeAgmEGjAdQm8JgQQw1TY2LrioWLKabfWy0vbdmbnfj5WrVtqZ1Xbdw6PHesTO7JR73nvqewAmTJgwYcKECRMm"
    "TJgwYcKECRMmTJgwYcKESWYKmekPwJBbWcprhLk85ecBtIIS1IEil4AYKKiBkPF/KTGAwMyWTBoIhYsS6iUgXkrH/wX1gmCYUDQA"
    "ZItEpBYpKG32DrduYwAwQ8RiqckjRpxAKDkGIItAsJBpy0zHCuojFI0yyEqO0qXUT/43NtYwzAAgI6TEmFVgOZIQ/jgAx1HQBYQQ"
    "wpY9k0kBgVJKgHUA/ZgCH431uz4HtnkZAKSL2GymLOScTig5nxKcRED0bFkzmaaF8D4oXh0dGH0P6PYwAEjBnT67IPs0EJwPgpMB"
    "YmBLl0kcxIOdYOB5D+jwMQBIopjNVQW8UXMjgB+DkCy2Ppkk0FcYlQl5RKbev7n72/sYACRQsgvnVoAIv6bAxQREx1Yjk2S6CKB4"
    "JkDkP/r6mtsZAMRRjAV1+2kIbqWgZxFCOLb8mKRQ8FACwWuiTP7oGWhYywAghmIqqCviOfpXAnIBW2pM0gAMXpA9wRtcrtaBVL9W"
    "PsWvj8uy1V7LA28SQvZnS4tJWuyqhCzgNNyPdMYCp98zuBoAZRaASsnKm7eI8PyTIGQBW1JM0tgcWB+k5LJUdQtSDwCs5dZsreGP"
    "FLiSFe0wyRCXQKYg/3AGPDfD0eFgADCJWAqrDyPgXycERQl9CNoiEL0NnM4GTm8Dr7OBaHIAXgfC6QBOB47TgWgsbDWng8IFnZBl"
    "PyD7QWU/IPlBgyOQ/H2gvl7I/j7Ivn7QQG+igaAbBOeM9TWuYAAwQflrbiDg7iMEQnxfAsCbKsBnL4SQvS8ESw0Ip2FaMxOBQg5C"
    "dDZBGl0HcXQdJHc74m1zUoogqHzD2EDT3xkAAIDNZsqmec+C4Jy4fQenhWA9GELOARCyF4LTsJqhcCJ5tkEODICKTtCgE1T2gPBm"
    "EE02OF0+BPO8jL5/OTgG0bEWomMNRMfXgByIZ/3AK2N9zsuT3WeQVACw5M2rITz/LiFkbuzvTA8+5wBo8hZDk30ACK9lGr5D0f2D"
    "kD1dkLxdkD2dkL1bIXvalGGpYQ6EnIOhLT4NnJC53dFUCiDo+Abi8DKIjtWA7I8DCKARMk4fG2honXEAYM6vOYrnyHsgxBJbvZ8N"
    "XcnZ0OQunvFKL4seyJ4OyN4uSN5tkNztkL1dgOSOgVWlg9Z2CrRFZ4DTZrZFRaUAgkNfwt/9Bqi/J9Yo4JAhf9fZ37RsxgBAdmHt"
    "8ZTgvViW8XKmedDNOhuanINmpLKLri3jO3knpPF/aXAo/l/MaaEtPAnaWeeBE0yZHs2HOLIK/p43ILtaYnlmLyjOGO1v/F/GA0B2"
    "Qe0FlJAXYhXs47P2hbbkHGiy95kJ6STI/l5Inh2me1fod183COSkXhunL4ax+jZw+iLMBAmOboS/+w3IY9/GKjgoUtDznf2Nb2Us"
    "AFhstVcSiidikd8nOhsMFddAyJqfmeZ7YGRcwTt3+everXHxRWMmvAnG6lsgWGpnjuU1tgHeLX8HDQzEhIyEEvzI2df4ZMYBQLat"
    "7hYAd8XiXNris6Cfc3FmKLrkHVfwkKLvUHqIzvS8ISLAVH8veFPFzIm1SH4Etr2MQO+7sTkfpTc5+xv/lDEAkF1YdzUIHpu2mWks"
    "h6HyWvDGsjTMOYuQfdsheTrHo+9dkL2dkH0DyLR6R6LJgWn+/eA02TMqDiO52+Ftewiyp2P6ICDjCudAw5K0BwBzYc3ZHMjr0zX7"
    "tUWnQzfnYhDCp/5C8PWHlHvnzt4JydsDAnHGKANvngdj7Z0gnICZVfYrwd/1/LStAUqpTAk909nX9F7aAoA5v+YojuM+mlbAj9PB"
    "UHV9Skf35aAD4sgaiGPrII6uB8QxMAF0cy6Drvj0GXnvwZGV8LY+MK2YDQUCsiSd5BpsXpp2AJCdX30geP4zAMboI8uzYKj+NXh9"
    "ScpGggO970ByrE77BVtnLUGNtQjV2TbU55TAnlWAIkM2mhw92OToxodbN+Hj7kZ1JxWsMC98FBw/M0mbJF83vE13QZ5e7YBblHG4"
    "e6BhXdoAQFZB7VxCyEoQWKM3IWtgrPktCJ96pL6SqxXe9scUV8+lkpSZ81CdXYT6nBJUZ9tQbS3CPKuy1N23g1tx97r38WWf8hy4"
    "tvRS6EvOmLFWEJW88DTdAcnVNJ2y4SFCxYNG+1vaUh8ACurM2RzdAJDyaE8hWA+AYe5NKdmkExxaBu+WvwE0mNILr0BvQU12EWqs"
    "xeM/NtRYi6EXpvdMJVnGVV88iw+3bVKYri2GZeHDmOlNR96WP4ZKiqOPCbSM9Tv3jXXvQMwBIKuw7m1CEDXka/KPhr7iZ0hFyj9f"
    "14sI9LyRUtdkFrSYl12E2nFFr7aGTHirLn5VeaIs4fLPnsYn3cp2NfPCx8HpCmY4J4AMX9vfERz8dDqWwD/H+hovSlkAmG66T1Ny"
    "NgylP0jJF+jtegHBnjeT9v0C4VGZnY8aazFqs4tRbS1CTXYx5lhyk3I9zqAPC9/4PXxSZEtIX/5jaG0ngMn011Gs04MxAwBz3txa"
    "ThDWRDuJJ5WVPzi0DN7WPyeKZxql5pxxs71o/KcYVVmFELjUSoH+euUbeK5luQKX7mAYq3/FtH+nJfk8Aj1vRU1DLgfJAa7hhoaY"
    "bCyxuaXZBo7XvEuA6JQ//5iUVX7J0wlv24NxOXe2xoB9cmdhXnbRTh+9NqcYJiE9ouaXzztMEQCIrmam9btbRHMuBg0MITj0eRQ7"
    "NtFzAn0bqJoPtPpTAgCybFl/JEBVtAE/fcVPU9dka3tk2sQQOl5ArXVH1N2GOmsJqq1FKDSkdxvtPGsRFtsqsaxvSwQEcEAOjjEi"
    "lt1BoPLnoJIXomNVNKzDc7MKNfeM9eOGpAOAMb92f1D602jqWXlzdSjan6IzPgIDn0F2t0SVaju7fH/U5ZSg1loMe1Z+xi7kxbaq"
    "yAAwbklx2fOZ5u9UYh6GuTfC0/i7aFOEvzDbape4+ho3JhUANDyeRRTaT7QFMFb/JmX5+GTJD1/Xc6qOuajyIFxQuQiLCuwzZiHX"
    "5RQre57eLoABwJ46wGlgrL4VrvXXggaH1VoBPAf6NIBFSQOArIKanwFEfSM+4WGs/jVIChNIBIc+B8QRhRF6Dk8ddRmOm1U34xZx"
    "nVVZlabs60t5rgXJ1QzRsQbS2CbIgWFQ0THe4GgFp8sDb6mHkHMAeNNcxIqxnggmGOf9Cu6GWwAqqY0HHJhdWHf1aH/D4wkHAFOh"
    "3UbA3ROV/1N2FXhjeUoviOCQcoamp4/6IY6dVTMjd7FSs7I0JE3h/ojA8Nfwb30B1Lc9/LUH+iAF+iA5GxDofg3EUAr97B9Ak7sI"
    "sWmcmgvdnMvh74yKBuBei6XmdaezKSr6p6idb57o/wYC1ayQQu6hKZ8TlgNjiple7jvonBmr/NitGCkyADhTcn6Au+F2+Frum1T5"
    "wxN4bYW35R64Gn8PGozNfemKToGQuziaRL6VGMhfo/1eLtopvdEM6uT0s2Co+AVSv69bWdoqV2fC+RWLMNMlSOW0swAkzza4Nt0I"
    "ybk++o1i7NvQOXyxIQo1VPwcRFcUTVbgB+bcuvqEAYCG0NuiusG5N4KkQWeYrPCFXllzBLS8wABAkhR7m3JgBHJgJOm06O7GW0H9"
    "MaDx8g/AvenXkGJwLsLrYKy6PrqdXEN/mxAAyCqoq6LAmapBo/DktGHykX2RR0bpeQGXzl0845V/4/B2yGGG31JKsfO/cTLTsdWX"
    "wbX2Cvj7/p1UCjZP0x9iS7kmjsHTfCdkyR+TeICm4PhoSgTPzSqonRv/ICChv1XL7kMEC/RzfpA2i1qJBVBmyYNVZ5zxAPCPps9A"
    "Kd0zNj0OCGRHpTkBII7uer6ezqRdr3/bS6C+bVN+xmTQom6uDQtqZwEA1jduR0NLH9zewJRxgcC2l6EvuwzTrxS8BMHhrwDJo8YN"
    "4EDozQCuiBsA6HPq5gC4KBpmGMIb0mdV08jUXe6gf8Ype4/bgSZHDxodvSGikJFuNDp6wqTEyJRNJrKnK2lUbYHe/0x6bTqdgF9e"
    "dSyuvfwI8PyefRfBoIgHn/0Cf3riEwQC4V0ef+/70NhOAa8vnHZqUFd6Gfwdj6hMZZJLjPm1v/EMNvbEBQC0GnozIURQW+2nLTgG"
    "6UVqGZnM0hUMZKyiu4J+NDq60eToRaOjB82OHjQ5euEIeMPtPOrxNTAAKvkSTvYS6P3XpPMTymfl4s3HL0f57LzwLqxGwP9deQzO"
    "PH4+zr3maXRuHwkTkBcR7HsffAysAJ3tOAQH/gvZ3arCCoAg8PRmANfGAQCqdCC4XH3O/wqkH7N15Jp1R8ADnxicNsEGkhq8E7HF"
    "ObDHrt7k6ME2tyMBUfj2hM8PCA59OZn5jCV/umhS5d9dKsvy8eid5+GUy58I/x3Dy2PiBoQs50vhbbxNpYdOLgfKfwV0+GIKAFmF"
    "2vPUdvvxljrw5qo0pLVWRmfdMtaP+bmz0uKetrqGxxW8F42jIUXfMjoIUWX1WcziLJ4uIIEAIDqbADE8sP3i8iOxsE75ezxkv3L8"
    "7JLD8ffnvgxr3Uiu1pise01WPfymKlVWAAixZBcYzhgdwCuxdgF+oH6Ax9lpuTNyemX17U2OnpQDgNGAFw0j3WjebVdvdvTCKfpT"
    "LA/fkWAex8kbln504aGqz3fFBYeGBYBQHUlrzDY+3axz4d18rzoXiyPfB2IIAGZzVQFAj1PDH8IZSqHJ2T8tAUBpunKzozdp1xiQ"
    "RGwe7dtptu9Q9l5velCSSwkOBMqT9HWYDFoUF6pvUy6blQOtlg8bEJSDozG7bsG6CJy+BLKvW0008BRYy61wdDhiAgCcQXsRIVBF"
    "R6MtOSdtfWOlALByoB2JaFLpcg3tVPDG8R19y9hA2Px7ukjCGZXF8Cm12cXW6Psgiq3Y0jkU17JnQgi0JefA1/aQqk7BbK3holHg"
    "0di4AJxK8583QZN3GNJZOMOcUAvrFPLNYCfaxwZj1u/v8LuxcaQbzbsr+2gfPGIGZhxkPyTfAHh9QYICu+HbVtq2DkGWZXAcp5Kb"
    "T0bndsckFX3mmF67Ju8I+Dr+Acg+KK8LIt9HLADAbK4qICp7joXcw9JihNfUY8frIwIAALzSthI3LzxF1bl9YnAPs715tBcNjh4M"
    "+Vxpr9d6vR7WnGz09vQp4ghIHACE3+mDQQnNbQOorbKpOt+mll6IYvgAKqe1xpg3QIAmbzGCA5+osAJwWHb2nJzR0a6RaQEAp9d8"
    "Rz1iHZ72C1nI3hfBvv9E/Nyrbd/gV/ueHDYfLlMZ7c7BcbO9D00joV29wzUEmsbmOwDwvIDZpSWoqKhAhb0c5fZy2CvKUVRkw+o1"
    "6/CrG3+twA3oAHIOSIxFZ5rcrXvurVW455enqjrfs2+smnKIbaxFk3eEKgAAAElnPAbAm9MCAMqRo4nKHLqQVZ/+AJC1YLxVYupO"
    "tz7vGK756kXcuvC7aHP2o3E81dbk6MHm0X5FtNmpLvkF+bDb7aioKIO9ogJ2exnK5pRC0ISvgaiwK4uhSN7ElQQLlhqA04c1o//x"
    "8nJcfs5BmFdRqHj3X/Lq15NpP3hzdRws0gUgQjaoqDzAyBFu+gBAQI9WE/3X5B8dM7aUZArh9eBzD4E0vGxCUG7n4xjfxN/pWIt3"
    "O9el/T0bjUaU28tCym4vg72yAhWVdphN6pibcnJyYDab4XK5IlgAnQnl4BOyF0IcWRHGn6e4/o638NbjV0CrnVolAgERN9wxOaU3"
    "b90vLuufEAIh7zAE+95XQRVAj55WDMBsrioghKiCM956AJAhY541uUdCHPpq6iaXNBSO51FaOgv2Cvsu891ejuLioph9x9y5VVi7"
    "dl2EGMA2UDmYMF5ITdF3wwIAACxf24nF5/4Nj955HhYtmBP2M6vWd+Env3kNbV1DUxB7xG8assZ6gCoAAMg+keIAwtR+k3Cc2u5i"
    "wVKd9srvaf0rxHHO9j3RnKSdzufl5cJut6OqqgJl5WUoKy/DvHnxr860V5RHBACAQvJuh2AqTwwAZNUjkLt4glW3Q9q6hnDiJY/h"
    "2EPnYt+6EuxbNwtiQEJDax/WNWzHJ8unZogW8o6EYJmLeAamQ7uO8viRpDV8B8DrUQEAodzRalY8Z54HwmmRAfZ/+pnvBgPK7GWo"
    "sNtRUVGO8go7KivtMJvNSbme8vIyhfUAnUCCAAAADGVXwDXWMGlZMAB8srwlorJPLB/PiXvfC+G04ExVqqjqOcIdHTUAUEL3V7Pn"
    "8VmZwYrLGeaktvk+exbKK8pRMR55t9vtMTXfYyEVFXaFdOGJ5QbgtDkwzrsJ7k23IFauOoUA47xbwGksiH8wsw4BdbMq9o86BkAo"
    "qVFjAQiW+owAAME4B4FUMd8rKkLRd7sd5RXlKC+bA40m9TsQK6sqUrIkONSiPg+EcKBUmnbAjoLAUHUdBHNlYq7dUgf0vqOGNLQq"
    "KgCwWOblq2X95Y2VGQEAXIKpywx6A8rtZaiosI/v6OWorKpImvkeE39bo0FxcTF6enomG3IJAhKqBUAy+hDkPa4jykGdEApPhDZv"
    "cQLBq1Lt7IAC5FdbMNjsVAUAxMhXqWyhA6fNjNlvnDYX4E2A5I7teTkOs3ea73ZUVIYi8CXFxchEqagoR3dPd9iY1Y6dlwaHQUXX"
    "pKW6iEsfQvuuaxjnLuR5AllW3p+xIwmkTXDWi9PmAkRQxFq1Mz4Ebq4HWKPOBaCkSlUA0FCaUYuXN5ZDcm6advTdPm6+2yvtaWO+"
    "RyMtLS1YsXwVGhua0LW1C8ODw/AHgiElI5MrEiEEoqcTmgQWj0nujj1qZgmAe2+wwumm+PBLL1Zu8E/I8RJCYdRzcHnkPQCMN1Ug"
    "KX0qKpqpNIRUQTUAqJz2q7SHPp3cACUAYNAbUGafgwq7HfYKO+z2MlRWVcBisWSkog8NDmH5shVYv34T2traMNA/ALfbE1bJI7vX"
    "ZFdJcCIBwNU44W/HHKxH5RwNrr8sC6Ioo3dQQv+QDEKAglwOtjwes47avmfMgDeGduSEA0CJum5KbnJdjiEAlGQYACjLBFx7/c9w"
    "3PHHZpyi+/1+rFz5Ddat/RYtm1vR3d2N0TEnZClM4IxEH0IDSEJJQqnonsCwY9ARVM7ZZZkJAofZRRxm75ZYadwSxN69P7xpbnLW"
    "pk61rqkHAAJqU/Nm+QwDAN6gLBDY3t6e9ve6aVMDvln1DRobN6OraytGhkcQCATCRshjWeZKdhsdnigJOlZP+Nvi/SIPq9mwORCm"
    "670iSWnqEpVVrShSDQAUMKl61dqcDIsBKAOAtrbOtLmn/v4BLPtqOTZu2IS29g4M9A/A6/VOWnse9914HAQSWQsgOtZO+NsJh0Wm"
    "ulzfHAYAjPYkcVZaVQItNUVhAcCkrkpJn1EAQHg9iK4Q1N+fdhaAz+PB8pWrsH7tBrS0tqK7uwcupwuy0jB3whp0yG7kIH3g9ba4"
    "f6c0OhEATj0m8oCXZev8YUrlkwQAnOoZG6YoLACiygJINMd7YkytMkgRAGBwYBBerw8Ggz4pM+3Xb9iIb1atRnPTZmzdug0jIyMI"
    "7oi+p4HsqgfojDsAiK4tE4aUVtsFFBdMXfo95JCwrnGvtm6iBW+YlbTNSdUzJsQUTRBQnQWQTpN/FMcB5kByrIr4uS2tW7DP/PhG"
    "sXt6evHVl8uxaeMmdHR0YmBwED6Pb5Loexq1LFEAvB5UxRis6Hf/dVGZ/+9/5g1T9r5PMmmr1cZajNEEAU2qwrtc5lkAyuMA7TED"
    "ALfLjRUrvsa6bzdiS0srent64XS59pq/h7RuR8YeTDeHwTj3xgT5/2vCAEDkjeu/X04EAE3OQUl1T1VaWaa4BwEz0gUwKs0EdER1"
    "/jWr12LNmnVoamzCtm3bMTIyCkkSM+LZldtE9Ixw8Ae4CNygA0gMB+kgJFfTHn+zmAgO2XfqDEAgSPHJ1xP9fyFnUdoAQFQxAEKI"
    "KppUlR9PkxjALEVll+1tUwNAZ9dWfL38a2zc2IDOzi4MDQzC6/elIbvARMk2yagtF1FnF1FfLqLOLqG+XIRBD5x2UzZWbNIqKsuN"
    "t/j7P5jQR3/cYj14fup38OVqH7x+ulfwrxJcErNeaglUCIg+duPBZ5AQwoHTz4bsnVrBW1tDhSWjo6P4esVKfPvtBrS2tqGvrw9u"
    "lzus+Z5uys9xFFWzJNTuUPRxZS8tnDyzUFsuRgQAUBGSrwd8HCtJKZUQ7PvvhL+fd2Lk6P+HX/nC7P4HZcwaZwCgoCJwbwDYpdAh"
    "mjCv14cTjz8VkiRlxD3nZUuoL5fGlTz0U1smQauyjaGuXFLYndcZVwAIDn0FSHvyE5YU8Djx8Mj+/4dfeMNO62EAMGMAoAwYwh67"
    "eDiasHRV/hMPpTh0IQ+zxoPSfB/q7CKKcmNDWV5XLipnBco9BPEbCz6R3v3HF1kiZkua2wPo6pEmFOEICWQwYgCA1CkJTme24/pK"
    "iqP353BAHYd5dgGzbVpYLJqdHTuyxw8EYkthXl+hAgAQr97/rZDdzXv8TasBLj0zcpb7wy/DmP+5izNqfTMAiGgBlKaV8mebZRyz"
    "iMMh8znsU8XDPluD/DwtBIGPGFmO9agSkx6YXSBh2wAf0QWI3+7/rwl/u/AUEyymyEHrF951Z7T/zwBAiQWgKwA4HSD7d/avp4bI"
    "WFQPHLFQwH61HOaWCSi2aWA2ahAV2R0fHzLXOrsYEQCovzcu9OCyfxDBwaUT/v6TiyK3an+60ofWLnFvczAjht4wAFBtBVRAdjUm"
    "rfDGYpBx6HwZJx+hRX2VBmWzBORYteB5Lqa55XgMK6stl/DflYhYqiJ7OsGbY0tX7m1/dEIKd/F+WlTbIwPNoy+PhSlaOjrtZ14y"
    "AIiqInBOCAASkGqrKJZQZ5dQZw+GovDlEsqKZEAwgTPb4plcDtGh09gGM+vKg4p5+mIJAMHhVWEbf277SeROus5uEf9bNrH4R1d8"
    "esatbQYACkuCg7v3r8ZAcrMk1JVLoTRbmYh6u4jacgm6ySxxyZeAG9UDYmx5EGvLJIX04LEjBaFyEL7OJyb8/YzjDDh438i9/w8+"
    "PxZm4tUicAnoVmQAkKJdgVE/YJ5i7uxQ0UxdeUjR6+wiivNUGtxUAuQgEMcxWoTXgcYYAKrnSCCEglISwQLoiNl3+rvfBA0MTWD9"
    "uef6yNV7jjEZL/97YmOStui0jFzbDACUbIzjfd9KA4ClhSJu/oEHdXYR+1TEzqSmkj+uc/SIoAf1x9qtAWrmiGjs1ERM1yEmfH8t"
    "CHRPHIRz/WUWFOVH9t+fecsJ396lv4YyaLL3yci1zTH1VkgOos3fqwpwCv9TJDj/O/6YKn/ITo7vuBIap7FutUoqAsURUNE1vccT"
    "HIWn+a4JcYySQh4//0FkynpRpHjk5YnXoC0+M3OtW6beykRfegmM1bdByIlcsdY7zMPhjH3KgEqBeJPOx+W0SisCRXfbNPx+EZ7m"
    "uyYQfgDAfTfmQKeN/D7+8boTgyPyXlZRFjT5hzMAmOmiyT8cgnU/CGZlTLCb2uOQLopzIJAQLi4gUKu0JHgagUBf+yMT2H4B4MgD"
    "dfjuUZFr/vuGJNz92FhY3z/TUn8MABLAEdDYIcSjqR2gNL4gIOiS4wJMoyTY3/s+goOfTvh7YS6Hx/+Qp+gcv/rTCNxeOoH2S2s7"
    "MbPXM1Pp+MwLaOwU4tHXCiIHUopuCoqCojKMOqqoK1CtBAY+hb/zqYkum47gjQcLYMuLvHt/vMKLd5dO7PrTlpyV0JFlDACQRqXB"
    "yXABAMjxjgPwuricdp+KoAILoEOd2d/1HHxtD04g+iAEePruPNTPjezO+AMU1945Emb4RjF0s87N/A2NqXR0pcGRXYA4pevibAGQ"
    "OAGAojjAODmIooDf5vsQ6Hk77P+/6zqrol5/ALjvyVF0D0x0UfRV12a0788AYJqlwZHE4yfo6I3D45XjXBFIhOiaiRA7cpBIo708"
    "jb+FOPJ12P9/+dkm/PhCZXMZWzqDeOiFiVOzNQXHQzDPmxmbGVPn+LEFN3bwcZht5483D1pYF8fjAxo6eKxuFtDVx8UvEzAFAAQG"
    "P4dr/bUTyD13yDUXmfGnXyrj6nN7ZVx80yD25nEhghn6OZfMmLXMKgHjWBrc2CHg5EOCMXcBKJXjS8LK6wHJh75hDu98ocU7X+iw"
    "slGzRyMEx1EctTCAC4/z4ZRDAtBH8BwWVCkFgK6wjUK+9scmVXyeBx75bS7OO0nZKAtJorj4pkFs7ph4TfqyH4EIJgYATCKXBkeS"
    "TR1xerySDxCMcbu/gKTDvUuMePgtI2Q5vDsgywRL1+iwdI0OedkSbrzQg0tP8UIjkEnJQUryJXQP8op7AmTRDf/WlxDo/xAE4clH"
    "sy0Er9xfgIMWKI9dXHv3MD5d6Q8z7GNBRhf9MACIcWkwDQxO+bmmOAFAKBUYHwBYtTGIq2+X0dmjfBccGuXx68cteOQtAx683onD"
    "F4iTdgZGAgDZ14PA0DKIIysgjnwDyL5JGzDtswW89VAB5pQof86P/dOJl/4VZgoR0cJQ+fOZZ80ydY7WDYgcCGzZxseaZi+uJcFr"
    "GkWc9YsxdPZEd/zWfgHn/caKd77QquIGoJTu/AEofK1/hjj05aQBT0EArrvUgs+et6lS/qVf+3DrXx1hmfMNc28Ap81jAMBEaSqw"
    "XEHdDkFzlxAHAIh9ILC1S8I5143BO81TixLBlfdm4eE3DRErAimloOM5fELIzp+p5JQjDfj6lSL89horzEbly3dTSwAX3zQYtpBS"
    "b/9JUkd9MRcgTVOBQYWZgPmV0Y/7GnUDG7aEXpNZT1GQI2NWYWxTgT4/xUW/HMOYK1ZlxgS3P2UGIRTXnOULmwnY0VVJQBSRrFSU"
    "CvjLr3Jw1CL1lYor1/txwQ0D8PhomE6/s6AtPG7GrmMGAPHuCeiMLhX4+lIdXluqwyerwwe3TjxsFBefpsfJR0y/cOfuJzxo2ybH"
    "/Bn97kkLjt0/iJpxVqB5pSFyEFlWzq1gNgK3XG3FleeaIAjqDdbXPnDjmj8MI9zYBiH3UOjnXDyj1zEDgKjnBZSOp8VohJJgdY94"
    "bTOPn96fhZZtQoSRVSI+/MoFW54bt/7IiO+fGl0N/+pNIh7+Z2SLoihXwtlH+eFwEXy0Sod+hzJl/HStZicAaDVAqU1CV+/U92a1"
    "EJx0pAEnH2nAsQfrYDKoB1FZpvj9ww489EJ4jgE+ax8Yqm6Y8euYAcB05gYaZkP2bo1ZV+DdzxrxwKvqctB9QxS/uMeNh1/24cFb"
    "TDiwXl0J8k/ucEb8zA9P9eC+n+xOFebCty08fvWoGaubp663L8nf07LoHw4PHLY8DueeaMKJh+tx+AHTa0hyeWT88JYhfLTcN0kA"
    "1w7DvF/PiFJfFgRMshuglBzkTy8ZVCv/7tLcIeHUa8bwygfKo3jPv+vDlq1Tm/5XTFD+kOw7V8K//+TAzRe7wHPhrSB7sYQTDtqV"
    "sfj3ci18YcaF33O9FY3vz8Id11qnrfzb+0ScdGXfpMrPZ+0DU90fwPEGtoAZAMRubNh0OgOffV+PP744/bbToAhcc4cLv/yzMmqt"
    "dz+dOp24eH4Q9/5kcpJQnif4vwu9+PD+EZTb9gx01tuDePUOB/S7GQhvfqoPq/xXK6zdjyRPvOLEYd/rRcOW8EFXje1UGGtun1GV"
    "fswFSHItwA434LBJimO+beFx48OWmF7Xkrf84DjgvhumBhU5ArnI325U1sCz71wJHz80ggdfN6Gpk8dxBwZw2Sl77sAuL/Dh19oJ"
    "Zv9V508f+D5b5cP/3TeCtq3ipA1OhspfQJN3OFu0DAASnwlomCIO8PMHLHG5tiff8OOyM/WorZj8u084VItPV4ZXmt9cbYR9NkB9"
    "TkXfl2UCfnPp5NZC3zAHf3BPV+jwA/TguOg7Dzu6g7jlfgc++MI3RXNjFow1t4E3VbIFywAg1j0zhTvnBk4NAOFdgPv/aYhIlw0A"
    "Fx7nxVlH+rFtgMPS1Vp8ulYLlzey99awRZwSAK4+34Bvm0W88sGersBRiwRcf4kBNCDG7FkV5kyMNXh90dUdjLlk/OXpUTz6TxdE"
    "cWreBmP1reC0OWyxMgCIlxtQPmH8tBJykC3bOdzzvDnCdF2KZ34ziqP321VydMlJfri8BL+434z3lukjjASP/Hofuc2CM48NYMnb"
    "PgRFiqMXaXHxaaHaAo7XIlbE5hYjoBEoguKuHX9Tq7qS5nWNfjz3jhuvf+iGyxNhYeceBkPlL+I6R4EBABNwxrKIALCDHKS8aNcu"
    "+I93DRHSjBOVf4eYDRRLbnXisfc43P4Pbdgil1OO0KCmQtnrPeEwLU44TBt+TgAh0RGRUgrqzgIoD6J3ARoRB9YEsXyjdrcZfBKe"
    "f8eFi88wTzGpR8JrH3jw7NuuSYN7ezw3Qyn0pRdDk3MgW5wMABJTEiwqLAneHQC+WD91/vy68zxhlX93+fEZXuy3IB+X3+rEwMgu"
    "JV1Uz+MvN5liRw6iho7crwfZXgF020F8u4Fcfg9+/t2NWL4Re7XmjmBgRMYNl+05uOPj5V688J4b73zsVXapukLoZl0ETf6RKTTC"
    "nQEACwROQg5i0k++qxZaZVx7gQdKyEEOWcDjy+ey8bcXfGjfLuPkIzRRVwVORQ6iSAaKQdYfCtAw8YnBYpxAbKiZ9QWatu/5v+58"
    "dBRPvubESUcYIEoUn6zwo7tfofOhyYau+Dxobcczc58BQBIeoMLo8t7kIJef4sXazeEX7K2XumHSKycHyc814o5fmOLEfaCFIgeg"
    "uwyk4cCpxydTDktO2A+nvb4GQ3sVR/UOynjmLbcq+nJt8RnQFp/OinpYIRCSSw6iyY34ub3JQS463o87rnJCI+ypXt891I/vneBT"
    "SQ6S5HFhogDSvFDR7PR51iy8+706CDyNJqwA3lIPnf2nMO//FPSzL2DKzyyA1HADpNFhKCEH0e626f/4TB++uziAFz/UY1ObgCP3"
    "C+L7J3hVk4OQONOER1TVbjsgKTe/q42FuOroFjz6sbI0I9GXQJt/NIT8o0JzGZgwAEBKlQTPgTS6VhE5yN7cAKWFMm6+2INpjQyP"
    "K7ppAMJPmLi7h4KOqFfKM+cW45GPunZ2VO4duNvBF6ArOR/6ORexRcZcgEwIBKbfwNCdgcApr0H9PlJk3cEAFOIG2J0WjFK6ix2I"
    "+tkCYxZAppQE8/EgCATkYGinjqMbsLndixUNGhTnUhw2PwDD7pggq99HbHkhchBKyU5KsLDhhSgHhjJhAJBAF2C2InKQhjixBFPJ"
    "H5MUmCxTdHTLaGqX0NQuoqlNQnO7hM2dHALBXYSZORYZL90+igNrQu4MzekHceSre2a5g6iaJUUkPgk3J4AJA4CUEsJpQAyzQaMh"
    "B/HrQbZVAj3lgM8AaIKgejeIrQu0tBXg5bjMC2zfJqKpPaTgje0SWjokfLtZmpTjb3cZcXI491YrVi8ZQl42BS3pAGmvVZQFCBXt"
    "+EALt6G2PDLzEcQRUNGV8VN6GQBkQGuwFAEAdpCDWC3jlkJ/CcjGgwF5N9cgqAEJWgGnFdhWBez/GWB0R50J6OiW0NwmoqlDQlOb"
    "hM0dIYX3TzN76PYR/HuZFpec7AcxeICKRqCtTpmlUbkR4IDa8iDe/TIyp6Hobocmez5bZAwAUvhBGssgDX8FJeQghy0QFRXOEJ8R"
    "dM2RwKJPAJ1/ykBgV09oNw8puojNnTIatojwxTGGptlt9dCKBsBjAumdKh5CIdesBinpADCRJnxSwPB2AgwAGACkdiBQBTlIHUBa"
    "lBXOEJ8J2Hgw6AGfY+/++hf+q8PH32ixqV0Dj8+R0PvVa2WcsngvdKn9JuS+dM0D5N2WFqGgBduAOa0g1iHsGhQy/YGhTBgApNXA"
    "0IYOAeguBYIqgnYjhaAuC4g5RM7R3MXhtJusGHEmj9Ty+gs8yN67+pinQFUDaOkWwJEP4jWBav1Abh+g94XhDJRh1FF4/CTCvEAW"
    "CGR1AEh1chBb2LHaYVOBw+oLZ7ieXQNJn/vAkFTl3786gBsunKJiUecHbNtByzcDJZ1hlX+HVJeJClwABgAMADLECmjs0IBQ9cpL"
    "xV3HDDqS99p0GorHf+mM2fnq7QrcANkP2dfDFhgDgFTnBogMAB4/wWg0uze3Kx2Yb43dFJ8Ksxn7WK2KP/+HK10oL47d99eWKYsD"
    "iMwNYDGATIkDbPe4kC2oK5xB1q4g38mH+PHEO+rGg1s1WszPzcE+1hxUZ1tRb80Gz/F4qW0LXmnbougcR+0XxA9PjW3pca3iQGAH"
    "kHswW2QMANI/E/D1yHbUFZSreEtBwLarxuDwBSKuOcuDR95SDgKOYABf9PXhi76+qO6troLDk7+RYv7M5lcoTAUyC4C5AKlPDqJM"
    "qb/odIHOblV+4lnte7gAAPD7K9148Lox6LVy3O9rwVwO7z2chRyrPubntlooChW4NJKXpQIZAKS4EMEMCFZl5CDVa4GC7oifpbYu"
    "0Mr1Yf/fRcf78fkjI8oCaVHKPlU83n04G9YsHuB1cfmO2vLIg9aprwdUDrJFxgAAaR8IbNnGIyAS0PnLgYoGgJuowETjByo3Avt8"
    "PeVbshfL+N9fh3HV6Z4Y3wnFVefq8cHjWbCYuJ1dgfGQOkUVgZTVA7AYQHoAgDT2rWJyEFrRAMwKFc7Aawr11ptHQQu2jys+UVCS"
    "S3D31W6cfxzBPS9m4ZOvp7dTlhZxePx3Zhy8QKOaHCSugUBvJ2BmE36YBZARJcH8hMIZlG8GKhtCv0fxZhZWefHa/Vn44PEsHHWg"
    "EPWuv/zF7InKr5QcJCoLQGSBQGYBzLSS4PiRgyzaR4M3/5aNrb0SvlobxFdrRWzYLKKlS5rQHGQxAkct0uCExVp85xAtivK5yCzB"
    "ohuxtQAkhbUALBDIACANBoWkCjlIaRGPC0/mceHJu/5/35CMzh4JgQBFrpVDXYXK6+BiHwfQaoDKWSK2bGfkIAwAkAHkIPpiUF+3"
    "enKQWEgEchBbHgdb3jQ8P14bl8uuK4sMAIwchMUA0oQiLLIbsIMcJPYWQCC5BKFRSo1SN8DdzhYYA4DMCARuak8/lmBCOGXDQuJW"
    "EszcAAYAGcMSHAcmX9kf3TTfJLsBdWpSgUwYAKR7MVDc5gRQGvdxYSQOFkDlLHnCmLTw5CAMABgApDw5SDFAhOSkAgHIcY4DECE+"
    "cYA6OyMHYQCQMW6AXRE5SDIyAdO3AJJYEszIQRgApE89ACKSg3T0xuEVyPENBFJOC5DYZzBqy4KMHIQBwEwLBMa+HoCKcZ6nR0hc"
    "CoLqlNKEszgAA4B0GBSCZAUC5QAojTNPQDJTgSwOwAAAKU8OUpE0CwBA/OsB4tAaXJhDkW2WWSaAAQBmFjlIPL5fjndFYHwCgQsq"
    "RQXkIN2MHIQBADIiENiyjUcgiLQrCSZxYwcSGTkIA4CZ0xq8gxwkHl2B8b25cXIQxL4piFUEMgCYURWBcSkIinMMYAc3ACMHYQDA"
    "ZBouABCvkuAQOQjiWg8QezegXiFNOAsEMgBgtQBJdgNIHFqDtRrAXiwxAGAAgMwgB9EVKxoZjjQsCY4bOUh5EJRSUIrxfyf+QHSA"
    "ii62yMAYgVI+DiD6exSRg1gtNOaZAJLC5CCUUjR18vjfNzqsbBTQ3CWgb4iDx8ftVmlMpiQH0WTPZ4uMAUCKuwEjKyJ+bmM7j8MX"
    "iGlHDkI5AZAjX7fDCby/XIMVm7RYv0XAtn4BYx4CSknYSmMlIo5uYgDAACDVU4GlUBYI1MQeAHaQg5A42gGcbg8A8AeArzYI+Gyt"
    "Fms3a9DWzWNolCAoEZAYX4foWAXMuZAtMgYAjBxkUnIQGgAl8SnaGXYE8d5/dfhgOY+WrRx6h3l4fOEVPR4YJAf62AJjAJDqBKGz"
    "QuQgVEwOOYgYANFODwACAQmrN/jw5bogVjdQbNoioXcIkGUCgB//iZ+iT24C+NgCYwCQHp2Bsqct5clBZElGx1Y/Pl0dxIoNIjY0"
    "U3T0Uvj92GtXJynyZCXIvh5w+mK2yBgApHYgMBIA7CAHKS+S408OQiUMDAXw5doglq0Vsa5JRutWYNSNMOY7SeyuDjVBSALR0wUt"
    "AwAGACmfClQYB4g1APT2+9A6MIrPV0v4ZqOMpg6gb3iXAu2+o6eqok8S3ggVIkketsAYAGRKT4CAkw+JrnzX7QNWNgj4ZLUG61q0"
    "O6PvokRAiJi2ih5W+YkAY/290Jgr2OJiAJA57EBKSoIliaKhXcAnazRY1aBBc5eAnhEOPn/iou/JFq3tRKb8DADSCAC0OQBvAiS3"
    "KnKQ7QMEn67R4quNGjS0C+jq5eD0cmGDcOmo6MWFWairKkLdXBve/u8GbO1xKDpOV3wWW1QMANLNDaiE5Fw/ZVlscxeP02/Kxpbt"
    "PAZHOUgyYl48kwyxZhtRV1mImiob6ucWoabShvp5Rcgyh0qJt/U48PfnvlR0Lk3hyeC0uWxBMQBIMyvAVLoHAFBK9xgjvkPRl2/S"
    "pu2urtMJqKkoRO34rl5TWYi6qiKU2LKnPO6+xz8efx4KzP8StvszAEhHANCXjZNZUYBOjMCnm1SV56O+qgg1VTbsU12MansBqsoL"
    "VJ9na7cDL769WtliLTgBvC6fLSYGAOmbCSAgaaXzs4usqK0qRN3cItRW2lBTVYSaigJotbFZOvc/uVRx57p+1jlsITEASFcAKI17"
    "X04s/PR9aopRbS9EbZUN9fOKYTHp4vad23sdePbNVcp8/4JjwOkK2EJiAJCeQng9CGcEaHILVwx6DWoqbaitsqFurg21478XFWQl"
    "/FoeWPKZ0qcH3azz2SJiAJDuT9sMBBMHAPPsBTsDcvXzilBTYUPFnLyUeBQ9/WNY8urXyh5b3lFs92cAgAzoCSiFPNof8/OWFltD"
    "UfeqItRV2lA714ZqewE0mtR9vX97Rvnur599Hls8DADSX7R5h8M3ujrq43OtxlAevcqGuqodZnwRzEZdWj2HoRE3nntDme8v5B7O"
    "uv0YAGSG8KbKnflutQU+Pzz/YPz5ljMy4jn8dcln8PmVsR/pZrHdn7ECZ0xPQAkIp9mtEEi5LHn1a/zugf+k/TMYGnZjyWvKfH8+"
    "9zDwxtls4TALIDOEEA6awuND2QBej0D3G+H79SeRh579AsMODx68/ey0LRH++/NfwOtT1vGoZ5H/5AEApQgSAsU0NVQO7tzdmEwu"
    "hvKrdv6uyTkInsbbQMUxxce/+M5q+AMiHrvrPHBcehlwo04vnvznCmUL03oweGMpWzCT6JpK7oSgaheAAG51F+VnbyaK4iBT/X0g"
    "mhxVx73+n29x8Q0vQhSltLrfh575Am6vMooyXen32AJBbOjeCeCKJgbgSqlptBnbI2CDqf5eEK26Gvf/fNqIi659HsGglDa7/+Mv"
    "LVMGjNYD2e4/hchqN1sSBQBQUPe0ueeYKKTWLwiBgK5Q1XEff7UZ5/30GcU+dTLlsReXKd799bMZ138sLQAajQWg3gUIsBczLdKQ"
    "XJjq7wOnU5fz/nzlFpxx1ZOKlSsZ4vL48eiLXynb/bP3A29ibD8x3myjsQDALIBEg4AmG8b6e8EZylQd982GrTj1h09g1OlNyft6"
    "/KVlGHP6FOb9WeQ/Mn272hjA5Nb8FDEA4lJHPz/C3kxMQMACU91d4IzqdsFvG7tx0qWPYdjhSbnd/6Fnv1C2+2ctgGCpZosgkgQd"
    "iLsLAEDV3CXq62EvJkZCBCNMdXeCN89TdVxz2wBOuORRDAynztjsp/65QvnuP/si9vKVhAD8PWqzAL3qYwCEtqqbQ9nL3kyM24eN"
    "tb8Hb6lVdVxb1xCO/8Gj2NbjSPo9eH1BPPScwt3fUs92f8Xetkpdk9GqPgYgYYu6i2IWQMxBgNPBWHM7+Cx1I7C7ukdwwiWPonP7"
    "cFKvf8lrKxS7JFrm+yvXNW+32gFqW6LIAsiqLABJ5UUxUQoCGhirb4NgXaTquN4BJ47/waNo2tKflOsOBEU88JSyll/ePA+a7Pns"
    "ZSu2tntUxgB49RbAqBRsgbph7apLFJkoBQEBhnm/gpB7qKrjBkfcOOmyx7Bpc+Kts6dfXal499fNuoC9ZMUFd15ARek4ALgH0KA+"
    "CDjSNkoBVTak5GphbyiOjUSGqhsh5B2h6rgxpw+nXP4E1jVsT+ju/9enP1NIkmKHYN2PvWCl+6yrVW0GoB9oCETbDqzq28SxDewN"
    "xXkarqHyOmgKjlV1nNPtx6k/fALL13Qk5Dqff/Mb9A06FUb+Wc2/qk12bKPaKaqtUfMBUIq1qi7OuYm9oUSAQMXPoCk8UdVxHl8Q"
    "Z139FD77ujWu1yeKEv78j6WKd39NzgHspcYTADC1DnNTLzb5c3UA0AxKJfaWEiAG+9XQlpyr0jSXcN5Pn8H7Sxvidl0vvq1m92e+"
    "v9o2YMnVrG7DoOTzqAFAlMhSdVcYhDjWyN5UgkRf+j3o5lyucoeWcfENL+Lt/8beXRNFCX9+8lOF7Eizock5iL1EVRtsAwBZ3UEB"
    "1/+iBgDPYGMPKNpUXaTjG/amEii64tOgL/+RSreQ4oc3vYzX3l8X02t55V/rsL13FMry/qzjT60ER1apfc+bR0e7RqbFCUgBVW5A"
    "cPAz1Xx3TKYnWttJ0Nt/qvq4q295VTE3PyL2qMu497GPlO/+KlOaM978pxLEoS+hLl4UWXcjAwCVP1N1oeIoywYkAwQKvwND5XWq"
    "h43eePc7ilt1p5LX3v9W8e6vKzk/I8aeJ9T8H12vijoupLskou7ykT5gMOeMgfDXqia/ZP4dkjGAlDPZIQ4t2zl2XIl8sqwFoijh"
    "yIMqo979L7vxJTjGIrcjE10R9ParGQCoFN+21yB7O1SWAHuvCbod7mlZAKP9LW0UUBU2Dg4tA5VF9taSIJqcg2CsvgUgvKrj/vLk"
    "p/i/u96O6jvf+nA92rcOK4z8XwhCGBu9WrIdcWSFyoPwrbu/vS8mcwGILD+vlhwkOPg5e3NJEsG6P4zVtwFEHev706+txM9/94aq"
    "GA6lFHc/osz3J7oiaPIOZy9IpQQHlqom3JGBFxCrwSABWX6eqozsBXreYMHAZIJA9gIYa24HiFbVcS++sxpX3/IqZFlZuumdjzYq"
    "3/1nnct2f9XBPxn+7jfVRv8pvOIzMQMA79Dm7YSQT9W2BweHl7M3mEwQyKqDsfb3AG9APGjHKaW45+H/gdLQ77t+wuz+2nxo8o9i"
    "L0WliEPLQAMDag/7yOncPBjT0WCyjOfVXkWg5y32BpMNApZqmOruAngjoqEd9wd2xXL6Bp346Ktm/G3JZ7ji5n9i/kn3YXP7AAgJ"
    "lSjvCuzRMHn/80BUxiWYAP7u16I57HkVbEEKxWYzZSF3kIDo1VyJseZ3ELL3ZW8yySJ5tsLTeCuo6FLk1++QksJsVJXnY1NLr7L2"
    "XkoBQibs/uaFjzIAUF34swbezXeqM/9BfWN9QSvQ6o/tcNC+Pjel5Fm1N+HrfIbFApAaU4iM9feCCFmTKv2OH4Ds3NF7Bsbwxao2"
    "RcpPKQ2bfNSVnMOUX7XvT+Hf+lwUB+IppcqvejpwMEDvoZTK6uiLOhHs/y97o6kAAvqSSUeRkd127ahT9GTi2HOisapuX2YCBPre"
    "h+ztUjsDUJQouTNu48F9jsZOAC+ptgK2Pg8qutlbRQqNIgszhWiH8lLQqHascIdpS85hQ2NVihwcg3/ri9Ec+oJ7oKE3bgAwvjr+"
    "oDYlCMkDX9cz7M2m0iiyurtB9LPCgwAFVHttYXf/HOiKvsseuNoNs+tZ1Xl/SqkMirtUrwW1B4wNNLYQ4C31xQwfM8qwVBtFVnc3"
    "OMPsyS0BhSgw6e5ffAZ70CpFcrVCHFyKKNyv18cGGlrjDgAAIInkt9Ec52l9gE0RTrkpRPeEHUVGSGhXVwoCE3Z/wQKt7UT2kFUS"
    "fnpa74/SbSC/j2oNRHOQa7hhEwV9WfUN+nvhbXuIvWmk0hQi06SjyAhIRBDYkTXYWzTFZ4FwOvaAVYi39QHQKAbsUEqfdw03NCQM"
    "AABAor7rQalT7XHi8DL4+//H3nYqjiILM4WIILI7MCFrwBuhKzqZPVioifp/CDEaMh0KB3zkumi/N+rkbNDtcOuMhS5CcLL63uZv"
    "IeQcAk6Tzd58Cs0eEHIPh+hqBfX3TTTvSajAb3dTf1fNACZM+BXYoA8VMfIOeFvuU9XCvRsC3DA23PgFos/cTk+yC2vXgxDVb5vo"
    "imCe/wAIz8xEtc0hVAqA0CAoFUFlEQRSKHVH5fFKvNDvlFIQUIBKoag+kUOfCfWY7rbgCLCjSYdw8HU+A9nVFK7KDKC7FD5M0R8I"
    "b4Zpv8fBqew/mMl+v2v9ddHU+wOUrh7tbzxwOt8/7fIsvSF/JSW4iqhleJBckNyt0OQdwTrEwtA/UdkPKrpAg6OQAkOQfYOQ/X2g"
    "gQHQ4AioOAoqOgHJHZoWI3lDqSPZP/4TAGhw/EcCIO2m9DQ8+ds4iPBZ9aC+XtDAYBh3YIfPT8MG/4S8w8FpbZAlJyD5QOVg6JOE"
    "Y+85zHv2NN2hmuhjR8efLJITAt6BgaQCgN8z2KM1FRYTggPVBwX7IHu2QshdPKMZYmTJCznoAA0MQvb1gfr7x5XcGVJuORBSYNCE"
    "TSESshdADoxMCEqF3lN45QfRQjv7gtDf5QCo5A3dQ3AkdG+BEVDJHRohR7gZXSBEqQxvy18gja6N9hSPOAcbn53udcSkQDtgLPhU"
    "B5xPCHLVjzreBhp0QJNz4AxT+FHQwABkXy9oYBiQ3OOKLqfMdfKWWtDgKOhewyj37Pzbffc/AoJl3tQ0FXIgZLUERyAHhscBQRoH"
    "BGHGrAFf298hDn8ZJXigdazfeTYwJqYEAMAzENDorR8RjruCqKWhASC7t4BSOeMDR7LkhezvB/X1ApJrXOFpSk8hEiy1kCUvqG9b"
    "pKBOaPdXtavTcUAIuTpUDgCcJuMtA1/HUwgORNcfQ0H9VJKOCnjbe2NxLTFr0Qp4hwe1xoJeQsjpiHLogSwHoclekJETXWRvT8ic"
    "VlnimQoimOeBSj7IU4CAdvaF4PXF03lKgOwLuQtSAIQ3ZGQHoa/rOQR635vGYyKXOQeblsbqemL6hAOewbU6U34FISQqAgDZ1QjZ"
    "3wchZ1HGxARkyQvZ0w7I3rS+D948FyACJG8XyO5uCqeHpug0aGJpvcl+0KADEEwZYw1QKsO75a/T7IylT431N94Vy+uKg5ZV6bJs"
    "2jUEqIue1PIAGObelBEvX3K3g0oeZIpQ0YPg6FpA9oPwevCWBeA05vi4ILwRvMmeEay+ns33TSfgBwo0jvVh4VSjvlMEAABDbmWp"
    "RtCtIgS26HecGhhrbgNJ83xypgFAQmMQGQAAVHTD3XQ7ZPeWaVgP6AuK/kXe4S1bY319cUnMeoe3bJVFfCeaUuFdZQJNcG+4EZKn"
    "M70Xsb5INUc/EwCEDz27tK7w64Jrww3TUn5Q6pRFfCceyh83C2CHWAqrDyOE/4QAWkTftwpd2RXQFR6f3kFAXx+oOMoUW1FvQjY4"
    "vS2tXcBA3wfwdi4BoeJ0zP4ApdKxzv7mr+L2rOP9ICy2mtMIJW+TaZaBCXlHwGD/CQivRzoHBGlgGDQ4llL5/hRRexBNNog2D1wa"
    "v2Mq+eHd8gDEkZXT5QSUKaFnOvua3ovvU0+AWArqfshxeGraF6stgMH+EwjWhelf6hscBQ2MgKZhWjC2TUg6EG1uSPnT3FUSHWvh"
    "bX8ENDAUg2nLuMI50LAk/rCbIMm21d0CICYpDCF3MfTlV4LTWJEpqUIqugDJAyr5ACpmqm0fCuryRhDBlDENQ3JgBL6up1WP7570"
    "fBQ3Ovsb/pIYuyuBYrHVXkkoniCxSPJzRujnXAxN4QkZ10cQagYKAFKouUeW/YA03tiT8q4DBxANwGvAcTqA0wG8HoTTZlxhD6UU"
    "gb734d/6UkzqPCillFJyhXOg4enEOV4JFkth7VkE5BVCEJMID2coha7kfAh5h86IbrNJ24FlETs6/qgsARD3avmdxhIhHAABhOPH"
    "f+cBjh//mwBCBFCiAeG1M+YdBIe+hL/7DVDv1hidE0FKpHOdfc3vJjbykgQx59cczfPcvwCYYpdumw3drHOhyTuctZ0yiZ/iD34G"
    "//bXJzRITfPEToniVNdA4+eJD70mSUwFdQt5jn5EQPJiekO6YuhmnQNN/lFsGg2TmLlkgf6lCHS/CRroje25QQfkIDk6Wk6/tAUA"
    "IFQxqBW074CQ/WJ+ck02NNaDIOQeDCFrPhtOwUR17YY4uh7iyAoER1YB4ljsvwNYKUrSWZ7B5m4kLfmaApJVWPt3QshPEb9xOBBy"
    "DoJg3R9C9n7gNBa2wpkg3EQe0bEWomMNRMequHZuUkofHutv/BmSXn2RImIurDmHJ9yzsYwLTDa8ljdVgLcuhJC1EIKlmlkHM3mX"
    "dzZCGv0W4ug6SO52JCCh5JaofKmrv+kNpET5VQqJJW9eDRGEtwhQk9CHoC0KlZ7qbOB1heD0RaEBmrwuxG3P6cBxOhBmOaSHYged"
    "odSp7AeV/YDkDzEQ+Xoh+/sg+ftBfX0x9+cV+PubIOOssYHGltSpv0w5mW2w2My/IZT7ZaxShUyYJBWQgABk+sexgeCdakZ3z1AA"
    "2M0a4PmnCSGHsCXEJI2LhZYRiBeP9re0ISU7MFJbiKWg7nLC4U8E6glHmTBJ3q5Ph6hMfpnIqj4kmxIsHhLwDKzVcjlLIJCiaKnG"
    "mDBJ7K6PZ6iXnu4caVyGlO/BTCMxFtTtpyG4lYKeRVi5H5PUMvVlQsgbIuQ73H1NG5A2TdhpKJb86mrCcb8GyPcJgcCWH5Mk7vZB"
    "QvAClXH32EBDK9KOhSGNxZBbNVsjaG4GwRUERM+WI5MEqr6XgjwZDAb+6B1u3Ya0pWHJBMmpyLYI+nM4gu9R0GOYe8AkTma+RICl"
    "MiUvO0XfGxhpG01/HqYME7OtspCTdReC0ItYCpFJjBR/OSh5Web8r7j6tvQjo4jYMljMtspCTtIeSzhyDAWOJQRVbDkzUaDwmynI"
    "Uo7SpRIXWJppSj9jAGBvMeZXlwgcfyyA7xBgIQgWsuU+4/P1PkLRCELWUcgfiRL9NJndeQwAkPiWZJ4TqniOr6bAXBDMBaX5BMRA"
    "QQ2EjP9LiQEEZqYyaaHVLkqol4B4KR3/F9QLkAECtABokWS5WZLF1nQO4DFhwoQJEyZMmDBhwoQJEyZMmDBhwoQJEyZMmEwu/w8w"
    "WUehqt+t2wAAAABJRU5ErkJggg=="
)


try:
    _PAGE_ICON = base64.b64decode(LOGO_PNG_B64)
except Exception:
    _PAGE_ICON = "✏️"

def _page_config(icon) -> None:
    st.set_page_config(
        page_title="Kurşun Kalem Dijital Okul · Yapay Zekâ Destekli Eğitim Platformu",
        page_icon=icon,
        layout="wide",
        initial_sidebar_state="auto",  # telefonda kapalı gelir; "expanded" menüyü içeriğin üstüne açar
    )


try:
    _page_config(_PAGE_ICON)
except Exception:  # eski Streamlit resmi kabul etmezse kalem emojisi
    _page_config("✏️")

BRAND_NAME = "KURŞUN KALEM DİJİTAL OKUL"
# İletişim: kendi numaranı yazana kadar boş bırak; boşsa sitede telefon gösterilmez.
SUPPORT_PHONE = "0533 926 96 17"  # boş bırakılırsa sitede telefon ve WhatsApp gösterilmez
SUPPORT_EMAIL = "destek@kursunkalemdijitalokul.com.tr"


def _whatsapp_link(text: str = "Merhaba, Kurşun Kalem Dijital Okul hakkında bilgi almak istiyorum.") -> str:
    """Telefon numarasından WhatsApp bağlantısı (0 ile başlayan Türkiye numarası 90'a çevrilir)."""
    digits = "".join(ch for ch in SUPPORT_PHONE if ch.isdigit())
    if not digits:
        return ""
    if digits.startswith("0"):
        digits = "90" + digits[1:]
    elif not digits.startswith("90"):
        digits = "90" + digits
    return f"https://wa.me/{digits}?text={urllib.parse.quote(text)}"


def _support_phone_html() -> str:
    if not SUPPORT_PHONE:
        return ""
    digits = "".join(ch for ch in SUPPORT_PHONE if ch.isdigit() or ch == "+")
    return f'<a href="tel:{digits}">{html.escape(SUPPORT_PHONE)}</a>'


def _support_line_html() -> str:
    parts = [_support_phone_html(), f'<a href="mailto:{SUPPORT_EMAIL}">{SUPPORT_EMAIL}</a>' if SUPPORT_EMAIL else ""]
    parts = [p for p in parts if p]
    return ("Destek: " + " · ".join(parts)) if parts else ""
BRAND_SHORT = "Kurşun Kalem"
BRAND_TAGLINE = "2027 Hedefli Soru & Redaksiyon Fabrikası • Dijimentor • Veli & Kurum Dijital Okulu"
DEFAULT_MODEL = "gemini-2.5-flash"
FALLBACK_MODEL = "gemini-3.5-flash-lite"
STATE_FILE_PATH = Path(".kursun_kalem_ofis_2028_state.json")
STATE_BACKUP_PATH = Path(".kursun_kalem_ofis_2028_state.bak.json")
EXTERNAL_CSS_PATH = Path("assets/style.css")

GRADE_LEVELS_2027: List[str] = [
    "5. Sınıf",
    "6. Sınıf",
    "7. Sınıf",
    "8. Sınıf (LGS)",
    "9. Sınıf",
    "10. Sınıf",
    "11. Sınıf (YKS)",
    "12. Sınıf (YKS)",
]

# Logo: mavi rozet üzerine onay işareti çizen sarı kurşun kalem
EMBEDDED_LOGO_SVG = """<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 64 64" width="512" height="512">
  <rect x="3" y="3" width="58" height="58" rx="16" fill="#1D4ED8" stroke="#0F172A" stroke-width="3"/>
  <ellipse cx="32" cy="56" rx="10" ry="2" fill="#0F172A" opacity=".25"/>
  <g transform="rotate(-10 32 34)">
    <rect x="22.5" y="7" width="19" height="8" rx="3.5" fill="#F472B6" stroke="#0F172A" stroke-width="2.4"/>
    <rect x="22" y="14" width="20" height="5" fill="#CBD5E1" stroke="#0F172A" stroke-width="2.4"/>
    <rect x="22.5" y="19" width="19" height="23" fill="#FACC15" stroke="#0F172A" stroke-width="2.4"/>
    <rect x="29" y="20.2" width="6" height="20.6" fill="#FDE047" opacity=".8"/>
    <polygon points="22.5,42 41.5,42 32,55" fill="#FDE7B0" stroke="#0F172A" stroke-width="2.4" stroke-linejoin="round"/>
    <polygon points="29.6,51.7 34.4,51.7 32,55" fill="#0F172A"/>
    <path d="M25.6 27.2q2.2-2.8 4.4 0M34 27.2q2.2-2.8 4.4 0" stroke="#0F172A" stroke-width="1.9" fill="none" stroke-linecap="round"/>
    <circle cx="25.4" cy="31" r="1.7" fill="#FB7185" opacity=".75"/><circle cx="38.6" cy="31" r="1.7" fill="#FB7185" opacity=".75"/>
    <path d="M28.6 31.6q3.4 4 6.8 0z" fill="#FB7185" stroke="#0F172A" stroke-width="1.8" stroke-linejoin="round"/>
  </g>
  <path d="M41 27.5q7.5-2 9-12.5" stroke="#0F172A" stroke-width="4.6" fill="none" stroke-linecap="round"/>
  <path d="M41 27.5q7.5-2 9-12.5" stroke="#FDE047" stroke-width="2.2" fill="none" stroke-linecap="round"/>
  <circle cx="50" cy="13.4" r="2.6" fill="#FDE7B0" stroke="#0F172A" stroke-width="1.6"/>
</svg>"""

SCHOOL_BACKPACK_SVG = """<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 260 300" width="260" height="300">
  <defs>
    <linearGradient id="bagBody" x1="0%" y1="0%" x2="100%" y2="100%">
      <stop offset="0%" stop-color="#172c56"/>
      <stop offset="100%" stop-color="#0f172a"/>
    </linearGradient>
    <linearGradient id="bagPocket" x1="0%" y1="0%" x2="0%" y2="100%">
      <stop offset="0%" stop-color="#334155"/>
      <stop offset="100%" stop-color="#1e293b"/>
    </linearGradient>
  </defs>
  <path d="M 98 56 Q 130 20 162 56" fill="none" stroke="#0f172a" stroke-width="10" stroke-linecap="round"/>
  <path d="M 88 64 C 58 95, 54 165, 66 245" fill="none" stroke="#334155" stroke-width="15" stroke-linecap="round"/>
  <path d="M 172 64 C 202 95, 206 165, 194 245" fill="none" stroke="#334155" stroke-width="15" stroke-linecap="round"/>
  <rect x="64" y="56" width="132" height="205" rx="32" fill="url(#bagBody)" stroke="#0f172a" stroke-width="3"/>
  <path d="M 68 92 Q 130 114 192 92 L 192 78 Q 130 56 68 78 Z" fill="#d4af37" opacity="0.28"/>
  <rect x="82" y="138" width="96" height="96" rx="20" fill="url(#bagPocket)" stroke="#d4af37" stroke-width="2"/>
  <circle cx="130" cy="186" r="22" fill="#ffffff" stroke="#0f172a" stroke-width="2"/>
  <text x="130" y="184" text-anchor="middle" font-family="Inter, Arial, sans-serif" font-size="8.5" font-weight="800" fill="#0f172a">OFİS</text>
  <text x="130" y="196" text-anchor="middle" font-family="Inter, Arial, sans-serif" font-size="7.5" font-weight="700" fill="#475569">ÇANTASI</text>
  <rect x="72" y="242" width="116" height="18" rx="9" fill="#090d16"/>
</svg>"""

HERO_SHOWCASE_SVG = """<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 440 330" width="440" height="330">
  <defs>
    <linearGradient id="bgCardGrad" x1="0%" y1="0%" x2="100%" y2="100%">
      <stop offset="0%" stop-color="#EEF2FF"/>
      <stop offset="100%" stop-color="#E0E7FF"/>
    </linearGradient>
    <linearGradient id="navyBanner" x1="0%" y1="0%" x2="100%" y2="100%">
      <stop offset="0%" stop-color="#1E2952"/>
      <stop offset="100%" stop-color="#2563EB"/>
    </linearGradient>
    <linearGradient id="goldBadgeGrad" x1="0%" y1="0%" x2="100%" y2="100%">
      <stop offset="0%" stop-color="#FACC15"/>
      <stop offset="100%" stop-color="#D97706"/>
    </linearGradient>
    <linearGradient id="pencilWoodGrad" x1="0%" y1="0%" x2="100%" y2="100%">
      <stop offset="0%" stop-color="#FDE047"/>
      <stop offset="100%" stop-color="#EAB308"/>
    </linearGradient>
  </defs>

  <rect x="22" y="18" width="396" height="292" rx="24" fill="url(#bgCardGrad)" stroke="#C7D2FE" stroke-width="1.5"/>

  <rect x="44" y="42" width="214" height="244" rx="18" fill="#FFFFFF" stroke="#E2E8F0" stroke-width="1.5"/>
  <rect x="44" y="42" width="214" height="58" rx="18" fill="url(#navyBanner)"/>
  <rect x="44" y="76" width="214" height="24" fill="url(#navyBanner)"/>
  <text x="62" y="68" font-family="Inter, Arial, sans-serif" font-size="10.5" font-weight="800" fill="#FACC15" letter-spacing="1.2">KURŞUN KALEM • 2027</text>
  <text x="62" y="87" font-family="Inter, Arial, sans-serif" font-size="13" font-weight="800" fill="#FFFFFF">Ölçme &amp; Redaksiyon Ofisi</text>

  <rect x="60" y="114" width="182" height="42" rx="10" fill="#F8FAFC" stroke="#E2E8F0"/>
  <circle cx="79" cy="135" r="8" fill="#2563EB"/>
  <text x="94" y="132" font-family="Inter, Arial, sans-serif" font-size="10.5" font-weight="700" fill="#1E2952">Maarif Kazanım Uyumu</text>
  <text x="94" y="146" font-family="Inter, Arial, sans-serif" font-size="9.5" font-weight="600" fill="#64748B">LGS &amp; YKS 2027 Müfredatı</text>

  <rect x="60" y="164" width="182" height="42" rx="10" fill="#F8FAFC" stroke="#E2E8F0"/>
  <circle cx="79" cy="185" r="8" fill="#4F46E5"/>
  <text x="94" y="182" font-family="Inter, Arial, sans-serif" font-size="10.5" font-weight="700" fill="#1E2952">Çeldirici &amp; Kök Denetimi</text>
  <text x="94" y="196" font-family="Inter, Arial, sans-serif" font-size="9.5" font-weight="600" fill="#64748B">Çift Katmanlı Editör Kontrolü</text>

  <rect x="60" y="214" width="182" height="52" rx="10" fill="#EFF6FF" stroke="#BFDBFE"/>
  <text x="74" y="233" font-family="Inter, Arial, sans-serif" font-size="9.5" font-weight="700" fill="#1D4ED8">HEDEF NET &amp; İSABET İVMESİ</text>
  <rect x="74" y="243" width="152" height="8" rx="4" fill="#DBEAFE"/>
  <rect x="74" y="243" width="124" height="8" rx="4" fill="#2563EB"/>

  <rect x="276" y="42" width="120" height="114" rx="18" fill="#FFFFFF" stroke="#E2E8F0" stroke-width="1.5"/>
  <circle cx="336" cy="82" r="22" fill="url(#goldBadgeGrad)"/>
  <polygon points="336,68 340,77 350,78 342,85 345,95 336,90 327,95 330,85 322,78 332,77" fill="#1E2952"/>
  <text x="336" y="121" text-anchor="middle" font-family="Inter, Arial, sans-serif" font-size="11" font-weight="800" fill="#1E2952">2027 HEDEF</text>
  <text x="336" y="136" text-anchor="middle" font-family="Inter, Arial, sans-serif" font-size="9.5" font-weight="600" fill="#64748B">Dijimentor &amp; Röntgen</text>

  <rect x="276" y="170" width="120" height="116" rx="18" fill="#1E2952"/>
  <g transform="translate(336, 214) rotate(-32)">
    <rect x="-8" y="-34" width="16" height="52" rx="2" fill="url(#pencilWoodGrad)"/>
    <rect x="-8" y="-38" width="16" height="6" rx="1.5" fill="#F43F5E"/>
    <polygon points="-8,18 8,18 0,34" fill="#FDE68A"/>
    <polygon points="-2.5,28 2.5,28 0,34" fill="#0F172A"/>
  </g>
  <text x="336" y="266" text-anchor="middle" font-family="Inter, Arial, sans-serif" font-size="10" font-weight="800" fill="#FACC15" letter-spacing="0.8">KURŞUN KALEM</text>
  <text x="336" y="279" text-anchor="middle" font-family="Inter, Arial, sans-serif" font-size="8.5" font-weight="600" fill="#E2E8F0">Dijital Okul</text>
</svg>"""


def embed_html(markup: str, height: int) -> None:
    """HTML/script gömme: yeni Streamlit'te st.iframe, eskisinde components.html."""
    frame = getattr(st, "iframe", None)
    if frame is not None:
        frame(markup, height=max(1, int(height)))
    else:
        import streamlit.components.v1 as components

        components.html(markup, height=height, scrolling=True)


def tr_upper(text: str) -> str:
    """Türkçe büyük harf: i -> İ, ı -> I (CSS'in text-transform'u bunu bilmez)."""
    return str(text).replace("i", "İ").replace("ı", "I").upper()


def svg_to_data_uri(svg_str: str) -> str:
    encoded = base64.b64encode(svg_str.encode("utf-8")).decode("ascii")
    return f"data:image/svg+xml;base64,{encoded}"


def get_embedded_logo_png_bytes() -> Optional[bytes]:
    try:
        return base64.b64decode(LOGO_PNG_B64)
    except Exception:
        pass
    try:
        import cairosvg  # type: ignore

        png = cairosvg.svg2png(bytestring=EMBEDDED_LOGO_SVG.encode("utf-8"), scale=2.0)
        if png:
            return png
    except Exception:
        pass

    try:
        from PIL import Image, ImageDraw  # type: ignore

        size = 320
        img = Image.new("RGBA", (size, size), (255, 255, 255, 0))
        draw = ImageDraw.Draw(img)
        draw.rounded_rectangle([15, 15, size - 15, size - 15], radius=80, fill=(29, 78, 216, 255),
                               outline=(15, 23, 42, 255), width=15)
        draw.line([(70, 170), (115, 215), (185, 135)], fill=(253, 224, 71, 255), width=30, joint="curve")
        out = io.BytesIO()
        img.save(out, format="PNG")
        return out.getvalue()
    except Exception:
        return None


# Resmi tarihler: MEB 2027 Sınav Uygulama Takvimi (LGS) ve ÖSYM 2027 takvimi (YKS).
# Başlama saatleri henüz açıklanmadı; sayaç için tahmini saat kullanılıyor.
LGS_TARGET = datetime(2027, 6, 13, 9, 30, 0)
YKS_TARGET = datetime(2027, 6, 19, 10, 15, 0)
# Açılış sayfasındaki rakamlar: yalnızca gerçek ve doğrulanabilir değerler yaz.
# Boş bırakılırsa rakam yerine özellik maddeleri gösterilir.
LANDING_STATS: List[Tuple[str, str]] = []  # örn. [("1.250", "kayıtlı öğrenci")]
# Tanıtım sayfasındaki "Ekibimiz" bölümü: doldurulunca görünür, boşken hiç gösterilmez.
# örn. [{"ad": "Ayşe Yılmaz", "brans": "Matematik Öğretmeni", "deneyim": "12 yıl LGS hazırlık deneyimi"}]
# "Koçlarımızla Tanışın": doldurulunca görünür. "foto" isteğe bağlı (GitHub'a yüklenen resmin adresi); yoksa baş harfler gösterilir.
# örn. [{"ad": "Ayşe Yılmaz", "brans": "Matematik", "deneyim": "12 yıl LGS hazırlık deneyimi", "foto": ""}]
LANDING_TEAM: List[Dict[str, str]] = []
# Üst şeritteki gerçek rakamlar (değiştirmek için yalnızca sayıyı yazın)
TEACHER_COUNT = 50
# Kurucu mesajı: boş bırakılırsa bölüm görünmez
FOUNDER_NAME = "Kurşun Kalem Dijital Ofis"
FOUNDER_TITLE = "Kurucu Ekip"
# Paragraflar arasında boş satır (\n\n) bırakılır; son paragraf vurgulu gösterilir.
FOUNDER_MESSAGE = (
    "Her akşam evlerde aynı soru sorulur: “Bugün dersler nasıldı?” Cevap çoğu zaman tek kelimedir: “İyi.” "
    "Oysa o “iyi”nin arkasında bazen anlaşılmamış bir konu, söylenemeyen bir kaygı, "
    "karnede ortaya çıkacak bir boşluk saklıdır.\n\n"
    "Kurşun Kalem'i bu sessizliği bozmak için kurduk. Hiçbir çocuk “anlamadım” demekten çekindiği için geride kalmasın, "
    "hiçbir anne baba çocuğunun zorlandığını sınav sonucunda öğrenmesin istedik.\n\n"
    "Gecemizi gündüzümüze kattık, öğretmenlerimize ve öğrencilerimize ulaştık. Yapay zekâ yükü taşıyor; "
    "ama çocuğunuzu tanıyan, ona inanan ve son sözü söyleyen her zaman bir öğretmen.\n\n"
    "Her büyük hayal bir kurşun kalemle yazılmaya başlar. Çocuğunuzun hikâyesini birlikte yazalım."
)
# Veli / öğretmen yorumları: yalnızca GERÇEK ve yazılı izni alınmış yorumlar yazılır. Eklenen her yorum,
# kurucu mesajıyla aynı kutuda sırayla (9 saniyede bir) döner; liste boşken kutuda yalnızca kurucu mesajı durur.
# örn. [{"metin": "Kızımın hangi konuda zorlandığını ilk kez net gördüm.", "kisi": "Ayşe H.", "rol": "8. sınıf velisi"}]
LANDING_TESTIMONIALS: List[Dict[str, str]] = []
# "Öğretmenlerimiz anlatıyor": kendi öğretmenlerinizin GERÇEK cümleleri (izinleriyle). Kurucu kutusunda sırayla döner.
# örn. [{"metin": "Gece yarısı soru hazırlamak yerine öğrencimle konuşmaya vakit ayırıyorum.", "kisi": "Ayşe Y.", "rol": "Matematik Öğretmeni"}]
# İsim istemeyen öğretmenler için "kisi" boş bırakılır; kartta yalnızca "rol" görünür.
# Yayımlanan her cümlenin öğretmen tarafından yazılı onaylandığı (WhatsApp mesajı) saklanmalıdır.
TEACHER_VOICES: List[Dict[str, str]] = [
    {"metin": "Eskiden akşamlarım soru hazırlamakla geçerdi. Şimdi taslağı yapay zekâ hazırlıyor, ben kontrol edip onaylıyorum. "
              "Kalan vakti öğrencilerimle konuşmaya ayırıyorum.", "kisi": "", "rol": "Kurşun Kalem Öğretmeni"},
    {"metin": "Hangi öğrencimin hangi konuda takıldığını artık sınav sonucunu beklemeden, aynı hafta görüyorum. "
              "Müdahale etmek için geç kalmıyorum.", "kisi": "", "rol": "Kurşun Kalem Öğretmeni"},
    {"metin": "Velilerle konuşurken elimde artık ‘çalışıyor, çalışmıyor’ gibi genel ifadeler değil, kazanım kazanım somut bilgi var. "
              "Görüşmeler çok daha verimli geçiyor.", "kisi": "", "rol": "Kurşun Kalem Öğretmeni"},
    {"metin": "Sınıfımda ‘anlamadım’ demekten çekinen öğrenciler vardı. Animasyonlu derslerle konuyu kendi hızlarında "
              "tekrar edebiliyorlar, bu onlara cesaret veriyor.", "kisi": "", "rol": "Kurşun Kalem Öğretmeni"},
    {"metin": "Sorularımın son sözü bende. Yapay zekâ hızlı, ama öğrencime giden her soruyu ben onaylıyorum. "
              "Bu bana güven veriyor.", "kisi": "", "rol": "Kurşun Kalem Öğretmeni"},
]
# Taksit mesajı: iyzico anlaşmanızda taksit varsa yazın (örn. "Tüm paketlerde kredi kartına 6 taksit"); boşken görünmez.
INSTALLMENT_NOTE = ""

PAGES = [
    "Ana Sayfa",
    "Animasyonlu Ders",
    "Teneffüs",
    "Seviyem",
    "Koç Paneli",
    "Soru & Redaksiyon Fabrikası",
    "Öğrenci Portalı & Çözüm",
    "Dijimentor",
    "Veli Takip Paneli",
    "Öğrenci Röntgeni",
    "B2B Lisans & Kurum",
    "Paketler & Abonelik Vitrini",
    "Sınıflarım",
    "Profilim & Rozetler",
    "Fotoğrafla Çöz",
    "Soru Bankam",
    "Öğretmene Sor",
    "Soru Havuzu",
    "Ekip Raporu",
    "Kayıtlar",
    "Yanlış Müzesi",
]

# Hangi rol hangi sayfaları görür
ROLE_PAGES: Dict[str, List[str]] = {
    "ogrenci": [
        "Ana Sayfa", "Animasyonlu Ders", "Teneffüs", "Seviyem", "Soru & Redaksiyon Fabrikası", "Öğrenci Portalı & Çözüm", "Fotoğrafla Çöz", "Öğretmene Sor", "Dijimentor",
        "Öğrenci Röntgeni", "Yanlış Müzesi", "Paketler & Abonelik Vitrini", "Profilim & Rozetler",
    ],
    "veli": ["Ana Sayfa", "Veli Takip Paneli", "Öğrenci Röntgeni", "Yanlış Müzesi", "Paketler & Abonelik Vitrini", "Profilim & Rozetler"],
    "ogretmen": [
        "Ana Sayfa", "Soru & Redaksiyon Fabrikası", "Soru Bankam", "Animasyonlu Ders", "Sınıflarım", "Öğrenci Röntgeni",
        "Yanlış Müzesi", "B2B Lisans & Kurum", "Paketler & Abonelik Vitrini", "Profilim & Rozetler",
    ],
}

# Öğretmene Sor: öğrenci başına günlük soru hakkı ve bir öğretmenin aynı anda üstlenebileceği soru sayısı
HELP_DAILY_LIMIT = 5
HELP_MAX_CLAIMS = 3
# Ücretsiz haklar: her öğrenciye bir kerelik deneme hakkı + (istersen) her ay yenilenen hak.
# Her cevap ekibe para ödettiği için aylık ücretsiz hak varsayılan olarak kapalı.
HELP_FREE_TRIAL = 2
HELP_FREE_MONTHLY = 0
# Çözüm ekibine cevap başına ödenen ücret (₺); Ekip Raporu'ndaki ödeme listesi bununla hesaplanır.
HELP_SOLVER_PAY = 40
# Soru paketleri (fiyatlar KDV dahil). Hesap: cevap maliyeti 40 ₺; fiyattan %20 KDV ve ~%3,5 ödeme
# komisyonu düşünce soru başına net ~72 / 64 / 59 ₺ kalır.
HELP_PACKS: List[Dict[str, Any]] = [
    {"id": "SP5", "name": "5 Soru", "credits": 5, "price": 449, "note": "Denemek için"},
    {"id": "SP15", "name": "15 Soru", "credits": 15, "price": 1199, "note": "En çok tercih edilen"},
    {"id": "SP30", "name": "30 Soru", "credits": 30, "price": 2199, "note": "Sınav dönemi için"},
]
# Yıllık 100 soru paketi: açılış kampanyası 28 Şubat 2027'ye (dahil) kadar 1.996 ₺, sonra 3.200 ₺.
YILLIK_PAKET_KAMPANYA_BITIS = (2027, 2, 28)
YILLIK_PAKET_KAMPANYA_FIYAT = 1996
YILLIK_PAKET_NORMAL_FIYAT = 3200


def _yillik_paket() -> Dict[str, Any]:
    import datetime as _dt
    bugun = _dt.datetime.now(_dt.timezone(_dt.timedelta(hours=3))).date()   # Türkiye saati
    kampanya = bugun <= _dt.date(*YILLIK_PAKET_KAMPANYA_BITIS)
    return {"id": "SPY100", "name": "Yıllık Paket · 100 Soru", "credits": 100,
            "price": YILLIK_PAKET_KAMPANYA_FIYAT if kampanya else YILLIK_PAKET_NORMAL_FIYAT,
            "note": "Açılışa özel · 28 Şubat 2027'ye kadar" if kampanya else "Yıl boyu destek"}


HELP_PACKS.append(_yillik_paket())


def _team_emails(key: str) -> set:
    """Secrets'taki [ekip] bölümünden e-posta listesi (küçük harfli)."""
    try:
        raw = st.secrets.get("ekip", {}).get(key, [])
    except Exception:
        raw = []
    if isinstance(raw, str):
        raw = [x for x in re.split(r"[,\s]+", raw) if x]
    return {str(x).strip().lower() for x in raw if str(x).strip()}


def is_team_admin(user: Optional[Dict[str, Any]]) -> bool:
    return bool(user) and user["email"].lower() in _team_emails("yoneticiler")


# Yönetici listesindeki hesapların rolünün önüne yazılan ünvan (ör. "Kurucu / Öğretmen")
ADMIN_TITLE = "Kurucu"
# True iken yönetici (kurucu) hesaplarına tüm öğretmen rozetleri verilir
FOUNDER_ALL_BADGES = True


def role_label(user: Optional[Dict[str, Any]]) -> str:
    """Hesapta görünen rol: yöneticinin verdiği ünvan varsa o, yoksa kurucular için 'Kurucu / Öğretmen', diğerleri için rol."""
    if not user:
        return ""
    title = (user.get("title") or "").strip()  # USER her çizimde veritabanından tazelendiği için yeni ünvan hemen görünür
    if title:
        return title
    base = ROLE_LABELS.get(user.get("role"), user.get("role") or "")
    return f"{ADMIN_TITLE} / {base}" if is_team_admin(user) else base


def is_coach(user: Optional[Dict[str, Any]]) -> bool:
    """Koç öğretmenler: yalnızca öğretmen hesapları. Secrets [ekip] 'koclar' listesi; liste yoksa çözüm ekibi ve yöneticiler."""
    if not user or user.get("role") != "ogretmen":
        return False
    koclar = _team_emails("koclar")
    if koclar:
        return user["email"].lower() in koclar or is_team_admin(user)
    return is_solver(user)


def is_solver(user: Optional[Dict[str, Any]]) -> bool:
    return bool(user) and (user["email"].lower() in _team_emails("cozumculer") or is_team_admin(user))


# Kayıt olmadan denemek isteyenler için ücretsiz başlangıç kotası (iş kararı: değiştirebilirsin)
FREE_PLAN: Dict[str, Any] = {
    "name": "Ücretsiz Başlangıç",
    "segment": "Deneme",
    "badge": "Ücretsiz",
    "monthly_price": 0,
    "monthly_quota": 50,
    "coach_quota": 3,
    "total_count": 0,
}

PAGE_DESCRIPTIONS: Dict[str, Tuple[str, str]] = {
    "Ana Sayfa": (
        "Genel Bakış, 2027 Kademe Vitrini & Kişisel Akış",
        "Kademe seçimi, eksik kazanım öncelik sırası, 2027 LGS ve YKS geri sayımı ile genel özet.",
    ),
    "Soru & Redaksiyon Fabrikası": (
        "Maarif Modeli Soru & Kalite Stüdyosu",
        "5–12. sınıf müfredatı, kademeli zorluk serisi, çeldirici denetimi, soru havuzu ve DOCX çıktı.",
    ),
    "Öğrenci Portalı & Çözüm": (
        "İnteraktif Mini Deneme, Hata Defteri & Çözüm Rehberi",
        "Süre takipli mini deneme çözün, netinizi görün, yanlışları Hata Defteri'ne alın ve adımlı çözüm inceleyin.",
    ),
    "Dijimentor": (
        "Akıllı Sınav, Faz Planı & Performans Mentorluğu",
        "2027 sınav takvimine göre aşamalı kamp ve haftalık aksiyon planı üretin.",
    ),
    "Veli Takip Paneli": (
        "Veli Karne Özeti & Bilgilendirme Merkezi",
        "Haftalık değişim kartları, kazanım ivmesi ve hazır veli bilgilendirme mesajları.",
    ),
    "Öğrenci Röntgeni": (
        "Öğrenci Röntgeni & Akademik Check-Up",
        "Ödev ve deneme sonuçlarından kazanım bazlı başarı, sınıf karşılaştırması ve telafi önerisi.",
    ),
    "B2B Lisans & Kurum": (
        "Kurumsal Lisans, Zümre & Deneme Planlayıcı",
        "Koltuk/kota planlaması, zümre dağılımı, kurum içi deneme takvimi ve DOCX teklif çıktısı.",
    ),
    "Fotoğrafla Çöz": (
        "Fotoğrafla Çöz",
        "Kitaptaki ya da defterdeki sorunun fotoğrafını yükle; Dijimentor önce ipucu versin ya da adım adım çözsün.",
    ),
    "Öğretmene Sor": (
        "Ben Bilmem, Öğretmenim Bilir!",
        "Takıldığın sorunun fotoğrafını gönder; öğretmen ekibimiz adım adım çözümüyle cevaplasın.",
    ),
    "Soru Havuzu": (
        "Soru Havuzu",
        "Öğrencilerin gönderdiği sorular. Bir soruyu üstlenin, çözümünü yazın ya da fotoğrafını yükleyin.",
    ),
    "Kayıtlar": (
        "Kayıtlar",
        "Siteye kaydolan öğrenci, veli ve öğretmenler; son kayıtlar, arama ve CSV olarak indirme. Yalnızca yöneticiler görür.",
    ),
    "Ekip Raporu": (
        "Çözüm Ekibi Raporu",
        "Dönem bazında her öğretmenin cevapladığı soru sayısı, cevap süresi ve öğrenci memnuniyeti.",
    ),
    "Soru Bankam": (
        "Soru Bankam: Taslak → Onay → Ödev",
        "Yapay zekânın ürettiği sorular önce taslak olarak gelir. Siz düzeltip onaylarsınız; öğrenciye yalnızca onaylı soru gider.",
    ),
    "Sınıflarım": (
        "Sınıflarım, Ödevler & Sınıf Analizi",
        "Sınıf oluşturun, öğrencileri kodla davet edin, test atayın ve kazanım bazlı sınıf karşılaştırmasını görün.",
    ),
    "Seviyem": (
        "Seviyem & Koçum",
        "Konu konu seviyen (Temel / Orta / İleri), sana özel çalışma listesi ve koç öğretmeninin haftalık notları.",
    ),
    "Koç Paneli": (
        "Koç Paneli",
        "Öğrencilerinizin haftalık durumu ve konu seviyeleri; haftalık not yazın, seviyeye uygun ders ve video gönderin.",
    ),
    "Animasyonlu Ders": (
        "Animasyonlu Ders Anlatımı",
        "Konu sahne sahne anlatılır: satırlar kalemle yazılır, anlatım sesli okunur, ders mini bir soruyla biter.",
    ),
    "Yanlış Müzesi": (
        "Yanlış Müzesi",
        "Burada yanlışlar sergilenir, öğrenciler değil. Haftanın eseri, koleksiyon ve kendi yanlışını gönderme.",
    ),
    "Profilim & Rozetler": (
        "Profilim, Seri & Rozetler",
        "Günlük hedefini ayarla, serini ve rozetlerini gör, veli bağlantı kodunu paylaş.",
    ),
    "Teneffüs": ("Teneffüs Oyunları", "Konuyu oynayarak pekiştir, sonra derse dön."),
    "Paketler & Abonelik Vitrini": (
        "Abonelik Paketleri & Ofis Çantası",
        "Öğrenci, 2027 YKS, Veli ve Kurumsal paketleri çantanıza ekleyin, kotaları yönetin ve iyzico planını inceleyin.",
    ),
}

HERO_PILL_CHIPS: List[Dict[str, str]] = [
    {"label": "YKS 2027", "grade": "12. Sınıf (YKS)", "exam": "2027 TYT - AYT", "page": "Dijimentor"},
    {"label": "LGS 2027", "grade": "8. Sınıf (LGS)", "exam": "2027 LGS", "page": "Soru & Redaksiyon Fabrikası"},
    {"label": "11. Sınıf", "grade": "11. Sınıf (YKS)", "exam": "2027 TYT - AYT", "page": "Soru & Redaksiyon Fabrikası"},
    {"label": "10. Sınıf", "grade": "10. Sınıf", "exam": "2027 TYT - AYT", "page": "Soru & Redaksiyon Fabrikası"},
    {"label": "9. Sınıf", "grade": "9. Sınıf", "exam": "2027 TYT - AYT", "page": "Soru & Redaksiyon Fabrikası"},
    {"label": "7. Sınıf", "grade": "7. Sınıf", "exam": "5-7. Sınıf Akademik Gelişim", "page": "Soru & Redaksiyon Fabrikası"},
    {"label": "6. Sınıf", "grade": "6. Sınıf", "exam": "5-7. Sınıf Akademik Gelişim", "page": "Soru & Redaksiyon Fabrikası"},
    {"label": "5. Sınıf", "grade": "5. Sınıf", "exam": "5-7. Sınıf Akademik Gelişim", "page": "Soru & Redaksiyon Fabrikası"},
    {"label": "Veli & Kurum", "grade": "8. Sınıf (LGS)", "exam": "2027 LGS", "page": "Veli Takip Paneli"},
    {"label": "Zümre & B2B", "grade": "8. Sınıf (LGS)", "exam": "2027 LGS", "page": "B2B Lisans & Kurum"},
]

KADEME_VITRIN_KARTLARI: List[Dict[str, str]] = [
    {
        "tag": "5–7. SINIF • 2027",
        "cta": "5–7. Sınıf • Aç",
        "title": "Ortaokul & Maarif Temeli",
        "desc": "Kazanım odaklı sorular, okuma hızı ve düzenli çalışma alışkanlığı.",
        "accent": "#2563EB",
        "grade": "7. Sınıf",
        "exam": "5-7. Sınıf Akademik Gelişim",
        "target_page": "Soru & Redaksiyon Fabrikası",
    },
    {
        "tag": "2027 LGS",
        "cta": "2027 LGS • Aç",
        "title": "8. Sınıf LGS Hazırlık",
        "desc": "Sözel-sayısal muhakeme, çeldirici analizi ve net yükselten deneme akışı.",
        "accent": "#4F46E5",
        "grade": "8. Sınıf (LGS)",
        "exam": "2027 LGS",
        "target_page": "Soru & Redaksiyon Fabrikası",
    },
    {
        "tag": "2027 YKS",
        "cta": "2027 YKS • Aç",
        "title": "TYT & AYT Lise Kampı",
        "desc": "Süre yönetimi, paragraf-analitik denge ve derece hedefleyen mentorluk.",
        "accent": "#7C3AED",
        "grade": "12. Sınıf (YKS)",
        "exam": "2027 TYT - AYT",
        "target_page": "Dijimentor",
    },
    {
        "tag": "VELİ & KURUM • 2027",
        "cta": "Veli & Kurum • Aç",
        "title": "Veli Takip & B2B Ofis",
        "desc": "Haftalık çalışma-soru özeti, veli mesajları ve zümre kota yönetimi.",
        "accent": "#0284C7",
        "grade": "8. Sınıf (LGS)",
        "exam": "2027 LGS",
        "target_page": "Veli Takip Paneli",
    },
]

# Ana sayfadaki sınıf seçici: sekme -> o sekmedeki seçenekler (HERO_PILL_CHIPS etiketleri)
GRADE_GROUPS: Dict[str, List[str]] = {
    "Ortaokul": ["5. Sınıf", "6. Sınıf", "7. Sınıf", "LGS 2027"],
    "Lise": ["9. Sınıf", "10. Sınıf", "11. Sınıf", "YKS 2027"],
    "Veli & Kurum": ["Veli & Kurum", "Zümre & B2B"],
}
CHIP_BY_LABEL: Dict[str, Dict[str, str]] = {c["label"]: c for c in HERO_PILL_CHIPS}

# Sol menü: (başlık, [(sayfa adı, menüde görünen kısa ad, ikon), ...])
NAV_GROUPS: List[Tuple[Optional[str], List[Tuple[str, str, str]]]] = [
    (None, [("Ana Sayfa", "Ana Sayfa", ":material/home:")]),
    ("Modüller", [
        ("Animasyonlu Ders", "Animasyonlu Ders", ":material/smart_display:"),
        ("Teneffüs", "Teneffüs Oyunları", ":material/sports_esports:"),
        ("Seviyem", "Seviyem & Koçum", ":material/insights:"),
        ("Soru & Redaksiyon Fabrikası", "Soru & Redaksiyon", ":material/edit_note:"),
        ("Soru Bankam", "Soru Bankam", ":material/inventory_2:"),
        ("Öğrenci Portalı & Çözüm", "Öğrenci Portalı", ":material/quiz:"),
        ("Fotoğrafla Çöz", "Fotoğrafla Çöz", ":material/photo_camera:"),
        ("Öğretmene Sor", "Öğretmenim Bilir", ":material/contact_support:"),
        ("Dijimentor", "Dijimentor", ":material/event_note:"),
        ("Öğrenci Röntgeni", "Öğrenci Röntgeni", ":material/monitor_heart:"),
        ("Yanlış Müzesi", "Yanlış Müzesi", ":material/museum:"),
    ]),
    ("Okul & Veli", [
        ("Sınıflarım", "Sınıflarım", ":material/groups:"),
        ("Veli Takip Paneli", "Veli Takip Paneli", ":material/family_restroom:"),
        ("B2B Lisans & Kurum", "B2B Lisans & Kurum", ":material/apartment:"),
    ]),
    ("Çözüm Ekibi", [
        ("Koç Paneli", "Koç Paneli", ":material/school:"),
        ("Soru Havuzu", "Soru Havuzu", ":material/inbox:"),
    ]),
    ("Yönetim", [
        ("Kayıtlar", "Kayıtlar", ":material/group:"),
        ("Ekip Raporu", "Ekip Raporu", ":material/payments:"),
    ]),
    ("Hesap", [
        ("Profilim & Rozetler", "Profilim & Rozetler", ":material/military_tech:"),
        ("Paketler & Abonelik Vitrini", "Paketler", ":material/shopping_bag:"),
    ]),
]

# Ana sayfadaki modül kartları: (kısaltma, başlık, açıklama, hedef sayfa, arka plan, yazı rengi)
MODULE_CARDS: List[Tuple[str, str, str, str, str, str]] = [
    ("AD", "Animasyonlu Ders", "Konu sahne sahne, kalemle yazılarak ve sesli anlatılır; sonunda mini soru.", "Animasyonlu Ders", "#FEF9C3", "#A16207"),
    ("SR", "Soru & Redaksiyon", "Kazanım etiketli soru üretimi; yayın öncesi öğretmen kontrolü için düzenlenebilir.", "Soru & Redaksiyon Fabrikası", "#EFF6FF", "#1D4ED8"),
    ("DM", "Dijimentor", "Seviyene göre her hafta yenilenen kişisel çalışma planı.", "Dijimentor", "#F0FDF4", "#15803D"),
    ("MD", "Mini Deneme", "Süre takipli denemeler ve otomatik hata defteri.", "Öğrenci Portalı & Çözüm", "#FEF3C7", "#B45309"),
    ("FC", "Fotoğrafla Çöz", "Sorunun fotoğrafını çek, ipucu al ya da adım adım çözümünü gör.", "Fotoğrafla Çöz", "#ECFEFF", "#0E7490"),
    ("ÖR", "Öğrenci Röntgeni", "Konu konu güçlü ve zayıf yönlerin net haritası.", "Öğrenci Röntgeni", "#F5F3FF", "#6D28D9"),
    ("VT", "Veli Takip", "Haftalık özet, ilerleme ve veli mesajları tek yerde.", "Veli Takip Paneli", "#FFF1F2", "#BE123C"),
    ("YM", "Yanlış Müzesi", "Haftanın en öğretici yanlışı, doğrusu ve kuralıyla. Sen de yanlışını gönder.", "Yanlış Müzesi", "#FEF9C3", "#B45309"),
]


# ---------------- Yanlış Müzesi: başlangıç koleksiyonu ve görünüm ----------------
# (ders, sınıf, konu, yanlış, doğrusu, kural) — öğretmenlerin en sık karşılaştığı yanlışlar
MUSEUM_SEED: List[Tuple[str, str, str, str, str, str]] = [
    ("Matematik", "7-8. sınıf", "Üslü ifadeler", "−2² = 4", "−2² = −4",
     "Üs yalnızca hemen önündeki sayıya uygulanır. (−2)² = 4, ama −2² = −(2²) = −4."),
    ("Matematik", "5-6. sınıf", "Kesirler", "1/2 + 1/3 = 2/5", "1/2 + 1/3 = 5/6",
     "Paydalar eşitlenmeden paylar toplanmaz: 3/6 + 2/6 = 5/6."),
    ("Matematik", "8. sınıf", "Kareköklü ifadeler", "√9 + √16 = √25 = 5", "√9 + √16 = 3 + 4 = 7",
     "Kareköklerin toplamı, toplamın kareköküne eşit değildir: √a + √b ≠ √(a + b)."),
    ("Matematik", "8. sınıf", "Özdeşlikler", "(a + b)² = a² + b²", "(a + b)² = a² + 2ab + b²",
     "Ortadaki 2ab terimi unutulmaz. Örnek: (2 + 3)² = 25, ama 2² + 3² = 13."),
    ("Matematik", "Lise · TYT", "Yüzdeler", "%20 zam, sonra %20 indirim = ilk fiyat", "100 TL → 120 TL → 96 TL",
     "İndirim, zamlı fiyat üzerinden hesaplanır. %20 zam ve %20 indirim fiyatı %4 düşürür."),
    ("Matematik", "Lise · AYT", "Logaritma", "log(a + b) = log a + log b", "log(a · b) = log a + log b",
     "Logaritma çarpımı toplama çevirir, toplamı değil."),
    ("Türkçe", "5-8. sınıf", "Yazım", "Yalnış", "Yanlış",
     "Kelime \"yanılmak\" fiilinden gelir: yanıl-ış → yanlış. Müzemizin adında bile var."),
    ("Türkçe", "5-8. sınıf", "Yazım", "Herkez geldi.", "Herkes geldi.",
     "\"Herkes\" kelimesi \"her\" ve \"kes\" (kişi) sözcüklerinden gelir; z ile değil s ile yazılır."),
    ("Türkçe", "5-8. sınıf", "Bağlaç \"de\"", "Bende geleceğim.", "Ben de geleceğim.",
     "Bağlaç olan de/da ayrı yazılır. Cümleden çıkarınca anlam bozulmuyorsa (Ben geleceğim.) bağlaçtır."),
    ("Fen Bilimleri", "6-7. sınıf", "Kütle ve ağırlık", "Ay'da kütlem azalır.", "Ay'da ağırlığım azalır, kütlem değişmez.",
     "Kütle madde miktarıdır, her yerde aynıdır. Ağırlık kütle çekim kuvvetine bağlıdır ve Ay'da daha azdır."),
    ("Fen Bilimleri", "8. sınıf", "Mevsimler", "Yazın Dünya Güneş'e yakın olduğu için hava sıcaktır.",
     "Mevsimler, Dünya'nın eksen eğikliği yüzünden oluşur.",
     "Kuzey Yarım Küre'de yazın güneş ışınları daha dik gelir. Dünya Güneş'e en uzak konumuna temmuz başında ulaşır."),
    ("İnkılap Tarihi", "8. sınıf", "Önemli tarihler", "Cumhuriyet 23 Nisan 1920'de ilan edildi.",
     "23 Nisan 1920'de TBMM açıldı; Cumhuriyet 29 Ekim 1923'te ilan edildi.",
     "Önce meclis açıldı, Cumhuriyet üç buçuk yıl sonra ilan edildi."),
    ("İngilizce", "5-8. sınıf", "Geniş zaman", "She go to school.", "She goes to school.",
     "Geniş zamanda he, she ve it ile fiile -s ya da -es eklenir."),
    ("İngilizce", "5-12. sınıf", "Fiiller", "I am agree.", "I agree.",
     "\"Agree\" zaten bir fiildir; önüne \"am\" gelmez."),
    ("Fizik", "Lise · TYT", "Serbest düşme", "Ağır cisimler daha hızlı düşer.",
     "Hava direnci yoksa bütün cisimler aynı ivmeyle düşer.",
     "Yer çekimi ivmesi cismin kütlesine bağlı değildir. Günlük hayattaki fark hava direncinden gelir."),
]
MUSEUM_SUBJECTS = ["Matematik", "Türkçe", "Fen Bilimleri", "İnkılap Tarihi", "İngilizce", "Din Kültürü",
                   "Fizik", "Kimya", "Biyoloji", "Edebiyat", "Tarih", "Coğrafya", "Diğer"]
MUSEUM_GRADES = ["5. sınıf", "6. sınıf", "7. sınıf", "8. sınıf (LGS)", "9. sınıf", "10. sınıf", "11. sınıf",
                 "12. sınıf (YKS)", "Mezun"]
YM_CSS = """
.ym-hero{background:#FACC15;border-radius:22px;padding:22px 24px;margin:.2rem 0 .8rem;color:#0F172A}
.ym-hero .ym-kick{display:inline-block;background:#0F172A;color:#FACC15;font-weight:800;font-size:.75rem;letter-spacing:.05em;padding:5px 11px;border-radius:999px}
.ym-hero h3{margin:.55rem 0 .2rem;font-size:1.35rem;color:#0F172A}
.ym-hero .ym-sub{color:#422006;margin:0 0 .9rem;font-size:.95rem}
.ym-eser{background:#fff;border-radius:18px;padding:18px 20px;box-shadow:0 5px 0 #0F172A;position:relative}
.ym-ust{display:flex;justify-content:space-between;gap:8px;flex-wrap:wrap;font-size:.8rem;font-weight:700;margin-bottom:.6rem}
.ym-ust .no{color:#B45309}.ym-ust .ders{color:#1D4ED8;background:#EFF6FF;padding:2px 10px;border-radius:999px}
.ym-satir{display:flex;align-items:baseline;gap:12px;margin:.25rem 0;flex-wrap:wrap}
.ym-satir small{width:64px;flex:none;font-weight:800;font-size:.8rem}
.ym-y small{color:#B91C1C}.ym-d small{color:#15803D}
.ym-y b{text-decoration:line-through;text-decoration-color:#DC2626;text-decoration-thickness:3px;color:#334155}
.ym-d b{color:#1D4ED8}
.ym-big .ym-satir b{font-size:1.7rem;line-height:1.2}
.ym-kural{border-top:1px dashed #E2E8F0;margin-top:.7rem;padding-top:.6rem;color:#475569;font-size:.92rem}
.ym-damga{position:absolute;right:16px;bottom:14px;border:3px solid #15803D;color:#15803D;font-weight:800;font-size:.72rem;padding:4px 8px;border-radius:7px;transform:rotate(-8deg)}
.ym-oy{color:#422006;font-size:.88rem;margin:.6rem 0 0}
.ym-kart{background:#fff;border:1.5px solid #E2E8F0;border-radius:16px;padding:14px 16px;box-shadow:0 3px 0 #E2E8F0;margin-bottom:.35rem}
.ym-kart .ym-satir b{font-size:1rem}
.ym-kart details{border-top:1px dashed #E2E8F0;margin-top:.5rem;padding-top:.4rem}
.ym-kart summary{cursor:pointer;font-weight:700;font-size:.88rem;color:#0F172A}
.ym-kart details p{margin:.3rem 0 0;color:#475569;font-size:.9rem}
.ym-yeni{background:#DCFCE7;color:#15803D;border-radius:999px;padding:1px 8px;font-size:.72rem;margin-left:6px}
.ym-durum{display:inline-block;border-radius:999px;padding:2px 10px;font-size:.78rem;font-weight:700}
.ym-durum.bekliyor{background:#FEF3C7;color:#B45309}.ym-durum.sergide{background:#DCFCE7;color:#15803D}.ym-durum.reddedildi{background:#F1F5F9;color:#475569}
html[data-theme=dark] .ym-eser,html[data-theme=dark] .ym-kart{background:#1B2640;border-color:#2B3A5C;box-shadow:none}
html[data-theme=dark] .ym-y b{color:#CBD5E1}html[data-theme=dark] .ym-d b{color:#93C5FD}
html[data-theme=dark] .ym-kural,html[data-theme=dark] .ym-kart details p{color:#CBD5E1}
html[data-theme=dark] .ym-kart summary{color:#F1F5F9}
"""

# Modül kartlarındaki çizgi ikonlar (kısaltma -> SVG içi)
_SVG = '<svg aria-hidden="true" width="26" height="26" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">{}</svg>'
MODULE_ICONS: Dict[str, str] = {
    "AD": _SVG.format('<rect x="2" y="4" width="20" height="14" rx="3"/><path d="M10 8.5v5l4-2.5z"/><path d="M8 21h8"/>'),
    "SR": _SVG.format('<path d="M17 3l4 4L8 20H4v-4L17 3z"/><path d="M14 6l4 4"/>'),
    "DM": _SVG.format('<rect x="3" y="4" width="18" height="17" rx="3"/><path d="M3 9h18M8 2v4M16 2v4M8 14l2 2 4-4"/>'),
    "MD": _SVG.format('<circle cx="12" cy="13" r="8"/><path d="M12 9v4l2.5 2.5M9 2h6"/>'),
    "ÖR": _SVG.format('<path d="M3 12h4l3-8 4 16 3-8h4"/>'),
    "VT": _SVG.format('<circle cx="9" cy="8" r="3"/><circle cx="17" cy="10" r="2.5"/><path d="M3 20c0-3 3-5 6-5s6 2 6 5M15 20c0-2 1.5-3.5 4-3.5"/>'),
    "FC": _SVG.format('<path d="M4 8h3l2-3h6l2 3h3a1 1 0 0 1 1 1v10a1 1 0 0 1-1 1H4a1 1 0 0 1-1-1V9a1 1 0 0 1 1-1z"/><circle cx="12" cy="13.5" r="3.5"/>'),
    "SE": _SVG.format('<path d="M12 3c1 3.5 5 5.5 5 10a5 5 0 0 1-10 0c0-2.5 1.5-4 2.5-5 .3 1.8 1.2 2.8 2.5 3.2C11.5 8.5 11 6 12 3z"/>'),
    "SO": _SVG.format('<rect x="3" y="4" width="18" height="12" rx="2"/><path d="M7 20h10M12 16v4M7 9h6M7 12h4"/>'),
    "YM": _SVG.format('<path d="M3 10l9-6 9 6"/><path d="M5 10v8M9.5 10v8M14.5 10v8M19 10v8M3 21h18"/>'),
}

# Eğlenceli tema açık/kapalı (False yaparsan sade görünüme döner)
FUN_THEME = True

# ==============================================================================
# 5–12. SINIF TAM MÜFREDAT MOTORU (MAARİF MODELİ, LGS & YKS)
# ==============================================================================
_MIDDLE_COMMON: Dict[str, Dict[str, List[str]]] = {
    "Türkçe": {
        "Okuma ve Anlama": [
            "Bağlamdan yararlanarak sözcük ve söz öbeklerinin anlamını tahmin etme",
            "Metindeki ana düşünce, yardımcı düşünceler ve başlık ilişkisini kurma",
            "Sözel mantık, tablo/grafik yorumlama ve muhakeme gerektiren metinleri çözümleme",
            "Metinler arası karşılaştırma yapma ve çıkarımda bulunma",
        ],
        "Dil Bilgisi ve Yazım": [
            "Sözcük türleri, fiilimsiler ve cümle ögeleri işlevini belirleme",
            "Yazım kuralları ve noktalama işaretlerinin anlamı belirlemedeki işlevi",
            "Cümlede anlam ilişkileri ve anlatım akıcılığını denetleme",
        ],
    },
    "Matematik": {
        "Sayılar ve İşlemler": [
            "Doğal sayılar, tam sayılar, kesirler ve ondalık gösterimlerle çok adımlı işlemler",
            "Çarpanlar ve katlar, EBOB-EKOK problem modellemeleri",
            "Üslü ve kareköklü ifadelerde akıl yürütme, tahmin ve cebirsel ifadeler",
        ],
        "Geometri ve Veri Analizi": [
            "Doğrular, açılar, çokgenler, üçgenler ve geometrik cisimler",
            "Veri toplama, grafik yorumlama, olasılık ve merkezi eğilim ölçüleri",
        ],
    },
    "Fen Bilimleri": {
        "Fiziksel Süreçler ve Kuvvet": [
            "Kuvvet, hareket, basınç, iş-enerji ve basit makineler",
            "Mevsimlerin oluşumu, ışık, ses ve elektrik enerjisi uygulamaları",
        ],
        "Madde, Doğa ve Canlılar": [
            "Maddenin yapısı, karışımlar, kimyasal tepkimeler ve asit-baz kavramları",
            "Hücre, sistemler, DNA-genetik kod, kalıtım ve ekoloji/sürdürülebilirlik",
        ],
    },
    "Sosyal Bilgiler / İnkılap Tarihi": {
        "Tarih ve Kültür": [
            "Birey, toplum, kültür ve miras; Millî Mücadele ve Atatürk İlkeleri",
            "Cumhuriyet kazanımları, çağdaş gelişmeler ve tarihsel kanıt okuma",
        ],
        "İnsan, Yer ve Çevre": [
            "Harita okuryazarlığı, nüfus, ekonomik faaliyetler ve çevre bilinci",
            "Haklar, sorumluluklar, demokratik süreçler ve küresel bağlantılar",
        ],
    },
    "İngilizce": {
        "Reading & Comprehension": [
            "Contextual vocabulary, inference and main idea in short texts",
            "Everyday communication, invitations, preferences and plans",
        ],
        "Language & Reasoning": [
            "Tenses, modals, comparatives and cohesive connectors in context",
            "Table/chart interpretation and situational dialogue completion",
        ],
    },
}

_HIGH_COMMON: Dict[str, Dict[str, List[str]]] = {
    "Türk Dili ve Edebiyatı": {
        "Anlama ve Yorumlama": [
            "Nitelikli metinlerde yapı, bakış açısı, anlatım biçimleri ve anlam çözümlemesi",
            "Dönem/zihniyet ilişkisi, edebi sanatlar ve metinler arası etkileşim",
        ],
        "Dil Bilgisi ve Yazım": [
            "Sözcükte ve cümlede anlam, paragraf kurgusu ve çeldirici analizi",
            "Ses bilgisi, yazım kuralları, noktalama işaretleri ve anlatım bozukluğu",
        ],
    },
    "Matematik": {
        "Temel Kavramlar ve Cebir": [
            "Temel kavramlar, bölünebilme, rasyonel/üslü/köklü ifadeler ve mutlak değer",
            "Denklemler, eşitsizlikler, oran-orantı, problemler ve fonksiyonlar",
        ],
        "Analitik, Geometri ve İleri Konular": [
            "Üçgenler, çokgenler, çember-daire, katı cisimler ve analitik geometri",
            "Polinomlar, logaritma, diziler, trigonometri, limit, türev ve integral",
        ],
    },
    "Fizik": {
        "Mekanik ve Hareket": [
            "Fizik bilimine giriş, hareket, Newton hareket yasaları, iş-güç-enerji",
            "İtme-momentum, tork-denge, basit makineler, kaldırma kuvveti ve basınç",
        ],
        "Elektrik, Manyetizma ve Dalgalar": [
            "Elektrostatik, elektrik akımı, manyetizma, elektromanyetik indüksiyon",
            "Dalgalar, optik, çembersel hareket, harmonik hareket ve modern fizik",
        ],
    },
    "Kimya": {
        "Madde ve Tepkimeler": [
            "Kimya bilimi, atom ve periyodik sistem, kimyasal türler arası etkileşimler",
            "Maddenin halleri, mol kavramı, kimyasal hesaplamalar ve tepkime hızı/denge",
        ],
        "Çözeltiler ve Enerji": [
            "Karışımlar, asitler-bazlar-tuzlar, kimya ve enerji, elektrokimya ve organik kimya",
        ],
    },
    "Biyoloji": {
        "Canlıların Temelleri ve Sistemler": [
            "Yaşam bilimi biyoloji, hücre zarından madde geçişi, canlıların sınıflandırılması",
            "Hücre bölünmeleri, kalıtım, ekosistem ekolojisi ve insan fizyolojisi sistemleri",
        ],
        "Genden Proteine ve Enerji": [
            "Nükleik asitler, protein sentezi, fotosentez ve hücresel solunum",
        ],
    },
    "Tarih": {
        "Tarihsel Süreç ve İnkılap": [
            "Tarih ve zaman, insanlığın ilk dönemleri, İslam tarihi ve Türk-İslam devletleri",
            "Osmanlı kurumları ve diplomasi, Kurtuluş Savaşı ve Atatürk İlke ve İnkılapları",
        ],
    },
    "Coğrafya": {
        "Doğal ve Beşeri Sistemler": [
            "Doğa ve insan, coğrafi koordinat ve iklim bilgisi, iç-dış kuvvetler",
            "Nüfus, yerleşme, ekonomik faaliyetler, bölgeler ve küresel çevre sorunları",
        ],
    },
}

FULL_CURRICULUM_2027: Dict[str, Dict[str, Dict[str, List[str]]]] = {
    "5. Sınıf": _MIDDLE_COMMON,
    "6. Sınıf": _MIDDLE_COMMON,
    "7. Sınıf": _MIDDLE_COMMON,
    "8. Sınıf (LGS)": {
        "Türkçe": {
            "Okuma ve Muhakeme": [
                "T.8.1.9. Sözel mantık ve muhakeme gerektiren metinleri analiz etme",
                "Metindeki ana düşünce, çıkarım ve başlık/görsel ilişkisini kurma",
                "Metinler arası karşılaştırma yapma ve yargı/kanıt türlerini ayırt etme",
            ],
            "Dil Bilgisi ve Yazım": [
                "Fiilimsiler (isim-fiil, sıfat-fiil, zarf-fiil) ve cümle ögeleri",
                "Yazım kuralları ve noktalama işaretlerinin anlamı belirlemedeki işlevi",
            ],
        },
        "Matematik": {
            "Sayılar ve Cebir": [
                "Çarpanlar ve katlar, EBOB-EKOK problem modellemeleri",
                "Üslü ve kareköklü ifadelerde akıl yürütme, tahmin ve işlemler",
                "Cebirsel ifadeler, özdeşlikler ve birinci dereceden denklemler",
            ],
            "Geometri, Olasılık ve Veri": [
                "Üçgenler, kenarortay/açıortay/yükseklik, eşlik-benzerlik ve dönüşüm geometrisi",
                "Olasılık ve istatistiksel veri analizi / grafik dönüştürme",
            ],
        },
        "Fen Bilimleri": {
            "2027 LGS Fen Kazanımları": [
                "Mevsimlerin oluşumu ve iklim/hava hareketleri",
                "DNA, genetik kod, mutasyon, modifikasyon, adaptasyon ve biyoteknoloji",
                "Basınç (katı, sıvı, gaz) ve madde-endüstri uygulamaları",
                "Basit makineler, enerji dönüşümleri, elektrik yükleri ve elektrik enerjisi",
            ],
        },
        "T.C. İnkılap Tarihi ve Atatürkçülük": {
            "Millî Mücadele ve Çağdaş Türkiye": [
                "Bir Kahraman Doğuyor ve Millî Uyanış: Bağımsızlık Yolunda Atılan Adımlar",
                "Millî Bir Destan: Ya İstiklal Ya Ölüm ve Atatürkçülük/Çağdaşlaşan Türkiye",
                "Demokratikleşme çabaları ve Atatürk'ten Sonraki Dış Politika",
            ],
        },
        "İngilizce": {
            "2027 LGS İngilizce Temaları": [
                "Friendship, Teen Life, In the Kitchen, On the Phone, The Internet",
                "Tourism, Chores, Science, Natural Forces & Reading Comprehension",
            ],
        },
    },
    "9. Sınıf": _HIGH_COMMON,
    "10. Sınıf": _HIGH_COMMON,
    "11. Sınıf (YKS)": _HIGH_COMMON,
    "12. Sınıf (YKS)": _HIGH_COMMON,
}


def get_branches_for_grade_2027(grade: str) -> List[str]:
    g_map = FULL_CURRICULUM_2027.get(grade)
    if g_map:
        return list(g_map.keys())
    return list(_MIDDLE_COMMON.keys())


def get_areas_for_grade_branch_2027(grade: str, branch: str) -> List[str]:
    g_map = FULL_CURRICULUM_2027.get(grade, {})
    if branch in g_map:
        return list(g_map[branch].keys())
    for other_g in FULL_CURRICULUM_2027.values():
        if branch in other_g:
            return list(other_g[branch].keys())
    return ["Genel Kazanımlar"]


def get_outcomes_for_2027(grade: str, branch: str, area: str) -> List[str]:
    g_map = FULL_CURRICULUM_2027.get(grade, {})
    if branch in g_map and area in g_map[branch]:
        return list(g_map[branch][area])
    for other_g in FULL_CURRICULUM_2027.values():
        if branch in other_g and area in other_g[branch]:
            return list(other_g[branch][area])
    return ["Kazanım odaklı beceri ve muhakeme sorusu üretimi"]



ONCELIKLI_EKSIK_SIRASI: List[Dict[str, str]] = [
    {
        "priority": "1. ÖNCELİK • %46 İSABET",
        "pct": 46,
        "topic": "T.8.1.9. Sözel mantık ve muhakeme gerektiren metinleri analiz etme",
        "branch": "Türkçe",
        "grade": "8. Sınıf (LGS)",
        "action": "Tablo/şema kurma ve telafi sorusu",
    },
    {
        "priority": "2. ÖNCELİK • %52 İSABET",
        "pct": 52,
        "topic": "Çarpanlar ve katlar, EBOB-EKOK problem modellemeleri",
        "branch": "Matematik",
        "grade": "8. Sınıf (LGS)",
        "action": "Yeni nesil kurgu & çeldirici analizi",
    },
    {
        "priority": "3. ÖNCELİK • DİKKAT",
        "topic": "Yazım kuralları ve noktalama işaretlerinin anlamı belirlemedeki işlevi",
        "branch": "Türkçe",
        "grade": "8. Sınıf (LGS)",
        "action": "Olumsuz soru kökü hız antrenmanı",
    },
]

DIJIMENTOR_PRESETS: Dict[str, Dict[str, Any]] = {
    "2027 LGS Derece & Net İvmesi": {
        "exam": "2027 LGS",
        "hours": 20,
        "goal": "Fen liseleri ve nitelikli Anadolu liseleri bandı (470+ puan ve 82+ net hedefi)",
        "focus": "Deneme Net Artırma & Zaman Yönetimi",
        "weak": "Sözel mantık ve muhakeme metinleri, cebirsel ifadeler ve çarpanlar-katlar yeni nesil problemleri, süre baskısı altında çeldirici ayıklama",
        "status": "Orta-üst seviye; Türkçe ve Matematikte son 15 soruda süre baskısı yaşıyor ve deneme analizini haftalık sistematik yapamıyor",
        "branch": "Türkçe",
        "grade": "8. Sınıf (LGS)",
        "topic": "T.8.1.9. Sözel mantık ve muhakeme gerektiren metinleri analiz etme",
    },
    "2027 YKS TYT-AYT Disiplin Rutini": {
        "exam": "2027 TYT - AYT",
        "hours": 30,
        "goal": "TYT 98+ net ve AYT alanında ilk 15 bin derece hedefi",
        "focus": "Haftalık Dengeli Çalışma Programı",
        "weak": "TYT Türkçe paragraf süresi ve anlam-yorum çeldiricileri, problem kurma hızı, AYT konu tekrar gecikmeleri ve deneme tempo dalgalanması",
        "status": "Düzenli çalışma alışkanlığı var ancak TYT süresini verimli bölme ve hafta sonu deneme analizlerini puan/net aksiyonuna çevirme konusunda gelişime açık",
        "branch": "Türk Dili ve Edebiyatı",
        "grade": "12. Sınıf (YKS)",
        "topic": "Nitelikli metinlerde yapı, bakış açısı, anlatım biçimleri ve anlam çözümlemesi",
    },
    "Dikkat & Çeldirici Tuzağı Temizliği": {
        "exam": "2027 LGS",
        "hours": 16,
        "goal": "Dikkat ve okuma kaynaklı net kayıplarını %70 azaltmak ve istikrarlı net artışı sağlamak",
        "focus": "Dikkat ve Çeldirici Tuzağı Azaltma",
        "weak": "Soru kökündeki 'ulaşılamaz / çıkarılamaz / değildir' ifadelerini kaçırma, öncül atlama ve çeldirici şıklara erken yönelme",
        "status": "Konu bilgisi yeterli olmasına rağmen hızlı okuma ve aceleci işaretleme nedeniyle bildiği sorularda hata yapıyor",
        "branch": "Türkçe",
        "grade": "8. Sınıf (LGS)",
        "topic": "Yazım kuralları ve noktalama işaretlerinin anlamı belirlemedeki işlevi",
    },
}

SUBSCRIPTION_TIERS: List[Dict[str, Any]] = [
    {
        "id": "ogrenci_temel",
        "segment": "Öğrenci",
        "name": "2027 LGS Başlangıç Dijital",
        "monthly_price": 1990,
        "monthly_quota": 400,
        "coach_quota": 30,
        "badge": "Temel",
        "desc": "5–8. sınıf öğrencileri için kazanım tekrarları, çeldirici farkındalığı ve adımlı çözüm desteği.",
        "features": [
            "Aylık 400 Maarif Modeli & LGS soru üretimi",
            "Öğrenci Portalı mini deneme ve ipucu/çözüm asistanı",
            "2027 LGS canlı geri sayım ve haftalık hedef takibi",
            "Çeldirici analizli standart DOCX test çıktısı",
            "Hata defteri ve kazanım özeti",
            "Mobil & masaüstü uyumlu kesintisiz çalışma arayüzü",
        ],
    },
    {
        "id": "ogrenci_pro",
        "segment": "Öğrenci",
        "name": "2027 LGS Hedef Pro",
        "monthly_price": 3290,
        "monthly_quota": 1500,
        "coach_quota": 90,
        "badge": "En Çok Tercih Edilen",
        "desc": "Yeni nesil muhakeme soruları, otomatik redaksiyon, Dijimentor planı ve veli raporu.",
        "features": [
            "Aylık 1.500 yapay zekâ soru ve redaksiyon hakkı",
            "Otomatik redaktör ile çeldirici ve soru kökü denetimi",
            "Dijimentor haftalık akıllı çalışma ve tempo programı",
            "Veli Takip Paneli canlı bildirim ve özet erişimi",
            "Soru köküne uygun başlıklandırılmış DOCX test çıktısı",
            "Yanlış soruları otomatik Hata Defteri'ne aktarma",
        ],
    },
    {
        "id": "ogrenci_elit",
        "segment": "Öğrenci",
        "name": "2027 LGS Tam Donanım Elit",
        "monthly_price": 4890,
        "monthly_quota": 3500,
        "coach_quota": 200,
        "badge": "Kapsamlı",
        "desc": "Yüksek soru üretim kotası, yoğun kalite denetimi, çeldirici raporu ve özel mentorluk senaryoları.",
        "features": [
            "Aylık 3.500 soru üretimi + düzenlenebilir taslaklar",
            "Dijimentor günlük deneme analizi & çeldirici tuzağı raporu",
            "Veli Takip Paneli + haftalık veli bilgilendirme merkezi",
            "Özel kurum/öğrenci başlıklı düzenlenebilir DOCX testler",
            "Zayıf kazanımlardan anında telafi testi üretimi",
            "Süre yönetimi ve dikkat kaybı azaltma protokolü",
        ],
    },
    {
        "id": "ogrenci_kamp",
        "segment": "Öğrenci",
        "name": "2027 LGS Final & Deneme Kampı",
        "monthly_price": 5690,
        "monthly_quota": 5000,
        "coach_quota": 260,
        "badge": "Kamp",
        "desc": "Sınava hazırlık maratonunda yüksek hacimli deneme üretimi, hız antrenmanı ve net ivme planı.",
        "features": [
            "Aylık 5.000 yeni nesil deneme ve kazanım sorusu",
            "Yoğun süre yönetimi ve son tur hızlandırma planları",
            "Dijimentor haftalık net artırma ve kritik kazanım takibi",
            "Ayrıntılı doğru/yanlış/net tablosu ve hata analizi",
            "Baskıya hazır DOCX deneme ve çalışma fasikülleri",
            "Veliye haftalık kamp ilerleme raporu paylaşımı",
        ],
    },
    {
        "id": "yks_sayisal",
        "segment": "YKS",
        "name": "2027 YKS MF (Sayısal) Akademi",
        "monthly_price": 3690,
        "monthly_quota": 1800,
        "coach_quota": 110,
        "badge": "TYT + AYT",
        "desc": "TYT ve AYT Matematik, Fizik, Kimya, Biyoloji ve Türkçe odaklı ileri hazırlık paketi.",
        "features": [
            "Aylık 1.800 TYT & AYT kazanım ve analitik soru üretimi",
            "Dijimentor net artırma, süre bölümü ve tekrar döngüsü",
            "Adımlı çözüm asistanı ile mantık ve işlem adımı analizi",
            "Konu bazlı zorluk kademeli test ve deneme üretimi",
            "Düzenlenebilir DOCX soru ve çözüm çıktısı",
            "Haftalık çalışma kapasitesi (%45/%30/%25) optimizasyonu",
        ],
    },
    {
        "id": "yks_ea_sozel",
        "segment": "YKS",
        "name": "2027 YKS EA & Sözel Atölye",
        "monthly_price": 3490,
        "monthly_quota": 1800,
        "coach_quota": 110,
        "badge": "TYT + AYT",
        "desc": "Türk Dili ve Edebiyatı, Tarih, Coğrafya, Matematik ve paragraf yorum-analiz paketi.",
        "features": [
            "Aylık 1.800 paragraf, edebiyat ve sosyal bilimler sorusu",
            "Çeldirici şık ayıklama ve metin analizi redaksiyonu",
            "Dijimentor okuma hızı ve deneme stratejisi mentorluğu",
            "Mini deneme modülü ile anlık net ve doğruluk hesabı",
            "Düzenlenebilir DOCX çalışma kağıdı ve test çıktısı",
            "Eksik kazanım odaklı haftalık tekrar planı",
        ],
    },
    {
        "id": "yks_vip",
        "segment": "YKS",
        "name": "2027 YKS Derece VIP",
        "monthly_price": 5490,
        "monthly_quota": 4500,
        "coach_quota": 280,
        "badge": "VIP",
        "desc": "Derece hedefleyen öğrenciler için yüksek soru kotası, derin analiz ve özel mentorluk.",
        "features": [
            "Aylık 4.500 soru üretimi ve kalite redaksiyonu",
            "Dijimentor hedef derece simülasyonu ve haftalık rapor",
            "Zor (LGS/ÖSYM) seviye muhakeme ve çeldirici setleri",
            "Yanlış sorulardan kişiye özel pekiştirme akışı",
            "Kurumsal standartta DOCX test ve plan çıktıları",
            "Öncelikli kapsam ve yoğun deneme hazırlık desteği",
        ],
    },
    {
        "id": "yks_tyt_sprint",
        "segment": "YKS",
        "name": "2027 TYT Hız & Paragraf Sprinti",
        "monthly_price": 3190,
        "monthly_quota": 1400,
        "coach_quota": 90,
        "badge": "TYT Odaklı",
        "desc": "TYT Türkçe ve temel matematikte okuma hızı, dikkat ve süre baskısını aşmaya yönelik paket.",
        "features": [
            "Aylık 1.400 TYT paragraf ve akıl yürütme sorusu",
            "Dikkat ve çeldirici tuzağı azaltma mentorluk planı",
            "İnteraktif mini deneme ile hız ve net takibi",
            "Zorluk seviyeli (Kolay–Zor) kademeli soru setleri",
            "DOCX formatında pratik test ve değerlendirme çıktısı",
            "Haftalık tempo ve dikkat KPI kontrol listesi",
        ],
    },
    {
        "id": "veli_aile",
        "segment": "Veli",
        "name": "Aile Takip & Rehberlik",
        "monthly_price": 2190,
        "monthly_quota": 600,
        "coach_quota": 60,
        "badge": "Veli Odaklı",
        "desc": "Öğrencinin çalışma düzenini, deneme ivmesini ve eksik kazanımlarını şeffaf izleyin.",
        "features": [
            "Veli Takip Paneli haftalık performans ve net özeti",
            "4 kategorili Veli Bilgilendirme & Otomatik Mesaj Merkezi",
            "WhatsApp, SMS ve E-posta için hazır veli mesaj şablonları",
            "Dijimentor çalışma disiplini ve motivasyon planı",
            "Aylık 600 soru üretimi ve 1 öğrenci profili dahil",
            "Veli mesajlarını ve raporları DOCX olarak indirme",
        ],
    },
    {
        "id": "veli_coklu",
        "segment": "Veli",
        "name": "Çoklu Kardeş Aile Paketi",
        "monthly_price": 3690,
        "monthly_quota": 2200,
        "coach_quota": 130,
        "badge": "2 Öğrenci",
        "desc": "İki kardeş için ayrı sınıf/sınav seviyelerinde takip, soru üretimi ve Dijimentor desteği.",
        "features": [
            "2 ayrı öğrenci profili (5–12. sınıf / 2027 LGS & YKS)",
            "Aylık 2.200 ortak soru üretim ve redaksiyon kotası",
            "Veli Takip Paneli karşılaştırmalı gelişim görünümü",
            "Otomatik veli bilgilendirme mesajları ve duyuru akışı",
            "İki kademe için ayrı DOCX test ve plan çıktısı",
            "Aile bütçesinde avantajlı çoklu paket kotası",
        ],
    },
    {
        "id": "veli_rehber_plus",
        "segment": "Veli",
        "name": "Aile Rehberlik & Deneme Plus",
        "monthly_price": 4390,
        "monthly_quota": 3000,
        "coach_quota": 160,
        "badge": "Plus",
        "desc": "Sınav yılındaki öğrencinin deneme, kazanım ve çalışma disiplini takibini üst düzeye taşıyan paket.",
        "features": [
            "Aylık 3.000 soru üretimi + otomatik redaksiyon",
            "Dijimentor haftalık çalışma ve sınav kaygısı desteği",
            "Veli Takip Paneli ders ve kazanım bazlı grafikler",
            "Düzenli veli bilgilendirme şablonları ve DOCX dışa aktarım",
            "Eksik kazanım telafi takibi ve özet bildirimleri",
            "Yüksek mentorluk kotası ile kesintisiz planlama",
        ],
    },
    {
        "id": "b2b_ogretmen",
        "segment": "Kurum / B2B",
        "name": "Öğretmen & Zümre Stüdyosu",
        "monthly_price": 7900,
        "monthly_quota": 6000,
        "coach_quota": 220,
        "badge": "Zümre",
        "desc": "Branş öğretmenleri ve zümre başkanları için kazanım testi, redaksiyon ve zümre üretim aracı.",
        "features": [
            "Aylık 6.000 soru üretimi + otomatik redaksiyon denetimi",
            "Türkiye Yüzyılı Maarif Modeli kazanım ve tema uyumu",
            "Kurum başlıklı düzenlenebilir DOCX sınav ve test çıktısı",
            "5 öğretmen/editör koltuğu ve zümre paylaşım akışı",
            "Çeldirici kalitesi ve dil/yazım doğruluğu kontrolü",
            "Hızlı kazanım tarama ve ölçme-değerlendirme setleri",
        ],
    },
    {
        "id": "b2b_kurs",
        "segment": "Kurum / B2B",
        "name": "Etüt Merkezi & Kurs Paketi",
        "monthly_price": 19900,
        "monthly_quota": 18000,
        "coach_quota": 600,
        "badge": "Kurumsal",
        "desc": "Kurs merkezleri ve butik okullar için ölçeklenebilir soru fabrikası, portal ve zümre yönetimi.",
        "features": [
            "Aylık 18.000 soru üretimi ve toplu test hazırlama",
            "Öğrenci Portalı, Dijimentor ve Veli Paneli kurumsal erişimi",
            "Zümre soru kotası dağıtımı ve kurum içi raporlama",
            "Kurum logolu/başlıklı DOCX sınav ve özet çıktıları",
            "25 öğretmen + 250 öğrenci hesabı kapasitesi",
            "Veli bilgilendirme şablonları ile kurumsal iletişim",
        ],
    },
    {
        "id": "b2b_kampus",
        "segment": "Kurum / B2B",
        "name": "Okul & Kampüs Lisansı",
        "monthly_price": 39900,
        "monthly_quota": 50000,
        "coach_quota": 1500,
        "badge": "Kampüs",
        "desc": "Tüm kademelerde standart ölçme-değerlendirme, zümre havuzu ve akıllı mentorluk altyapısı.",
        "features": [
            "Aylık 50.000 soru üretimi + öncelikli redaksiyon",
            "Tüm modüllerde kurumsal yetkilendirme ve takip",
            "Branş zümreleri arası otomatik kota ve deneme planı",
            "İdareci ve zümre performans/kapasite raporları",
            "Sınırsız DOCX test/teklif çıktısı ve kurumsal şablon",
            "Kampüs geneli standart sınav ve kazanım uyumu",
        ],
    },
    {
        "id": "b2b_ozel",
        "segment": "Kurum / B2B",
        "name": "Kurumsal Zincir & Yayınevi",
        "monthly_price": 74900,
        "monthly_quota": 140000,
        "coach_quota": 3500,
        "badge": "Enterprise",
        "desc": "Çok şubeli eğitim kurumları ve içerik ekipleri için yüksek kapasite ve özel editörlük.",
        "features": [
            "Aylık 140.000 yüksek hacimli soru üretim kotası",
            "Çok şubeli kampüs ve zümre kapasite yönetimi",
            "Sıkı redaksiyon, çeldirici ve kazanım kalite standardı",
            "Kurumsal teklif, özet ve sınav DOCX otomasyonu",
            "Yüksek hacimli Dijimentor mentorluk ve analiz kotası",
            "Kurumsal onboarding ve özel yapılandırma desteği",
        ],
    },
    {
        "id": "b2b_yayinevi_pro",
        "segment": "Kurum / B2B",
        "name": "Akademik İçerik & Soru Bankası Pro",
        "monthly_price": 98900,
        "monthly_quota": 220000,
        "coach_quota": 5000,
        "badge": "Ultra B2B",
        "desc": "Yayınevleri ve büyük eğitim grupları için tam kapasiteli soru fabrikası ve ölçme stüdyosu.",
        "features": [
            "Aylık 220.000 soru üretim ve redaksiyon kapasitesi",
            "Tüm sınıf kademeleri ve sınav türlerinde çoklu üretim",
            "Gelişmiş zümre dağılımı ve kurumsal raporlama",
            "5.000 Dijimentor plan kotası ile geniş mentorluk ağı",
            "Standartlaştırılmış DOCX kitapçık ve rapor çıktıları",
            "Kurumsal ölçekte kesintisiz içerik üretim altyapısı",
        ],
    },
]

PARENT_MESSAGE_TOPICS: Dict[str, Dict[str, Any]] = {
    "1. Akademik İlerleme ve Başarı Takibi": {
        "subtopics": [
            "Haftalık Soru ve Net Özeti",
            "Türkiye Yüzyılı Maarif Modeli Kazanım Analizi",
            "Deneme Sınavı ve 2027 LGS Değerlendirmesi",
        ],
        "templates": {
            "Haftalık Soru ve Net Özeti": (
                "Sayın {parent_name},\n\n"
                "Kurşun Kalem Dijital Okul platformunda öğrencimiz {student_name} ({grade}) "
                "bu hafta toplam {weekly_solved} soru çözmüştür. "
                "{correct_count} doğru, {wrong_count} yanlış ve {blank_count} boş ile "
                "%{accuracy} başarı oranı elde edilmiştir.\n\n"
                "Güçlü Kazanım: {strong_topic}\n"
                "Pekiştirilmesi Önerilen Alan: {weak_topic}\n\n"
                "Kurşun Kalem Dijital Okul"
            ),
            "Türkiye Yüzyılı Maarif Modeli Kazanım Analizi": (
                "Sayın {parent_name},\n\n"
                "Öğrencimiz {student_name}'in Türkiye Yüzyılı Maarif Modeli beceri temelli kazanım tablosu güncellenmiştir. "
                "'{strong_topic}' alanında güçlü bir ilerleme kaydedilirken, '{weak_topic}' kazanımında "
                "ek pekiştirme testleri tanımlanmıştır.\n\n"
                "Kurşun Kalem Dijital Okul"
            ),
            "Deneme Sınavı ve 2027 LGS Değerlendirmesi": (
                "Sayın {parent_name},\n\n"
                "Öğrencimiz {student_name}'in son deneme performansında doğruluk oranı %{accuracy} seviyesindedir. "
                "Bir sonraki deneme oturumumuz {next_exam_date} tarihinde '{next_exam_name}' adıyla yapılacaktır.\n\n"
                "Kurşun Kalem Dijital Okul"
            ),
        },
    },
    "2. Çalışma Disiplini ve Dijimentor Takibi": {
        "subtopics": [
            "Dijimentor Çalışma Planı Uyumu",
            "Aktif Kullanım ve Düzenlilik",
            "Eksik Telafi Uyarıları",
        ],
        "templates": {
            "Dijimentor Çalışma Planı Uyumu": (
                "Sayın {parent_name},\n\n"
                "Öğrencimiz {student_name}, haftalık Dijimentor çalışma planının %{mentor_completion} "
                "kısmını tamamlamıştır. Düzenli çalışma temposu net artışını desteklemektedir.\n\n"
                "Kurşun Kalem Dijital Okul"
            ),
            "Aktif Kullanım ve Düzenlilik": (
                "Sayın {parent_name},\n\n"
                "{student_name} bu hafta platformda düzenli soru ve mini test çözümü gerçekleştirmiştir. "
                "Günlük kısa tekrar rutinlerinin sürdürülmesi önerilmektedir.\n\n"
                "Kurşun Kalem Dijital Okul"
            ),
            "Eksik Telafi Uyarıları": (
                "Sayın {parent_name},\n\n"
                "Öğrencimiz {student_name}'in '{weak_topic}' kazanımındaki telafi görevlerinin tamamlanması "
                "konu bütünlüğü açısından önem taşımaktadır.\n\n"
                "Kurşun Kalem Dijital Okul"
            ),
        },
    },
    "3. Sınav, Ödev ve Takvim Duyuruları": {
        "subtopics": [
            "Yaklaşan Sınav ve Deneme Takvimi",
            "Ödev ve Etkinlik Bilgilendirmesi",
            "Özel Dönem Bilgilendirmeleri",
        ],
        "templates": {
            "Yaklaşan Sınav ve Deneme Takvimi": (
                "Sayın {parent_name},\n\n"
                "{next_exam_date} tarihinde '{next_exam_name}' sınav oturumu yapılacaktır. "
                "Öğrencimiz {student_name}'in sınav saatinden 15 dakika önce hazır bulunmasını rica ederiz.\n\n"
                "Kurşun Kalem Dijital Okul"
            ),
            "Ödev ve Etkinlik Bilgilendirmesi": (
                "Sayın {parent_name},\n\n"
                "Öğrencimiz {student_name} için '{weak_topic}' ve '{strong_topic}' odaklı "
                "haftalık çalışma görevi tanımlanmıştır.\n\n"
                "Kurşun Kalem Dijital Okul"
            ),
            "Özel Dönem Bilgilendirmeleri": (
                "Sayın {parent_name},\n\n"
                "Kurşun Kalem Dijital Okul 2027 kamp ve kazanım tekrar programları aktif edilmiştir. "
                "Detaylara panel üzerinden ulaşabilirsiniz.\n\n"
                "Kurşun Kalem Dijital Okul"
            ),
        },
    },
    "4. Abonelik, Paket ve Kurumsal İşlemler": {
        "subtopics": [
            "Ofis Çantası & Paket Durumu",
            "Ödeme ve Fatura Bilgilendirmesi",
            "Destek ve Veli-Öğretmen İletişimi",
        ],
        "templates": {
            "Ofis Çantası & Paket Durumu": (
                "Sayın {parent_name},\n\n"
                "Öğrencimiz {student_name} hesabında {rem_questions} soru üretim kotası ve "
                "{rem_mentor} Dijimentor plan hakkı tanımlıdır.\n\n"
                "Kurşun Kalem Dijital Okul"
            ),
            "Ödeme ve Fatura Bilgilendirmesi": (
                "Sayın {parent_name},\n\n"
                "Abonelik ve ödeme bilgilendirmeleri {parent_email} adresine iletilmektedir. "
                "Her türlü soru için Veli Takip Paneli üzerinden bize ulaşabilirsiniz.\n\n"
                "Kurşun Kalem Dijital Okul"
            ),
            "Destek ve Veli-Öğretmen İletişimi": (
                "Sayın {parent_name},\n\n"
                "Öğrencimiz {student_name}'in gelişim süreciyle ilgili rehberlik ve öğretmen görüşmesi "
                "taleplerinizi Veli Takip Paneli üzerinden iletebilirsiniz.\n\n"
                "Kurşun Kalem Dijital Okul"
            ),
        },
    },
}

LOGO_DATA_URI = svg_to_data_uri(EMBEDDED_LOGO_SVG)
BACKPACK_DATA_URI = svg_to_data_uri(SCHOOL_BACKPACK_SVG)
HERO_SHOWCASE_URI = svg_to_data_uri(HERO_SHOWCASE_SVG)
LOGO_PNG_BYTES = get_embedded_logo_png_bytes()

# ==============================================================================
# KUNDUZ İLHAMLI KURUMSAL TASARIM SİSTEMİ + GİRİŞ ANİMASYONLARI
# ==============================================================================
REFINED_OFFICE_CSS = """
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&family=Plus+Jakarta+Sans:wght@600;700;800&family=Baloo+2:wght@600;700;800&display=swap');

:root {
    --kp-navy: #1E2952;
    --kp-navy-2: #2E3F8F;
    --kp-indigo: #5A52E8;
    --kp-purple-bar: #6E47E5;
    --kp-blue-accent: #2563EB;
    --kp-navy-soft: #EEF2FF;
    --kp-gold: #D97706;
    --kp-gold-bright: #FACC15;
    --kp-bg: #FFFFFF;
    --kp-surface: #FFFFFF;
    --kp-surface-alt: #F8FAFC;
    --kp-border: #E2E8F0;
    --kp-text: #1E293B;
    --kp-muted: #64748B;
}

@keyframes kpSoftEnter {
    from { opacity: 0.72; transform: translateY(5px); }
    to { opacity: 1; transform: translateY(0); }
}

@keyframes kpHeroEntrance {
    0% { opacity: 0; transform: translateY(10px) scale(0.99); }
    100% { opacity: 1; transform: translateY(0) scale(1); }
}

@keyframes kpStaggerCard {
    0% { opacity: 0; transform: translateY(8px); }
    100% { opacity: 1; transform: translateY(0); }
}

@keyframes kpTopProgressOnce {
    0% { width: 0%; opacity: 0.9; }
    70% { width: 85%; opacity: 0.9; }
    100% { width: 100%; opacity: 0; }
}

@keyframes kpSkeletonShimmer {
    0% { background-position: -200% 0; }
    100% { background-position: 200% 0; }
}

.kp-top-loader {
    position: fixed;
    top: 0;
    left: 0;
    height: 3px;
    z-index: 9998;
    pointer-events: none;
    background: linear-gradient(90deg, var(--kp-purple-bar) 0%, var(--kp-blue-accent) 60%, var(--kp-gold-bright) 100%);
    animation: kpTopProgressOnce 0.45s ease-out forwards;
}

.kp-skeleton-card {
    background: #FFFFFF;
    border: 1px solid var(--kp-border);
    border-radius: 14px;
    padding: 1rem 1.15rem;
    margin-bottom: 0.85rem;
}
.kp-skel-line {
    height: 12px;
    border-radius: 8px;
    margin-bottom: 0.55rem;
    background: linear-gradient(90deg, #F1F5F9 25%, #E2E8F0 50%, #F1F5F9 75%);
    background-size: 200% 100%;
    animation: kpSkeletonShimmer 1.35s ease-in-out infinite;
}

html, body, [class*="css"] {
    font-family: 'Inter', -apple-system, BlinkMacSystemFont, sans-serif;
    color: var(--kp-text);
}
h1, h2, h3, .kp-kd-hero-title, .kp-page-strip-title, .kp-pkg-title, .kp-mod-title {
    font-family: 'Plus Jakarta Sans', 'Inter', sans-serif;
}
.stApp { background: #FFFFFF; }
[data-testid="stHeader"] {
    background: rgba(255, 255, 255, 0.96);
    backdrop-filter: blur(8px);
    border-bottom: 1px solid var(--kp-border);
}
[data-testid="stDecoration"] { display: none; }
.block-container {
    /* Streamlit'in üstteki sabit şeridi (~60px) içeriği örtmesin */
    padding-top: 4.5rem;
    padding-bottom: 4.5rem;
    padding-left: clamp(1rem, 3vw, 3rem);
    padding-right: clamp(1rem, 3vw, 3rem);
    /* Geniş ekranlarda kenarlar boş kalmasın */
    max-width: min(1600px, 96vw);
    animation: kpSoftEnter 0.24s cubic-bezier(0.22, 1, 0.36, 1) both;
}

section[data-testid="stSidebar"] {
    background: #FFFFFF;
    border-right: 1px solid var(--kp-border);
}
section[data-testid="stSidebar"] [data-testid="stVerticalBlock"] {
    gap: 0.34rem;
}
.kp-sidebar-brand {
    display: flex;
    align-items: center;
    gap: 0.72rem;
    padding: 0.15rem 0.2rem 0.85rem 0.2rem;
    border-bottom: 1px solid var(--kp-border);
    margin-bottom: 0.65rem;
}
.kp-sidebar-brand img {
    width: 42px;
    height: 42px;
    object-fit: contain;
}
.kp-sidebar-brand-title {
    font-size: 0.98rem;
    font-weight: 800;
    color: #0F172A;
    line-height: 1.2;
}
.kp-sidebar-brand-sub {
    font-size: 0.78rem;
    color: var(--kp-muted);
    margin-top: 2px;
}
/* ---------- Sol menü: çerçevesiz, ikonlu linkler ---------- */
[data-testid="stSidebar"] .stButton > button {
    width: 100% !important;
    display: flex !important;
    justify-content: flex-start !important;
    align-items: center !important;
    gap: 0.55rem;
    border-radius: 8px !important;
    padding: 0.5rem 0.75rem !important;
    min-height: 2.5rem;
    font-size: 0.9rem !important;
    font-weight: 500 !important;
    border: 0 !important;
    background: transparent !important;
    color: #334155 !important;
    box-shadow: none !important;
    transition: background-color 0.14s ease, color 0.14s ease !important;
}
[data-testid="stSidebar"] .stButton > button > div { justify-content: flex-start !important; }
[data-testid="stSidebar"] .stButton > button:hover {
    background: #F1F5F9 !important;
    color: #0F172A !important;
}
[data-testid="stSidebar"] .stButton > button[kind="primary"] {
    background: #EFF6FF !important;
    color: #1D4ED8 !important;
    font-weight: 600 !important;
}
.kp-nav-title {
    font-size: 0.7rem;
    font-weight: 700;
    letter-spacing: 0.06em;
    line-height: 1.2;
    color: #64748B;
    padding: 1rem 0.75rem 0.35rem 0.75rem;
}
/* Streamlit metin bloklarına negatif alt boşluk veriyor; başlıklar butonun altına kaymasın */
[data-testid="stSidebar"] [data-testid="stMarkdown"]:has(.kp-nav-title),
[data-testid="stSidebar"] .stMarkdown:has(.kp-nav-title),
[data-testid="stSidebar"] [data-testid="stElementContainer"]:has(.kp-nav-title),
[data-testid="stSidebar"] .element-container:has(.kp-nav-title) {
    margin-bottom: 0 !important;
    height: auto !important;
    overflow: visible !important;
}
[data-testid="stSidebar"] [data-testid="stMarkdownContainer"]:has(.kp-nav-title) { margin-bottom: 0 !important; }
.kp-sidebar-meta {
    background: #F8FAFC;
    border: 1px solid #E2E8F0;
    border-radius: 12px;
    padding: 0.85rem 0.9rem;
    margin-top: 1rem;
    font-size: 0.8rem;
    color: #334155;
    line-height: 1.45;
}
.kp-meta-head { display: flex; justify-content: space-between; align-items: center; font-weight: 700; color: #0F172A; }
.kp-meta-sub { color: #475569; margin: 0.15rem 0 0.6rem 0; }
.kp-meter-label { display: flex; justify-content: space-between; font-size: 0.76rem; color: #475569; margin: 0.45rem 0 0.2rem 0; }
.kp-meter { height: 6px; background: #E2E8F0; border-radius: 3px; overflow: hidden; }
.kp-meter > span { display: block; height: 100%; background: #1D4ED8; border-radius: 3px; }
.kp-status { display: flex; align-items: center; gap: 0.4rem; font-size: 0.76rem; color: #475569; margin-top: 0.7rem; padding-top: 0.6rem; border-top: 1px solid #E2E8F0; }
.kp-status-dot { width: 8px; height: 8px; border-radius: 50%; flex-shrink: 0; }

/* ---------- Üst şerit ---------- */
.kp-topbar {
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 0.75rem;
    flex-wrap: wrap;
    padding: 0.2rem 0 0.9rem 0;
    margin-bottom: 1.5rem;
    border-bottom: 1px solid #E2E8F0;
    font-size: 0.85rem;
    color: #475569;
}
.kp-topbar-brand { font-weight: 700; color: #0F172A; }
.kp-topbar a { color: #1D4ED8; text-decoration: none; }
.kp-topbar a.kp-topbar-brand { color: inherit; font-weight: 700; }
.kp-topbar a.kp-topbar-brand:hover { text-decoration: underline; }
a.kk-site-link, a.kk-site-link:visited { display: block; margin: 0.5rem 0 0.2rem; padding: 0.5rem 0.7rem; border-radius: 8px;
  color: #1D4ED8; font-size: 0.86rem; font-weight: 600; text-decoration: none; }
a.kk-site-link:hover { background: rgba(37, 99, 235, 0.1); }

/* ---------- Hero ---------- */
.kp-eyebrow {
    display: inline-block;
    font-size: 0.82rem;
    font-weight: 600;
    color: #1D4ED8;
    background: #EFF6FF;
    padding: 0.3rem 0.75rem;
    border-radius: 999px;
    margin-bottom: 1rem;
}
.kp-hero-title {
    font-family: 'Plus Jakarta Sans', 'Inter', sans-serif;
    font-size: clamp(2rem, 3.6vw, 3.1rem);
    font-weight: 800;
    line-height: 1.1;
    letter-spacing: -0.02em;
    color: #0F172A;
    margin: 0 0 1rem 0;
    padding: 0;
}
.kp-hero-title em { font-style: normal; color: #1D4ED8; }
.kp-hero-lead { font-size: 1.1rem; line-height: 1.6; color: #475569; margin: 0 0 1.4rem 0; max-width: 42rem; }
.kp-stats { display: flex; gap: 2.2rem; flex-wrap: wrap; margin-top: 1.4rem; }
.kp-stat-num { font-family: 'Plus Jakarta Sans', sans-serif; font-size: 1.7rem; font-weight: 800; color: #0F172A; line-height: 1.2; }
.kp-stat-lbl { font-size: 0.82rem; color: #64748B; }
.st-key-hero_cta_primary button, .st-key-hero_cta_secondary button {
    min-height: 3rem;
    font-size: 0.95rem !important;
    border-radius: 10px !important;
}

.kp-preview {
    background: #FFFFFF;
    border: 1px solid #E2E8F0;
    border-radius: 16px;
    padding: 1.3rem;
    box-shadow: 0 20px 50px rgba(15, 23, 42, 0.08);
}
.kp-preview-head { display: flex; justify-content: space-between; align-items: flex-start; gap: 0.5rem; }
.kp-preview-head small { display: block; font-size: 0.78rem; color: #64748B; }
.kp-preview-head strong { font-size: 1.05rem; color: #0F172A; }
.kp-pill { font-size: 0.75rem; font-weight: 600; color: #1D4ED8; background: #EFF6FF; padding: 0.2rem 0.6rem; border-radius: 999px; white-space: nowrap; }
.kp-preview-stats { display: grid; grid-template-columns: repeat(3, minmax(0, 1fr)); gap: 0.6rem; margin: 1.1rem 0; }
.kp-preview-stat { background: #F8FAFC; border-radius: 10px; padding: 0.7rem; }
.kp-preview-stat b { display: block; font-size: 1.25rem; color: #0F172A; }
.kp-preview-stat span { font-size: 0.75rem; color: #64748B; }
.kp-preview-row { display: flex; justify-content: space-between; gap: 0.75rem; font-size: 0.86rem; color: #334155; padding: 0.6rem 0; border-top: 1px solid #E2E8F0; }
.kp-preview-row span:last-child { color: #0F172A; font-weight: 600; text-align: right; }

/* ---------- Bölüm başlıkları ---------- */
.kp-section-title { font-family: 'Plus Jakarta Sans', sans-serif; font-size: 1.45rem; font-weight: 700; color: #0F172A; margin: 0; letter-spacing: -0.01em; }
.kp-section-sub { font-size: 0.95rem; color: #475569; margin: 0.3rem 0 0.9rem 0; }
.kp-gap { height: 3rem; }

/* ---------- Kartlı kapsayıcılar (st.container(border=True)) ---------- */
[data-testid="stVerticalBlockBorderWrapper"] { border-radius: 14px !important; }

/* Sınıf seçici: hap şeklinde butonlar */
[class*="st-key-grade_chip_"] button { border-radius: 999px !important; min-height: 2.75rem; font-weight: 500 !important; font-size: 0.9rem !important; }

/* Modül kartları */
.kp-mod-icon { width: 40px; height: 40px; border-radius: 10px; display: flex; align-items: center; justify-content: center; font-weight: 800; font-size: 0.85rem; margin-bottom: 0.7rem; }
.kp-mod-title { font-family: 'Plus Jakarta Sans', sans-serif; font-weight: 700; font-size: 1rem; color: #0F172A; }
.kp-mod-desc { font-size: 0.86rem; line-height: 1.5; color: #475569; margin-top: 0.3rem; min-height: 3.9rem; }
[class*="st-key-mod_open_"] button, .st-key-prio_all button, [class*="st-key-landing_try_"] button, .st-key-landing_kvkk button {
    border: 0 !important;
    background: transparent !important;
    color: #1D4ED8 !important;
    padding: 0 !important;
    min-height: 0 !important;
    font-weight: 600 !important;
    font-size: 0.88rem !important;
    justify-content: flex-start !important;
}
[class*="st-key-mod_open_"] button:hover, .st-key-prio_all button:hover, [class*="st-key-landing_try_"] button:hover { color: #1E3A8A !important; text-decoration: underline; }

/* Başlangıç adımları ve programlar */
.kk-adim { position: relative; padding: 0.2rem 0 0.5rem 3rem; min-height: 6.2rem; }
.kk-adim i { position: absolute; left: 0; top: 0; width: 2.2rem; height: 2.2rem; border-radius: 50%; display: flex; align-items: center;
  justify-content: center; font-style: normal; font-weight: 800; background: #FACC15; color: #0F172A; border: 2px solid #0F172A; }
.kk-adim.tamam i { background: #16A34A; color: #FFFFFF; }
.kk-adim b { display: block; font-size: 1.05rem; color: #0F172A; line-height: 2.2rem; }
.kk-adim p { margin: 0.1rem 0 0; font-size: 0.9rem; color: #475569; line-height: 1.45; }
.kk-prog b { display: block; font-size: 1.08rem; color: #0F172A; margin-top: 0.6rem; }
.kk-prog p { margin: 0.25rem 0 0.6rem; font-size: 0.88rem; color: #475569; line-height: 1.45; min-height: 5.2rem; }
.kk-prog-ikon { display: flex; width: 2.8rem; height: 2.8rem; border-radius: 12px; align-items: center; justify-content: center; font-size: 1.35rem; }
.kk-prog-fiyat { font-size: 1.3rem; font-weight: 800; color: #1D4ED8; margin-bottom: 0.5rem; min-height: 2.9rem; }
.kk-prog-fiyat span { font-size: 0.8rem; font-weight: 600; color: #64748B; }
.kk-hero { display: flex; align-items: center; justify-content: space-between; gap: 1rem; background: var(--b); color: var(--y); border: 3px solid #0F172A;
  border-radius: 24px; box-shadow: 7px 7px 0 #0F172A; padding: 1.5rem 1.8rem; margin: 0 0.5rem 2rem 0; position: relative; overflow: hidden; }
.kk-hero::before { content: ""; position: absolute; inset: 0; opacity: 0.13; background-image: linear-gradient(currentColor 1px, transparent 1px), linear-gradient(90deg, currentColor 1px, transparent 1px); background-size: 24px 24px; }
.kk-hero-yazi { position: relative; min-width: 0; }
.kk-hero-yazi > span { display: inline-block; background: #FACC15; color: #0F172A; border: 2px solid #0F172A; border-radius: 999px; padding: 0.2rem 0.85rem; font-weight: 800; font-size: 0.92rem; transform: rotate(-2deg); }
.kk-hero[style*="FACC15"] .kk-hero-yazi > span { background: #FFFFFF; }
.stApp .kk-hero .kk-hero-bas { color: var(--y) !important; font-family: 'Baloo 2', 'Plus Jakarta Sans', sans-serif !important; font-weight: 800; font-size: clamp(1.8rem, 3.6vw, 2.9rem); line-height: 1.1; margin: 0.6rem 0 0.3rem; padding: 0; }
.stApp .kk-hero p { color: var(--y); font-size: 1.05rem; margin: 0; opacity: 0.95; }
.kk-hero-res { position: relative; flex: 0 0 210px; height: 130px; }
.kk-hero-res img { position: absolute; right: 34px; top: 6px; width: 112px; height: 112px; border-radius: 26px; border: 3px solid #0F172A; }
.kk-hero-res i { position: absolute; font-style: normal; font-weight: 800; font-size: 1.15rem; background: #FFFFFF; color: #0F172A; border: 2px solid #0F172A; border-radius: 10px; padding: 0.1rem 0.5rem; z-index: 1; }
.kk-hero-res i:nth-child(1) { left: 0; top: 4px; transform: rotate(-9deg); } .kk-hero-res i:nth-child(2) { right: 0; top: 34px; transform: rotate(9deg); } .kk-hero-res i:nth-child(3) { left: 14px; bottom: 6px; transform: rotate(6deg); }
.kk-kapak { height: 118px; border-radius: 12px; border: 2px solid #0F172A; display: flex; align-items: center; justify-content: center; font-size: 3.4rem; line-height: 1; }
.kk-kapak.video { position: relative; height: 150px; color: #FFFFFF; gap: 0.8rem; padding: 0 1rem; }
.kk-kapak.video img { width: 58px; height: 58px; border-radius: 14px; border: 2px solid #0F172A; }
.kk-kapak.video strong { font-family: 'Baloo 2', 'Plus Jakarta Sans', sans-serif; font-size: 1.45rem; line-height: 1.15; color: #FFFFFF; }
.kk-kapak.video em { position: absolute; right: 8px; bottom: 8px; font-style: normal; font-size: 0.78rem; font-weight: 700; background: #0F172A; color: #FFFFFF; border-radius: 6px; padding: 0.1rem 0.45rem; }
.kk-icerik small { display: block; color: #475569; font-weight: 700; font-size: 0.78rem; margin-top: 0.6rem; }
.kk-icerik b { display: block; font-size: 1.05rem; color: #0F172A; } .kk-icerik p { margin: 0.1rem 0 0.5rem; font-size: 0.88rem; color: #475569; line-height: 1.4; min-height: 2.5rem; }
.kk-secbas { font-weight: 700; color: #0F172A; margin: 0 0 0.3rem; }
@media (prefers-reduced-motion: no-preference) { .kk-hero-res img { animation: kkSallan 3s ease-in-out infinite alternate; transform-origin: 50% 90%; }
  [class*="st-key-card_oy_"], [class*="st-key-card_hd_"] { transition: transform .15s ease; } [class*="st-key-card_oy_"]:hover, [class*="st-key-card_hd_"]:hover { transform: translateY(-4px) rotate(-.6deg); } }
@keyframes kkSallan { from { transform: rotate(-5deg); } to { transform: rotate(5deg); } }
@media (max-width: 640px) { .kk-hero { padding: 1.1rem 1.1rem; border-radius: 18px; } .kk-hero-res { flex-basis: 74px; height: 74px; } .kk-hero-res i { display: none; }
  .kk-hero-res img { right: 0; top: 0; width: 68px; height: 68px; border-radius: 16px; } .kk-kapak { height: 88px; font-size: 2.6rem; } .kk-icerik p { min-height: 0; }
  .stApp [data-testid="stHorizontalBlock"]:has(> [data-testid="stColumn"] [class*="st-key-card_hd_"]) > [data-testid="stColumn"],
  .stApp [data-testid="stHorizontalBlock"]:has(> [data-testid="stColumn"] [class*="st-key-card_sp_"]) > [data-testid="stColumn"] { width: 100% !important; flex: 1 1 100% !important; min-width: 100% !important; } }
.kk-sp { position: relative; padding-top: 0.3rem; }
.kk-sp b { display: block; font-size: 1.15rem; color: #0F172A; padding-right: 6.2rem; } .kk-sp small { display: block; color: #64748B; margin: 0.15rem 0 0.6rem; }
.kk-sp-rozet { position: absolute; right: 0; top: 0.2rem; background: #FACC15; color: #0F172A; font-size: 0.74rem; font-weight: 800; border-radius: 999px; padding: 0.2rem 0.65rem; }
.kk-sp .kk-prog-fiyat { font-size: 1.5rem; min-height: 0; } .kk-sp ul { list-style: none; margin: 0 0 0.8rem; padding: 0; }
.kk-sp li { font-size: 0.9rem; color: #334155; margin: 0 0 0.35rem; padding-left: 1.4rem; position: relative; } .kk-sp li::before { content: "✓"; position: absolute; left: 0; color: #16A34A; font-weight: 800; }
.kk-gorecek { display: grid; grid-template-columns: repeat(auto-fit, minmax(210px, 1fr)); gap: 0.9rem; margin-top: 0.8rem; }
.kk-gorecek div { background: #FFFFFF; border: 1px solid #E2E8F0; border-radius: 14px; padding: 0.9rem 1rem; }
.kk-gorecek b { color: #0F172A; } .kk-gorecek p { margin: 0.25rem 0 0; font-size: 0.88rem; color: #475569; }
@media (max-width: 640px) {
  .kk-adim, .kk-prog p, .kk-prog-fiyat { min-height: 0; }
  .stApp .st-key-card_start [data-testid="stHorizontalBlock"] > [data-testid="stColumn"], .stApp .st-key-card_link [data-testid="stHorizontalBlock"] > [data-testid="stColumn"],
  [data-testid="stHorizontalBlock"]:has(> [data-testid="stColumn"] [class*="st-key-card_prog_"]) > [data-testid="stColumn"] {
    width: 100% !important; flex: 1 1 100% !important; min-width: 100% !important; }
}

/* Öncelik satırları */
.kp-prio-num { width: 32px; height: 32px; border-radius: 50%; background: #F1F5F9; font-weight: 700; font-size: 0.9rem; display: flex; align-items: center; justify-content: center; color: #0F172A; }
.kp-prio-title { font-weight: 600; font-size: 0.95rem; color: #0F172A; line-height: 1.4; }
.kp-prio-sub { font-size: 0.8rem; color: #64748B; margin-top: 0.15rem; }
.kp-prio-divider { border-top: 1px solid #E2E8F0; margin: 0.35rem 0; }
/* Kullanıcı kartı, seri, bugün kartları */
.kp-user-card { display: flex; align-items: flex-start; gap: 0.6rem; padding: 0.6rem 0.7rem; margin: 0 0 0.6rem 0; border: 1px solid #E2E8F0; border-radius: 12px; background: #FFFFFF; }
.kp-avatar { width: 34px; height: 34px; border-radius: 50%; background: #1D4ED8; color: #FFFFFF; font-weight: 800; display: flex; align-items: center; justify-content: center; flex-shrink: 0; }
.kp-user-name { font-weight: 700; font-size: 0.88rem; color: #0F172A; line-height: 1.25; overflow-wrap: anywhere; }
.kp-user-role { font-size: 0.75rem; color: #64748B; }
.kp-streak-pill { display: inline-block; margin-top: 0.3rem; font-size: 0.72rem; font-weight: 800; color: #9A3412; background: #FFEDD5; border-radius: 999px; padding: 0.15rem 0.55rem; white-space: nowrap; }
.kp-today-label { font-size: 0.78rem; font-weight: 700; color: #64748B; letter-spacing: 0.05em; }
.kp-today-big { font-family: 'Plus Jakarta Sans', sans-serif; font-size: 2.2rem; font-weight: 800; color: #0F172A; line-height: 1.15; margin-top: 0.2rem; }
.kp-today-big span { font-size: 0.95rem; font-weight: 600; color: #64748B; }
.kp-today-sub { font-size: 0.86rem; color: #475569; min-height: 2.6rem; margin-bottom: 0.6rem; }
.kp-banner { border-radius: 12px; padding: 0.75rem 1rem; margin-bottom: 0.9rem; font-size: 0.92rem; color: #0F172A; }
.kp-banner-hw { background: #EFF6FF; border: 1px solid #BFDBFE; }
.kp-banner-review { background: #FEF9C3; border: 1px solid #FDE047; }
.kp-banner-ai { background: #FFF7ED; border: 1px solid #FED7AA; }
.kp-ok-chip { display: inline-block; margin-left: 0.6rem; padding: 0.1rem 0.55rem; border-radius: 999px; font-size: 0.78rem;
  font-weight: 700; background: #DCFCE7; color: #15803D; }
.kp-code { font-family: ui-monospace, monospace; font-weight: 800; font-size: 1.05rem; letter-spacing: 0.12em; background: #FFFFFF; border: 1px dashed #1D4ED8; border-radius: 8px; padding: 0.1rem 0.5rem; }
.kp-step { padding: 0.5rem 0; }
.kp-streak-hero { display: flex; align-items: center; gap: 1.2rem; background: #FFF7ED; border: 1px solid #FED7AA; border-radius: 16px; padding: 1.2rem 1.4rem; }
.kp-streak-num { font-family: 'Plus Jakarta Sans', sans-serif; font-size: 3.4rem; font-weight: 800; color: #EA580C; line-height: 1; }

.kp-empty-chart { display: flex; align-items: center; justify-content: center; text-align: center; border: 2px dashed #CBD5E1; border-radius: 14px; color: #64748B; font-size: 0.92rem; line-height: 1.6; background: rgba(255,255,255,0.6); }
.kp-empty-chart b { color: #0F172A; }

/* Rozetler */
.kp-badge-grid { display: grid; grid-template-columns: repeat(auto-fill, minmax(118px, 1fr)); gap: 0.7rem; }
.kp-cow { display: flex; align-items: center; gap: 1rem; padding: 1rem 1.2rem; border-radius: 18px; border: 1px solid #FED7AA;
    background: linear-gradient(90deg, #FFF7ED, #FEFCE8); }
.kp-cow svg { flex: 0 0 54px; border-radius: 50%; box-shadow: 0 0 0 5px rgba(234, 88, 12, 0.16), 0 10px 22px -8px #EA580C; }
.kp-cow small { display: block; font-size: 0.72rem; font-weight: 800; letter-spacing: 0.06em; color: #C2410C; }
.kp-cow b { display: block; font-size: 1.15rem; color: #0F172A; margin: 0.1rem 0; }
.kp-cow span { display: block; font-size: 0.88rem; color: #475569; line-height: 1.45; }
.kp-cow strong { color: #C2410C; }
.kp-cow.mine { border-color: #F59E0B; box-shadow: 0 0 0 3px rgba(245, 158, 11, 0.25); }
.kp-cow.empty b { font-size: 1rem; }
.kp-badge { text-align: center; padding: 0.8rem 0.5rem; border-radius: 14px; border: 1px solid #E2E8F0; background: #FFFFFF; }
.kp-badge-off { opacity: 0.75; }
.kp-badge-off .kp-badge-name { color: #64748B; }
.kp-badge-name { font-weight: 700; font-size: 0.85rem; color: #0F172A; margin-top: 0.3rem; }
.kp-badge-sub { font-size: 0.72rem; color: #64748B; margin-top: 0.15rem; line-height: 1.3; }

.kp-tag-warn { font-size: 0.75rem; font-weight: 600; color: #92400E; background: #FEF3C7; padding: 0.2rem 0.6rem; border-radius: 999px; }
.kp-page-strip {
    display: flex;
    align-items: baseline;
    justify-content: space-between;
    gap: 1rem;
    padding: 0.05rem 0 0.7rem 0;
    margin-bottom: 1rem;
    border-bottom: 1px solid var(--kp-border);
    animation: kpHeroEntrance 0.32s cubic-bezier(0.22, 1, 0.36, 1) both;
}
.kp-page-strip-title {
    font-size: 1.28rem;
    font-weight: 800;
    color: var(--kp-navy);
    margin: 0;
}
.kp-page-strip-desc {
    font-size: 0.83rem;
    color: var(--kp-muted);
    margin: 0.2rem 0 0 0;
}

.kp-kademe-card {
    background: #FFFFFF;
    border: 1px solid var(--kp-border);
    border-radius: 16px;
    padding: 1rem 1.1rem;
    height: 146px;
    display: flex;
    flex-direction: column;
    justify-content: flex-start;
    margin-bottom: 0.55rem;
    box-shadow: 0 3px 12px rgba(37, 99, 235, 0.04);
    transition: transform 0.16s ease, box-shadow 0.16s ease;
    animation: kpStaggerCard 0.44s cubic-bezier(0.22, 1, 0.36, 1) both;
}
.kp-kademe-card:hover {
    transform: translateY(-2px);
    box-shadow: 0 8px 18px rgba(37, 99, 235, 0.09);
}
.kp-kademe-tag {
    display: inline-block;
    width: fit-content;
    font-size: 0.7rem;
    font-weight: 800;
    color: #FFFFFF;
    padding: 0.22rem 0.65rem;
    border-radius: 999px;
}
.kp-kademe-title {
    font-size: 1rem;
    font-weight: 800;
    color: var(--kp-navy);
    margin: 0.55rem 0 0.25rem 0;
}
.kp-kademe-desc {
    font-size: 0.8rem;
    color: var(--kp-muted);
    line-height: 1.42;
    margin: 0;
}

.kp-priority-card {
    background: #FFFFFF;
    border: 1px solid var(--kp-border);
    border-left: 4px solid #2563EB;
    border-radius: 14px;
    padding: 0.95rem 1.05rem;
    height: 132px;
    margin-bottom: 0.55rem;
    animation: kpStaggerCard 0.46s cubic-bezier(0.22, 1, 0.36, 1) both;
}
.kp-priority-badge {
    font-size: 0.7rem;
    font-weight: 800;
    color: #1D4ED8;
    background: #EFF6FF;
    padding: 0.18rem 0.58rem;
    border-radius: 999px;
    display: inline-block;
}
.kp-priority-title {
    font-size: 0.94rem;
    font-weight: 800;
    color: var(--kp-navy);
    margin: 0.45rem 0 0.2rem 0;
}
.kp-priority-sub {
    font-size: 0.79rem;
    color: var(--kp-muted);
    margin: 0;
}

.kp-value-strip {
    background: linear-gradient(90deg, #1E2952 0%, #2563EB 65%, #5A52E8 100%);
    color: #FFFFFF;
    border-radius: 14px;
    padding: 0.85rem 1.2rem;
    margin-bottom: 1.05rem;
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 1rem;
    flex-wrap: wrap;
}
.kp-value-strip-item {
    display: flex;
    align-items: center;
    gap: 0.48rem;
    font-size: 0.82rem;
    font-weight: 600;
}
.kp-value-dot {
    width: 8px;
    height: 8px;
    border-radius: 50%;
    background: #FACC15;
    display: inline-block;
}

div[data-testid="stMetric"] {
    background: #FFFFFF;
    border: 1px solid var(--kp-border);
    border-radius: 14px;
    padding: 0.92rem 1.05rem;
    box-shadow: 0 3px 10px rgba(15, 23, 42, 0.04);
    animation: kpStaggerCard 0.42s cubic-bezier(0.22, 1, 0.36, 1) both;
}
div[data-testid="stMetric"] [data-testid="stMetricValue"] {
    font-size: 1.52rem;
    font-weight: 800;
    color: var(--kp-navy);
}

.kp-card, .kp-bag-shell, .kp-pkg-card, .kp-pay-box, .kp-kpi-card, .kp-metric-box, .kp-studio-banner {
    background: #FFFFFF;
    border: 1px solid var(--kp-border);
    border-radius: 16px;
    box-shadow: 0 4px 14px rgba(15, 23, 42, 0.04);
    animation: kpStaggerCard 0.42s cubic-bezier(0.22, 1, 0.36, 1) both;
}
.kp-card, .kp-bag-shell, .kp-pkg-card, .kp-pay-box, .kp-studio-banner {
    padding: 1.15rem 1.25rem;
}
.kp-card { margin-bottom: 0.65rem; }

.kp-studio-banner {
    margin-bottom: 1.05rem;
    border-left: 4px solid #2563EB;
}
.kp-studio-title {
    font-size: 1.14rem;
    font-weight: 800;
    color: var(--kp-navy);
    margin: 0;
}
.kp-studio-sub {
    font-size: 0.84rem;
    color: var(--kp-muted);
    margin: 0.22rem 0 0 0;
}
.kp-kpi-card { padding: 0.92rem 1.02rem; }
.kp-kpi-label {
    font-size: 0.7rem;
    font-weight: 700;
    color: #64748B;
}
.kp-kpi-value {
    font-size: 1.25rem;
    font-weight: 800;
    color: var(--kp-navy);
    margin-top: 0.2rem;
}
.kp-kpi-sub {
    font-size: 0.76rem;
    color: var(--kp-muted);
    margin-top: 0.15rem;
}

.kp-metric-box {
    padding: 1.05rem 0.95rem;
    text-align: center;
    border-bottom: 4px solid #2563EB;
}
.kp-metric-num {
    font-size: 1.62rem;
    font-weight: 800;
    color: var(--kp-navy);
    line-height: 1.15;
    font-variant-numeric: tabular-nums;
}
.kp-metric-lbl {
    font-size: 0.71rem;
    color: #64748B;
    margin-top: 0.3rem;
    letter-spacing: 0.08em;
    font-weight: 700;
}

.kp-bag-shell {
    margin-bottom: 1.2rem;
    border-top: 4px solid #2563EB;
}
.kp-bag-visual {
    background: linear-gradient(160deg, #1E2952 0%, #2563EB 100%);
    border-radius: 14px;
    padding: 1rem 0.85rem;
    display: flex;
    flex-direction: column;
    align-items: center;
    color: #FFFFFF;
}
.kp-bag-visual img {
    width: 102px;
    height: 118px;
    object-fit: contain;
}
.kp-bag-count-pill {
    margin-top: 0.5rem;
    background: #FACC15;
    color: #0F172A;
    font-size: 0.74rem;
    font-weight: 800;
    padding: 0.2rem 0.7rem;
    border-radius: 999px;
}
.kp-bag-item-chip {
    background: #F8FAFC;
    border: 1px solid #E2E8F0;
    border-left: 3.5px solid #2563EB;
    border-radius: 10px;
    padding: 0.62rem 0.85rem;
    margin-bottom: 0.45rem;
    display: flex;
    justify-content: space-between;
    align-items: center;
}

.kp-pkg-card { margin-bottom: 0.65rem; }
.kp-pkg-featured {
    border: 2px solid #2563EB !important;
    background: linear-gradient(180deg, #EFF6FF 0%, #FFFFFF 35%) !important;
}
.kp-pkg-top {
    display: flex;
    justify-content: space-between;
    align-items: center;
    gap: 0.5rem;
}
.kp-pkg-seg {
    font-size: 0.71rem;
    font-weight: 700;
    color: #1D4ED8;
    background: #EFF6FF;
    padding: 0.2rem 0.58rem;
    border-radius: 6px;
}
.kp-pkg-badge {
    font-size: 0.71rem;
    font-weight: 800;
    color: #92400E;
    background: #FEF3C7;
    border: 1px solid #F59E0B;
    padding: 0.2rem 0.58rem;
    border-radius: 6px;
}
.kp-pkg-title {
    font-size: 1.04rem;
    font-weight: 800;
    color: var(--kp-navy);
    margin: 0.55rem 0 0.2rem 0;
}
.kp-pkg-price {
    font-size: 1.38rem;
    font-weight: 800;
    color: var(--kp-text);
    margin-bottom: 0.4rem;
}
.kp-pkg-price span {
    font-size: 0.8rem;
    font-weight: 500;
    color: #64748B;
}
.kp-pkg-desc {
    font-size: 0.82rem;
    color: var(--kp-muted);
    line-height: 1.42;
    margin-bottom: 0.7rem;
    min-height: 3.1rem;
}
.kp-pkg-feats {
    list-style: none;
    padding: 0.65rem 0 0 0;
    margin: 0;
    border-top: 1px solid var(--kp-border);
}
.kp-pkg-feats li {
    font-size: 0.79rem;
    color: #334155;
    padding: 0.16rem 0;
}

.kp-dist-bar {
    display: flex;
    height: 9px;
    border-radius: 999px;
    overflow: hidden;
    background: #E2E8F0;
    margin: 0.5rem 0 0.45rem 0;
}
.kp-dist-legend {
    display: flex;
    flex-wrap: wrap;
    gap: 1rem;
    font-size: 0.78rem;
    color: var(--kp-muted);
}

.stButton > button,
div[data-testid="stFormSubmitButton"] > button {
    border-radius: 8px;
    font-weight: 600;
    font-size: 0.9rem;
    border: 1px solid #CBD5E1;
    background-color: #FFFFFF;
    color: #1E293B;
}
.stButton > button:hover,
div[data-testid="stFormSubmitButton"] > button:hover {
    border-color: #2563EB;
    background-color: #EFF6FF;
    color: #1D4ED8;
}
.stButton > button[kind="primary"],
div[data-testid="stFormSubmitButton"] > button[kind="primary"] {
    background: #2563EB !important;
    border-color: #2563EB !important;
    color: #FFFFFF !important;
}
.stButton > button[kind="primary"]:hover,
div[data-testid="stFormSubmitButton"] > button[kind="primary"]:hover {
    background: #1D4ED8 !important;
    border-color: #1D4ED8 !important;
}

/* ---------- Streamlit'in varsayılan kırmızısını marka mavisine çevir ---------- */
button[kind="segmented_controlActive"], [data-testid="stBaseButton-segmented_controlActive"] {
    background: #1D4ED8 !important; border-color: #1D4ED8 !important; color: #FFFFFF !important;
}
button[kind="segmented_control"]:hover, [data-testid="stBaseButton-segmented_control"]:hover {
    border-color: #1D4ED8 !important; color: #1D4ED8 !important;
}
[data-baseweb="tab-highlight"] { background-color: #1D4ED8 !important; }
button[data-baseweb="tab"][aria-selected="true"], button[data-baseweb="tab"][aria-selected="true"] p { color: #1D4ED8 !important; }
[data-testid="stSlider"] [role="slider"] { background-color: #1D4ED8 !important; border-color: #1D4ED8 !important; }
[data-testid="stSlider"] [data-testid="stThumbValue"] { color: #1D4ED8 !important; }
[data-testid="stCheckbox"] label span[aria-checked], [data-baseweb="checkbox"] [data-checked="true"] { background-color: #1D4ED8 !important; border-color: #1D4ED8 !important; }
a { color: #1D4ED8; }

/* ---------- Sol menü: kartlar arası nefes payı ---------- */
.kp-sidebar-meta { margin-bottom: 1.1rem; }
[data-testid="stSidebar"] [data-testid="stExpander"] { margin-top: 0.4rem; }
.kp-user-card { margin-bottom: 0.9rem; }

/* ---------- Deneme sonrası kutlama ---------- */
.kp-celebrate { display: flex; align-items: center; gap: 0.8rem; background: #DCFCE7; border: 1px solid #86EFAC; border-radius: 14px; padding: 0.8rem 1rem; margin: 0.6rem 0 1rem; font-size: 0.95rem; color: #14532D; }
.kp-celebrate b { font-size: 1.1rem; }

/* ---------- Telefon ---------- */
@media (max-width: 640px) {
    .block-container { padding-left: 1rem; padding-right: 1rem; }
    .kp-hero-title { font-size: 2rem !important; }
    .kp-hero-lead { font-size: 1rem; }
    .kp-stats { gap: 1.2rem; }
    .kp-stat-num { font-size: 1.5rem !important; }
    .kp-preview { transform: none !important; }
    .kp-sticker { right: 6px; top: -14px; font-size: 0.75rem; }
    .kp-topbar { font-size: 0.78rem; }
    .kp-today-big { font-size: 1.8rem; }
    .kp-badge-grid { grid-template-columns: repeat(auto-fill, minmax(96px, 1fr)); }
    .kp-gap { height: 1.8rem; }
    [data-testid="stHorizontalBlock"] { flex-wrap: wrap; gap: 0.75rem; }
    [data-testid="stHorizontalBlock"] > [data-testid="stColumn"] { min-width: calc(50% - 0.5rem) !important; flex: 1 1 calc(50% - 0.5rem) !important; }
}

@media (prefers-reduced-motion: reduce) {
    .block-container,
    .kp-top-loader,
    .kp-top-compact-bar,
    .kp-kd-kicker,
    .kp-kd-hero-title,
    .kp-kd-hero-sub,
    .kp-kd-social-row,
    .kp-feature-strip-card,
    .kp-showcase-frame,
    .kp-page-strip,
    .kp-kademe-card,
    .kp-priority-card,
    div[data-testid="stMetric"],
    .kp-card,
    .kp-bag-shell,
    .kp-pkg-card,
    .kp-pay-box,
    .kp-kpi-card,
    .kp-metric-box,
    .kp-studio-banner {
        animation: none !important;
        opacity: 1 !important;
        transform: none !important;
    }
}
"""

# ==============================================================================
# EĞLENCELİ TEMA KATMANI: defter zemini, fosforlu vurgu, "pop" gölgeli kartlar
# ==============================================================================
FUN_THEME_CSS = """
:root {
    --fun-ink: #0F172A;
    --fun-yellow: #FDE047;
    --fun-yellow-deep: #FACC15;
    --fun-blue: #1D4ED8;
    --fun-paper: #FFFDF6;
}

/* Kareli defter zemini */
.stApp {
    background-color: var(--fun-paper);
    background-image:
        linear-gradient(rgba(29, 78, 216, 0.06) 1px, transparent 1px),
        linear-gradient(90deg, rgba(29, 78, 216, 0.06) 1px, transparent 1px);
    background-size: 26px 26px;
}
[data-testid="stHeader"] { background: rgba(255, 253, 246, 0.9); }

/* Başlıklarda yuvarlak, samimi yazı tipi */
.kp-hero-title, .kp-section-title, .kp-stat-num, .kp-mod-title, .kp-metric-num, .kp-page-strip-title {
    font-family: 'Baloo 2', 'Plus Jakarta Sans', sans-serif !important;
    letter-spacing: 0 !important;
}
.kp-hero-title { font-size: clamp(2.3rem, 4vw, 3.4rem); line-height: 1.05; }
.kp-section-title { font-size: 1.7rem; }

/* Fosforlu kalem vurgusu */
.kp-hero-title em {
    color: var(--fun-ink);
    background: linear-gradient(100deg, transparent 2%, var(--fun-yellow) 4%, var(--fun-yellow) 96%, transparent 98%);
    background-size: 100% 42%;
    background-repeat: no-repeat;
    background-position: 0 88%;
    padding: 0 0.15em;
}

/* Çıkartma gibi etiket */
.kp-eyebrow {
    background: var(--fun-yellow);
    color: var(--fun-ink);
    border: 2px solid var(--fun-ink);
    box-shadow: 2px 2px 0 var(--fun-ink);
    transform: rotate(-2deg);
    font-weight: 700;
}

/* Rakamlar: her biri kendi rengiyle */
.kp-stats > div:nth-child(1) .kp-stat-num { color: #1D4ED8; }
.kp-stats > div:nth-child(2) .kp-stat-num { color: #DB2777; }
.kp-stats > div:nth-child(3) .kp-stat-num { color: #059669; }
.kp-stat-num { font-size: 2.1rem; }

/* Butonlar: kalın çerçeve + bastıkça gömülen gölge */
.stButton > button, div[data-testid="stFormSubmitButton"] > button {
    border: 2px solid var(--fun-ink) !important;
    border-radius: 12px !important;
    box-shadow: 3px 3px 0 var(--fun-ink);
    font-weight: 700 !important;
    transition: transform 0.08s ease, box-shadow 0.08s ease, background-color 0.12s ease !important;
}
.stButton > button:hover, div[data-testid="stFormSubmitButton"] > button:hover {
    transform: translate(-1px, -1px);
    box-shadow: 4px 4px 0 var(--fun-ink);
    background-color: #FEF9C3 !important;
    color: var(--fun-ink) !important;
    border-color: var(--fun-ink) !important;
}
.stButton > button:active { transform: translate(2px, 2px); box-shadow: 1px 1px 0 var(--fun-ink); }
.stButton > button[kind="primary"]:hover { background: #1E40AF !important; color: #FFFFFF !important; }

/* Sol menü ve link görünümlü butonlar bu stilden muaf */
[data-testid="stSidebar"] .stButton > button,
[class*="st-key-mod_open_"] button, .st-key-prio_all button, [class*="st-key-landing_try_"] button, .st-key-landing_kvkk button {
    box-shadow: none !important;
    transform: none !important;
}
[data-testid="stSidebar"] .stButton > button { border: 0 !important; }
[data-testid="stSidebar"] .stButton > button[kind="primary"] {
    background: var(--fun-yellow) !important;
    color: var(--fun-ink) !important;
}
[class*="st-key-mod_open_"] button, .st-key-prio_all button, [class*="st-key-landing_try_"] button, .st-key-landing_kvkk button { border: 0 !important; }
[class*="st-key-mod_open_"] button:hover, .st-key-prio_all button:hover, [class*="st-key-landing_try_"] button:hover { background: transparent !important; }

/* Kartlar: kalın çerçeve + renkli pop gölge */
[class*="st-key-card_"] {
    border: 2px solid var(--fun-ink) !important;
    border-radius: 18px !important;
    background: #FFFFFF;
    box-shadow: 5px 5px 0 var(--fun-ink);
}
.kp-preview {
    position: relative;
    border: 2px solid var(--fun-ink);
    border-radius: 20px;
    box-shadow: 7px 7px 0 var(--fun-yellow-deep), 7px 7px 0 2px var(--fun-ink);
    transform: rotate(1.2deg);
    transition: transform 0.2s ease;
}
.kp-preview:hover { transform: rotate(0deg); }
.kp-preview-stat { border: 2px solid #E2E8F0; border-radius: 12px; }
.kp-preview-stat:nth-child(1) { background: #EFF6FF; }
.kp-preview-stat:nth-child(2) { background: #FDF2F8; }
.kp-preview-stat:nth-child(3) { background: #ECFDF5; }
.kp-meter { height: 10px; border-radius: 999px; border: 1.5px solid var(--fun-ink); background: #FFFFFF; }
.kp-meter > span { border-radius: 999px; }
.kp-sticker {
    position: absolute;
    top: -18px;
    right: -14px;
    background: #F472B6;
    color: #FFFFFF;
    font-weight: 800;
    font-size: 0.85rem;
    padding: 0.45rem 0.8rem;
    border: 2px solid var(--fun-ink);
    border-radius: 999px;
    box-shadow: 2px 2px 0 var(--fun-ink);
    transform: rotate(8deg);
    white-space: nowrap;
}

/* Modül ikonları: hover'da zıplama */
.kp-mod-icon {
    width: 52px; height: 52px; border-radius: 14px;
    border: 2px solid var(--fun-ink);
    box-shadow: 2px 2px 0 var(--fun-ink);
    transition: transform 0.2s ease;
}
[class*="st-key-card_mod_"]:hover .kp-mod-icon { transform: rotate(-8deg) scale(1.08); }

/* Sınıf hapları */
[class*="st-key-grade_chip_"] button { background: #FFFFFF; }

/* Öncelik numaraları */
.kp-prio-num { background: var(--fun-yellow); border: 2px solid var(--fun-ink); }

/* Geri sayım kutuları */
.kp-metric-box {
    border: 2px solid var(--fun-ink) !important;
    border-radius: 16px !important;
    box-shadow: 4px 4px 0 var(--fun-ink) !important;
}
.kp-metric-num { font-size: 2.2rem !important; color: var(--fun-blue) !important; }

/* Sol menü kota kutusu */
.kp-sidebar-meta { border: 2px solid var(--fun-ink); box-shadow: 3px 3px 0 var(--fun-ink); background: #FFFFFF; }

.kp-badge-on { border: 2px solid var(--fun-ink); box-shadow: 3px 3px 0 var(--fun-ink); transition: transform 0.15s ease; }
.kp-badge-on:hover { transform: rotate(-3deg) scale(1.04); }
.kp-user-card { border: 2px solid var(--fun-ink); box-shadow: 2px 2px 0 var(--fun-ink); }
.kp-avatar { background: var(--fun-yellow); color: var(--fun-ink); border: 2px solid var(--fun-ink); }
.kp-today-big, .kp-streak-num { font-family: 'Baloo 2', sans-serif !important; }
.kp-streak-hero { border: 2px solid var(--fun-ink); box-shadow: 4px 4px 0 #FB923C, 4px 4px 0 2px var(--fun-ink); }
.kp-banner { border: 2px solid var(--fun-ink) !important; }
.st-key-card_today { background: #F0FDF4 !important; }
.kp-celebrate { border: 2px solid var(--fun-ink); box-shadow: 4px 4px 0 #22C55E, 4px 4px 0 2px var(--fun-ink); transform: rotate(-0.6deg); }
.kp-celebrate b { font-family: 'Baloo 2', sans-serif; font-size: 1.3rem; }
.st-key-card_review { background: #FEFCE8 !important; }
.st-key-card_homework { background: #EFF6FF !important; }

@media (prefers-reduced-motion: reduce) {
    .kp-preview, .kp-eyebrow, .kp-sticker, .kp-mod-icon, .kp-badge-on { transform: none !important; transition: none !important; }
}
"""

# Her modül kartına kendi pastel zemini
FUN_THEME_CSS += "".join(
    f'.st-key-card_mod_{i} {{ background: {bg} !important; }}\n'
    for i, (_c, _t, _d, _p, bg, _fg) in enumerate(MODULE_CARDS)
)

# Tema role göre: öğrenci renkli/eğlenceli ekranı, öğretmen ve veli sade/kurumsal ekranı görür.
# FUN_ROLES'u değiştirerek kimin renkli tema göreceğini seçebilirsin, örn. {"ogrenci", "veli"}.
FUN_ROLES = {"ogrenci"}
_theme_user = st.session_state.get("user") or {}
FUN_ACTIVE: bool = bool(FUN_THEME and _theme_user.get("role") in FUN_ROLES)

PRO_INNER_CSS = """
.stApp { background: #F8FAFC !important; background-image: none !important; }
[data-testid="stHeader"] { background: rgba(248, 250, 252, 0.92) !important; }
[data-testid="stSidebar"] { background: #FFFFFF !important; border-right: 1px solid #E2E8F0; }
[class*="st-key-card_"] {
    border: 1px solid #E2E8F0 !important; border-radius: 12px !important;
    background: #FFFFFF !important; box-shadow: 0 1px 2px rgba(15, 23, 42, 0.04) !important;
}
.stButton > button, div[data-testid="stFormSubmitButton"] > button {
    border-radius: 8px !important; box-shadow: none !important; transform: none !important; font-weight: 600 !important;
}
.kp-eyebrow { transform: none !important; box-shadow: none !important; }
"""

# Sağ üstteki Streamlit menüsü, paylaş/yıldız/GitHub simgeleri ve "çalışıyor" göstergesi gizlenir.
# Yalnızca Secrets'taki [ekip] yoneticiler listesindeki hesaplar menüyü görmeye devam eder.
HIDE_CHROME_CSS = """
[data-testid="stToolbarActions"], [data-testid="stMainMenu"], #MainMenu,
[data-testid="stAppDeployButton"], .stAppDeployButton, [data-testid="stDecoration"],
[data-testid="stStatusWidget"], footer { display: none !important; visibility: hidden !important; }
/* Menü gizlenince boş kalan üst bant görünmez olsun (kenar çubuğu açma düğmesi çalışmaya devam eder) */
[data-testid="stHeader"] { background: transparent !important; border-bottom: 0 !important; box-shadow: none !important; }
/* stToolbar gizlenmez: menüyü açan düğme onun içindedir */
[data-testid="stExpandSidebarButton"] { width: auto !important; height: 2.6rem !important; padding: 0 0.9rem !important; gap: 0.35rem;
  background: #1D4ED8 !important; color: #FFFFFF !important; border-radius: 10px !important; visibility: visible !important; }
[data-testid="stExpandSidebarButton"] * { color: #FFFFFF !important; }
[data-testid="stExpandSidebarButton"]::after { content: "Menü"; font-weight: 700; font-size: 0.95rem; color: #FFFFFF; }
"""

css_to_inject = REFINED_OFFICE_CSS + ("\n" + FUN_THEME_CSS if FUN_ACTIVE else ("\n" + PRO_INNER_CSS if _theme_user else ""))
if not is_team_admin(_theme_user):
    css_to_inject += "\n" + HIDE_CHROME_CSS
if EXTERNAL_CSS_PATH.exists():
    try:
        ext_css = EXTERNAL_CSS_PATH.read_text(encoding="utf-8").strip()
        if ext_css:
            css_to_inject = f"{css_to_inject}\n\n{ext_css}"
    except Exception:
        pass

st.markdown(f"<style>{css_to_inject}</style>", unsafe_allow_html=True)

# ==============================================================================
# AÇILIŞ ANİMASYONU (oturum başına bir kez)
# ==============================================================================
SPLASH_ENABLED = True
SPLASH_TITLE = "Kurşun Kalem"
SPLASH_SUBTITLE = "Dijital Okul"

SPLASH_HTML = """
<style>
/* Açılışta sayfa kapsayıcılarının dönüşümü kapatılır; yoksa tam ekran perde onların içine hapsolur */
.block-container, [data-testid="stMainBlockContainer"], [data-testid="stMain"], .stMain,
[data-testid="stAppViewContainer"], [data-testid="stVerticalBlock"],
[data-testid="stElementContainer"]:has(.kp-splash), [data-testid="stMarkdownContainer"]:has(.kp-splash),
.element-container:has(.kp-splash), .stMarkdown:has(.kp-splash) {{
    animation: none !important; transform: none !important; filter: none !important; contain: none !important;
}}
.kp-splash {{
    position: fixed; inset: 0; z-index: 1000001;
    display: flex; flex-direction: column; align-items: center; justify-content: center; gap: 0.6rem;
    background-color: #FFFDF6;
    background-image:
        linear-gradient(rgba(29, 78, 216, 0.07) 1px, transparent 1px),
        linear-gradient(90deg, rgba(29, 78, 216, 0.07) 1px, transparent 1px);
    background-size: 26px 26px;
    animation: kpSplashOut 0.55s cubic-bezier(0.7, 0, 0.84, 0) 2.45s forwards;
    pointer-events: none;
}}
.kp-splash-logo {{
    width: 92px; height: 92px; filter: drop-shadow(4px 4px 0 #0F172A);
    animation: kpSplashPop 0.55s cubic-bezier(0.34, 1.56, 0.64, 1) both;
}}
.kp-splash-word {{ position: relative; display: inline-block; margin-top: 0.4rem; }}
.kp-splash-title {{
    font-family: 'Baloo 2', 'Plus Jakarta Sans', sans-serif; font-weight: 800; color: #0F172A;
    font-size: clamp(2.6rem, 8vw, 4.6rem); line-height: 1; white-space: nowrap;
    clip-path: inset(-10% 100% -10% 0);
    animation: kpSplashWrite 1.05s cubic-bezier(0.45, 0, 0.25, 1) 0.45s forwards;
}}
.kp-splash-pencil {{
    position: absolute; top: -0.35em; left: 0; width: 0.9em; height: 0.9em;
    font-size: clamp(2.6rem, 8vw, 4.6rem); transform: translateX(-30%);
    opacity: 0;
    animation: kpSplashPencil 1.05s cubic-bezier(0.45, 0, 0.25, 1) 0.45s forwards;
}}
.kp-splash-mark {{
    height: 0.32em; font-size: clamp(2.6rem, 8vw, 4.6rem); margin-top: -0.38em;
    background: #FDE047; border-radius: 6px; transform-origin: left center; transform: scaleX(0); opacity: 0;
    position: relative; z-index: -1;
    animation: kpSplashMark 0.45s ease-out 1.4s forwards;
}}
.kp-splash-sub {{
    /* "Dijital Okul": başlığın ~%70'i boyutunda, aynı yazı tipinde; başlıktan sonra o da yazılır */
    font-family: 'Baloo 2', 'Plus Jakarta Sans', sans-serif; font-weight: 800; letter-spacing: 0.01em;
    color: #1D4ED8; font-size: clamp(1.9rem, 5.8vw, 3.3rem); line-height: 1.05; white-space: nowrap; margin-top: 0.15rem;
    clip-path: inset(-15% 100% -15% 0);
    animation: kpSplashWrite 0.6s cubic-bezier(0.45, 0, 0.25, 1) 1.6s forwards;
}}
@keyframes kpSplashPop {{ from {{ transform: scale(0.3) rotate(-18deg); opacity: 0; }} to {{ transform: scale(1) rotate(0); opacity: 1; }} }}
@keyframes kpSplashWrite {{ to {{ clip-path: inset(-10% 0 -10% 0); }} }}
@keyframes kpSplashPencil {{
    0% {{ left: 0; opacity: 1; }}
    92% {{ left: 100%; opacity: 1; }}
    100% {{ left: 100%; opacity: 0; }}
}}
@keyframes kpSplashMark {{ from {{ opacity: 1; }} to {{ transform: scaleX(1); opacity: 1; }} }}
@keyframes kpSplashSub {{ to {{ opacity: 1; transform: translateY(0); }} }}
@keyframes kpSplashOut {{ to {{ opacity: 0; transform: translateY(-4%); visibility: hidden; }} }}
@media (prefers-reduced-motion: reduce) {{
    .kp-splash {{ animation: kpSplashOut 0.3s ease 0.6s forwards; }}
    .kp-splash-logo, .kp-splash-title, .kp-splash-mark, .kp-splash-sub {{ animation: none; clip-path: none; transform: none; opacity: 1; }}
    .kp-splash-pencil {{ display: none; }}
}}
</style>
<div class="kp-splash" aria-hidden="true">
    <img class="kp-splash-logo" src="{logo}" alt=""/>
    <div class="kp-splash-word">
        <div class="kp-splash-title">{title}</div>
        <svg class="kp-splash-pencil" viewBox="0 0 24 24" aria-hidden="true">
            <g transform="translate(4 20) rotate(45) scale(0.42)">
                <polygon points="0,0 -6,-11 6,-11" fill="#FDE7B0" stroke="#0F172A" stroke-width="2.6" stroke-linejoin="round"/>
                <polygon points="0,0 -2.6,-4.8 2.6,-4.8" fill="#0F172A"/>
                <rect x="-6" y="-33" width="12" height="22" fill="#FACC15" stroke="#0F172A" stroke-width="2.6"/>
                <rect x="-6" y="-38" width="12" height="5" fill="#CBD5E1" stroke="#0F172A" stroke-width="2.6"/>
                <rect x="-6" y="-45" width="12" height="7" rx="3" fill="#F472B6" stroke="#0F172A" stroke-width="2.6"/>
            </g>
        </svg>
        <div class="kp-splash-mark"></div>
    </div>
    <div class="kp-splash-sub">{subtitle}</div>
</div>
"""


def render_splash_once() -> None:
    """Oturumun ilk açılışında logolu, kalemle yazılan giriş animasyonunu gösterir."""
    if not SPLASH_ENABLED or st.session_state.get("_splash_done"):
        return
    st.session_state["_splash_done"] = True
    # Açılış sayfasındaki logo yazısı, perde kalktıktan sonra yazılmaya başlasın
    st.session_state.setdefault("_lp_brand_delay", "2.9s")
    st.markdown(
        SPLASH_HTML.format(
            logo=LOGO_DATA_URI, title=html.escape(SPLASH_TITLE), subtitle=html.escape(SPLASH_SUBTITLE)
        ),
        unsafe_allow_html=True,
    )


render_splash_once()



def trigger_loader_bar() -> None:
    st.session_state["loader_nonce"] = uuid.uuid4().hex[:8]


def render_top_loader_bar() -> None:
    nonce = st.session_state.get("loader_nonce", "init")
    st.markdown(
        f'<div class="kp-top-loader" data-load-id="{html.escape(str(nonce))}"></div>',
        unsafe_allow_html=True,
    )


def render_loading_skeleton(placeholder: Any, lines: int = 3) -> None:
    bars = "".join(['<div class="kp-skel-line" style="width:94%;"></div>' for _ in range(max(2, lines))])
    placeholder.markdown(f'<div class="kp-skeleton-card">{bars}</div>', unsafe_allow_html=True)


# ==============================================================================
# YARDIMCI FONKSİYONLAR, KOTA YÖNETİMİ VE KALICI DURUM
# ==============================================================================
def _default_parent_stats() -> Dict[str, Any]:
    """Boş başlangıç değerleri. Buraya örnek veri yazılmaz: ekranda gerçek sanılır."""
    return {
        "student_name": "Öğrenci", "grade": "", "parent_name": "Velimiz", "parent_phone": "", "parent_email": "",
        "weekly_solved": 0, "correct": 0, "wrong": 0, "blank": 0, "active_days": 0,
        "strong_topic": "", "weak_topic": "",
    }


def _default_parent_announcements() -> List[Dict[str, str]]:
    return []


def _default_activity_log() -> List[Dict[str, str]]:
    return []


def current_user() -> Optional[Dict[str, Any]]:
    return st.session_state.get("user")


def current_user_id() -> Optional[int]:
    u = current_user()
    return int(u["id"]) if u else None


def load_persisted_state() -> Dict[str, Any]:
    """Giriş yapan kullanıcının kayıtlı durumu (her kullanıcıya ayrı)."""
    uid = current_user_id()
    return db.load_state(uid) if uid else {}


def save_persisted_state() -> None:
    payload = {
        "backpack_cart": st.session_state.get("backpack_cart", {}),
        "selected_tier_id": st.session_state.get("selected_tier_id", SUBSCRIPTION_TIERS[1]["id"]),
        "used_question_quota": int(st.session_state.get("used_question_quota", 0)),
        "used_coach_quota": int(st.session_state.get("used_coach_quota", 0)),
        "remaining_question_quota": int(st.session_state.get("remaining_question_quota", 0)),
        "remaining_coach_quota": int(st.session_state.get("remaining_coach_quota", 0)),
        "parent_student_stats": st.session_state.get("parent_student_stats", _default_parent_stats()),
        "parent_announcements": st.session_state.get("parent_announcements", _default_parent_announcements()),
        "activity_log": st.session_state.get("activity_log", _default_activity_log()),
        "question_bank_2028": st.session_state.get("question_bank_2028", []),
        "error_notebook_2028": st.session_state.get("error_notebook_2028", []),
        "b2b_org_cache": st.session_state.get("b2b_org_cache"),
        "last_b2b_summary": st.session_state.get("last_b2b_summary", ""),
        "active_plan": st.session_state.get("active_plan"),
        "reviews_completed": int(st.session_state.get("reviews_completed", 0)),
        "photo_solves": int(st.session_state.get("photo_solves", 0)),
    }
    uid = current_user_id()
    if not uid:
        return
    try:
        db.save_state(uid, payload)
    except Exception:
        pass


def attach_logo_to_doc(doc: Document, width_in: float = 1.15) -> None:
    if not LOGO_PNG_BYTES:
        return
    try:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(4)
        p.add_run().add_picture(io.BytesIO(LOGO_PNG_BYTES), width=Inches(width_in))
    except Exception:
        pass


def resolve_gemini_api_key() -> Optional[str]:
    key: Optional[str] = None
    try:
        if "GEMINI_API_KEY" in st.secrets:
            key = str(st.secrets["GEMINI_API_KEY"]).strip()
    except Exception:
        key = None
    if not key:
        env_val = os.environ.get("GEMINI_API_KEY", "").strip()
        if env_val:
            key = env_val
    return key if key else None


def resolve_iyzico_config() -> Tuple[str, str, str]:
    api_key = ""
    secret_key = ""
    base_url = "https://sandbox-api.iyzipay.com"
    try:
        if "iyzico" in st.secrets:
            sec = st.secrets["iyzico"]
            api_key = str(sec.get("api_key", "")).strip()
            secret_key = str(sec.get("secret_key", "")).strip()
            base_url = str(sec.get("base_url", base_url)).strip()
    except Exception:
        pass
    if not api_key:
        for k_name in ("IYZICO_API_KEY", "IYSU_API_KEY"):
            val = os.environ.get(k_name, "").strip()
            if val:
                api_key = val
                break
            try:
                if k_name in st.secrets:
                    api_key = str(st.secrets[k_name]).strip()
                    if api_key:
                        break
            except Exception:
                pass
    if not secret_key:
        for s_name in ("IYZICO_SECRET_KEY", "IYSU_SECRET_KEY"):
            val = os.environ.get(s_name, "").strip()
            if val:
                secret_key = val
                break
            try:
                if s_name in st.secrets:
                    secret_key = str(st.secrets[s_name]).strip()
                    if secret_key:
                        break
            except Exception:
                pass
    env_url = os.environ.get("IYZICO_BASE_URL", "").strip()
    if env_url:
        base_url = env_url
    else:
        try:
            if "IYZICO_BASE_URL" in st.secrets and str(st.secrets["IYZICO_BASE_URL"]).strip():
                base_url = str(st.secrets["IYZICO_BASE_URL"]).strip()
        except Exception:
            pass
    return api_key, secret_key, base_url


def _secret(path: str, default: str = "") -> str:
    """secrets.toml'dan 'bolum.anahtar' biçiminde değer okur."""
    try:
        node: Any = st.secrets
        for part in path.split("."):
            node = node[part]
        return str(node).strip()
    except Exception:
        return default


def client_ip() -> str:
    try:
        fwd = st.context.headers.get("X-Forwarded-For", "")
        if fwd:
            return fwd.split(",")[0].strip()
        return st.context.headers.get("X-Real-Ip", "") or "127.0.0.1"
    except Exception:
        return "127.0.0.1"


APP_PUBLIC_URL = "https://kursunkalemdijitalokul.com.tr"


def iyzico_callback_url() -> str:
    """iyzico ödeme bitince kartı bu adrese POST eder. Streamlit POST kabul etmediği için araya küçük bir
    yönlendirme fonksiyonu konur (Supabase Edge Function: iyzico-callback); o da ziyaretçiyi ?odeme=<token> ile siteye döndürür."""
    return (_secret("iyzico.callback_url") or _secret("app_url") or APP_PUBLIC_URL).strip()


def iyzico_is_live() -> bool:
    return "sandbox" not in resolve_iyzico_config()[2]


def initialize_iyzico_checkout(
    buyer_name: str,
    buyer_surname: str,
    buyer_email: str,
    buyer_phone: str,
    amount_try: float,
    basket_title: str,
    identity_number: str = "",
) -> Dict[str, Any]:
    api_key, secret_key, base_url = resolve_iyzico_config()
    if not api_key or not secret_key:
        return {
            "status": "failure",
            "errorMessage": (
                "IYZICO_API_KEY ve IYZICO_SECRET_KEY tanımlı değil. "
                "Streamlit Secrets veya ortam değişkenlerine anahtarlarınızı ekleyin."
            ),
        }
    options = {"api_key": api_key, "secret_key": secret_key, "base_url": base_url}
    price_str = f"{max(1.0, float(amount_try)):.2f}"
    user = current_user() or {}
    full_name = f"{buyer_name.strip()} {buyer_surname.strip()}".strip() or user.get("name", "Müşteri")
    # iyzico T.C. kimlik no ister; kullanıcı girmezse secrets'taki varsayılan kullanılır.
    identity = identity_number.strip() or _secret("iyzico.identity_number", "11111111111")
    address = _secret("iyzico.address", "Türkiye")
    city = _secret("iyzico.city", "Istanbul")
    request = {
        "locale": "tr",
        "conversationId": f"KP28-{uuid.uuid4().hex[:12]}",
        "price": price_str,
        "paidPrice": price_str,
        "currency": "TRY",
        "basketId": f"B28-{uuid.uuid4().hex[:12]}",
        "paymentGroup": "PRODUCT",
        "callbackUrl": iyzico_callback_url(),
        "enabledInstallments": [1, 2, 3, 6, 9, 12],
        "buyer": {
            "id": f"U{user.get('id', 0)}",
            "name": buyer_name.strip() or full_name,
            "surname": buyer_surname.strip() or "-",
            "gsmNumber": buyer_phone.strip() or "+900000000000",
            "email": buyer_email.strip() or user.get("email", ""),
            "identityNumber": identity,
            "registrationAddress": address,
            "ip": client_ip(),
            "city": city,
            "country": "Turkey",
        },
        "shippingAddress": {"contactName": full_name, "city": city, "country": "Turkey", "address": address},
        "billingAddress": {"contactName": full_name, "city": city, "country": "Turkey", "address": address},
        "basketItems": [
            {
                "id": "BI_KP28_101",
                "name": basket_title[:120],
                "category1": "Dijital Eğitim 2027",
                "itemType": "VIRTUAL",
                "price": price_str,
            }
        ],
    }
    checkout_form_initialize = iyzipay.CheckoutFormInitialize().create(request, options)
    raw_res = checkout_form_initialize.read().decode("utf-8")
    return json.loads(raw_res)


def retrieve_iyzico_checkout(token: str) -> Dict[str, Any]:
    """Ödeme formunun sonucunu iyzico'dan sorgular. paymentStatus == 'SUCCESS' ise ödeme alınmıştır."""
    api_key, secret_key, base_url = resolve_iyzico_config()
    options = {"api_key": api_key, "secret_key": secret_key, "base_url": base_url}
    res = iyzipay.CheckoutForm().retrieve({"locale": "tr", "token": token}, options)
    return json.loads(res.read().decode("utf-8"))


def get_gemini_client() -> genai.Client:
    api_key = resolve_gemini_api_key()
    if not api_key:
        raise RuntimeError(
            "GEMINI_API_KEY bulunamadı. Lütfen Streamlit Secrets veya ortam "
            "değişkenlerinde GEMINI_API_KEY tanımlayın."
        )
    return genai.Client(api_key=api_key)


def call_gemini_text(
    prompt: str,
    system_instruction: str,
    model: str = DEFAULT_MODEL,
) -> str:
    client = get_gemini_client()
    candidate_models = [DEFAULT_MODEL, FALLBACK_MODEL]
    if model and model not in (
        "gemini-2.5-pro",
        "gemini-3.1-pro-preview",
        "gemini-2.5-flash-lite",
    ):
        candidate_models.insert(0, model)

    deduped_models: List[str] = []
    for m in candidate_models:
        if m and m not in deduped_models:
            deduped_models.append(m)

    errors_by_model: List[str] = []
    for candidate_model in deduped_models:
        for attempt in range(3):
            try:
                response = client.models.generate_content(
                    model=candidate_model,
                    contents=prompt,
                    config=types.GenerateContentConfig(
                        system_instruction=system_instruction,
                        temperature=0.7,
                    ),
                )
                text = getattr(response, "text", None)
                if not text:
                    raise RuntimeError("Modelden boş yanıt döndü.")
                return text.strip()
            except Exception as exc:
                err_str = str(exc)
                errors_by_model.append(f"[{candidate_model}] {err_str}")
                if "404" in err_str or "NOT_FOUND" in err_str:
                    break
                if any(tok in err_str for tok in ("503", "UNAVAILABLE", "429", "RESOURCE_EXHAUSTED", "overloaded")):
                    time.sleep(1.2 * (attempt + 1))
                    continue
                break

    raise RuntimeError(f"Model çağrısı başarısız oldu: {' | '.join(errors_by_model[-2:])}")


def call_gemini_vision(image_bytes: bytes, mime_type: str, prompt: str, system_instruction: str) -> str:
    """Fotoğraftaki soruyu Gemini'ye gönderir (çok kipli istek)."""
    client = get_gemini_client()
    errors: List[str] = []
    for model_name in [DEFAULT_MODEL, FALLBACK_MODEL]:
        try:
            response = client.models.generate_content(
                model=model_name,
                contents=[types.Part.from_bytes(data=image_bytes, mime_type=mime_type), prompt],
                config=types.GenerateContentConfig(system_instruction=system_instruction, temperature=0.4),
            )
            text = getattr(response, "text", None)
            if text:
                return text.strip()
            errors.append(f"[{model_name}] boş yanıt")
        except Exception as exc:
            errors.append(f"[{model_name}] {exc}")
    raise RuntimeError("Görsel çözüm başarısız: " + " | ".join(errors[-2:]))


# ==============================================================================
# ÖĞRENME KAYITLARI, SERİ & ROZETLER
# ==============================================================================
def user_progress(uid: int) -> Dict[str, Any]:
    days = db.activity_days(uid)
    active = [d["day"] for d in days if d["solved"] > 0]
    today_row = next((d for d in days if d["day"] == date.today().isoformat()), None)
    user = db.get_user(uid) or {}
    return {
        "streak": gamify.streak(active),
        "solved_today": int(today_row["solved"]) if today_row else 0,
        "goal": int(user.get("daily_goal", 20)),
        "total_solved": sum(int(d["solved"]) for d in days),
    }


def check_and_award_badges() -> List[str]:
    """Yeni kazanılan rozetleri verir, ekranda kutlar ve adlarını döner."""
    uid = current_user_id()
    if not uid:
        return []
    prog = user_progress(uid)
    last = db.recent_exam_results(uid, 1)
    ctx = {
        "streak": prog["streak"],
        "total_solved": prog["total_solved"],
        "exams": db.exam_count(uid),
        "last_exam_size": (last[0]["correct"] + last[0]["wrong"] + last[0]["blank"]) if last else 0,
        "last_exam_accuracy": last[0]["accuracy"] if last else 0,
        "reviews_completed": int(st.session_state.get("reviews_completed", 0)),
        "photo_solves": int(st.session_state.get("photo_solves", 0)),
        "assignments_done": len([a for a in db.student_assignments(uid) if a.get("submitted_at")]),
    }
    new_names: List[str] = []
    for code in gamify.earned_badges(ctx):
        if db.award_badge(uid, code):
            name = gamify.BADGES[code][0]
            new_names.append(name)
            st.toast(f"Yeni rozet: {name}!", icon=":material/military_tech:")
    if new_names:
        st.balloons()
    return new_names


def record_exam(correct: int, wrong: int, blank: int, source: str, assignment_id: Optional[int] = None) -> None:
    """Deneme sonucunu kalıcı kayıtlara işler: günlük aktivite, sonuç geçmişi, ödev teslimi, rozetler."""
    uid = current_user_id()
    if not uid:
        return
    db.record_practice(uid, correct, wrong, blank)
    db.add_exam_result(uid, source, correct, wrong, blank, assignment_id)
    graded = correct + wrong
    acc = 100.0 * correct / graded if graded else 0.0
    if graded >= 3 and acc >= 80:
        st.session_state["celebrate"] = "Tam isabet!" if acc >= 100 else "Harika iş!"
        st.balloons()
    if assignment_id:
        db.submit_assignment(assignment_id, uid, correct, wrong, blank)
    check_and_award_badges()


def badge_svg(color: str, earned: bool, code: str = "seri_7") -> str:
    fill = color if earned else "#CBD5E1"
    stroke = "#0F172A" if earned else "#94A3B8"
    return (
        f'<svg aria-hidden="true" width="44" height="44" viewBox="0 0 48 48">'
        f'<path d="M16 4h16l-4 12h-8z" fill="{stroke}" opacity="0.25"/>'
        f'<circle cx="24" cy="28" r="15" fill="{fill}" stroke="{stroke}" stroke-width="2.5"/>'
        f'<g transform="translate(24 28) scale(0.78) translate(-12 -12)">{gamify.badge_glyph(code, fill)}</g></svg>'
    )


def render_badge_grid(earned: Dict[str, str]) -> None:
    cells = []
    for code, (name, how, color) in gamify.BADGES.items():
        got = code in earned
        when = datetime.fromisoformat(earned[code]).strftime("%d.%m.%Y") if got else how
        cells.append(
            f'<div class="kp-badge {"kp-badge-on" if got else "kp-badge-off"}">{badge_svg(color, got, code)}'
            f'<div class="kp-badge-name">{html.escape(name)}</div>'
            f'<div class="kp-badge-sub">{html.escape(when)}</div></div>'
        )
    st.markdown(f'<div class="kp-badge-grid">{"".join(cells)}</div>', unsafe_allow_html=True)


TEACHER_BADGE_REFRESH_MIN = 10


def teacher_badges_cached(teacher_id: int, force: bool = False) -> Dict[str, Dict[str, Any]]:
    """Rozet durumunu oturumda saklar; en fazla 10 dakikada bir yeniden hesaplar (her tıklamada 20+ sorgu atılmasın)."""
    key = f"_tbadges_{teacher_id}"
    cached = st.session_state.get(key)
    if cached and not force and (time.time() - cached["at"]) < TEACHER_BADGE_REFRESH_MIN * 60:
        return cached["status"]
    earned = db.user_badges(teacher_id)
    if FOUNDER_ALL_BADGES and is_team_admin(db.get_user(teacher_id)):
        for code in gamify.TEACHER_BADGES:
            if code not in earned:
                db.award_badge(teacher_id, code)
    status = db.teacher_badge_status(teacher_id)
    for code, st_ in status.items():
        if st_["earned"] and code not in earned and db.award_badge(teacher_id, code):
            st.toast(f"Yeni rozet: {gamify.TEACHER_BADGES[code][0]}", icon=":material/military_tech:")
    st.session_state[key] = {"at": time.time(), "status": status}
    return status


def render_teacher_badges(teacher_id: int, compact: bool = False) -> None:
    """Öğretmen rozetleri: kazanılanlar renkli, kazanılmayanlar gri ve ilerlemesiyle."""
    status = teacher_badges_cached(teacher_id)
    earned = db.user_badges(teacher_id)
    n_earned = sum(1 for c in gamify.TEACHER_BADGES if c in earned)
    st.markdown(
        f'<h2 class="kp-section-title" style="margin-top:1.2rem;">Rozetlerim '
        f'<span style="font-size:1rem;color:#64748B;">({n_earned}/{len(gamify.TEACHER_BADGES)})</span></h2>'
        + ("" if compact else '<p class="kp-section-sub">Rozetler miktarı değil, öğrencilerinize gerçekten yarayan işi ödüllendirir.</p>'),
        unsafe_allow_html=True,
    )
    cells = []
    for code, (name, how, color) in gamify.TEACHER_BADGES.items():
        got = code in earned
        sub = (f"{datetime.fromisoformat(earned[code]).strftime('%d.%m.%Y')}" if got
               else f"{how} · {status.get(code, {}).get('progress', '')}")
        cells.append(
            f'<div class="kp-badge {"kp-badge-on" if got else "kp-badge-off"}">{badge_svg(color, got, code)}'
            f'<div class="kp-badge-name">{html.escape(name)}</div><div class="kp-badge-sub">{html.escape(sub)}</div></div>'
        )
    st.markdown(f'<div class="kp-badge-grid">{"".join(cells)}</div>', unsafe_allow_html=True)


def coach_of_week_html(w: Optional[Dict[str, Any]], public: bool = False, me: Optional[int] = None) -> str:
    """Haftanın Koçu kartı. public=True: tanıtım sayfası (öğrencinin adı yazılmaz, koçun soyadı kısaltılır)."""
    cup = gamify.badge_icon("t_haftanin_kocu", "#EA580C", 54)
    if not w:
        return (f'<div class="kp-cow empty">{cup}<div><small>HAFTANIN KOÇU</small><b>Her pazartesi açıklanır</b>'
                f'<span>Geçen haftayı platformda zirvede bitiren koçluk öğrencisinin koçu, bir hafta boyunca bu ünvanı taşır.</span></div></div>')
    coach = short_student_name(w["coach_name"]) if public else w["coach_name"]
    who = "Koçluk öğrencisi" if public else f'Öğrencisi {html.escape(short_student_name(w["student_name"]))}'
    mine = me is not None and int(w["coach_id"]) == int(me)
    title = "Tebrikler, Haftanın Koçu sizsiniz!" if mine else html.escape(coach)
    return (f'<div class="kp-cow{" mine" if mine else ""}">{cup}<div><small>HAFTANIN KOÇU · {html.escape(week_label(w["week"]))}</small>'
            f'<b>{title}</b><span>{who} haftayı <strong>{int(w["active_days"])}/7 gün</strong> çalışıp '
            f'<strong>{int(w["weekly_solved"])} soru</strong> çözerek zirvede bitirdi.</span></div></div>')


def coach_badges_html(coach_id: int) -> str:
    """Koçun kazandığı koçluk rozetleri (öğrenci ve veliye gösterilir); yoksa boş metin."""
    earned = db.user_badges(int(coach_id))
    chips = [
        f'<span style="display:inline-flex;align-items:center;gap:0.35rem;margin:0.35rem 0.5rem 0 0;font-size:0.8rem;'
        f'font-weight:700;color:#334155">{gamify.badge_icon(c, gamify.TEACHER_BADGES[c][2], 22)}{html.escape(gamify.TEACHER_BADGES[c][0])}</span>'
        for c in gamify.COACH_BADGE_CODES if c in earned
    ]
    return "".join(chips)


def clear_page_ephemeral_state(target_page: str) -> None:
    if target_page != "Öğrenci Portalı & Çözüm":
        st.session_state.pop("last_exam_report", None)
    if target_page != "Öğrenci Röntgeni":
        st.session_state.pop("xray_last_scan", None)


def _nav_to(page_name: str) -> None:
    """Menü düğmesinin geri çağrısı: Streamlit bunu sayfa çizilmeden önce çalıştırır."""
    if page_name in PAGES:
        clear_page_ephemeral_state(page_name)
        st.session_state.active_page = page_name
        trigger_loader_bar()


def navigate_to(page_name: str) -> None:
    if page_name in PAGES:
        clear_page_ephemeral_state(page_name)
        st.session_state.active_page = page_name
        trigger_loader_bar()
        st.rerun()


def record_activity(module_name: str, summary: str) -> None:
    logs: List[Dict[str, str]] = st.session_state.setdefault("activity_log", [])
    logs.insert(
        0,
        {
            "time": datetime.now().strftime("%H:%M:%S"),
            "module": module_name,
            "summary": summary,
        },
    )
    st.session_state["activity_log"] = logs[:15]
    save_persisted_state()


def get_tier_by_id(tier_id: str) -> Dict[str, Any]:
    return next((t for t in SUBSCRIPTION_TIERS if t["id"] == tier_id), SUBSCRIPTION_TIERS[1])


def ensure_bag_initialized() -> None:
    if "backpack_cart" not in st.session_state or not isinstance(st.session_state["backpack_cart"], dict):
        default_id = st.session_state.get("selected_tier_id", SUBSCRIPTION_TIERS[1]["id"])
        st.session_state["backpack_cart"] = {default_id: 1}


def get_bag_items() -> Dict[str, int]:
    ensure_bag_initialized()
    cleaned: Dict[str, int] = {}
    for k, v in st.session_state["backpack_cart"].items():
        try:
            qty = int(v)
        except Exception:
            qty = 0
        if qty > 0:
            cleaned[str(k)] = qty
    st.session_state["backpack_cart"] = cleaned
    return cleaned


def get_bag_summary() -> Dict[str, Any]:
    bag = get_bag_items()
    entries: List[Dict[str, Any]] = []
    total_monthly_price = 0
    total_monthly_quota = 0
    total_coach_quota = 0
    total_count = 0

    for tid, qty in bag.items():
        tier = get_tier_by_id(tid)
        line_price = int(tier["monthly_price"]) * qty
        line_quota = int(tier["monthly_quota"]) * qty
        line_coach = int(tier["coach_quota"]) * qty

        total_monthly_price += line_price
        total_monthly_quota += line_quota
        total_coach_quota += line_coach
        total_count += qty

        entries.append(
            {
                "tier": tier,
                "qty": qty,
                "line_price": line_price,
                "line_quota": line_quota,
                "line_coach": line_coach,
            }
        )

    if entries:
        title = entries[0]["tier"]["name"] if len(entries) == 1 else f"Ofis Çantası ({total_count} Paket)"
        segment = entries[0]["tier"]["segment"] if len(entries) == 1 else "Karma / Çoklu Paket"
        badge = entries[0]["tier"]["badge"] if len(entries) == 1 else f"{len(entries)} Çeşit"
    else:
        title = "Boş Çanta"
        segment = "Seçim Bekleniyor"
        badge = "0 Paket"

    return {
        "id": "backpack_bundle",
        "name": title,
        "segment": segment,
        "badge": badge,
        "monthly_price": total_monthly_price,
        "monthly_quota": total_monthly_quota,
        "coach_quota": total_coach_quota,
        "total_count": total_count,
        "entries": entries,
        "has_coaching": any(e["tier"]["id"] == "kocluk" for e in entries),
    }


def is_dev_mode() -> bool:
    """Geliştirme modu: ödeme olmadan kota açan simülasyon butonu sadece burada görünür.
    Açmak için secrets.toml'a dev_mode = true ekle ya da KK_DEV_MODE=1 ortam değişkenini ver."""
    if os.environ.get("KK_DEV_MODE", "").strip() == "1":
        return True
    try:
        return bool(st.secrets.get("dev_mode", False))
    except Exception:
        return False


BILLING_MONTHS = {"Aylık Abonelik": 1, "3 Aylık (%10 İndirim)": 3, "Yıllık (%20 İndirim)": 12}


def get_active_plan() -> Dict[str, Any]:
    """Kotayı belirleyen paket. Çantadaki paketler değil, ödemesi doğrulanmış paket geçerlidir.
    Paket süresi bitince ücretsiz pakete dönülür; kullanım her 30 günde bir sıfırlanır."""
    if is_dev_mode():
        return get_bag_summary()
    plan = st.session_state.get("active_plan")
    if not isinstance(plan, dict):
        return dict(FREE_PLAN)
    now = datetime.now()
    try:
        if plan.get("expires_at") and now > datetime.fromisoformat(plan["expires_at"]):
            st.session_state["active_plan"] = None
            st.session_state["used_question_quota"] = 0
            st.session_state["used_coach_quota"] = 0
            return dict(FREE_PLAN)
        period_start = datetime.fromisoformat(plan["period_start"])
        if now >= period_start + timedelta(days=30):
            while now >= period_start + timedelta(days=30):
                period_start += timedelta(days=30)
            plan["period_start"] = period_start.isoformat(timespec="seconds")
            st.session_state["used_question_quota"] = 0
            st.session_state["used_coach_quota"] = 0
    except Exception:
        pass
    return plan


def activate_plan(summary: Dict[str, Any], billing_cycle: str) -> None:
    """Ödeme doğrulandıktan sonra çantadaki paketleri aktif paket yapar."""
    now = datetime.now()
    months = BILLING_MONTHS.get(billing_cycle, 1)
    st.session_state["active_plan"] = {
        "name": summary["name"],
        "segment": summary.get("segment", ""),
        "badge": summary.get("badge", ""),
        "monthly_price": int(summary["monthly_price"]),
        "monthly_quota": int(summary["monthly_quota"]),
        "coach_quota": int(summary["coach_quota"]),
        "total_count": int(summary.get("total_count", 1)),
        "billing_cycle": billing_cycle,
        "started_at": now.isoformat(timespec="seconds"),
        "period_start": now.isoformat(timespec="seconds"),
        "expires_at": (now + timedelta(days=30 * months)).isoformat(timespec="seconds"),
        "has_coaching": bool(summary.get("has_coaching")),
    }
    sync_plan_quotas(st.session_state["active_plan"], reset_usage=True)
    if st.session_state["active_plan"]["has_coaching"] and current_user_id():
        try:
            db.assign_coach(current_user_id(), st.session_state["active_plan"]["expires_at"], "",
                            (current_user() or {}).get("grade") or "")
        except ValueError:
            pass  # boşta koç yoksa Seviyem > Koçum sekmesi açıldığında tekrar denenir


def sync_plan_quotas(summary: Dict[str, Any], reset_usage: bool = False) -> None:
    if reset_usage:
        st.session_state["used_question_quota"] = 0
        st.session_state["used_coach_quota"] = 0

    used_q = max(0, int(st.session_state.get("used_question_quota", 0)))
    used_c = max(0, int(st.session_state.get("used_coach_quota", 0)))
    total_q = max(0, int(summary["monthly_quota"]))
    total_c = max(0, int(summary["coach_quota"]))

    if used_q > total_q:
        used_q = total_q
        st.session_state["used_question_quota"] = used_q
    if used_c > total_c:
        used_c = total_c
        st.session_state["used_coach_quota"] = used_c

    st.session_state["remaining_question_quota"] = max(0, total_q - used_q)
    st.session_state["remaining_coach_quota"] = max(0, total_c - used_c)
    save_persisted_state()


def cb_add_tier_to_bag(tier_id: str, qty: int = 1) -> None:
    bag = dict(get_bag_items())
    bag[tier_id] = bag.get(tier_id, 0) + max(1, int(qty))
    st.session_state["backpack_cart"] = bag
    st.session_state["selected_tier_id"] = tier_id
    sync_plan_quotas(get_active_plan(), reset_usage=False)
    tier = get_tier_by_id(tier_id)
    record_activity("Ofis Çantası", f"{tier['name']} çantaya eklendi")


def cb_update_bag_qty(tier_id: str, delta: int) -> None:
    bag = dict(get_bag_items())
    if tier_id not in bag:
        return
    new_qty = bag[tier_id] + delta
    tier = get_tier_by_id(tier_id)
    if new_qty <= 0:
        del bag[tier_id]
        record_activity("Ofis Çantası", f"{tier['name']} çantadan çıkarıldı")
    else:
        bag[tier_id] = new_qty
        record_activity("Ofis Çantası", f"{tier['name']} adedi {new_qty} yapıldı")
    st.session_state["backpack_cart"] = bag
    if bag:
        st.session_state["selected_tier_id"] = next(iter(bag.keys()))
    sync_plan_quotas(get_active_plan(), reset_usage=False)


def cb_clear_bag() -> None:
    st.session_state["backpack_cart"] = {}
    sync_plan_quotas(get_active_plan(), reset_usage=False)
    record_activity("Ofis Çantası", "Çantadaki tüm paketler silindi")


def consume_quota(kind: str, amount: int = 1) -> Tuple[bool, str]:
    summary = get_active_plan()
    sync_plan_quotas(summary, reset_usage=False)

    if kind == "question":
        rem = int(st.session_state.get("remaining_question_quota", 0))
        if rem < amount:
            return False, (
                f"Aktif paketinizde ({summary['name']}) yeterli soru üretim kotası kalmadı "
                f"(Kalan: {rem}, İstenen: {amount}). Paketler vitrininden paket ekleyebilirsiniz."
            )
        st.session_state["used_question_quota"] = int(st.session_state.get("used_question_quota", 0)) + amount
        sync_plan_quotas(summary, reset_usage=False)
        return True, ""

    rem_c = int(st.session_state.get("remaining_coach_quota", 0))
    if rem_c < amount:
        return False, (
            f"Aktif paketinizde ({summary['name']}) Dijimentor plan kotası doldu "
            f"(Kalan: {rem_c}). Paketler vitrininden paket ekleyebilirsiniz."
        )
    st.session_state["used_coach_quota"] = int(st.session_state.get("used_coach_quota", 0)) + amount
    sync_plan_quotas(summary, reset_usage=False)
    return True, ""


def refund_quota(kind: str, amount: int = 1) -> None:
    if kind == "question":
        st.session_state["used_question_quota"] = max(
            0, int(st.session_state.get("used_question_quota", 0)) - amount
        )
    else:
        st.session_state["used_coach_quota"] = max(
            0, int(st.session_state.get("used_coach_quota", 0)) - amount
        )
    sync_plan_quotas(get_active_plan(), reset_usage=False)


def add_to_question_bank(
    grade: str,
    branch: str,
    outcome: str,
    difficulty: str,
    content_text: str,
) -> None:
    bank: List[Dict[str, str]] = st.session_state.setdefault("question_bank_2028", [])
    bank.insert(
        0,
        {
            "id": uuid.uuid4().hex[:6].upper(),
            "date": datetime.now().strftime("%d.%m.%Y %H:%M"),
            "grade": grade,
            "branch": branch,
            "outcome": outcome,
            "difficulty": difficulty,
            "content": content_text,
        },
    )
    st.session_state["question_bank_2028"] = bank[:40]
    save_persisted_state()


def add_to_error_notebook(
    question_num: int,
    question_text: str,
    user_ans: str,
    correct_ans: str,
    elapsed_sec: float,
) -> None:
    nb: List[Dict[str, Any]] = st.session_state.setdefault("error_notebook_2028", [])
    now = datetime.now()
    diag = "Süre / Dikkat Baskısı" if elapsed_sec > 90 else "Çeldirici / Kavram İncelemesi"
    nb.insert(
        0,
        {
            "id": uuid.uuid4().hex[:6].upper(),
            "num": question_num,
            "date": now.strftime("%d.%m.%Y %H:%M"),
            "review_1d": (now + timedelta(days=1)).strftime("%d.%m.%Y"),
            "review_3d": (now + timedelta(days=3)).strftime("%d.%m.%Y"),
            "review_7d": (now + timedelta(days=7)).strftime("%d.%m.%Y"),
            "user_ans": user_ans,
            "correct_ans": correct_ans,
            "elapsed_sec": round(elapsed_sec, 1),
            "diagnosis": diag,
            "question_text": question_text,
            "stage": 0,
            "done": False,
        },
    )
    st.session_state["error_notebook_2028"] = nb[:50]
    save_persisted_state()


# ==============================================================================
# GÜÇLÜ SORU AYRIŞTIRICI & DOCX ÜRETİCİLERİ
# ==============================================================================
def extract_answer_key(raw_text: str) -> Dict[int, str]:
    if not raw_text.strip():
        return {}

    parts = re.split(
        r"(?:^|\n)#*\s*(?:Cevap\s*Anahtar\w*|Yanıt\s*Anahtar\w*)[^\n]*",
        raw_text,
        maxsplit=1,
        flags=re.IGNORECASE,
    )
    key_map: Dict[int, str] = {}

    patterns = [
        r"(?:Soru\s*)?(\d+)\s*[\.\-\:\)\]]\s*\**\s*([A-D])\b",
        r"(\d+)\s*\.\s*Soru\s*[\:\-\)\]]\s*\**\s*([A-D])\b",
        r"\b(\d+)\s*[-–—]\s*\**\s*([A-D])\b",
    ]

    if len(parts) > 1:
        for pat in patterns:
            for m in re.finditer(pat, parts[1], flags=re.IGNORECASE):
                q_num = int(m.group(1))
                ans_letter = m.group(2).upper()
                if q_num not in key_map:
                    key_map[q_num] = ans_letter

    q_blocks = re.split(
        r"(?=(?:^|\n)\s*(?:#+\s*)?(?:\*{0,2})\s*(?:Soru\s*\d+|\d+\s*[\.\)]))",
        parts[0],
        flags=re.IGNORECASE,
    )
    for blk in q_blocks:
        num_m = re.match(r"^\s*(?:#+\s*)?(?:\*{0,2})\s*(?:Soru\s*)?(\d+)\b", blk, flags=re.IGNORECASE)
        if not num_m:
            continue
        q_num = int(num_m.group(1))
        if q_num in key_map:
            continue
        ans_m = re.search(
            r"(?:Doğru\s*(?:Cevap|Yanıt)|Cevap|Yanıt)\s*[\:\-–]\s*\**\s*([A-D])\b",
            blk,
            flags=re.IGNORECASE,
        )
        if ans_m:
            key_map[q_num] = ans_m.group(1).upper()

    return key_map


def parse_quiz_questions(raw_text: str) -> List[Dict[str, Any]]:
    if not raw_text.strip():
        return []

    answer_map = extract_answer_key(raw_text)
    main_body = re.split(
        r"(?:^|\n)\s*#*\s*(?:Cevap\s*Anahtar\w*|Yanıt\s*Anahtar\w*)",
        raw_text,
        maxsplit=1,
        flags=re.IGNORECASE,
    )[0].strip()

    if not main_body:
        return []

    header_split_pattern = (
        r"(?=(?:^|\n)\s*(?:#{1,6}\s*)?(?:\*\*)?\s*(?:Soru\s+\d+|\d+\s*(?:\.\s*Soru|\)|\.\s+(?=[A-ZÇĞİÖŞÜ\"“'\*]))))"
    )
    raw_blocks = re.split(header_split_pattern, main_body, flags=re.IGNORECASE | re.MULTILINE)

    parsed: List[Dict[str, Any]] = []
    seen_nums: set[int] = set()

    for idx_b, block in enumerate(raw_blocks, start=1):
        text = block.strip()
        if len(text) < 15:
            continue

        num_match = re.match(
            r"^\s*(?:#{1,6}\s*)?(?:\*\*)?\s*(?:Soru\s+)?(\d+)\b",
            text,
            flags=re.IGNORECASE,
        )
        q_num = int(num_match.group(1)) if num_match else idx_b
        if q_num in seen_nums:
            q_num = max(seen_nums) + 1

        lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
        stem_lines: List[str] = []
        options: Dict[str, str] = {}
        current_opt: Optional[str] = None

        opt_pattern = re.compile(
            r"^\s*(?:[-*•]\s*)?(?:\*\*)?\s*([A-D])\s*[\)\.\:]\s*(?:\*\*)?\s*(.+)$",
            flags=re.IGNORECASE,
        )

        for ln in lines:
            if re.match(r"^\s*\[?(?:Redaksiyon|Çözüm|Cevap\s*Anahtar|Doğru\s*Cevap)", ln, flags=re.IGNORECASE):
                current_opt = None
                continue
            if re.match(r"^\s*[-_=]{3,}\s*$", ln):
                continue

            opt_m = opt_pattern.match(ln)
            if opt_m:
                letter = opt_m.group(1).upper()
                opt_val = re.sub(r"\*\*$", "", opt_m.group(2).strip()).strip()
                options[letter] = opt_val
                current_opt = letter
            elif current_opt:
                extra = re.sub(r"\*\*$", "", ln).strip()
                if extra:
                    options[current_opt] = f"{options[current_opt]} {extra}".strip()
            else:
                stem_lines.append(ln)

        if len(options) >= 2:
            ordered_opts = {k: options[k] for k in ["A", "B", "C", "D"] if k in options}
            for k, v in options.items():
                if k not in ordered_opts:
                    ordered_opts[k] = v

            seen_nums.add(q_num)
            parsed.append(
                {
                    "num": q_num,
                    "stem": "\n".join(stem_lines).strip(),
                    "options": ordered_opts,
                    "correct": answer_map.get(q_num),
                    "full_text": text,
                }
            )

    return parsed


def format_countdown(target: datetime) -> Tuple[int, int, int, int]:
    now = datetime.now()
    delta = target - now
    if delta.total_seconds() <= 0:
        return 0, 0, 0, 0
    total_seconds = int(delta.total_seconds())
    days = total_seconds // 86400
    hours = (total_seconds % 86400) // 3600
    minutes = (total_seconds % 3600) // 60
    seconds = total_seconds % 60
    return days, hours, minutes, seconds


def render_countdown_boxes(target: datetime) -> None:
    d, h, m, s = format_countdown(target)
    c1, c2, c3, c4 = st.columns(4)
    for col, val, lbl in [
        (c1, f"{d:03d}", "GÜN"),
        (c2, f"{h:02d}", "SAAT"),
        (c3, f"{m:02d}", "DAKİKA"),
        (c4, f"{s:02d}", "SANİYE"),
    ]:
        col.markdown(
            f"""
            <div class="kp-metric-box">
                <div class="kp-metric-num">{val}</div>
                <div class="kp-metric-lbl">{lbl}</div>
            </div>
            """,
            unsafe_allow_html=True,
        )


# Öğrenci sayfalarının renkli karşılama şeridi: (zemin, yazı rengi, el yazısı söz, karalamalar)
PAGE_HERO: Dict[str, Tuple[str, str, str, str]] = {
    "Animasyonlu Ders": ("#1D4ED8", "#FFFFFF", "Tahta canlansın!", "√49 ▶ 2⁵"),
    "Teneffüs": ("#FACC15", "#0F172A", "Zil çaldı!", "🎲 🍕 🚂"),
    "Seviyem": ("#7C3AED", "#FFFFFF", "Bakalım neredesin?", "6/6 ★ ↗"),
    "Soru & Redaksiyon Fabrikası": ("#0E7490", "#FFFFFF", "Bir soru daha!", "A B C D"),
    "Öğrenci Portalı & Çözüm": ("#DC2626", "#FFFFFF", "Süre başladı!", "⏱ ✓ ✓"),
    "Fotoğrafla Çöz": ("#0F766E", "#FFFFFF", "Çek, gönder, öğren!", "📷 ? !"),
    "Öğretmene Sor": ("#EA580C", "#FFFFFF", "Ben bilmem, öğretmenim bilir!", "? ✎ !"),
    "Dijimentor": ("#15803D", "#FFFFFF", "Bugün ne çalışsam? bitti!", "Pzt ✓ Sal"),
    "Öğrenci Röntgeni": ("#1E3A8A", "#FFFFFF", "İçini görelim!", "%80 ↗ ✓"),
    "Yanlış Müzesi": ("#BE185D", "#FFFFFF", "Yanlıştan korkma!", "✗ → ✓"),
    "Profilim & Rozetler": ("#B45309", "#FFFFFF", "Bunlar senin!", "🏅 ★ 🔥"),
    "Paketler & Abonelik Vitrini": ("#1D4ED8", "#FFFFFF", "Hangisi sana göre?", "✓ ✓ ✓"),
}


def hero_html(title: str, desc: str, bg: str, fg: str, soz: str, karalama: str, title_is_html: bool = False) -> str:
    marks = "".join(f"<i>{html.escape(x)}</i>" for x in karalama.split(" ")[:3])
    baslik = title if title_is_html else html.escape(title)
    return (f'<div class="kk-hero" style="--b:{bg};--y:{fg}"><div class="kk-hero-yazi"><span>{html.escape(soz)}</span><div class="kk-hero-bas" role="heading" aria-level="1">{baslik}</div>'
            f'<p>{html.escape(desc)}</p></div><div class="kk-hero-res" aria-hidden="true">{marks}<img src="{LOGO_DATA_URI}" alt=""/></div></div>')


def render_page_strip(page_name: str) -> None:
    title, desc = PAGE_DESCRIPTIONS.get(page_name, (page_name, "Kurşun Kalem Dijital Okul 2027 çalışma alanı."))
    if FUN_ACTIVE and page_name in PAGE_HERO:
        st.markdown(hero_html(title, desc, *PAGE_HERO[page_name]), unsafe_allow_html=True)
        return
    st.markdown(
        f"""
        <div class="kp-page-strip">
            <div>
                <h2 class="kp-page-strip-title">{html.escape(title)}</h2>
                <p class="kp-page-strip-desc">{html.escape(desc)}</p>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )


def build_test_docx(
    institution: str,
    branch: str,
    grade: str,
    learning_area: str,
    outcome: str,
    context_theme: str,
    generated_content: str,
) -> bytes:
    doc = Document()
    for section in doc.sections:
        section.top_margin = Inches(0.75)
        section.bottom_margin = Inches(0.75)
        section.left_margin = Inches(0.75)
        section.right_margin = Inches(0.75)

    attach_logo_to_doc(doc, width_in=1.15)
    title_p = doc.add_paragraph()
    title_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_run = title_p.add_run(f"{institution.upper()} — DEĞERLENDİRME TESTİ")
    title_run.bold = True
    title_run.font.size = Pt(14)
    title_run.font.color.rgb = RGBColor(30, 41, 82)

    sub_p = doc.add_paragraph()
    sub_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sub_run = sub_p.add_run(f"Branş: {branch}  |  Sınıf: {grade}  |  Öğrenme Alanı: {learning_area}")
    sub_run.font.size = Pt(10)
    sub_run.font.color.rgb = RGBColor(71, 85, 105)

    meta_p = doc.add_paragraph()
    meta_run = meta_p.add_run(
        f"Hedef Kazanım: {outcome}\nBağlam / Tema: {context_theme}\nTarih: {datetime.now().strftime('%d.%m.%Y')}"
    )
    meta_run.font.size = Pt(9.5)
    meta_run.font.color.rgb = RGBColor(51, 65, 85)

    doc.add_paragraph("─" * 78)

    for line in generated_content.splitlines():
        cleaned = line.strip()
        if not cleaned:
            continue
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.line_spacing = 1.15
        run = p.add_run(cleaned)
        run.font.size = Pt(10.5)
        if re.match(r"^(Soru\s*\d+|Cevap\s*Anahtarı|Çözüm)", cleaned, re.IGNORECASE):
            run.bold = True
            run.font.color.rgb = RGBColor(30, 41, 82)

    footer_p = doc.add_paragraph()
    footer_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    footer_run = footer_p.add_run(f"\n{BRAND_NAME} • 2027")
    footer_run.italic = True
    footer_run.font.size = Pt(8.5)
    footer_run.font.color.rgb = RGBColor(100, 116, 139)

    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer.getvalue()


def build_coach_docx(title_meta: str, plan_text: str) -> bytes:
    doc = Document()
    for section in doc.sections:
        section.top_margin = Inches(0.75)
        section.bottom_margin = Inches(0.75)
        section.left_margin = Inches(0.75)
        section.right_margin = Inches(0.75)

    attach_logo_to_doc(doc, width_in=1.15)
    h = doc.add_paragraph()
    h.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = h.add_run(f"{BRAND_NAME.upper()} — DİJİMENTOR ÇALIŞMA PLANI")
    r.bold = True
    r.font.size = Pt(14)
    r.font.color.rgb = RGBColor(30, 41, 82)

    m = doc.add_paragraph()
    mr = m.add_run(f"{title_meta}\nTarih: {datetime.now().strftime('%d.%m.%Y')}")
    mr.font.size = Pt(9.5)
    mr.font.color.rgb = RGBColor(71, 85, 105)

    doc.add_paragraph("─" * 78)

    for line in plan_text.splitlines():
        cleaned = line.strip()
        if not cleaned:
            continue
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.line_spacing = 1.15
        run = p.add_run(cleaned)
        run.font.size = Pt(10.5)
        if cleaned.startswith("#") or cleaned.endswith(":"):
            run.bold = True
            run.font.color.rgb = RGBColor(30, 41, 82)

    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer.getvalue()


def build_commercial_brief_docx(
    title: str,
    summary: Dict[str, Any],
    billing_cycle: str,
    installment: int,
    total_amount: int,
    extra_notes: str,
) -> bytes:
    doc = Document()
    for section in doc.sections:
        section.top_margin = Inches(0.75)
        section.bottom_margin = Inches(0.75)
        section.left_margin = Inches(0.75)
        section.right_margin = Inches(0.75)

    attach_logo_to_doc(doc, width_in=1.15)
    h = doc.add_paragraph()
    h.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = h.add_run(f"{BRAND_NAME.upper()} — OFİS ÇANTASI & ABONELİK ÖZETİ")
    r.bold = True
    r.font.size = Pt(14)
    r.font.color.rgb = RGBColor(30, 41, 82)

    sub = doc.add_paragraph()
    sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sub.add_run(f"{title}  |  Tarih: {datetime.now().strftime('%d.%m.%Y')}").font.size = Pt(9.5)

    doc.add_paragraph("─" * 78)

    lines: List[str] = [
        f"Çanta Durumu: {summary['name']} ({summary['total_count']} Adet Paket)",
        f"Aylık Liste Toplamı: {summary['monthly_price']:,} ₺".replace(",", "."),
        f"Tercih Edilen Dönem: {billing_cycle}",
        f"Hesaplanan Toplam Tutar: {total_amount:,} ₺".replace(",", "."),
        f"Toplam Aylık Soru Kotası: {summary['monthly_quota']:,} Soru".replace(",", "."),
        f"Toplam Dijimentor Plan Kotası: {summary['coach_quota']} Plan / Ay",
        "",
        "Çantadaki Paketler:",
    ]

    for entry in summary.get("entries", []):
        t = entry["tier"]
        qty = entry["qty"]
        lines.append(
            f"• {t['name']} x{qty} ({t['segment']}) — {entry['line_price']:,} ₺/ay | "
            f"{entry['line_quota']:,} soru/ay".replace(",", ".")
        )

    if extra_notes.strip():
        lines += ["", "Ek / Kurumsal Notlar:", extra_notes.strip()]

    for line in lines:
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(3.5)
        run = p.add_run(line)
        run.font.size = Pt(10.5)
        if line.startswith(("Çanta Durumu", "Çantadaki Paketler", "Ek / Kurumsal Notlar")):
            run.bold = True
            run.font.color.rgb = RGBColor(30, 41, 82)

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf.getvalue()


def render_school_backpack_panel() -> Dict[str, Any]:
    summary = get_bag_summary()
    entries = summary["entries"]

    st.markdown('<div class="kp-bag-shell">', unsafe_allow_html=True)
    h_col, clr_col = st.columns([4, 1])
    with h_col:
        st.markdown("#### Kurşun Kalem Ofis Çantası")
        st.caption("Seçili paketler, adet kontrolleri, kota çubukları ve aylık toplam özet.")
    with clr_col:
        if entries:
            st.button(
                "Çantayı Boşalt",
                key="bag_clear_all",
                width="stretch",
                on_click=cb_clear_bag,
            )

    v_col, list_col = st.columns([1.1, 2.9])

    with v_col:
        chips_html = ""
        for entry in entries:
            safe_name = html.escape(entry["tier"]["name"])
            safe_qty = int(entry["qty"])
            chips_html += (
                f'<div style="background:#FFFFFF;color:#0F172A;border:1px solid #CBD5E1;'
                f'border-radius:7px;padding:0.22rem 0.5rem;font-size:0.74rem;font-weight:600;'
                f'margin-top:0.28rem;width:100%;text-align:center;">'
                f'{safe_name} (x{safe_qty})</div>'
            )
        if not chips_html:
            chips_html = '<div style="color:#E2E8F0;font-size:0.78rem;margin-top:0.35rem;text-align:center;">Çanta boş</div>'

        st.markdown(
            f"""
            <div class="kp-bag-visual">
                <img src="{BACKPACK_DATA_URI}" alt="Ofis Çantası"/>
                <div class="kp-bag-count-pill">{summary['total_count']} Paket</div>
                <div style="width:100%;margin-top:0.3rem;">{chips_html}</div>
            </div>
            """,
            unsafe_allow_html=True,
        )

    with list_col:
        if not entries:
            st.info("Ofis çantanız şu an boş. Aşağıdaki paketlerden **Çantaya Ekle** butonunu kullanabilirsiniz.")
        else:
            for entry in entries:
                t = entry["tier"]
                qty = entry["qty"]
                c_info, c_minus, c_plus, c_rem = st.columns([4.6, 0.75, 0.75, 1.15])
                with c_info:
                    st.markdown(
                        f"""
                        <div class="kp-bag-item-chip">
                            <div>
                                <div style="font-weight:700;font-size:0.88rem;color:#0F172A;">
                                    {html.escape(t['name'])}
                                    <span style="color:#64748B;font-size:0.76rem;font-weight:500;"> • {html.escape(t['segment'])}</span>
                                </div>
                                <div style="color:#475569;font-size:0.78rem;margin-top:0.12rem;">
                                    Adet: <b>{qty}</b> • Soru: <b>{entry['line_quota']:,}/ay</b> • Dijimentor: <b>{entry['line_coach']}/ay</b>
                                </div>
                            </div>
                            <div style="font-weight:700;font-size:0.92rem;color:#2563EB;white-space:nowrap;">
                                {entry['line_price']:,} ₺/ay
                            </div>
                        </div>
                        """.replace(",", "."),
                        unsafe_allow_html=True,
                    )
                with c_minus:
                    st.button("−", key=f"bag_minus_{t['id']}", width="stretch", on_click=cb_update_bag_qty, args=(t["id"], -1))
                with c_plus:
                    st.button("+", key=f"bag_plus_{t['id']}", width="stretch", on_click=cb_update_bag_qty, args=(t["id"], +1))
                with c_rem:
                    st.button("Çıkar", key=f"bag_del_{t['id']}", width="stretch", on_click=cb_update_bag_qty, args=(t["id"], -qty))

            st.markdown("<div style='margin-top:0.45rem;'></div>", unsafe_allow_html=True)
            m1, m2, m3 = st.columns(3)
            m1.metric("Aylık Toplam", f"{summary['monthly_price']:,} ₺".replace(",", "."))
            m2.metric("Aylık Soru Kotası", f"{summary['monthly_quota']:,}".replace(",", "."))
            m3.metric("Dijimentor Plan", f"{summary['coach_quota']} / Ay")

            plan_now = get_active_plan()
            rem_q = int(st.session_state.get("remaining_question_quota", plan_now["monthly_quota"]))
            rem_c = int(st.session_state.get("remaining_coach_quota", plan_now["coach_quota"]))
            q_pct = min(1.0, max(0.0, rem_q / max(1, int(plan_now["monthly_quota"]))))
            c_pct = min(1.0, max(0.0, rem_c / max(1, int(plan_now["coach_quota"]))))

            st.markdown("<div style='margin-top:0.55rem;'></div>", unsafe_allow_html=True)
            st.caption(f"Aktif paketin: **{plan_now['name']}** (çantadaki paketler ödeme doğrulanınca aktif olur)")
            pb1, pb2 = st.columns(2)
            with pb1:
                st.progress(q_pct, text=f"Kullanılabilir Soru Kotası: {rem_q:,} / {plan_now['monthly_quota']:,}".replace(",", "."))
            with pb2:
                st.progress(c_pct, text=f"Kullanılabilir Dijimentor: {rem_c} / {plan_now['coach_quota']} Plan")

    st.markdown("</div>", unsafe_allow_html=True)
    return summary


def apply_paid_plan(payment: Dict[str, Any]) -> str:
    """Doğrulanmış ödemenin karşılığını verir: soru kredisi ya da abonelik paketi."""
    plan = payment["plan"]
    if plan.get("kind") == "help_credits":
        db.add_help_credits(payment["user_id"], int(plan["credits"]), "satin_alma", payment["token"])
        return f"{plan['credits']} soru hakkı hesabına eklendi."
    activate_plan(plan, payment["billing_cycle"])
    return "Paketin aktif!"


def verify_payment_token(token: str) -> Tuple[str, str]:
    """iyzico'dan dönen token'ı doğrular (yalnızca ödemeyi başlatan kullanıcı için)."""
    pay = db.get_payment(token)
    if not pay or int(pay["user_id"]) != int(current_user_id() or 0):
        return "none", "Bu ödeme bu hesaba ait görünmüyor. Ödemeyi başlattığınız hesapla giriş yapın."
    if pay["status"] == "success":
        return "done", "Bu ödeme zaten onaylandı ve hesabınıza işlendi."
    if pay["status"] != "pending":
        return "failed", "Bu ödeme tamamlanmadı. Kartınızdan çekim yapılmadıysa yeniden deneyebilirsiniz."
    return verify_pending_payment(pay)


def verify_pending_payment(pending_pay: Optional[Dict[str, Any]] = None) -> Tuple[str, str]:
    """Bekleyen ödemeyi iyzico'dan sorgular. ('ok'|'failed'|'pending'|'none', mesaj)"""
    pending_pay = pending_pay or db.latest_pending_payment(current_user_id())
    if not pending_pay:
        return "none", "Bekleyen ödeme yok."
    try:
        chk = retrieve_iyzico_checkout(pending_pay["token"])
    except Exception as exc:
        chk = {"status": "failure", "errorMessage": str(exc)}
    paid_ok = (
        chk.get("status") == "success"
        and chk.get("paymentStatus") == "SUCCESS"
        and float(chk.get("paidPrice") or 0) + 0.01 >= float(pending_pay["amount"])
    )
    if paid_ok:
        if not db.mark_payment(pending_pay["token"], "success"):
            return "done", "Bu ödeme zaten onaylandı ve hesabınıza işlendi."
        msg = apply_paid_plan(pending_pay)
        record_activity("iyzico", f"Ödeme doğrulandı: {pending_pay['plan'].get('name', '')}")
        st.session_state.pop("iyzico_last_response", None)
        return "ok", msg
    if chk.get("paymentStatus") == "FAILURE":
        db.mark_payment(pending_pay["token"], "failed")
        return "failed", "Ödeme başarısız görünüyor. Kartınızdan çekim yapılmadıysa tekrar deneyebilirsiniz."
    return "pending", f"Ödeme henüz tamamlanmamış görünüyor. {chk.get('errorMessage', '')}"


# Google Play (Android) uygulaması yalnızca kullanım içindir: uygulama içinde satın alma gösterilmez.
STORE_APP_MSG = "Bu uygulamada satın alma yapılmaz. Hesabınızdaki paketler ve haklar burada otomatik olarak kullanılır."


def store_app_mode() -> bool:
    return bool(st.session_state.get("_store_app"))


SITE_PAKET_URL = "https://kursunkalemdijitalokul.com.tr/fiyatlar.html"


def seviye_paket_onerisi(res: Dict[str, Any]) -> Optional[Dict[str, str]]:
    """Seviye testi sonucuna göre sitedeki paketlerden uygun olanı önerir (fiyatlar sitedekiyle aynı)."""
    lvl = res.get("level")
    m = re.match(r"\s*(\d+)", str(res.get("grade", "")))
    g = int(m.group(1)) if m else 0
    ders = str(res.get("branch", ""))
    if g in (5, 6, 7):
        p = {"ad": "5–7. Sınıf Tüm Dersler", "fiyat": "2.990 ₺", "neden": "Tüm derslerde konu konu ilerleme ve takıldığı sorulara öğretmen çözümü."}
    elif g == 8:
        if lvl == "temel":
            p = {"ad": f"LGS Tek Ders ({ders})", "fiyat": "2.490 ₺", "neden": f"{ders} dersindeki eksiklere odaklı çalışma ve 15 soru çözümü."}
        elif lvl == "orta":
            p = {"ad": "LGS Tüm Dersler", "fiyat": "3.990 ₺", "neden": "Orta seviyeyi İleri’ye taşımak için tüm derslerde düzenli pratik ve 40 soru çözümü."}
        else:
            p = {"ad": "LGS + Koçluk", "fiyat": "17.900 ₺", "neden": "Konu iyi; şimdi hedef puan için haftalık koç planı ve birebir etüt."}
    elif g >= 9:
        if lvl == "temel":
            p = {"ad": f"YKS Tek Ders ({ders})", "fiyat": "2.490 ₺", "neden": f"{ders} dersindeki eksiklere odaklı çalışma ve soru çözümü."}
        elif lvl == "orta":
            p = {"ad": "TYT Tüm Dersler", "fiyat": "4.490 ₺", "neden": "Temel derslerde düzenli pratik ve öğretmen onaylı çözümler."}
        else:
            p = {"ad": "TYT + AYT", "fiyat": "6.990 ₺", "neden": "Konu iyi; TYT ve AYT’yi birlikte planlı ilerletmek için."}
    else:
        return None
    return p


def render_seviye_paket_onerisi(res: Dict[str, Any]) -> None:
    if store_app_mode():
        return
    p = seviye_paket_onerisi(res)
    if not p:
        return
    lvl_txt = LEVEL_LABELS.get(res.get("level"), "")
    st.markdown(
        f"<div style='border:2px solid #1D4ED8;border-radius:16px;padding:14px 16px;background:#EFF6FF;margin:10px 0'>"
        f"<div style='font-size:.8rem;font-weight:700;color:#1D4ED8'>SEVİYENE GÖRE ÖNERİ · {html.escape(lvl_txt)}</div>"
        f"<div style='font-size:1.1rem;font-weight:800;color:#0F172A;margin-top:4px'>{html.escape(p['ad'])} "
        f"<span style='color:#1D4ED8'>· {html.escape(p['fiyat'])}</span></div>"
        f"<div style='color:#475569;margin-top:4px'>{html.escape(p['neden'])}</div></div>",
        unsafe_allow_html=True,
    )
    oc1, oc2 = st.columns(2)
    wa = _whatsapp_link(
        f"Merhaba, seviye testinde {res.get('grade', '')} {res.get('branch', '')} · {res.get('outcome', '')} konusunda "
        f"{lvl_txt} seviye çıktı. {p['ad']} paketi hakkında bilgi almak istiyorum."
    )
    if wa:
        oc1.link_button("WhatsApp’tan bilgi al", wa, type="primary", width="stretch", icon=":material/chat:")
    oc2.link_button("Tüm paketleri gör", SITE_PAKET_URL, width="stretch", icon=":material/sell:")


def render_iyzico_form() -> None:
    if store_app_mode():
        return
    iyz_res = st.session_state.get("iyzico_last_response")
    if isinstance(iyz_res, dict) and iyz_res.get("status") == "success":
        pay_url = iyz_res.get("paymentPageUrl")
        if pay_url:
            st.link_button("🔒 Güvenli Ödeme Sayfasına Git (iyzico)", str(pay_url), type="primary")
            st.caption("Kart bilgileriniz yalnızca iyzico'nun sayfasına girilir; bizim sitemizde saklanmaz. "
                       "Ödeme bitince bu siteye otomatik döner ve paketiniz açılır.")


def render_iyzico_simulator(
    package_name: str,
    monthly_price: int,
    summary: Optional[Dict[str, Any]] = None,
) -> None:
    if store_app_mode():
        st.info(STORE_APP_MSG)
        return
    bag_summary = summary if summary is not None else get_bag_summary()
    effective_monthly = int(bag_summary["monthly_price"]) if bag_summary["total_count"] > 0 else int(monthly_price)
    display_label = f"{package_name} ({bag_summary['total_count']} Paket)" if bag_summary["total_count"] > 0 else package_name

    st.markdown('<div class="kp-pay-box">', unsafe_allow_html=True)
    st.markdown("#### 🔒 Güvenli Ödeme")
    st.caption("Ödeme iyzico altyapısıyla, 3D Secure ile alınır. Kart bilgileriniz bizim sitemizde saklanmaz.")

    c1, c2 = st.columns([1.3, 1])
    with c1:
        billing_cycle = st.selectbox("Dönem Seçimi", ["Aylık Abonelik", "3 Aylık (%10 İndirim)", "Yıllık (%20 İndirim)"], key=f"cycle_{display_label}")
    with c2:
        st.markdown(f'<div style="margin-top:1.9rem;font-size:.86rem;color:#475569">💳 '
                    f'{html.escape(INSTALLMENT_NOTE) if INSTALLMENT_NOTE else "Taksit seçenekleri ödeme sayfasında kartınıza göre gösterilir."}</div>',
                    unsafe_allow_html=True)
    installment = 1

    if "3 Aylık" in billing_cycle:
        total_amount = round(effective_monthly * 3 * 0.90)
    elif "Yıllık" in billing_cycle:
        total_amount = round(effective_monthly * 12 * 0.80)
    else:
        total_amount = effective_monthly

    st.markdown("<div style='margin:0.65rem 0;'></div>", unsafe_allow_html=True)
    m1, m2, m3 = st.columns(3)
    m1.metric("Ödenecek Tutar (KDV dahil)", f"{total_amount:,} ₺".replace(",", "."))
    m2.metric("Dönem", billing_cycle.split(" (")[0])
    m3.metric("Ödeme", "iyzico · 3D Secure")
    if not iyzico_is_live():
        st.info("Test modu: iyzico deneme ortamı açık, gerçek para çekilmez. Canlıya geçince bu uyarı kalkar.")

    st.markdown("<div style='margin:0.65rem 0;'></div>", unsafe_allow_html=True)
    _u = current_user() or {}
    _name_parts = str(_u.get("name", "")).split()
    b_col1, b_col2, b_col3, b_col4 = st.columns(4)
    with b_col1:
        buyer_name = st.text_input("Ad", value=" ".join(_name_parts[:-1]) or (_name_parts[0] if _name_parts else ""), key=f"iyz_name_{display_label}")
    with b_col2:
        buyer_surname = st.text_input("Soyad", value=_name_parts[-1] if len(_name_parts) > 1 else "", key=f"iyz_surname_{display_label}")
    with b_col3:
        buyer_email = st.text_input("E-posta", value=_u.get("email", ""), key=f"iyz_email_{display_label}")
    with b_col4:
        buyer_tc = st.text_input("T.C. kimlik no", max_chars=11, key=f"iyz_tc_{display_label}",
                                 help="iyzico fatura için ister. Bilgi sadece ödeme isteğine eklenir, saklanmaz.")

    sub_ok = legal_consent_box({"name": f"{display_label} ({billing_cycle})", "price": int(total_amount)}, f"sub_{display_label}")
    btn_c1, btn_c2, btn_c3 = st.columns([1.8, 1.8, 1.1])
    with btn_c1:
        if st.button("Ödemeye Geç", key=f"iyz_live_btn_{display_label}", type="primary", width="stretch", icon=":material/lock:",
                     disabled=not sub_ok):
            if total_amount <= 0:
                st.warning("Ödeme başlatmak için önce çantanıza en az bir paket ekleyin.")
            else:
                load_slot = st.empty()
                render_loading_skeleton(load_slot, lines=2)
                try:
                    res_dict = initialize_iyzico_checkout(
                        buyer_name=buyer_name,
                        buyer_surname=buyer_surname,
                        buyer_email=buyer_email,
                        buyer_phone="",
                        amount_try=float(total_amount),
                        basket_title=f"{BRAND_NAME} 2027 - {display_label} ({billing_cycle})",
                        identity_number=buyer_tc,
                    )
                except Exception as exc:
                    res_dict = {"status": "failure", "errorMessage": str(exc)}
                load_slot.empty()
                if res_dict.get("status") == "success" and res_dict.get("token"):
                    # Kota burada AÇILMAZ; ödeme iyzico'dan doğrulanınca açılır.
                    db.create_payment(res_dict["token"], current_user_id(), int(total_amount), billing_cycle,
                                      {**bag_summary, "consent": consent_record()})
                    record_activity("iyzico", f"{display_label} ({total_amount:,} ₺) ödeme formu açıldı".replace(",", "."))
                    st.session_state["iyzico_last_response"] = res_dict
                    st.success("Güvenli ödeme sayfanız hazır. Aşağıdaki düğmeye basarak ödemeyi tamamlayın.")
                else:
                    st.error(f"iyzico yanıtı: {res_dict.get('errorMessage', 'Bilinmeyen hata')}")

    with btn_c2:
        if is_dev_mode():
            if st.button("Simülasyon ile Kota Aktifleştir (geliştirici)", key=f"pay_btn_{display_label}", width="stretch"):
                activate_plan(bag_summary, billing_cycle)
                record_activity("Simülasyon", f"{display_label} ({total_amount:,} ₺) aktiflendi".replace(",", "."))
                st.success("Geliştirici modu: paket ödeme olmadan aktifleştirildi.")
        else:
            pending_pay = db.latest_pending_payment(current_user_id())
            if st.button("Ödemeyi tamamladım, doğrula", key=f"verify_btn_{display_label}",
                         width="stretch", disabled=pending_pay is None):
                v_status, v_msg = verify_pending_payment()
                if v_status == "ok":
                    st.success(f"Ödemen doğrulandı. {v_msg}")
                    st.balloons()
                elif v_status == "failed":
                    st.error(v_msg)
                else:
                    st.info(v_msg)

    with btn_c3:
        brief_docx = build_commercial_brief_docx(
            title=f"{display_label} Özeti",
            summary=bag_summary,
            billing_cycle=billing_cycle,
            installment=int(installment),
            total_amount=int(total_amount),
            extra_notes="Ödeme altyapısı: iyzico (3D Secure)",
        )
        st.download_button(
            label="Özet DOCX",
            data=brief_docx,
            file_name="kursun_kalem_ofis_2027_cantasi_ozet.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            key=f"dl_brief_{display_label}",
            width="stretch",
        )

    render_iyzico_form()

    st.markdown("</div>", unsafe_allow_html=True)


TR_MONTHS = ["Ocak", "Şubat", "Mart", "Nisan", "Mayıs", "Haziran", "Temmuz", "Ağustos", "Eylül", "Ekim", "Kasım", "Aralık"]


def _delta_html(now: float, before: float, unit: str = "", pts: bool = False) -> str:
    if not before:
        return '<em class="flat">geçen ay veri yok</em>'
    diff = now - before
    if abs(diff) < 0.05:
        return '<em class="flat">geçen ayla aynı</em>'
    sign = "▲" if diff > 0 else "▼"
    val = f"{abs(diff):.1f} puan" if pts else f"{abs(diff):.0f}{unit}"
    return f'<em class="{"up" if diff > 0 else "down"}">{sign} {val} geçen aya göre</em>'


def _report_calendar(d: Dict[str, Any]) -> str:
    start, end = d["start"], d["end"]
    by_day = {str(r["day"])[:10]: int(r["solved"] or 0) for r in d["cur"]["rows"]}
    cells = ['<span class="h">Pt</span><span class="h">Sa</span><span class="h">Ça</span><span class="h">Pe</span>'
             '<span class="h">Cu</span><span class="h">Ct</span><span class="h">Pz</span>']
    cells += ['<span class="e"></span>'] * start.weekday()
    for i in range((end - start).days + 1):
        dd = start + timedelta(days=i)
        n = by_day.get(dd.isoformat(), 0)
        lvl = 0 if n <= 0 else 1 if n < 10 else 2 if n < 25 else 3
        cells.append(f'<span class="c l{lvl}" title="{dd.day} {TR_MONTHS[dd.month - 1]}: {n} soru">{dd.day}</span>')
    return f'<div class="cal">{"".join(cells)}</div>'


def _report_weeks_svg(d: Dict[str, Any]) -> str:
    start, end = d["start"], d["end"]
    weeks: Dict[str, int] = {}
    labels: Dict[str, str] = {}
    by_day = {str(r["day"])[:10]: int(r["solved"] or 0) for r in d["cur"]["rows"]}
    for i in range((end - start).days + 1):
        dd = start + timedelta(days=i)
        k = db.week_key(dd)
        weeks[k] = weeks.get(k, 0) + by_day.get(dd.isoformat(), 0)
        labels.setdefault(k, f"{dd.day} {TR_MONTHS[dd.month - 1][:3]}")
    keys = list(weeks)
    mx = max(weeks.values()) if weeks and max(weeks.values()) > 0 else 1
    w, h, gap = 300, 120, 14
    bw = (w - gap * (len(keys) + 1)) / max(len(keys), 1)
    bars = []
    for i, k in enumerate(keys):
        v = weeks[k]
        bh = 0 if v <= 0 else max(4, (h - 34) * v / mx)
        x = gap + i * (bw + gap)
        y = h - 20 - bh
        bars.append(f'<rect x="{x:.1f}" y="{y:.1f}" width="{bw:.1f}" height="{bh:.1f}" rx="5" fill="#1D4ED8"/>'
                    f'<text x="{x + bw / 2:.1f}" y="{max(y - 4, 10):.1f}" text-anchor="middle" font-size="10" fill="#0F172A" font-weight="700">{v}</text>'
                    f'<text x="{x + bw / 2:.1f}" y="{h - 5}" text-anchor="middle" font-size="9" fill="#64748B">{labels[k]}</text>')
    return (f'<svg viewBox="0 0 {w} {h}" width="100%" role="img" aria-label="Haftalara göre çözülen soru">'
            f'<line x1="0" y1="{h - 20}" x2="{w}" y2="{h - 20}" stroke="#E2E8F0"/>{"".join(bars)}</svg>')


def _report_summary(d: Dict[str, Any]) -> List[str]:
    cur, prev = d["cur"], d["prev"]
    first = (d["user"].get("name") or "Öğrenci").split()[0]
    out: List[str] = []
    if cur["active_days"] == 0:
        return [f"{first} bu ay henüz platformda çalışma kaydı oluşturmadı. Kısa ve düzenli çalışmalar "
                "(günde 15–20 dakika) en hızlı ilerlemeyi sağlar."]
    if prev["active_days"]:
        if cur["active_days"] > prev["active_days"]:
            out.append(f"{first} bu ay {cur['active_days']} gün çalıştı; geçen aydan {cur['active_days'] - prev['active_days']} gün fazla. Düzeni güçleniyor.")
        elif cur["active_days"] < prev["active_days"]:
            out.append(f"{first} bu ay {cur['active_days']} gün çalıştı; geçen aya göre {prev['active_days'] - cur['active_days']} gün az. "
                       "Haftada en az 4 gün hedeflemek iyi olur.")
        else:
            out.append(f"{first} bu ay da geçen ay gibi {cur['active_days']} gün çalıştı.")
    else:
        out.append(f"{first} bu ay {cur['active_days']} gün çalıştı ve {cur['solved']} soru çözdü.")
    if cur["best_streak"] >= 3:
        out.append(f"En uzun serisi üst üste {cur['best_streak']} gün oldu.")
    if prev["accuracy"] and cur["correct"] + cur["wrong"]:
        diff = cur["accuracy"] - prev["accuracy"]
        if diff >= 3:
            out.append(f"Doğruluk oranı %{prev['accuracy']:.0f}'den %{cur['accuracy']:.0f}'e yükseldi.")
        elif diff <= -3:
            out.append(f"Doğruluk oranı %{prev['accuracy']:.0f}'den %{cur['accuracy']:.0f}'e indi; yanlışların tekrar edilmesi faydalı olur.")
    ups = [c for c in d["changes"] if c["dir"] > 0]
    if ups:
        u = ups[0]
        out.append(f"“{u['outcome'][:70]}” konusunda {LEVEL_LABELS.get(u['from'], '')} seviyeden {LEVEL_LABELS.get(u['to'], '')} seviyeye çıktı.")
    weak = sorted([l for l in d["levels"] if l["level"] == "temel"], key=lambda l: float(l["accuracy"]))
    if weak:
        out.append(f"Önümüzdeki ay odaklanılacak konu: “{weak[0]['outcome'][:70]}” ({weak[0]['branch']}).")
    return out


SUCCESS_REPORT_CSS = """
*{box-sizing:border-box} body{margin:0;background:#EEF2F7;font-family:'Inter','Segoe UI',Arial,sans-serif;color:#0F172A}
.page{max-width:820px;margin:18px auto;background:#fff;border-radius:18px;padding:30px 34px;box-shadow:0 20px 40px -30px rgba(15,23,42,.5)}
.top{display:flex;align-items:center;gap:14px;border-bottom:3px solid #FACC15;padding-bottom:14px}
.top img{width:52px;height:52px} .top h1{margin:0;font-size:22px} .top small{color:#64748B;display:block;margin-top:2px}
.top .who{margin-left:auto;text-align:right} .top .who b{display:block;font-size:17px} .top .who span{color:#64748B;font-size:13px}
h2{font-size:15px;margin:24px 0 10px;color:#1D4ED8;text-transform:uppercase;letter-spacing:.05em}
.kpis{display:grid;grid-template-columns:repeat(4,1fr);gap:10px;margin-top:18px}
.kpi{border:1px solid #E2E8F0;border-radius:14px;padding:12px;text-align:center}
.kpi b{display:block;font-size:24px} .kpi span{display:block;font-size:12px;color:#475569}
.kpi em{display:block;font-style:normal;font-size:11px;margin-top:4px} em.up{color:#16A34A} em.down{color:#DC2626} em.flat{color:#94A3B8}
.k1{background:#FEF9C3}.k2{background:#DBEAFE}.k3{background:#DCFCE7}.k4{background:#FCE7F3}
.sum{background:linear-gradient(135deg,#FFFBEB,#EFF6FF);border:1px solid #FDE68A;border-radius:14px;padding:14px 16px}
.sum p{margin:0 0 6px;line-height:1.55;font-size:14px} .sum p:last-child{margin:0}
.two{display:grid;grid-template-columns:1fr 1fr;gap:16px}
.cal{display:grid;grid-template-columns:repeat(7,1fr);gap:4px}
.cal span{text-align:center;font-size:11px;border-radius:6px;padding:6px 0}
.cal .h{color:#64748B;font-weight:700} .cal .c{color:#0F172A}
.l0{background:#F1F5F9;color:#94A3B8!important} .l1{background:#BFDBFE} .l2{background:#60A5FA} .l3{background:#1D4ED8;color:#fff!important}
.legend{font-size:11px;color:#64748B;margin-top:6px}
table{width:100%;border-collapse:collapse;font-size:13px} th{text-align:left;color:#64748B;font-weight:600;border-bottom:1px solid #E2E8F0;padding:6px}
td{padding:6px;border-bottom:1px solid #F1F5F9;vertical-align:top}
.lv{display:inline-block;border-radius:999px;padding:1px 9px;font-size:11px;font-weight:700;color:#fff}
.lv-temel{background:#F97316}.lv-orta{background:#2563EB}.lv-ileri{background:#16A34A}
.chips{display:flex;flex-wrap:wrap;gap:8px} .chip{display:inline-flex;align-items:center;gap:6px;border:1px solid #E2E8F0;border-radius:999px;padding:4px 10px 4px 4px;font-size:12px;font-weight:600}
.note{border-left:4px solid #FACC15;background:#FFFBEB;border-radius:8px;padding:8px 12px;margin-bottom:8px;font-size:13px}
.note small{color:#92400E;display:block;font-weight:700;margin-bottom:2px}
.empty{color:#94A3B8;font-size:13px;margin:0}
.foot{margin-top:22px;border-top:1px dashed #CBD5E1;padding-top:10px;font-size:11px;color:#94A3B8;display:flex;justify-content:space-between;gap:10px}
.printbtn{position:fixed;right:18px;bottom:18px;background:#1D4ED8;color:#fff;border:0;border-radius:999px;padding:10px 18px;font-weight:700;cursor:pointer;box-shadow:0 10px 20px -10px #1D4ED8}
@media (max-width:640px){.page{padding:18px;margin:0;border-radius:0}.kpis{grid-template-columns:1fr 1fr}.two{grid-template-columns:1fr}.top{flex-wrap:wrap}.top .who{margin-left:0;text-align:left;width:100%}}
@media print{body{background:#fff}.page{box-shadow:none;margin:0;max-width:none;border-radius:0;padding:10mm 12mm}.printbtn{display:none}
 .kpi,.sum,.note,.cal span,.lv{-webkit-print-color-adjust:exact;print-color-adjust:exact} @page{size:A4;margin:8mm}}
"""


def success_report_html(d: Dict[str, Any], for_print: bool = True) -> str:
    u, cur, prev = d["user"], d["cur"], d["prev"]
    month_name = f"{TR_MONTHS[d['start'].month - 1]} {d['start'].year}"
    days_in = (d["end"] - d["start"]).days + 1
    esc = html.escape
    kpis = (
        f'<div class="kpi k1"><b>{cur["active_days"]}<small style="font-size:13px;color:#64748B"> / {days_in}</small></b><span>Çalıştığı Gün</span>'
        f'{_delta_html(cur["active_days"], prev["active_days"], " gün")}</div>'
        f'<div class="kpi k2"><b>{cur["solved"]}</b><span>Çözülen Soru</span>{_delta_html(cur["solved"], prev["solved"], " soru")}</div>'
        f'<div class="kpi k3"><b>%{cur["accuracy"]:.0f}</b><span>Doğruluk</span>{_delta_html(cur["accuracy"], prev["accuracy"], pts=True)}</div>'
        f'<div class="kpi k4"><b>{cur["best_streak"]}</b><span>En Uzun Seri (gün)</span><em class="flat">üst üste çalışma</em></div>'
    )
    summary = "".join(f"<p>{esc(x)}</p>" for x in _report_summary(d))
    lv = d["levels"]
    if lv:
        strong = sorted([l for l in lv if l["level"] == "ileri"], key=lambda l: -float(l["accuracy"]))[:5]
        weak = sorted([l for l in lv if l["level"] == "temel"], key=lambda l: float(l["accuracy"]))[:5]
        mid = sorted([l for l in lv if l["level"] == "orta"], key=lambda l: -float(l["accuracy"]))[:5]
        def rows(items: List[Dict[str, Any]]) -> str:
            return "".join(f'<tr><td>{esc(str(l["branch"]))}</td><td>{esc(str(l["outcome"])[:90])}</td>'
                           f'<td><span class="lv lv-{l["level"]}">{LEVEL_LABELS.get(l["level"], "")}</span></td><td>%{float(l["accuracy"]):.0f}</td></tr>'
                           for l in items)
        level_html = ('<table><tr><th>Ders</th><th>Konu (kazanım)</th><th>Seviye</th><th>Doğruluk</th></tr>'
                      + rows(strong) + rows(mid) + rows(weak) + "</table>"
                      + f'<p class="legend">Toplam {len(lv)} konuda seviye belirlendi: {sum(1 for l in lv if l["level"] == "ileri")} İleri · '
                      f'{sum(1 for l in lv if l["level"] == "orta")} Orta · {sum(1 for l in lv if l["level"] == "temel")} Temel. '
                      "Tabloda her seviyeden en fazla 5 konu gösterilir.</p>")
    else:
        level_html = '<p class="empty">Henüz konu seviyesi belirlenmedi. Seviye testleri ve ödevler çözüldükçe burada görünür.</p>'
    ch = [c for c in d["changes"] if not c["new"] and c["dir"] != 0]
    change_html = "".join(
        f'<tr><td>{esc(str(c["outcome"])[:80])}</td><td><span class="lv lv-{c["from"]}">{LEVEL_LABELS.get(c["from"], "")}</span> → '
        f'<span class="lv lv-{c["to"]}">{LEVEL_LABELS.get(c["to"], "")}</span></td><td>{"🎉 Yükseldi" if c["dir"] > 0 else "Tekrar gerekli"}</td></tr>'
        for c in sorted(ch, key=lambda c: -c["dir"]))
    change_html = (f'<table><tr><th>Konu</th><th>Değişim</th><th></th></tr>{change_html}</table>' if change_html
                   else '<p class="empty">Bu ay seviye değişimi olmadı.</p>')
    if d["subs"]:
        subs_html = ('<table><tr><th>Ödev</th><th>Tarih</th><th>D / Y / B</th><th>Doğruluk</th></tr>' + "".join(
            f'<tr><td>{esc(str(x["title"])[:60])}</td><td>{str(x["submitted_at"])[8:10]}.{str(x["submitted_at"])[5:7]}</td>'
            f'<td>{x["correct"]} / {x["wrong"]} / {x["blank"]}</td><td>%{float(x["accuracy"]):.0f}</td></tr>' for x in d["subs"]) + "</table>")
    else:
        subs_html = '<p class="empty">Bu ay teslim edilen ödev yok.</p>'
    if d["exams"]:
        avg = sum(float(x["accuracy"]) for x in d["exams"]) / len(d["exams"])
        exams_html = f'<p style="margin:0;font-size:14px">Bu ay <b>{len(d["exams"])}</b> deneme ve test çözüldü, ortalama doğruluk <b>%{avg:.0f}</b>.</p>'
    else:
        exams_html = '<p class="empty">Bu ay deneme çözülmedi.</p>'
    if d["badges"]:
        badge_html = '<div class="chips">' + "".join(
            f'<span class="chip">{gamify.badge_icon(b["code"], gamify.BADGES.get(b["code"], ("", "", "#1D4ED8"))[2], 24)}'
            f'{esc(gamify.BADGES.get(b["code"], (b["code"], "", ""))[0])}</span>' for b in d["badges"]) + "</div>"
    else:
        badge_html = '<p class="empty">Bu ay yeni rozet kazanılmadı.</p>'
    notes_html = "".join(f'<div class="note"><small>{esc(week_label(n["week"]))} · {esc(n["coach_name"])}</small>{esc(n["note"])}</div>'
                         for n in d["notes"]) or '<p class="empty">Bu ay koç notu yok.</p>'
    printbtn = '<button class="printbtn" onclick="window.print()">🖨️ Yazdır / PDF Kaydet</button>' if for_print else ""
    return f"""<!DOCTYPE html><html lang="tr"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>{esc(u.get('name') or 'Öğrenci')} · {month_name} Başarı Raporu</title><style>{SUCCESS_REPORT_CSS}</style></head><body><div class="page">
<div class="top"><img src="{LOGO_DATA_URI}" alt=""/><div><h1>Aylık Başarı Raporu</h1><small>{month_name} · Kurşun Kalem Dijital Okul</small></div>
<div class="who"><b>{esc(u.get('name') or '')}</b><span>{esc(u.get('grade') or '')}</span></div></div>
<div class="kpis">{kpis}</div>
<h2>Bu Ayın Özeti</h2><div class="sum">{summary}</div>
<div class="two"><div><h2>Çalışma Takvimi</h2>{_report_calendar(d)}
<p class="legend">Renk koyulaştıkça o gün daha çok soru çözüldü (1–9 · 10–24 · 25+).</p></div>
<div><h2>Haftalara Göre Soru</h2>{_report_weeks_svg(d)}</div></div>
<h2>Konu Seviyeleri</h2>{level_html}
<h2>Bu Ay Seviyesi Değişen Konular</h2>{change_html}
<h2>Ödevler</h2>{subs_html}
<h2>Denemeler</h2>{exams_html}
<h2>Kazanılan Rozetler</h2>{badge_html}
<h2>Koç Öğretmen Notları</h2>{notes_html}
<div class="foot"><span>Bu rapor, öğrencinin {month_name} ayındaki platform verilerinden otomatik oluşturulmuştur.</span>
<span>Oluşturulma: {datetime.now().strftime('%d.%m.%Y %H:%M')}</span></div></div>{printbtn}</body></html>"""


def render_success_report(student_id: int, key: str) -> None:
    """Aylık başarı raporu: ay seç, önizle, indir (yazdırılabilir, PDF olarak kaydedilebilir)."""
    today = date.today()
    months = []
    y, m = today.year, today.month
    for _ in range(6):
        months.append((y, m))
        y, m = (y - 1, 12) if m == 1 else (y, m - 1)
    labels = {f"{TR_MONTHS[mm - 1]} {yy}" + (" (devam ediyor)" if (yy, mm) == (today.year, today.month) else ""): (yy, mm) for yy, mm in months}
    c1, c2 = st.columns([1.2, 2], vertical_alignment="bottom")
    with c1:
        sel = st.selectbox("Ay", list(labels), key=f"sr_month_{key}")
    yy, mm = labels[sel]
    data = db.success_report_data(int(student_id), yy, mm)
    doc = success_report_html(data)
    fname_name = re.sub(r"[^A-Za-z0-9]+", "_", str(data["user"].get("name") or "ogrenci").translate(str.maketrans("çğıöşüÇĞİÖŞÜ", "cgiosuCGIOSU"))).strip("_").lower() or "ogrenci"
    with c2:
        st.download_button("Raporu İndir (yazdırılabilir)", doc.encode("utf-8"), file_name=f"basari_raporu_{fname_name}_{yy}_{mm:02d}.html",
                           mime="text/html", key=f"sr_dl_{key}_{yy}_{mm}", icon=":material/download:", width="stretch")
    st.caption("İndirdiğiniz dosyayı açıp sağ alttaki “Yazdır / PDF Kaydet” düğmesiyle yazdırabilir ya da PDF olarak kaydedebilirsiniz.")
    embed_html(success_report_html(data, for_print=False), height=1180)


def render_student_xray_panel() -> None:
    st.markdown(
        """
        <div class="kp-studio-banner">
            <div class="kp-studio-title">Öğrenci Röntgeni — Kazanım bazlı gerçek performans</div>
            <div class="kp-studio-sub">
                Teslim edilen ödevler ve çözülen denemelerden hesaplanır: hangi kazanımda ne kadar başarılı,
                sınıf ortalamasının neresinde, hangi ödevler eksik.
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    student_id: Optional[int] = None
    student_name = ""
    teacher_scope: Optional[int] = None
    grade_hint = ""
    if ROLE == "ogretmen":
        classes = db.teacher_classes(USER["id"])
        if not classes:
            st.info("Röntgen için önce **Sınıflarım** sayfasından sınıf oluşturup öğrenci ekleyin.")
            return
        f1, f2 = st.columns(2)
        with f1:
            cls_map = {c["name"]: c for c in classes}
            cls_name = st.selectbox("Sınıf", list(cls_map.keys()), key="xray_cls")
        members = db.class_members(cls_map[cls_name]["id"])
        if not members:
            st.info("Bu sınıfta henüz öğrenci yok.")
            return
        with f2:
            mem_map = {m["name"]: m for m in members}
            student_name = st.selectbox("Öğrenci", list(mem_map.keys()), key="xray_stu")
        student_id = mem_map[student_name]["id"]
        teacher_scope = USER["id"]
        grade_hint = cls_map[cls_name].get("grade") or ""
    elif ROLE == "veli":
        student_id = LIVE_STUDENT_ID
        if not student_id:
            st.info("Röntgen için önce **Profilim** sayfasından çocuğunuzun hesabını bağlayın.")
            return
        child = db.get_user(student_id) or {}
        student_name = child.get("name", "")
        grade_hint = child.get("grade") or ""
    else:
        student_id = USER["id"]
        student_name = USER["name"]
        grade_hint = USER.get("grade") or ""

    with st.expander("📄 Aylık Başarı Raporu", expanded=False):
        render_success_report(student_id, f"xr_{student_id}")

    xr = db.student_xray(student_id, teacher_scope)
    prog = user_progress(student_id)
    if not xr["done"] and not xr["exams"]:
        st.info(
            f"{student_name} için henüz yeterli veri yok. Ödev teslim edildikçe ve mini denemeler çözüldükçe "
            "röntgen kendiliğinden dolar."
        )
        if xr["assigned"]:
            st.caption(f"Atanmış ama teslim edilmemiş ödev: {len(xr['missing'])}")
        return

    m1, m2, m3, m4 = st.columns(4)
    if xr["avg_acc"] is not None:
        diff = round(xr["avg_acc"] - (xr["avg_class"] or xr["avg_acc"]), 1)
        m1.metric("Ödev doğruluğu", f"%{xr['avg_acc']}", f"{diff:+} puan sınıfa göre" if xr["avg_class"] is not None else None)
    else:
        m1.metric("Ödev doğruluğu", "—")
    m2.metric("Teslim edilen ödev", f"{xr['done']} / {xr['assigned']}",
              f"{len(xr['overdue'])} gecikmiş" if xr["overdue"] else None, delta_color="inverse")
    m3.metric("Çalışma serisi", f"{prog['streak']} gün")
    last_exam = xr["exams"][-1] if xr["exams"] else None
    m4.metric("Son deneme doğruluğu", f"%{round(float(last_exam['accuracy']), 1)}" if last_exam else "—")

    t_col, c_col = st.columns([3, 2])
    with t_col:
        st.markdown("#### Kazanım tablosu")
        if xr["outcomes"]:
            st.dataframe(
                [{"Kazanım": o["outcome"], "Branş": o["branch"] or "—", "Ödev": o["n"],
                  "Doğruluk (%)": o["acc"], "Sınıf ort. (%)": o["class_acc"],
                  "Fark": round(o["acc"] - o["class_acc"], 1), "Ort. net": o["net"]} for o in xr["outcomes"]],
                width="stretch", hide_index=True,
            )
            st.caption("En zayıf kazanım en üstte. Fark, aynı ödevlerdeki sınıf ortalamasına göredir.")
        else:
            st.caption("Teslim edilmiş ödev yok; kazanım tablosu ödevlerden oluşur.")
    with c_col:
        st.markdown("#### Doğruluk gidişatı")
        if len(xr["exams"]) >= 2:
            import pandas as pd

            trend = pd.DataFrame({"Doğruluk (%)": [float(e["accuracy"]) for e in xr["exams"]]},
                                 index=range(1, len(xr["exams"]) + 1))
            st.line_chart(trend, height=225, color="#2563EB")
            st.caption(f"Son {len(xr['exams'])} deneme/ödev, soldan sağa eskiden yeniye.")
        else:
            st.caption("Gidişat grafiği için en az iki deneme gerekli.")

    if xr["missing"]:
        with st.expander(f"Teslim edilmemiş ödevler ({len(xr['missing'])})"):
            for r in xr["missing"]:
                due = f" · son teslim {str(r['due_date'])[:10]}" if r.get("due_date") else ""
                late = " · **gecikmiş**" if r in xr["overdue"] else ""
                st.markdown(f"- {r['title']}{due}{late}")

    weak = [o for o in xr["outcomes"] if o["acc"] < 70 or o["acc"] + 10 < o["class_acc"]]
    st.markdown("#### Telafi önerisi")
    if not weak:
        st.success("Belirgin bir zayıf kazanım yok. Mevcut tempoyla devam; yeni kazanımlara geçilebilir.")
        return
    focus = weak[0]
    reasons = []
    if focus["acc"] < 70:
        reasons.append(f"doğruluk %{focus['acc']}")
    if focus["acc"] + 10 < focus["class_acc"]:
        reasons.append(f"sınıf ortalamasının {round(focus['class_acc'] - focus['acc'], 1)} puan altında")
    st.markdown(
        f'<div class="kp-card"><b>{html.escape(focus["outcome"])}</b> '
        f'({html.escape(focus["branch"] or "branş belirtilmemiş")}): {html.escape(", ".join(reasons))}. '
        f'Bu kazanımdan kısa bir tekrar testi ve konu anlatımı önerilir.'
        + (f'<br><span style="color:#64748B;font-size:0.85rem;">Diğer zayıf kazanımlar: '
           f'{html.escape(", ".join(o["outcome"] for o in weak[1:4]))}</span>' if len(weak) > 1 else "")
        + "</div>",
        unsafe_allow_html=True,
    )
    a1, a2 = st.columns(2)
    with a1:
        if ROLE != "veli" and st.button("Bu kazanım için soru üret", key="xray_to_factory", type="primary", width="stretch"):
            st.session_state["factory_focus_topic"] = focus["outcome"]
            if focus["branch"]:
                st.session_state["factory_branch"] = focus["branch"]
            if grade_hint in GRADE_LEVELS_2027:
                st.session_state["factory_grade"] = grade_hint
                st.session_state["factory_grade_sync"] = True
            st.session_state["fab_theme_inp"] = focus["outcome"]
            st.session_state["factory_sync_pending"] = True
            record_activity("Röntgen -> Fabrika", f"{focus['outcome']} Soru Fabrikasına aktarıldı")
            navigate_to("Soru & Redaksiyon Fabrikası")
    with a2:
        if ROLE == "ogrenci" and st.button("Dijimentor planına ekle", key="xray_to_mentor", width="stretch"):
            st.session_state["dk_weak"] = ", ".join(o["outcome"] for o in weak[:3])
            record_activity("Röntgen -> Dijimentor", "Zayıf kazanımlar mentorluğa aktarıldı")
            navigate_to("Dijimentor")


# ==============================================================================
# KVKK AYDINLATMA METNİ (geçici taslak; yayından önce hukukçuya kontrol ettirin)
# Köşeli parantezli alanları BURADAN doldurun; metin kayıt formunda, tanıtım sayfasının
# altında ve Profil sayfasında otomatik olarak bu bilgilerle gösterilir.
# ==============================================================================
KVKK_BILGI: Dict[str, str] = {
    "unvan": "Kurşun Kalem EdTech",
    "adres": "Yeşilce, Göktürk Cd 34418 Kağıthane/İstanbul",
    "vergi_no": "[MERSİS NO ya da VERGİ NO]",
    "kep": "[VARSA KEP ADRESİ]",
    "eposta": SUPPORT_EMAIL,
    "telefon": SUPPORT_PHONE or "[VARSA TELEFON]",
    "hesap_silme_suresi": "[ör. 6 AY]",
    "guvenlik_kaydi_suresi": "[ör. 2 YIL]",
    "eposta_saglayici": "[E-POSTA SAĞLAYICISI, ör. Google Workspace]",
    "eposta_ulke": "[ÜLKE]",
    # Supabase projesini oluştururken seçtiğin bölge (Project Settings > General'da yazar)
    "supabase_bolge": "İrlanda (AWS eu-west-1 bölgesi)",
}
KVKK_GUNCELLEME = "27.12.2026"


def kvkk_doldurulmus(key: str) -> str:
    """Alan doldurulmuşsa değerini, hâlâ köşeli parantezli taslaksa boş metni döndürür."""
    val = str(KVKK_BILGI.get(key, "") or "").strip()
    return "" if (not val or val.startswith("[")) else val


def kvkk_bicim() -> Dict[str, str]:
    """Metinlerde kullanılacak bilgiler: doldurulmamış alanlar ziyaretçiye köşeli parantezle görünmez."""
    return {k: (kvkk_doldurulmus(k) or "(yakında eklenecek)") for k in KVKK_BILGI}

KVKK_AYDINLATMA_MD = """
Kurşun Kalem Dijital Okul platformunun kurucusu ve işleteni Kurşun Kalem Dijital Ofis olarak, 6698 sayılı Kişisel Verilerin Korunması Kanunu ("KVKK") uyarınca, platformumuzu kullanan öğrenci, veli ve öğretmenlerin kişisel verilerini nasıl işlediğimizi aşağıda açıklıyoruz. Bu metin bilgilendirme amaçlıdır; sizden onay istenmez.

#### 1. Veri sorumlusu

| Bilgi | Değer |
| --- | --- |
| Ünvan | {unvan} |
| Adres | {adres} |
| MERSİS / Vergi no | {vergi_no} |
| E-posta | {eposta} |
| KEP adresi | {kep} |
| Telefon | {telefon} |

#### 2. İşlenen kişisel veriler

Yalnızca hizmeti sunmak için gereken verileri işleriz. Kart bilgileriniz bize ulaşmaz; doğrudan ödeme kuruluşu iyzico tarafından alınır.

| Veri kategorisi | Örnekler | Kimden |
| --- | --- | --- |
| Kimlik | Ad soyad | Öğrenci, veli, öğretmen |
| İletişim | E-posta adresi, (varsa) telefon | Tüm kullanıcılar |
| Hesap ve güvenlik | Kullanıcı rolü, şifrelenmiş parola (özet değeri), giriş kayıtları, IP adresi | Tüm kullanıcılar |
| Eğitim ve performans | Sınıf düzeyi, çözülen sorular, deneme sonuçları, hata defteri, çalışma serisi, rozetler, ödev teslimleri, hazırladığı ya da izlediği animasyonlu dersler | Öğrenci |
| Sınıf bilgileri | Sınıf adı, sınıf kodu, atanan ödevler | Öğretmen |
| Veli bağlantısı | Velinin hangi öğrenciye bağlı olduğu | Veli |
| Yüklediğiniz içerik | "Fotoğrafla Çöz" ve "Öğretmenim Bilir" ile gönderilen soru fotoğrafları, yazılan sorular ve notlar; çözüm ekibinin cevapları | Öğrenci, çözüm ekibi öğretmenleri |
| Müşteri işlem | Seçilen paket, ödeme tutarı, ödeme durumu, fatura için iyzico'ya iletilen ad soyad, e-posta ve T.C. kimlik no | Paket satın alan kullanıcı |

Fotoğraflar sunucularımızda saklanmaz; yalnızca çözüm üretmek için yapay zekâ hizmetine gönderilir. Özel nitelikli kişisel veri (sağlık, din vb.) toplamayız; lütfen fotoğraf ve notlarda bu tür bilgilere yer vermeyin.

#### 3. İşleme amaçları ve hukuki sebepler

Verilerinizi aşağıdaki amaçlarla ve KVKK'nın 5. maddesinin 2. fıkrasındaki hukuki sebeplere dayanarak işleriz. Bu işlemelerin hiçbiri açık rızaya dayanmadığı için sizden ayrıca açık rıza istenmez.

| Amaç | Hukuki sebep (KVKK m.5/2) |
| --- | --- |
| Hesap oluşturma, giriş ve hesap güvenliği | (c) Sözleşmenin kurulması ve ifası; (f) meşru menfaat |
| Soru üretimi, mini deneme, hata defteri, tekrar testleri, Dijimentor planı ve fotoğrafla çözüm hizmetinin sunulması | (c) Sözleşmenin ifası |
| Seri, günlük hedef ve rozetlerin hesaplanması | (c) Sözleşmenin ifası |
| Öğretmenin sınıfa ödev ataması ve sonuçları görmesi | (c) Sözleşmenin ifası |
| "Öğretmenim Bilir" ile gönderilen soruların çözüm ekibi öğretmenlerince cevaplanması, cevap kalitesinin ve ekip ödemelerinin takibi | (c) Sözleşmenin ifası; (f) meşru menfaat |
| Bağlı veliye öğrencinin çalışma özetinin gösterilmesi ve haftalık rapor gönderilmesi | (c) Sözleşmenin ifası |
| Paket satışı, ödeme doğrulama, kota yönetimi, faturalandırma | (c) Sözleşmenin ifası; (ç) hukuki yükümlülük (vergi mevzuatı) |
| Destek taleplerinin yanıtlanması | (c) Sözleşmenin ifası |
| Hizmetin güvenliği, kötüye kullanımın önlenmesi, hataların giderilmesi | (f) Meşru menfaat |
| Resmî mercilerin talepleri ve olası uyuşmazlıklar | (ç) Hukuki yükümlülük; (e) bir hakkın tesisi, kullanılması veya korunması |

Verilerinizi reklam veya pazarlama amacıyla kullanmayız ve üçüncü kişilere satmayız.

#### 4. Toplama yöntemi

Veriler, platformu kullandığınızda elektronik ortamda ve otomatik yollarla toplanır: kayıt ve profil formları, çözdüğünüz denemeler, yüklediğiniz fotoğraflar, ödeme adımları ve destek yazışmaları aracılığıyla. Öğrencinin performans verileri, bağlı velinin ve sınıfın öğretmeninin ekranında gösterilmek üzere platform içinde üretilir.

#### 5. Verilerin aktarılması

Verilerinizi yalnızca hizmeti sunmak için gereken ölçüde, aşağıdaki alıcı gruplarına aktarırız.

**Yurt içi**

| Alıcı | Aktarılan veri | Amaç |
| --- | --- | --- |
| iyzico Ödeme Hizmetleri A.Ş. | Ad soyad, e-posta, T.C. kimlik no, IP adresi, ödeme tutarı | Ödemenin alınması ve doğrulanması |
| Bağlı veli | Öğrencinin çalışma özeti, deneme sonuçları, rozetleri, konu seviyeleri, koç öğretmenin haftalık notları | Veli takibi (öğrencinin paylaştığı bağlantı koduyla) |
| Koç öğretmen (yalnızca Koçlu Takip paketinde ya da kurumun atamasında) | Öğrencinin adı, sınıfı, çalışma özeti, konu seviyeleri | Haftalık takip, geri bildirim notu ve seviyeye uygun içerik gönderimi; koçluk bitince erişim sona erer |
| Sınıfın öğretmeni | Öğrencinin adı, ödev sonuçları, haftalık çözülen soru sayısı | Ödev ve sınıf takibi (öğrencinin katıldığı sınıf için) |
| Çözüm ekibindeki öğretmenler | Öğrencinin adı ve soyadının baş harfi, sınıf düzeyi, gönderdiği soru fotoğrafı ve notu | "Öğretmenim Bilir" sorusunun cevaplanması |
| Yetkili kamu kurum ve kuruluşları | Talep edilen veriler | Hukuki yükümlülük |

**Yurt dışı**

Platformun çalışması için yurt dışında bulunan altyapı hizmetleri kullanılır. Bu aktarımlar KVKK'nın 9. maddesi uyarınca, Kişisel Verileri Koruma Kurulu'nun ilan ettiği standart sözleşmeler imzalanarak ve Kurum'a bildirilerek yapılır.

| Alıcı | Ülke | Aktarılan veri | Amaç |
| --- | --- | --- | --- |
| Supabase Inc. | {supabase_bolge} | Hesap, eğitim, sınıf, ödeme kayıtları | Veritabanı barındırma |
| Snowflake Inc. (Streamlit Community Cloud) | ABD | Platform kullanılırken işlenen tüm veriler, IP adresi | Uygulama barındırma |
| Google LLC (Gemini API) | ABD | Soru üretim talepleri, fotoğraflar, çözüm istenen soru metinleri | Yapay zekâ ile soru ve çözüm üretimi |
| {eposta_saglayici} | {eposta_ulke} | Veli adı, e-posta adresi, haftalık rapor içeriği | Haftalık veli raporunun gönderilmesi |

#### 6. Saklama süresi

Verilerinizi işleme amacı sürdükçe saklar, süre dolunca siler, yok eder veya anonim hale getiririz.

| Veri | Saklama süresi |
| --- | --- |
| Hesap, eğitim ve sınıf verileri | Hesap açık kaldığı sürece; hesap kapatıldıktan sonra {hesap_silme_suresi} içinde silinir |
| Ödeme ve fatura kayıtları | İlgili vergi ve ticaret mevzuatında öngörülen süre boyunca |
| "Fotoğrafla Çöz" fotoğrafları | Platform tarafından saklanmaz; yapay zekâ hizmet sağlayıcısının kendi saklama koşulları geçerlidir |
| Güvenlik ve erişim kayıtları | {guvenlik_kaydi_suresi} |

#### 7. 18 yaşından küçük kullanıcılar

Platformu kullanan öğrencilerin çoğu 18 yaşından küçüktür. 18 yaşından küçük kullanıcılar platformu velilerinin bilgisi ve izniyle kullanmalıdır. Velilerin bu metni çocuklarıyla birlikte okumasını öneririz.

Veliler, çocuklarının hesabını bağlantı koduyla kendi hesaplarına bağlayarak çalışma özetini görebilir. Velisi olduğunuz çocuğunuz adına KVKK'dan doğan hakları kullanmak için de aşağıdaki başvuru yolunu izleyebilirsiniz.

#### 8. Haklarınız ve başvuru yolu

KVKK'nın 11. maddesi uyarınca şu haklara sahipsiniz:

1. Kişisel verilerinizin işlenip işlenmediğini öğrenme
2. İşlenmişse buna ilişkin bilgi talep etme
3. İşlenme amacını ve amacına uygun kullanılıp kullanılmadığını öğrenme
4. Yurt içinde veya yurt dışında aktarıldığı üçüncü kişileri bilme
5. Eksik veya yanlış işlenmişse düzeltilmesini isteme
6. KVKK'nın 7. maddesindeki şartlar çerçevesinde silinmesini veya yok edilmesini isteme
7. Düzeltme, silme ve yok etme işlemlerinin, verilerin aktarıldığı üçüncü kişilere bildirilmesini isteme
8. Yalnızca otomatik sistemlerle analiz edilmesi sonucu aleyhinize bir sonuç çıkmasına itiraz etme
9. Kanuna aykırı işleme nedeniyle zarara uğramanız hâlinde zararın giderilmesini talep etme

**Nasıl başvurulur:** Talebinizi yazılı olarak {adres} adresine, KEP adresimize ({kep}) ya da platformda kayıtlı e-posta adresinizden {eposta} adresine iletebilirsiniz. Başvurunuzda ad soyadınızı, iletişim bilgilerinizi ve talebinizi açıkça belirtin. Başvurular en geç 30 gün içinde ücretsiz yanıtlanır; işlem ayrıca bir maliyet gerektirirse Kurul'un belirlediği tarifedeki ücret alınabilir.

Hesabınızı ve verilerinizi silmek için de aynı adrese yazabilirsiniz.
"""


@st.dialog("KVKK Aydınlatma Metni", width="large")
def show_kvkk_dialog() -> None:
    render_kvkk_text()


def render_kvkk_text() -> None:
    """Aydınlatma metnini (doldurulmuş haliyle) ekrana basar."""
    st.caption(f"Son güncelleme: {KVKK_GUNCELLEME}")
    st.markdown(KVKK_AYDINLATMA_MD.format(**kvkk_bicim()))

# ==============================================================================
# YASAL METİNLER (GEÇİCİ TASLAK — yayından önce bir avukata okutun)
# ==============================================================================
LEGAL_GUNCELLEME = "28.11.2026"
LEGAL_SURUM = "2026-11-28"

LEGAL_ON_BILGILENDIRME_MD = """
**ÖN BİLGİLENDİRME FORMU**

Bu form, 6502 sayılı Tüketicinin Korunması Hakkında Kanun ve Mesafeli Sözleşmeler Yönetmeliği uyarınca,
sözleşme kurulmadan önce sizi bilgilendirmek için hazırlanmıştır.

#### 1. Hizmet sağlayıcı
| | |
| --- | --- |
| Ünvan | {unvan} |
| Adres | {adres} |
| MERSİS / Vergi no | {vergi_no} |
| E-posta | {eposta} |
| Telefon | {telefon} |
| KEP | {kep} |

#### 2. Hizmetin temel nitelikleri
Kurşun Kalem Dijital Okul, internet üzerinden sunulan bir eğitim hizmetidir:
- **Abonelik paketleri:** Seçilen paketin kapsamındaki aylık soru üretim kotası, Dijimentor planları ve ilgili modüllere erişim.
- **Öğretmenim Bilir soru paketleri:** Öğrencinin gönderdiği her soru fotoğrafının, çözüm ekibimizdeki bir öğretmen tarafından
  yazılı ve/veya fotoğraflı çözümle cevaplanması. Bir soru = bir kredi.
- **Koçlu Takip paketi (aylık):** Öğrencinin branşına ve sınıfına uygun bir koç öğretmen ataması; her hafta yazılı geri bildirim notu
  (veli de görür); haftada bir, **20 dakikalık birebir online etüt** (ayda en fazla 4); seviyeye göre ders ve video gönderimi; aylık soru üretim hakkı.
  Etüt, koçun haftalık notunda bildirdiği gün ve saatte, notta yer alan görüntülü görüşme bağlantısı üzerinden yapılır. En az 24 saat önceden
  haber verilen etüt aynı hafta içinde ertelenir; haber verilmeden katılınmayan etüdün o haftaki hakkı kullanılmış sayılır; koçun iptal ettiği
  etüt telafi edilir. Etütler kayda alınmaz; veli dilerse görüşmeye katılabilir.
- Yapay zekâ ile üretilen içerikler hata içerebilir; öğretmen cevapları insan tarafından hazırlanır.

#### 3. Fiyat ve ödeme
- Tüm fiyatlar Türk lirasıdır ve **KDV dahildir**. Ek kargo, kurulum ya da teslim masrafı yoktur.
- Ödeme, iyzico Ödeme Hizmetleri A.Ş. altyapısıyla kredi/banka kartı ile alınır. Kart bilgileriniz tarafımızca görülmez ve saklanmaz.
- Taksit seçenekleri ve varsa vade farkı, ödeme sayfasında bankanız tarafından gösterilir.

#### 4. İfa (teslim)
Ödemeniz doğrulandığında satın aldığınız paket ya da soru kredileri **hesabınıza anında tanımlanır.**
Öğretmenim Bilir sorularının cevaplanma süresi ekibin yoğunluğuna göre değişir; cevaplanamayan sorunun kredisi otomatik iade edilir.
Koçlu Takip paketinde koç ataması ödemeden sonra en geç 3 iş günü içinde yapılır; bu sürede koç atanamazsa bedelin tamamı iade edilir.

#### 5. Cayma hakkı
- Sözleşmenin kurulduğu tarihten itibaren **14 gün** içinde hiçbir gerekçe göstermeden ve cezai şart ödemeden cayabilirsiniz.
- Mesafeli Sözleşmeler Yönetmeliği m.15 uyarınca, **onayınızla ifasına başlanan hizmetlerde** ve **elektronik ortamda anında
  ifa edilen hizmetlerde** cayma hakkı kullanılamaz. Ödeme sırasında hizmetin hemen başlamasını onayladığınızda,
  **kullanılan kısım için** cayma hakkınız sona erer.
- Buna rağmen, tüketici lehine olarak: 14 gün içinde başvurmanız halinde **kullanılmamış soru kredilerinin** bedeli
  (paket fiyatı ÷ kredi sayısı × kullanılmayan kredi) ve **hiç kullanılmamış abonelik paketlerinin** bedeli iade edilir.
- Cayma bildirimini {eposta} adresine, ad soyad, hesap e-postası ve ödeme tarihini yazarak iletebilirsiniz.
- İade, bildiriminizin bize ulaşmasından itibaren **14 gün** içinde, ödemede kullandığınız karta yapılır.

#### 6. Şikâyet ve uyuşmazlıklar
- Şikâyetlerinizi {eposta} adresine iletebilirsiniz.
- Ticaret Bakanlığınca her yıl ilan edilen parasal sınırlar içinde **Tüketici Hakem Heyetine**, bu sınırların üzerindeki
  uyuşmazlıklarda **Tüketici Mahkemesine** başvurabilirsiniz.
- Tüketici mahkemesinde dava açmadan önce **arabulucuya başvurulması zorunludur** (dava şartı arabuluculuk).
  Tüketici hakem heyetinin görevine giren uyuşmazlıklarda bu şart aranmaz.

#### 7. Diğer
- 18 yaşından küçük kullanıcılar adına satın alma işlemi veli veya vasi tarafından ya da onların onayıyla yapılır.
- Sözleşme metni, onay tarihi ve sipariş bilgileri hesabınızla ilişkili olarak saklanır; {eposta} adresinden bir örneğini isteyebilirsiniz.
"""

LEGAL_MESAFELI_SATIS_MD = """
**MESAFELİ HİZMET SÖZLEŞMESİ**

#### Madde 1 – Taraflar
**Sağlayıcı:** {unvan}, {adres}, MERSİS/Vergi no: {vergi_no}, E-posta: {eposta}, Telefon: {telefon}

**Tüketici (Alıcı):** Ödeme sayfasında adı soyadı ve e-postası yazılı kişi. Hizmetten yararlanan öğrenci 18 yaşından küçükse
alıcı, onun velisi veya vasisidir ya da onların onayıyla hareket eder.

#### Madde 2 – Konu
Bu sözleşme, alıcının internet sitesi üzerinden elektronik ortamda satın aldığı abonelik paketi ya da Öğretmenim Bilir soru
paketinin sunulmasına ilişkin tarafların hak ve yükümlülüklerini, 6502 sayılı Kanun ve Mesafeli Sözleşmeler Yönetmeliği
hükümlerine göre düzenler.

#### Madde 3 – Hizmet, bedel ve ödeme
Hizmetin adı, kapsamı, KDV dahil toplam bedeli ve ödeme şekli, ödeme öncesinde gösterilen **sipariş özetinde** yazılıdır ve
bu sözleşmenin ayrılmaz parçasıdır. Ödeme iyzico altyapısıyla alınır.

#### Madde 4 – İfa
Ödeme doğrulandığında hizmet alıcının hesabına anında tanımlanır. Öğretmenim Bilir kredileri süresizdir; her gönderilen soru bir
kredi düşer. Çözüm ekibi tarafından cevaplanamayan (okunmayan, eksik, eğitim dışı) sorularda kredi iade edilir.

#### Madde 5 – Tarafların yükümlülükleri
- Sağlayıcı, hizmeti özenle ve tanıtıldığı biçimde sunmayı; teknik aksaklıkları makul sürede gidermeyi üstlenir.
- Alıcı, hesap bilgilerini doğru vermeyi, şifresini korumayı ve hizmeti Kullanım Şartlarına uygun kullanmayı kabul eder.
- Yapay zekâ ile üretilen içerikler hata içerebilir; sağlayıcı bu içeriklerin sınav başarısını garanti etmez.

#### Madde 6 – Cayma hakkı
Ön Bilgilendirme Formunun 5. maddesi bu sözleşmenin parçasıdır. Alıcı, ödeme sırasında hizmetin hemen ifasına başlanmasını
onayladığını ve onayla ifasına başlanan kısım için cayma hakkının sona ereceğini bildiğini kabul eder.

#### Madde 7 – Kişisel veriler
Kişisel veriler, sitedeki KVKK Aydınlatma Metnine uygun olarak işlenir.

#### Madde 8 – Uyuşmazlıklar
Uyuşmazlıklarda Ticaret Bakanlığınca ilan edilen parasal sınırlar içinde alıcının veya sağlayıcının yerleşim yerindeki
Tüketici Hakem Heyeti, sınırların üzerinde Tüketici Mahkemesi yetkilidir. Tüketici mahkemesinde dava açmadan önce arabulucuya
başvuru zorunludur.

#### Madde 9 – Yürürlük
Alıcı, ödeme öncesinde bu sözleşmeyi ve Ön Bilgilendirme Formunu okuduğunu ve elektronik ortamda onayladığını kabul eder.
Sözleşme, onay anında kurulur.
"""

LEGAL_IADE_MD = """
**İPTAL, CAYMA VE İADE KOŞULLARI**

- **14 gün cayma:** Satın alma tarihinden itibaren 14 gün içinde {eposta} adresine yazarak cayma hakkınızı kullanabilirsiniz.
- **Öğretmenim Bilir kredileri:** 14 gün içinde başvurursanız **kullanılmamış kredilerin** bedeli orantılı olarak iade edilir.
  Kullanılmış (gönderilmiş) sorular, hizmet onayınızla ifa edildiği için iade edilmez.
- **Cevaplanamayan soru:** Çözüm ekibi sorunuzu cevaplayamazsa (fotoğraf okunmuyor, soru eksik vb.) krediniz **otomatik olarak**
  hesabınıza iade edilir; ayrıca başvurmanız gerekmez.
- **Abonelik paketleri:** 14 gün içinde ve paketin kotası hiç kullanılmadıysa bedelin tamamı iade edilir.
- **Koçlu Takip:** 14 gün içinde ve henüz hiç etüt yapılmadıysa bedelin tamamı iade edilir.
- **İade süresi:** Cayma bildiriminiz bize ulaştıktan sonra en geç 14 gün içinde, ödemede kullandığınız karta iade yapılır.
  Paranın kartınıza yansıma süresi bankanıza bağlıdır.
- **Hatalı ya da eksik hizmet:** Ödediğiniz halde paketiniz ya da krediniz tanımlanmadıysa {eposta} adresine yazın; ödeme kaydını
  inceleyip en geç 3 iş günü içinde dönüş yaparız.
"""

LEGAL_KULLANIM_MD = """
**KULLANIM ŞARTLARI**

#### 1. Hizmet
Kurşun Kalem Dijital Okul ("Platform"), {unvan} tarafından sunulan; öğretmen, öğrenci ve velilere yönelik bir eğitim platformudur.
Platformu kullanarak bu şartları kabul etmiş olursunuz.

#### 2. Hesaplar
- Kayıt sırasında doğru bilgi vermeli ve şifrenizi kimseyle paylaşmamalısınız. Hesabınızda yapılan işlemlerden siz sorumlusunuz.
- 18 yaşından küçük öğrenciler platformu veli veya vasilerinin bilgisi ve onayıyla kullanır. Okul ya da kurum tarafından açılan
  hesaplarda bilgilendirme ve onay yükümlülüğü hesabı açan kuruma aittir.
- Öğretmen hesabı ile yalnızca kendi sınıflarınızın verilerine erişebilirsiniz.

#### 3. Yapay zekâ ile üretilen içerik
Sorular, çözümler ve planlar yapay zekâ ile üretilebilir ve **hata içerebilir.** Öğretmenin verdiği ödevlerde sorular öğrenciye
gitmeden önce öğretmen onayından geçer. Bireysel kullanımda üretilen sorular öğretmen onayından geçmez ve uygulamada bu şekilde
işaretlenir. Platform, sınav sonucu ya da başarı garantisi vermez.

#### 4. Öğretmenim Bilir
- Yalnızca eğitimle ilgili soruların fotoğrafını gönderin. Fotoğrafta **adınızı, yüzünüzü ya da başka kişisel bilgiyi** göstermeyin.
- Sınav sırasında kopya amacıyla kullanım, hakaret, uygunsuz içerik ve sistemi kötüye kullanma yasaktır; bu durumda hesap
  kapatılabilir ve kullanılmış krediler iade edilmez.
- Cevaplar çözüm ekibimizdeki öğretmenlerce hazırlanır; açıklama amaçlıdır.

#### 5. Fikri mülkiyet
- Platformun tasarımı, yazılımı ve markası {unvan}'a aittir.
- Yüklediğiniz içeriklerin (soru, fotoğraf, not) hakları sizde kalır; hizmetin sunulması için bunları işlememize ve saklamamıza
  izin vermiş olursunuz.
- Öğretmenlerin kendi oluşturup onayladığı sorular öğretmene aittir.
- Başkasına ait telifli içerikleri (yayınevi kitapları vb.) yalnızca kişisel eğitim amacıyla ve ilgili mevzuata uygun biçimde yükleyin.

#### 6. Hizmetin sürekliliği
Platformu kesintisiz sunmaya çalışırız; ancak bakım, altyapı sağlayıcılarından kaynaklanan arızalar veya mücbir sebeplerle
kısa kesintiler olabilir. Kalıcı verilerinizi korumak için makul önlemleri alırız.

#### 7. Sorumluluğun sınırı
Yürürlükteki tüketici mevzuatından doğan haklarınız saklı kalmak kaydıyla, platformun dolaylı zararlardan sorumluluğu,
ilgili hizmet için ödediğiniz bedelle sınırlıdır.

#### 8. Hesabın kapatılması
Hesabınızı istediğiniz zaman {eposta} adresine yazarak kapattırabilirsiniz. Bu şartlara aykırı kullanımda hesabınızı askıya
alabilir ya da kapatabiliriz.

#### 9. Değişiklikler ve uygulanacak hukuk
Bu şartları güncelleyebiliriz; önemli değişiklikleri sitede duyururuz. Türk hukuku uygulanır. Tüketici uyuşmazlıklarında
Tüketici Hakem Heyetleri ve Tüketici Mahkemeleri yetkilidir.
"""

LEGAL_CEREZ_MD = """
**ÇEREZ POLİTİKASI**

#### Hangi çerezleri kullanıyoruz?
Platform **reklam veya takip amaçlı çerez kullanmaz** ve ziyaretinizi üçüncü taraf analiz araçlarıyla izlemez.

| Tür | Amaç | Süre |
| --- | --- | --- |
| Zorunlu oturum çerezleri / bağlantı bilgileri | Sayfanın çalışması, giriş yaptığınız oturumun sürdürülmesi ve güvenlik | Oturum boyunca |
| Barındırma altyapısının teknik çerezleri | Uygulamanın barındırıldığı altyapının (Streamlit Community Cloud) çalışması | Altyapı sağlayıcısının belirlediği süre |

Zorunlu çerezler hizmetin sunulması için gerekli olduğundan açık rızanıza bağlı değildir.

#### Üçüncü taraf içerikler
- **Yazı tipleri:** Sayfa yazı tipleri Google Fonts'tan yüklenir; bu sırada IP adresiniz Google'a iletilir.
- **Ödeme:** Ödeme formu iyzico tarafından sunulur ve iyzico kendi çerezlerini kullanabilir.
- **Videolar:** Öğretmenin ödeve eklediği YouTube veya Vimeo videoları ilgili platformun çerezlerini kullanabilir.

#### Çerezleri nasıl yönetirsiniz?
Tarayıcınızın ayarlarından çerezleri silebilir veya engelleyebilirsiniz; ancak zorunlu çerezleri engellerseniz giriş yapmak
gibi bazı özellikler çalışmayabilir.

Sorularınız için: {eposta}
"""

LEGAL_DOCS: Dict[str, Tuple[str, str]] = {
    "kullanim": ("Kullanım Şartları", LEGAL_KULLANIM_MD),
    "on_bilgi": ("Ön Bilgilendirme Formu", LEGAL_ON_BILGILENDIRME_MD),
    "mesafeli": ("Mesafeli Hizmet Sözleşmesi", LEGAL_MESAFELI_SATIS_MD),
    "iade": ("İptal ve İade Koşulları", LEGAL_IADE_MD),
    "cerez": ("Çerez Politikası", LEGAL_CEREZ_MD),
}


def render_legal_doc(key: str, order: Optional[Dict[str, Any]] = None) -> None:
    title, body = LEGAL_DOCS[key]
    st.caption(f"Son güncelleme: {LEGAL_GUNCELLEME}")
    if order and key in ("on_bilgi", "mesafeli"):
        st.markdown(
            f"**Sipariş özeti** — Hizmet: **{html.escape(order['name'])}** · Toplam: **{order['price']:,} ₺ (KDV dahil)** · "
            f"Ödeme: kredi/banka kartı (iyzico) · İfa: ödeme doğrulanınca hesaba anında tanımlanır".replace(",", ".")
        )
    st.markdown(body.format(**kvkk_bicim()))


@st.dialog("Sözleşmeler ve Politikalar", width="large")
def show_legal_dialog(key: str = "kullanim") -> None:
    labels = {k: v[0] for k, v in LEGAL_DOCS.items()}
    labels["kvkk"] = "KVKK Aydınlatma Metni"
    sel = st.selectbox("Metin", list(labels.keys()), index=list(labels.keys()).index(key),
                       format_func=lambda k: labels[k], key="legal_sel")
    if sel == "kvkk":
        render_kvkk_text()
    else:
        render_legal_doc(sel)


def legal_consent_box(order: Dict[str, Any], key: str) -> bool:
    """Ödeme öncesi zorunlu onay. True dönerse ödeme başlatılabilir."""
    with st.expander("Ön Bilgilendirme Formu ve Mesafeli Hizmet Sözleşmesi (okumak için tıklayın)"):
        render_legal_doc("on_bilgi", order)
        st.markdown("---")
        render_legal_doc("mesafeli", order)
        st.markdown("---")
        render_legal_doc("iade")
    return st.checkbox(
        "Ön Bilgilendirme Formu'nu ve Mesafeli Hizmet Sözleşmesi'ni okudum, kabul ediyorum. Hizmetin ödeme onayıyla "
        "hemen ifasına başlanmasını onaylıyorum; ifasına başlanan kısım için cayma hakkımın sona ereceğini biliyorum.",
        key=f"legal_ok_{key}",
    )


def consent_record() -> Dict[str, str]:
    return {"version": LEGAL_SURUM, "at": datetime.now().isoformat(timespec="seconds"), "ip": client_ip()}



# ==============================================================================
# GİRİŞ / KAYIT VE TANITIM SAYFASI (giriş yapmamış ziyaretçiler)
# ==============================================================================
def _database_url() -> str:
    """Supabase/Postgres adresi: Secrets'ta [database] url = "..." ya da DATABASE_URL = "..." """
    for path in ("database.url", "DATABASE_URL"):
        val = _secret(path, "")
        if val:
            return val
    return os.environ.get("DATABASE_URL", "") or os.environ.get("KK_DATABASE_URL", "")


db.configure(_database_url())
db.begin_run()  # bu çizim için okuma önbelleği sıfırdan başlar


@st.cache_resource
def _init_database(url_marker: str, schema_version: str) -> bool:
    # schema_version değişince (yeni tablo/sütun eklendiğinde) önbellek atlanır ve tablolar yeniden kurulur;
    # böylece GitHub'a yeni kod yüklendiğinde uygulamayı yeniden başlatmak gerekmez.
    db.init_db()
    db.cleanup_invalid_coaches()  # öğrenci/veli hesabına açılmış koç profilleri temizlenir
    return True


try:
    _init_database(db.backend(), db.SCHEMA_VERSION)
except Exception as _db_exc:
    st.error(
        "Veritabanına bağlanılamadı. Streamlit Secrets'taki [database] url değerini kontrol edin "
        "(Supabase'te 'Session pooler' bağlantı adresini ve doğru şifreyi kullanın)."
    )
    st.caption(f"Teknik ayrıntı: {type(_db_exc).__name__}: {str(_db_exc).split('@')[-1][:300]}")
    st.stop()


REMEMBER_COOKIE = "kk_hatirla"


def _cookie_script(value: str, max_age: int) -> None:
    """Tarayıcıya çerez yazar/siler. Streamlit çerez yazamadığı için görünmez bir parçayla yapılır."""
    import streamlit.components.v1 as components

    safe = re.sub(r"[^A-Za-z0-9_\-]", "", value)
    components.html(
        "<script>try{const d=(window.parent&&window.parent.document)||document;"
        f"d.cookie='{REMEMBER_COOKIE}={safe}; max-age={int(max_age)}; path=/; SameSite=Lax; Secure';"
        "}catch(e){}</script>",
        height=0,
    )


def _remember_cookie_value() -> str:
    try:
        return str(st.context.cookies.get(REMEMBER_COOKIE) or "")
    except Exception:
        return ""


def apply_pending_cookie() -> None:
    """Girişten sonraki ilk çizimde 'beni hatırla' çerezini yazar (rerun öncesi yazılamıyor)."""
    pending = st.session_state.pop("_remember_set", None)
    if pending:
        _cookie_script(pending, db.REMEMBER_DAYS * 24 * 3600)


def logout() -> None:
    raw = _remember_cookie_value()
    if raw:
        db.revoke_remember_token(raw)  # anahtar sunucuda da geçersiz: çerez kalsa bile tekrar giriş yapılamaz
    for k in list(st.session_state.keys()):
        del st.session_state[k]
    st.session_state["_remember_clear"] = True
    st.rerun()


def _login_form() -> None:
    with st.form("login_form", border=False):
        email = st.text_input("E-posta", key="login_email")
        password = st.text_input("Şifre", type="password", key="login_pw")
        remember = st.checkbox(f"Beni hatırla ({db.REMEMBER_DAYS} gün)", key="login_remember",
                               help="Bu cihazda tekrar şifre sormaz. Ortak kullanılan bilgisayarlarda işaretlemeyin.")
        if st.form_submit_button("Giriş yap", type="primary", width="stretch"):
            user = db.authenticate(email, password)
            if user:
                st.session_state["user"] = user
                if remember:
                    st.session_state["_remember_set"] = db.create_remember_token(user["id"])
                st.rerun()
            else:
                st.error("E-posta ya da şifre hatalı.")
    _forgot_password()


def _smtp_cfg() -> Dict[str, Any]:
    try:
        return dict(st.secrets.get("smtp", {}))
    except Exception:
        return {}


def _forgot_password() -> None:
    with st.expander("Şifremi unuttum"):
        cfg = _smtp_cfg()
        if not reports.smtp_ready(cfg):
            st.caption(
                "E-postayla şifre sıfırlama şu an kapalı. Hesabınızı öğretmeniniz açtıysa şifrenizi o sıfırlayabilir; "
                + (f"diğer durumlarda {SUPPORT_EMAIL} adresine yazın." if SUPPORT_EMAIL else "diğer durumlarda bize ulaşın.")
            )
            return
        st.caption("Hesabınızı öğretmeniniz açtıysa (e-postanız yoksa) şifrenizi öğretmeniniz sıfırlar.")
        fp_email = st.text_input("Kayıtlı e-postanız", key="fp_email")
        if st.button("Sıfırlama kodu gönder", key="fp_send", width="stretch"):
            try:
                made = db.create_reset_code(fp_email)
                if made:
                    user_fp, code = made
                    reports.send_email(
                        cfg, user_fp["email"], "Kurşun Kalem Dijital Okul • Şifre sıfırlama kodu",
                        f"Merhaba {user_fp['name']},\n\nŞifre sıfırlama kodunuz: {code}\n\n"
                        f"Kod {db.RESET_TTL_MIN} dakika geçerlidir. Bu isteği siz yapmadıysanız bu e-postayı yok sayın; "
                        "şifreniz değişmez.\n\nKurşun Kalem Dijital Okul",
                    )
                st.session_state["fp_sent"] = True
                st.success("Bu e-posta kayıtlıysa kod gönderildi. Gelen kutunuzu (ve gereksiz klasörünü) kontrol edin.")
            except ValueError as exc:
                st.warning(str(exc))
            except Exception:
                st.error("E-posta gönderilemedi. Biraz sonra tekrar deneyin.")
        if st.session_state.get("fp_sent"):
            with st.form("fp_form", border=False):
                fp_code = st.text_input("E-postadaki 8 haneli kod", max_chars=8)
                fp_pw = st.text_input("Yeni şifre (en az 8 karakter)", type="password")
                fp_pw2 = st.text_input("Yeni şifre (tekrar)", type="password")
                if st.form_submit_button("Şifreyi değiştir", type="primary", width="stretch"):
                    if fp_pw != fp_pw2:
                        st.error("Şifreler aynı değil.")
                    else:
                        try:
                            db.reset_password_with_code(fp_email, fp_code, fp_pw)
                            st.session_state.pop("fp_sent", None)
                            st.success("Şifreniz değişti. Yeni şifrenizle giriş yapabilirsiniz.")
                        except ValueError as exc:
                            st.error(str(exc))


def _register_form() -> None:
    if st.session_state.get("reg_role_pending"):
        st.session_state["reg_role"] = st.session_state.pop("reg_role_pending")
    role_label = st.radio(
        "Hesap türü", list(db.ROLE_LABELS.values()), horizontal=True, key="reg_role"
    )
    role = next(k for k, v in db.ROLE_LABELS.items() if v == role_label)
    with st.form("register_form", border=False):
        name = st.text_input("Ad soyad")
        email = st.text_input("E-posta")
        password = st.text_input("Şifre (en az 8 karakter)", type="password")
        grade = None
        link_code = ""
        if role == "ogrenci":
            grade = st.selectbox("Sınıfın", GRADE_LEVELS_2027, index=3)
        elif role == "veli":
            link_code = st.text_input("Öğrenci bağlantı kodu (isteğe bağlı)", help="Çocuğunuzun Profil sayfasında yazan 6 haneli kod.")
        with st.expander("KVKK Aydınlatma Metni (okumak için tıklayın)", icon=":material/policy:"):
            render_kvkk_text()
        # KVKK 2026/347 ilke kararı: aydınlatma metni için onay değil, okunduğuna dair beyan alınır
        read_notice = st.checkbox("KVKK Aydınlatma Metni'ni okudum, bilgi edindim.")
        with st.expander("Kullanım Şartları (okumak için tıklayın)", icon=":material/gavel:"):
            render_legal_doc("kullanim")
        terms_ok = st.checkbox("Kullanım Şartları'nı okudum ve kabul ediyorum.", key="reg_terms")
        minor_ok = True
        if role == "ogrenci":
            minor_ok = st.checkbox("18 yaşından küçüksem bu platformu velimin bilgisi ve izniyle kullanıyorum.")
        if st.form_submit_button("Hesap oluştur", type="primary", width="stretch"):
            if not read_notice:
                st.error("Devam etmek için Aydınlatma Metni'ni okuduğunuzu işaretleyin.")
                return
            if not terms_ok:
                st.error("Devam etmek için Kullanım Şartları'nı kabul edin.")
                return
            if not minor_ok:
                st.error("18 yaşından küçükseniz velinizin bilgisi ve izni gereklidir; ilgili kutuyu işaretleyin.")
                return
            try:
                user = db.create_user(email, name, password, role, grade)
                if role == "veli" and link_code.strip():
                    try:
                        db.link_parent(user["id"], link_code)
                        user = db.get_user(user["id"])
                    except ValueError as exc:
                        st.warning(f"Hesap açıldı ama öğrenci bağlanamadı: {exc}")
                st.session_state["user"] = user
                st.rerun()
            except ValueError as exc:
                st.error(str(exc))


def landing_stats_html() -> str:
    if LANDING_STATS:
        items = "".join(
            f'<div><div class="kp-stat-num">{html.escape(n)}</div><div class="kp-stat-lbl">{html.escape(l)}</div></div>'
            for n, l in LANDING_STATS[:3]
        )
    else:
        facts = [("5–12", "sınıf düzeyi"), ("3", "rol: öğrenci · veli · öğretmen"), ("1 dk", "ücretsiz kayıt")]
        items = "".join(
            f'<div><div class="kp-stat-num">{n}</div><div class="kp-stat-lbl">{l}</div></div>' for n, l in facts
        )
    return f'<div class="kp-stats">{items}</div>'


# Açılış sayfası: kurumsal görünüm (içerideki eğlenceli tema bundan etkilenmez)
LANDING_CSS = """
.stApp { background: #FFFFFF !important; background-image: none !important; }
[data-testid="stHeader"] { background: rgba(255,255,255,0.92) !important; }
.block-container { max-width: min(1360px, 94vw) !important; padding-top: 2.2rem !important; }
.lp, .lp * { font-family: 'Inter', system-ui, sans-serif; }
.lp h1, .lp h2, .lp h3, .lp-h { font-family: 'Plus Jakarta Sans', 'Inter', sans-serif !important; color: #0F172A; letter-spacing: -0.02em; }

/* Butonlar: düz, ince çerçeve */
.stButton > button, div[data-testid="stFormSubmitButton"] > button, .stLinkButton > a, .stDownloadButton > button {
    border: 1px solid #CBD5E1 !important; border-radius: 8px !important; box-shadow: none !important;
    transform: none !important; font-weight: 600 !important; min-height: 2.6rem;
}
.stButton > button:hover, div[data-testid="stFormSubmitButton"] > button:hover, .stLinkButton > a:hover {
    background: #F8FAFC !important; color: #0F172A !important; border-color: #94A3B8 !important;
    transform: none !important; box-shadow: none !important;
}
.stButton > button[kind="primary"], div[data-testid="stFormSubmitButton"] > button[kind="primaryFormSubmit"] {
    background: #1D4ED8 !important; border-color: #1D4ED8 !important; color: #FFFFFF !important;
}
.stButton > button[kind="primary"]:hover, div[data-testid="stFormSubmitButton"] > button[kind="primaryFormSubmit"]:hover {
    background: #1E40AF !important; border-color: #1E40AF !important; color: #FFFFFF !important;
}
[class*="st-key-landing_try_"] button, .st-key-landing_kvkk button, .st-key-lp_kvkk_trust button {
    border: 0 !important; background: transparent !important; color: #1D4ED8 !important;
    padding-left: 0 !important; min-height: 0; justify-content: flex-start;
}
[class*="st-key-landing_try_"] button:hover, .st-key-landing_kvkk button:hover, .st-key-lp_kvkk_trust button:hover {
    background: transparent !important; color: #1E40AF !important; text-decoration: underline;
}

/* Kartlar: ince çerçeve, gölge yok */
[class*="st-key-card_"], [class*="st-key-lp_"][data-testid="stVerticalBlockBorderWrapper"],
[class*="st-key-lp_"] {
    border-radius: 12px !important; box-shadow: none !important; transform: none !important;
}
[class*="st-key-card_"] { border: 1px solid #E2E8F0 !important; background: #FFFFFF !important; }
.st-key-card_auth { box-shadow: 0 12px 32px -12px rgba(15, 23, 42, 0.18) !important; }

/* Sekmeler ve giriş alanları */
.stTabs [data-baseweb="tab"] { font-weight: 600; }
.stTextInput input { border-radius: 8px !important; }

.lp-nav { display: flex; align-items: center; justify-content: space-between; padding: 0.4rem 0 1.1rem 0;
          border-bottom: 1px solid #EEF2F7; margin-bottom: 2.2rem; }
.lp-brand { display: flex; align-items: center; gap: 10px; font-weight: 700; color: #0F172A; font-size: 1.02rem; }
.lp-brand img { width: 32px; height: 32px; border-radius: 8px; }
.lp-nav-links { display: flex; align-items: center; gap: clamp(0.9rem, 1.6vw, 1.6rem); font-size: 0.9rem; white-space: nowrap; }
.lp-brand, .lp-brand-word, .lp-brand-text { white-space: nowrap; }
@media (max-width: 1250px) { .lp-nav-links a.lp-nav-opt { display: none; } }
.lp-nav-links a { color: #475569 !important; text-decoration: none !important; }
.lp-nav-links a:hover { color: #0F172A !important; }

.lp-eyebrow { display: inline-block; font-size: 0.78rem; font-weight: 600; color: #1D4ED8; background: #EFF6FF;
              border: 1px solid #DBEAFE; padding: 0.3rem 0.7rem; border-radius: 999px; letter-spacing: 0.01em; }
.lp-hero-title { font-size: clamp(2.1rem, 3.6vw, 3.1rem); line-height: 1.1; font-weight: 800; margin: 1rem 0 1rem 0; }
.lp-hero-title span { color: #1D4ED8; }
.lp-lead { font-size: 1.1rem; line-height: 1.65; color: #475569; max-width: 40rem; margin: 0 0 1.3rem 0; }
.lp-checks { list-style: none; padding: 0; margin: 0 0 1.5rem 0; display: grid; gap: 0.45rem; }
.lp-checks li { color: #334155; font-size: 0.95rem; display: block; position: relative; padding-left: 1.75rem; line-height: 1.55; }
.lp-checks li::before { content: ""; position: absolute; left: 0; top: 0.18rem; width: 18px; height: 18px; flex: none; border-radius: 50%; background: #DCFCE7
    url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 24 24' fill='none' stroke='%2316A34A' stroke-width='3' stroke-linecap='round' stroke-linejoin='round'%3E%3Cpath d='M20 6 9 17l-5-5'/%3E%3C/svg%3E") center/12px no-repeat; }

.lp-section { margin-top: 4.5rem; }
.lp-kicker { font-size: 0.95rem; font-weight: 700; color: #1D4ED8; text-transform: none; letter-spacing: 0; margin-bottom: 0.5rem; }
.lp-h2 { font-size: clamp(1.6rem, 2.4vw, 2.1rem); font-weight: 800; line-height: 1.2; margin: 0 0 0.6rem 0; }
.lp-sub { color: #64748B; font-size: 1rem; line-height: 1.6; max-width: 46rem; margin: 0 0 1.6rem 0; }
.lp-center { text-align: center; }
.lp-center .lp-sub { margin-left: auto; margin-right: auto; }

/* Ürün önizlemesi */
.lp-shot { border: 1px solid #E2E8F0; border-radius: 14px; background: #FFFFFF; overflow: hidden;
           box-shadow: 0 24px 48px -24px rgba(15, 23, 42, 0.25); }
.lp-shot-bar { display: flex; align-items: center; gap: 6px; padding: 0.6rem 0.9rem; background: #F8FAFC; border-bottom: 1px solid #E2E8F0; }
.lp-shot-bar i { width: 9px; height: 9px; border-radius: 50%; background: #CBD5E1; display: inline-block; }
.lp-shot-bar span { margin-left: 0.6rem; font-size: 0.78rem; color: #64748B; }
.lp-shot-body { padding: 1.1rem 1.2rem 1.2rem 1.2rem; }
.lp-shot-kpis { display: grid; grid-template-columns: repeat(3, 1fr); gap: 0.7rem; margin-bottom: 1rem; }
.lp-kpi { border: 1px solid #EEF2F7; border-radius: 10px; padding: 0.65rem 0.75rem; }
.lp-kpi b { display: block; font-size: 1.35rem; color: #0F172A; font-family: 'Plus Jakarta Sans', sans-serif; }
.lp-kpi small { color: #64748B; font-size: 0.75rem; }
.lp-row { display: grid; grid-template-columns: 1fr 120px 44px; gap: 0.8rem; align-items: center; padding: 0.55rem 0;
          border-top: 1px solid #F1F5F9; font-size: 0.86rem; color: #334155; }
.lp-row:first-of-type { border-top: 0; }
.lp-bar { height: 8px; background: #F1F5F9; border-radius: 999px; overflow: hidden; }
.lp-bar > span { display: block; height: 100%; border-radius: 999px; }
.lp-row em { font-style: normal; font-weight: 700; text-align: right; color: #0F172A; }
.lp-pending { margin-top: 0.9rem; display: flex; justify-content: space-between; align-items: center; background: #FFFBEB;
              border: 1px solid #FDE68A; border-radius: 10px; padding: 0.6rem 0.8rem; font-size: 0.85rem; color: #92400E; }
.lp-pending b { color: #78350F; }
.lp-note { font-size: 0.75rem; color: #94A3B8; margin-top: 0.6rem; text-align: right; }

/* Adımlar */
.lp-steps { display: grid; grid-template-columns: repeat(3, 1fr); gap: 1.2rem; }
.lp-step { border: 1px solid #E2E8F0; border-radius: 12px; padding: 1.3rem 1.3rem 1.2rem 1.3rem; background: #FFFFFF; }
.lp-step-num { width: 30px; height: 30px; border-radius: 8px; background: #EFF6FF; color: #1D4ED8; font-weight: 800;
               display: flex; align-items: center; justify-content: center; font-size: 0.9rem; margin-bottom: 0.8rem; }
.lp-step h3 { font-size: 1.05rem; font-weight: 700; margin: 0 0 0.35rem 0; }
.lp-step p { color: #64748B; font-size: 0.92rem; line-height: 1.55; margin: 0; }

/* Özellikler */
.lp-feat-ico { width: 38px; height: 38px; border-radius: 10px; background: #F1F5F9; color: #1D4ED8;
               display: flex; align-items: center; justify-content: center; margin-bottom: 0.75rem; }
.lp-feat-ico svg { width: 20px; height: 20px; }
.lp-feat-title { font-weight: 700; color: #0F172A; font-size: 1rem; margin-bottom: 0.3rem; font-family: 'Plus Jakarta Sans', sans-serif; }
.lp-feat-desc { color: #64748B; font-size: 0.9rem; line-height: 1.55; min-height: 4.2em; }

/* Fiyatlar */
.lp-price-seg { font-size: 0.8rem; font-weight: 700; color: #1D4ED8; }
.lp-price-name { font-size: 1.2rem; font-weight: 800; color: #0F172A; margin: 0.25rem 0 0.4rem 0; font-family: 'Plus Jakarta Sans', sans-serif; }
.lp-price-val { font-size: 1.9rem; font-weight: 800; color: #0F172A; font-family: 'Plus Jakarta Sans', sans-serif; }
.lp-price-val small { font-size: 0.9rem; font-weight: 500; color: #64748B; }
.lp-price-desc { color: #64748B; font-size: 0.9rem; margin: 0.3rem 0 0.9rem 0; min-height: 2.8em; }
.lp-price-list { list-style: none; padding: 0; margin: 0 0 1rem 0; display: grid; gap: 0.45rem; }
.lp-price-list li { font-size: 0.9rem; color: #334155; padding-left: 1.4rem; position: relative; }
.lp-price-list li::before { content: "✓"; position: absolute; left: 0; color: #16A34A; font-weight: 800; }
.st-key-card_price_teacher { border: 2px solid #1D4ED8 !important; }
.lp-ribbon { display: inline-block; background: #1D4ED8; color: #FFFFFF; font-size: 0.72rem; font-weight: 700;
             padding: 0.2rem 0.55rem; border-radius: 999px; margin-left: 0.4rem; vertical-align: middle; }

/* Güven */
.lp-trust { display: grid; grid-template-columns: repeat(4, 1fr); gap: 1rem; }
.lp-trust > div { border-top: 2px solid #E2E8F0; padding-top: 0.9rem; }
.lp-trust b { display: block; color: #0F172A; font-size: 0.95rem; margin-bottom: 0.3rem; }
.lp-trust span { color: #64748B; font-size: 0.88rem; line-height: 1.5; }

/* Son çağrı bandı: metin ve düğmeler aynı koyu kutuda */
.st-key-lp_cta_band { background: #0F172A; border-radius: 20px; padding: 2.6rem 2.8rem; margin-top: 4.5rem;
    background-image: radial-gradient(circle at 100% 0%, rgba(29, 78, 216, 0.35), transparent 55%); }
.lp-cta { color: #E2E8F0; }
.lp-cta h2 { color: #FFFFFF !important; font-size: 1.9rem; font-weight: 800; margin: 0 0 0.45rem 0; padding: 0 !important; }
.lp-cta p { color: #94A3B8; margin: 0; font-size: 1rem; }
.st-key-lp_cta_band [data-testid="stLinkButton"] a { background: transparent !important; color: #FFFFFF !important;
    border: 1px solid rgba(255, 255, 255, 0.35) !important; }
.st-key-lp_cta_band [data-testid="stLinkButton"] a:hover { border-color: #FFFFFF !important; background: rgba(255, 255, 255, 0.06) !important; }
.st-key-lp_cta_band button, .st-key-lp_cta_band [data-testid="stLinkButton"] a { min-height: 2.9rem !important; font-weight: 600 !important; }

/* Altbilgi */
.st-key-lp_footer { border-top: 1px solid #E2E8F0; margin-top: 4rem; padding-top: 2.6rem; }
.lp-foot-logo { display: flex; align-items: center; gap: 0.55rem; margin-bottom: 0.7rem; }
.lp-foot-logo img { width: 34px; height: 34px; border-radius: 8px; }
.lp-foot-logo b { font-size: 1.02rem; color: #0F172A; }
.lp-foot-brand p { color: #64748B; font-size: 0.88rem; line-height: 1.6; margin: 0; max-width: 300px; }
.lp-foot-col h4 { font-size: 0.78rem !important; font-weight: 700 !important; letter-spacing: 0.06em;
    color: #0F172A !important; margin: 0 0 0.8rem 0 !important; padding: 0 !important; }
.lp-foot-col a { display: block; color: #64748B !important; text-decoration: none; font-size: 0.88rem; margin-bottom: 0.55rem; }
.lp-foot-col a:hover { color: #1D4ED8 !important; }
.lp-foot-bottom { display: flex; justify-content: space-between; flex-wrap: wrap; gap: 0.5rem; border-top: 1px solid #EEF2F7;
    margin-top: 1.6rem; padding: 1.2rem 0 0.4rem 0; color: #94A3B8; font-size: 0.8rem; }
.lp-foot-legal { color: #94A3B8; font-size: 0.76rem; padding-bottom: 1.5rem; }
@media (max-width: 900px) { .st-key-lp_cta_band { padding: 2rem 1.4rem; } .lp-cta h2 { font-size: 1.5rem; } }
[data-testid="stExpander"] details { border-radius: 10px !important; border-color: #E2E8F0 !important; }

@media (max-width: 900px) {
    .lp-steps, .lp-trust { grid-template-columns: 1fr; }
    .lp-nav-links { display: none; }
    .lp-shot-kpis { grid-template-columns: 1fr 1fr 1fr; }
}

/* ---- v2: daha kurumsal düzen ---- */
.lp-nav { border-bottom: 0; margin-bottom: 0; padding: 0; }
.st-key-lp_navbar { border-bottom: 1px solid #EEF2F7; padding-bottom: 0.9rem; margin-bottom: 3rem; }
.st-key-lp_nav_login button { border: 0 !important; background: transparent !important; color: #334155 !important; }
.st-key-lp_nav_login button:hover { color: #0F172A !important; background: #F1F5F9 !important; }
.lp-hero-title { font-size: clamp(2.3rem, 4vw, 3.5rem); line-height: 1.08; letter-spacing: -0.03em !important; }
.lp-hero-title span { color: #1D4ED8; }
.lp-trustline { display: flex; flex-wrap: wrap; gap: 0.4rem 1.2rem; color: #64748B; font-size: 0.86rem; margin-top: 0.9rem; }
.lp-trustline span { white-space: nowrap; display: inline-flex; align-items: center; }
.lp-trustline span::before { content: "✓"; color: #16A34A; font-weight: 800; margin-right: 0.35rem; }

/* Uygulama penceresi */
.lp-app { display: grid; grid-template-columns: 150px 1fr; min-height: 360px; }
.lp-app-side { background: #F8FAFC; border-right: 1px solid #EEF2F7; padding: 0.9rem 0.6rem; }
.lp-app-side .lp-side-brand { display: flex; align-items: center; gap: 6px; font-weight: 700; font-size: 0.76rem; color: #0F172A; margin: 0 0 0.9rem 0.3rem; }
.lp-app-side .lp-side-brand img { width: 18px; height: 18px; border-radius: 5px; }
.lp-side-item { font-size: 0.76rem; color: #475569; padding: 0.42rem 0.55rem; border-radius: 6px; margin-bottom: 2px; }
.lp-side-item.on { background: #E0E7FF; color: #1E3A8A; font-weight: 600; }
.lp-side-sep { font-size: 0.62rem; color: #94A3B8; letter-spacing: 0.06em; margin: 0.8rem 0 0.3rem 0.55rem; }
.lp-app-main { padding: 1rem 1.1rem; }
.lp-app-head { display: flex; justify-content: space-between; align-items: baseline; margin-bottom: 0.8rem; }
.lp-app-head b { font-size: 0.95rem; color: #0F172A; }
.lp-app-head small { color: #94A3B8; font-size: 0.72rem; }
.lp-tbl { width: 100%; border-collapse: collapse; font-size: 0.76rem; margin-top: 0.4rem; }
.lp-tbl th { text-align: left; color: #94A3B8; font-weight: 500; padding: 0.35rem 0.3rem; border-bottom: 1px solid #EEF2F7; }
.lp-tbl td { padding: 0.42rem 0.3rem; border-bottom: 1px solid #F8FAFC; color: #334155; }
.lp-pill { display: inline-block; padding: 0.08rem 0.45rem; border-radius: 999px; font-size: 0.68rem; font-weight: 600; }
.lp-pill.r { background: #FEE2E2; color: #B91C1C; } .lp-pill.y { background: #FEF3C7; color: #92400E; } .lp-pill.g { background: #DCFCE7; color: #166534; }

/* Soru onay kartı */
.lp-q { border: 1px solid #E2E8F0; border-radius: 12px; padding: 1.1rem 1.2rem; background: #FFFFFF; }
.lp-q-top { display: flex; justify-content: space-between; align-items: center; margin-bottom: 0.7rem; }
.lp-q-tag { font-size: 0.72rem; font-weight: 600; color: #92400E; background: #FEF3C7; border-radius: 999px; padding: 0.15rem 0.55rem; }
.lp-q-meta { font-size: 0.74rem; color: #94A3B8; }
.lp-q-stem { font-size: 0.92rem; color: #0F172A; line-height: 1.55; margin-bottom: 0.7rem; }
.lp-q-opt { display: flex; gap: 0.6rem; align-items: center; border: 1px solid #EEF2F7; border-radius: 8px; padding: 0.45rem 0.6rem; margin-bottom: 0.35rem; font-size: 0.85rem; color: #334155; }
.lp-q-opt b { width: 22px; height: 22px; border-radius: 6px; background: #F1F5F9; display: flex; align-items: center; justify-content: center; font-size: 0.75rem; }
.lp-q-opt.ok { border-color: #86EFAC; background: #F0FDF4; } .lp-q-opt.ok b { background: #16A34A; color: #FFFFFF; }
.lp-q-actions { display: flex; gap: 0.5rem; margin-top: 0.8rem; }
.lp-q-actions span { font-size: 0.8rem; font-weight: 600; border-radius: 7px; padding: 0.4rem 0.8rem; border: 1px solid #CBD5E1; color: #334155; }
.lp-q-actions span.p { background: #1D4ED8; border-color: #1D4ED8; color: #FFFFFF; }

/* Kimler için */
.lp-aud { display: grid; grid-template-columns: repeat(4, 1fr); gap: 1.6rem; }
.lp-aud a { color: #1D4ED8; }
.lp-aud h3 { font-size: 1.05rem; font-weight: 700; margin: 0 0 0.35rem 0; }
.lp-aud p { color: #64748B; font-size: 0.92rem; line-height: 1.55; margin: 0; }
.lp-aud > div { border-left: 2px solid #DBEAFE; padding-left: 1rem; }

/* Gri bant */
.st-key-lp_band_feat { background: #F8FAFC; border: 1px solid #EEF2F7; border-radius: 20px; padding: 2.6rem 2.2rem 2.2rem 2.2rem; margin-top: 4.5rem; }
.st-key-lp_band_feat .lp-section { margin-top: 0; }
.st-key-lp_band_feat [class*="st-key-card_feat_"] { background: #FFFFFF !important; }
.lp-feat-desc { min-height: 0; }

@media (max-width: 900px) {
    .lp-app { grid-template-columns: 1fr; } .lp-app-side { display: none; }
    .lp-aud { grid-template-columns: 1fr; }
}
@media (min-width: 901px) and (max-width: 1200px) { .lp-aud { grid-template-columns: repeat(2, 1fr); } }

/* Veliler için */
.lp-parent { display: grid; grid-template-columns: repeat(3, 1fr); gap: 1rem; margin-top: 1.6rem; text-align: left; }
.lp-parent > div { border: 1px solid #E2E8F0; border-radius: 14px; padding: 1.1rem 1.2rem; background: #FFFFFF; }
.lp-parent h3 { font-size: 0.98rem; font-weight: 700; margin: 0 0 0.35rem 0; color: #0F172A; }
.lp-parent p { color: #64748B; font-size: 0.88rem; line-height: 1.55; margin: 0; }
.lp-parent-note { margin-top: 1rem; font-size: 0.86rem; color: #475569; background: #F8FAFC; border: 1px solid #EEF2F7; border-radius: 12px; padding: 0.8rem 1rem; text-align: left; }
@media (max-width: 900px) { .lp-parent { grid-template-columns: 1fr; } }

/* Tanıtım filmi (üst bölüm) */
.st-key-lp_hero_video video { border-radius: 16px; border: 1px solid #E2E8F0; box-shadow: 0 18px 40px rgba(15, 23, 42, 0.12); background: #FFFDF6; }
.lp-video-note { text-align: center; color: #64748B; font-size: 0.82rem; margin-top: 0.4rem; }

/* Animasyonlu ders tanıtımı */
.lp-new { display: inline-block; font-size: 0.66rem; font-weight: 800; letter-spacing: 0.04em; color: #FFFFFF; background: #DC2626;
    border-radius: 999px; padding: 0.08rem 0.45rem; vertical-align: middle; margin-left: 0.15rem; }
.lp-kicker .lp-new { margin: 0 0.3rem 0 0; }
.lp-announce { display: inline-flex; align-items: center; gap: 0.5rem; font-size: 0.84rem; color: #0F172A !important; text-decoration: none !important;
    background: #FEF9C3; border: 1px solid #FDE047; border-radius: 999px; padding: 0.3rem 0.8rem 0.3rem 0.35rem; margin-bottom: 0.9rem; }
.lp-announce b { background: #0F172A; color: #FDE047; border-radius: 999px; padding: 0.1rem 0.55rem; font-size: 0.72rem; }
.lp-announce:hover { border-color: #EAB308; }
.lp-announce { white-space: nowrap; max-width: 100%; overflow: hidden; text-overflow: ellipsis; }
.lp-why { display: flex; flex-direction: column; gap: 1rem; margin-bottom: 1.1rem; }
.lp-why > div { display: flex; gap: 0.8rem; align-items: flex-start; }
.lp-why-ico { flex: 0 0 40px; height: 40px; border-radius: 12px; background: #FFFFFF; border: 1px solid #E2E8F0; display: flex;
    align-items: center; justify-content: center; font-size: 1.2rem; box-shadow: 0 2px 0 rgba(15, 23, 42, 0.06); }
.lp-why b { color: #0F172A; font-size: 0.98rem; } .lp-why p { color: #64748B; font-size: 0.88rem; line-height: 1.5; margin: 0.15rem 0 0 0; }
.lp-announce { display: none; }
@media (min-width: 640px) { .lp-announce { display: inline-flex; } }

/* Rozet vitrini */
.lp-badges { display: grid; grid-template-columns: repeat(2, 1fr); gap: 0.65rem; }
.lp-badge { display: flex; align-items: center; gap: 0.7rem; border: 1px solid #E2E8F0; border-radius: 12px; padding: 0.6rem 0.75rem; background: #FFFFFF; }
.lp-badge b { display: block; font-size: 0.9rem; color: #0F172A; }
.lp-badge span { display: block; font-size: 0.78rem; color: #64748B; line-height: 1.35; }
.lp-badge-ico { flex: 0 0 40px; width: 40px; height: 40px; border-radius: 50%; display: flex; align-items: center; justify-content: center;
    box-shadow: 0 3px 0 rgba(15, 23, 42, 0.12); }
.lp-badge-ico svg { width: 40px; height: 40px; display: block; }
.lp-badge.star { border-color: #FCA5A5; background: #FEF2F2; box-shadow: 0 0 0 3px rgba(220, 38, 38, 0.08); }
.lp-star-body { padding: 1rem 1.1rem 0.9rem 1.1rem; }
.lp-star .kp-stars { border: 0; padding: 0; }
.lp-star .kp-stars-meta { font-size: 0.78rem; }
.lp-star-head { display: flex; justify-content: space-between; align-items: baseline; margin-bottom: 0.6rem; }
.lp-star-head b { font-size: 0.98rem; color: #0F172A; } .lp-star-head small { color: #94A3B8; font-size: 0.75rem; }
.lp-me-top { display: flex; align-items: center; gap: 1rem; margin-bottom: 1rem; }
.lp-me-streak { flex: 0 0 74px; height: 74px; border-radius: 16px; background: linear-gradient(135deg, #F97316, #DC2626);
    color: #FFFFFF; display: flex; flex-direction: column; align-items: center; justify-content: center; }
.lp-me-streak b { font-size: 1.7rem; line-height: 1; } .lp-me-streak span { font-size: 0.7rem; opacity: 0.9; }
.lp-me-new { font-size: 0.86rem; font-weight: 700; color: #B91C1C; background: #FEF2F2; border: 1px solid #FECACA;
    border-radius: 999px; padding: 0.25rem 0.7rem; display: inline-block; margin-bottom: 0.5rem; }
.lp-me-days { display: flex; gap: 4px; }
.lp-me-days i { font-style: normal; font-size: 0.66rem; font-weight: 700; width: 26px; height: 26px; border-radius: 7px;
    display: flex; align-items: center; justify-content: center; background: #F1F5F9; color: #94A3B8; }
.lp-me-days i.on { background: #FFEDD5; color: #C2410C; }
.lp-me-chips { display: grid; grid-template-columns: repeat(10, 1fr); gap: 4px; margin-bottom: 1rem; }
.lp-me-chip span { width: 100%; aspect-ratio: 1; border-radius: 50%; display: flex; align-items: center; justify-content: center; }
.lp-me-chip svg { width: 58%; height: 58%; } .lp-me-chip.off { opacity: 0.55; }
.lp-me-stats { display: grid; grid-template-columns: repeat(3, 1fr); gap: 0.5rem; border-top: 1px solid #F1F5F9; padding-top: 0.8rem; }
.lp-me-stats b { display: block; font-size: 1.15rem; color: #0F172A; } .lp-me-stats small { color: #64748B; font-size: 0.72rem; }
/* Ücretsiz araçlar */
.st-key-lp_tools { border: 1px solid #E2E8F0; border-radius: 20px; padding: 0.6rem 1.4rem 1.4rem; background: #FFFFFF;
    box-shadow: 0 18px 40px -28px rgba(15, 23, 42, 0.35); }
.lp-cd-row { display: grid; grid-template-columns: repeat(2, 1fr); gap: 1rem; margin-top: 0.6rem; }
.lp-cd { border-radius: 18px; padding: 1.3rem 1.4rem; background: linear-gradient(135deg, #0F172A, #1E3A8A); color: #FFFFFF; }
.lp-cd small { display: inline-block; font-weight: 800; font-size: 0.78rem; letter-spacing: 0.06em; color: #0F172A; background: #FACC15;
    border-radius: 999px; padding: 0.15rem 0.6rem; }
.lp-cd b { display: block; font-size: clamp(2.6rem, 5vw, 3.6rem); line-height: 1; margin: 0.6rem 0 0.2rem; color: #FFFFFF; font-weight: 800; }
.lp-cd span { color: #CBD5E1; font-size: 0.95rem; } .lp-cd em { display: block; margin-top: 0.6rem; font-style: normal; color: #94A3B8; font-size: 0.8rem; }
.lp-net-res { display: grid; grid-template-columns: 220px 1fr; gap: 1rem; align-items: start; margin-top: 0.8rem; }
.lp-net-total { border-radius: 16px; padding: 1.1rem; background: #EFF6FF; border: 1px solid #BFDBFE; text-align: center; }
.lp-net-total small { color: #1D4ED8; font-weight: 700; } .lp-net-total b { display: block; font-size: 2.6rem; color: #0F172A; line-height: 1.1; }
.lp-net-total span { font-size: 0.8rem; color: #64748B; }
.lp-net-tbl { width: 100%; border-collapse: collapse; font-size: 0.9rem; }
.lp-net-tbl th { text-align: left; color: #64748B; font-weight: 600; border-bottom: 1px solid #E2E8F0 !important; padding: 0.35rem; }
.lp-net-tbl td { padding: 0.35rem; border-bottom: 1px solid #F1F5F9 !important; }
.lp-quiz-res { margin-top: 0.8rem; border-radius: 16px; padding: 1rem 1.2rem; background: #FEF9C3; border: 1px solid #FDE047; }
.lp-quiz-res b { font-size: 1.1rem; color: #0F172A; } .lp-quiz-res p { margin: 0.3rem 0 0; color: #334155; }
@media (max-width: 900px) { .lp-cd-row, .lp-net-res { grid-template-columns: 1fr; } }
/* Yorumlar */
.lp-testi { display: grid; grid-template-columns: repeat(auto-fit, minmax(260px, 1fr)); gap: 1rem; text-align: left; }
.lp-testi figure { margin: 0; border: 1px solid #E2E8F0; border-radius: 18px; padding: 1.2rem; background: #FFFFFF; }
.lp-testi blockquote { margin: 0 0 0.8rem; color: #0F172A; font-size: 1rem; line-height: 1.55; }
.lp-testi figcaption b { display: block; color: #0F172A; } .lp-testi figcaption span { color: #64748B; font-size: 0.85rem; }
.lp-installment { margin-top: 0.6rem; display: inline-block; background: #ECFDF5; border: 1px solid #A7F3D0; color: #065F46;
    border-radius: 999px; padding: 0.35rem 0.9rem; font-weight: 700; font-size: 0.9rem; }
/* Sizi Arayalım */
.st-key-lp_contact { border: 1px solid #E2E8F0; border-radius: 20px; padding: 1.4rem; background: #F8FAFC; }
.lp-quick { display: flex; flex-direction: column; gap: 0.7rem; }
.lp-qc { display: flex; align-items: center; gap: 0.8rem; padding: 0.9rem 1rem; border-radius: 16px; background: #FFFFFF;
    border: 1px solid #E2E8F0; color: #0F172A !important; text-decoration: none !important; transition: transform .15s ease, border-color .15s ease; }
.lp-qc:hover { transform: translateY(-2px); border-color: #1D4ED8; }
.lp-qc i { font-style: normal; font-size: 1.5rem; width: 46px; height: 46px; border-radius: 14px; background: #EFF6FF;
    display: flex; align-items: center; justify-content: center; flex: none; }
.lp-qc b { display: block; } .lp-qc small { color: #64748B; }
.lp-qc-wa { background: #25D366; border-color: #25D366; color: #FFFFFF !important; }
.lp-qc-wa i { background: rgba(255, 255, 255, 0.2); } .lp-qc-wa small { color: #ECFDF5; }
.lp-qc-wa:hover { border-color: #128C7E; background: #1EBE5B; }
.lp-tbadges { position: relative; overflow: hidden; margin-top: 2.2rem; border-radius: 22px; padding: 1.8rem 1.8rem 1.9rem;
    background: radial-gradient(circle at 88% -10%, rgba(250, 204, 21, 0.28), rgba(250, 204, 21, 0) 42%),
                linear-gradient(135deg, #0F172A 0%, #1E3A8A 100%);
    box-shadow: 0 24px 48px -24px rgba(30, 58, 138, 0.55); }
.lp-tbadges::after { content: ""; position: absolute; right: -60px; bottom: -80px; width: 260px; height: 260px; border-radius: 50%;
    border: 36px solid rgba(255, 255, 255, 0.04); pointer-events: none; }
.lp-tb-head { display: flex; flex-wrap: wrap; align-items: flex-end; justify-content: space-between; gap: 0.6rem 1.2rem; margin-bottom: 1.3rem; }
.lp-tb-kick { display: inline-block; font-size: 0.74rem; font-weight: 800; letter-spacing: 0.06em; color: #0F172A; background: #FACC15;
    border-radius: 999px; padding: 0.2rem 0.7rem; margin-bottom: 0.55rem; }
.lp-tb-head h3 { margin: 0; font-size: clamp(1.35rem, 2vw, 1.7rem); font-weight: 800; color: #FFFFFF !important; letter-spacing: -0.02em; }
.lp-tb-head p { margin: 0; color: #CBD5E1; font-size: 0.92rem; line-height: 1.5; max-width: 30rem; }
.lp-tb-grid { position: relative; z-index: 1; display: grid; grid-template-columns: repeat(3, 1fr); gap: 0.85rem; }
.lp-tb { position: relative; display: flex; align-items: center; gap: 0.85rem; padding: 0.95rem 1rem; border-radius: 16px;
    background: rgba(255, 255, 255, 0.07); border: 1px solid rgba(255, 255, 255, 0.12); overflow: hidden;
    transition: transform .18s ease, background .18s ease, border-color .18s ease; }
.lp-tb::before { content: ""; position: absolute; left: 0; top: 0; bottom: 0; width: 4px; background: var(--c); }
.lp-tb:hover { transform: translateY(-3px); background: rgba(255, 255, 255, 0.12); border-color: var(--c); }
.lp-tb svg { flex: 0 0 46px; display: block; border-radius: 50%; box-shadow: 0 0 0 4px rgba(255, 255, 255, 0.1), 0 8px 18px -6px var(--c); }
.lp-tb b { display: block; font-size: 0.98rem; color: #FFFFFF; } .lp-tb span { display: block; font-size: 0.8rem; color: #CBD5E1; line-height: 1.4; margin-top: 0.1rem; }
@media (max-width: 1100px) { .lp-tb-grid { grid-template-columns: repeat(2, 1fr); } }
.kp-cow { display: flex; align-items: center; gap: 1rem; padding: 1rem 1.2rem; border-radius: 18px; border: 1px solid #FED7AA;
    background: linear-gradient(90deg, #FFF7ED, #FEFCE8); }
.kp-cow svg { flex: 0 0 54px; border-radius: 50%; box-shadow: 0 0 0 5px rgba(234, 88, 12, 0.16), 0 10px 22px -8px #EA580C; }
.kp-cow small { display: block; font-size: 0.72rem; font-weight: 800; letter-spacing: 0.06em; color: #C2410C; }
.kp-cow b { display: block; font-size: 1.15rem; color: #0F172A; margin: 0.1rem 0; }
.kp-cow span { display: block; font-size: 0.88rem; color: #475569; line-height: 1.45; }
.kp-cow strong { color: #C2410C; }
.kp-cow.mine { border-color: #F59E0B; box-shadow: 0 0 0 3px rgba(245, 158, 11, 0.25); }
.kp-cow.empty b { font-size: 1rem; }
.lp-tbadges .kp-cow { position: relative; z-index: 1; margin-bottom: 0.95rem; background: linear-gradient(90deg, rgba(234, 88, 12, 0.28), rgba(250, 204, 21, 0.12));
    border-color: rgba(250, 204, 21, 0.55); }
.lp-tbadges .kp-cow b { color: #FFFFFF; } .lp-tbadges .kp-cow span { color: #E2E8F0; } .lp-tbadges .kp-cow small { color: #FDE047; }
.lp-tbadges .kp-cow strong { color: #FDE047; }
@media (max-width: 900px) { .lp-tb-grid { grid-template-columns: 1fr; } }
.lp-badge-foot { text-align: center; color: #64748B; font-size: 0.86rem; margin-top: 1.1rem; }
@media (max-width: 900px) { .lp-badges { grid-template-columns: 1fr; } }

/* Bireysel paket tablosu ve ekip */
.lp-tiers { width: 100%; border-collapse: collapse; font-size: 0.88rem; }
.lp-tiers th, .lp-tiers td { text-align: left; padding: 0.55rem 0.6rem; border-bottom: 1px solid #EEF2F7; vertical-align: top; }
.lp-tiers th { color: #64748B; font-weight: 600; font-size: 0.78rem; }
.lp-tiers td.p { white-space: nowrap; font-weight: 700; color: #0F172A; }
.lp-tiers small { color: #64748B; }
.lp-team { display: grid; grid-template-columns: repeat(3, 1fr); gap: 1rem; margin-top: 1.4rem; text-align: left; }
.lp-team > div { border: 1px solid #E2E8F0; border-radius: 14px; padding: 1rem 1.2rem; }
.lp-team b { display: block; color: #0F172A; } .lp-team span { color: #1D4ED8; font-size: 0.85rem; font-weight: 600; }
.lp-team p { color: #64748B; font-size: 0.86rem; margin: 0.35rem 0 0 0; line-height: 1.5; }
@media (max-width: 900px) { .lp-team { grid-template-columns: 1fr; } }

/* Logo yazısı: kalemle yazılır */
.lp-brand-word { position: relative; display: inline-block; }
.lp-brand-text { display: inline-block; clip-path: inset(-20% 100% -20% 0);
    animation: lpWrite 1.1s cubic-bezier(0.45, 0, 0.25, 1) var(--lp-d, 0.25s) forwards; }
.lp-brand-pencil { position: absolute; top: -0.55em; left: 0; width: 1.25em; height: 1.25em; opacity: 0; pointer-events: none; transform: translateX(-40%);
    animation: lpPencil 1.1s cubic-bezier(0.45, 0, 0.25, 1) var(--lp-d, 0.25s) forwards; }
@keyframes lpWrite { to { clip-path: inset(-20% 0 -20% 0); } }
@keyframes lpPencil { 0% { left: 0; opacity: 1; } 90% { left: 100%; opacity: 1; } 100% { left: 100%; opacity: 0; } }
@media (prefers-reduced-motion: reduce) {
    .lp-brand-text { animation: none; clip-path: none; } .lp-brand-pencil { display: none; }
}

/* ---- v3 düzeltmeleri ---- */
/* Açılış sayfasında Streamlit üst bandı tamamen kalkar (menü zaten gizli, kenar çubuğu yok) */
[data-testid="stHeader"] { display: none !important; }
.block-container { padding-top: 1.4rem !important; }
.lp-hero-title, .lp-hero-title * { color: #0F172A !important; }
.lp-hero-title .lp-hl, .lp-hero-title .lp-hl * { color: #1D4ED8 !important; font-style: normal; }
/* Ürün penceresindeki tabloya Streamlit'in tablo çerçeveleri gelmesin */
.lp-tbl, .lp-tbl tr, .lp-tbl th, .lp-tbl td { border: 0 !important; background: transparent !important; }
.lp-tbl th { border-bottom: 1px solid #EEF2F7 !important; }
.lp-tbl td { border-bottom: 1px solid #F8FAFC !important; }
.lp-kpi small { display: block; line-height: 1.3; margin-top: 0.15rem; }
.lp-kpi b { line-height: 1.2; }
.st-key-lp_nav_login button p, .st-key-lp_nav_trial button p { font-size: 0.92rem; }

/* Üst menü hizası: bağlantılar ve butonlar aynı yükseklikte, dikey ortalı */
.st-key-lp_navbar [data-testid="stHorizontalBlock"] { align-items: center !important; }
.st-key-lp_navbar [data-testid="stElementContainer"], .st-key-lp_navbar [data-testid="stMarkdownContainer"],
.st-key-lp_navbar .stMarkdown { margin: 0 !important; }
.st-key-lp_navbar .lp-nav { min-height: 2.6rem; }
.st-key-lp_navbar button { min-height: 2.6rem !important; height: 2.6rem; padding-top: 0 !important; padding-bottom: 0 !important; }
.st-key-lp_theme_toggle button { border: 0 !important; background: transparent !important; color: #475569 !important; }
.st-key-lp_theme_toggle button:hover { background: #F1F5F9 !important; color: #0F172A !important; }

/* Yasal bağlantılar: düz yazı görünümü */
.st-key-lp_legal_links { gap: 0.55rem !important; }
.st-key-lp_legal_links button { border: 0 !important; background: transparent !important; color: #64748B !important; box-shadow: none !important;
    font-weight: 400 !important; min-height: 0 !important; padding: 0 !important; justify-content: flex-start !important; }
.st-key-lp_legal_links button:hover { color: #1D4ED8 !important; background: transparent !important; }
.st-key-lp_legal_links button p { font-size: 0.88rem !important; text-align: left !important; margin: 0 !important; line-height: 1.4 !important; }
.st-key-lp_legal_links [data-testid="stElementContainer"] { margin: 0 !important; }

/* ===== Renk katmanı: logodan gelen palet (mavi, kalem sarısı, silgi pembesi, ödül turuncusu) ===== */
.lp-kicker { display: inline-block; background: #DBEAFE; color: #1D4ED8 !important; border-radius: 999px; padding: 0.28rem 0.85rem; font-size: 0.85rem; }
.lp-center .lp-h2::after { content: ""; display: block; width: 116px; height: 14px; margin: 0.55rem auto 0;
    background: url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 120 14'%3E%3Cpath d='M4 9 Q 19 2 34 8 T 64 8 T 94 8 T 116 7' fill='none' stroke='%23FACC15' stroke-width='5' stroke-linecap='round'/%3E%3C/svg%3E") center / contain no-repeat; }
.lp-hero-title .lp-hl { background: linear-gradient(transparent 64%, #FDE68A 64%, #FDE68A 92%, transparent 92%); padding: 0 0.1em; }
.lp-mascot { display: block; width: 64px; height: 74px; margin: 0 auto 0.4rem; animation: lpBob 3s ease-in-out infinite; }
.lp-mascot.wave { animation: lpWave 2.8s ease-in-out infinite; transform-origin: 50% 90%; }
@keyframes lpBob { 0%, 100% { transform: translateY(0); } 50% { transform: translateY(-6px); } }
@keyframes lpWave { 0%, 60%, 100% { transform: rotate(0); } 70% { transform: rotate(-8deg); } 80% { transform: rotate(7deg); } 90% { transform: rotate(-3deg); } }
@media (prefers-reduced-motion: reduce) { .lp-mascot { animation: none !important; } }
/* Veliler: kalem sarısı zemin */
#veliler { background: linear-gradient(180deg, #FFFBEB 0%, #FEF3C7 100%); border: 1px solid #FDE68A; border-radius: 24px; padding: 2.6rem 2rem 2.2rem; }
#veliler .lp-kicker { background: #FDE68A; color: #92400E !important; }
.lp-parent > div { border-top: 5px solid #FACC15; box-shadow: 0 10px 24px -18px rgba(146, 64, 14, 0.45); }
.lp-parent > div:nth-child(2) { border-top-color: #F472B6; } .lp-parent > div:nth-child(3) { border-top-color: #1D4ED8; }
/* Özellikler: açık mavi bant, her simge kendi renginde */
.st-key-lp_band_feat { background: linear-gradient(180deg, #EFF6FF 0%, #F8FAFF 100%) !important; border-color: #DBEAFE !important; }
.st-key-card_feat_0 .lp-feat-ico { background: #DBEAFE; color: #1D4ED8; }
.st-key-card_feat_1 .lp-feat-ico { background: #FFEDD5; color: #C2410C; }
.st-key-card_feat_2 .lp-feat-ico { background: #DCFCE7; color: #15803D; }
.st-key-card_feat_3 .lp-feat-ico { background: #FCE7F3; color: #BE185D; }
.st-key-card_feat_4 .lp-feat-ico { background: #EDE9FE; color: #6D28D9; }
.st-key-card_feat_5 .lp-feat-ico { background: #CCFBF1; color: #0F766E; }
[class*="st-key-card_feat_"] { transition: transform .18s ease, box-shadow .18s ease; }
[class*="st-key-card_feat_"]:hover { transform: translateY(-3px); box-shadow: 0 16px 30px -22px rgba(29, 78, 216, 0.55); }
/* Ücretsiz araçlar: mavi-sarı zemin */
.st-key-lp_tools { background: linear-gradient(135deg, #EFF6FF 0%, #FFFFFF 55%, #FEF9C3 100%) !important; border-color: #BFDBFE !important; }
#araclar .lp-kicker { background: #FEF08A; color: #854D0E !important; }
/* Sizi Arayalım: silgi pembesi zemin */
.st-key-lp_contact { background: linear-gradient(135deg, #FDF2F8 0%, #FFF7ED 100%) !important; border-color: #FBCFE8 !important; }
#iletisim .lp-kicker { background: #FBCFE8; color: #9D174D !important; }
/* Fiyatlar ve yasal metinler sade kalır */
#fiyatlar .lp-kicker { background: #DCFCE7; color: #166534 !important; }

/* ===== Kahraman: kime hitap ===== */
.lp-who { display: flex; flex-wrap: wrap; align-items: center; gap: 0.5rem; margin-top: 1.1rem; }
.lp-who small { width: 100%; font-size: 0.8rem; font-weight: 700; color: #64748B; letter-spacing: 0.02em; }
.lp-who a { display: inline-flex; align-items: center; gap: 0.4rem; padding: 0.5rem 0.95rem; border-radius: 999px; font-weight: 700;
    font-size: 0.92rem; text-decoration: none !important; border: 2px solid transparent; transition: transform .15s ease, box-shadow .15s ease; }
.lp-who a i { font-style: normal; }
.lp-who a:hover { transform: translateY(-2px); box-shadow: 0 10px 20px -14px rgba(15, 23, 42, 0.6); }
.lp-who .w-veli { background: #FEF3C7; color: #92400E !important; border-color: #FDE68A; }
.lp-who .w-ogr { background: #DBEAFE; color: #1E40AF !important; border-color: #BFDBFE; }
.lp-who .w-std { background: #FCE7F3; color: #9D174D !important; border-color: #FBCFE8; }
.lp-who .w-kurum { background: #DCFCE7; color: #166534 !important; border-color: #BBF7D0; }
/* ===== Rakam şeridi ===== */
.lp-proof { display: grid; grid-template-columns: repeat(4, 1fr); gap: 0; margin: 2.6rem 0 0; border-radius: 20px; overflow: hidden;
    background: linear-gradient(135deg, #0F172A 0%, #1E3A8A 100%); box-shadow: 0 20px 40px -26px rgba(30, 58, 138, 0.7); }
.lp-proof > div { padding: 1.2rem 1rem; text-align: center; border-right: 1px solid rgba(255, 255, 255, 0.1); }
.lp-proof > div:last-child { border-right: 0; }
.lp-proof b { display: block; font-size: clamp(1.5rem, 2.6vw, 2.1rem); font-weight: 800; color: #FACC15; line-height: 1.15; }
.lp-proof span { display: block; color: #E2E8F0; font-size: 0.88rem; margin-top: 0.15rem; }
/* ===== Koçlar ===== */
.lp-team > div { text-align: center; padding: 1.3rem 1.1rem !important; border-top: 4px solid #FACC15 !important; background: #FFFFFF; }
.lp-team > div:nth-child(4n+2) { border-top-color: #F472B6 !important; } .lp-team > div:nth-child(4n+3) { border-top-color: #1D4ED8 !important; }
.lp-team > div:nth-child(4n+4) { border-top-color: #16A34A !important; }
.lp-team b { display: block; color: #0F172A; } .lp-team span:not(.lp-av) { display: block; color: #1D4ED8; font-weight: 600; font-size: 0.88rem; }
.lp-team p { color: #64748B; font-size: 0.86rem; margin: 0.35rem 0 0; }
.lp-av { width: 72px; height: 72px; border-radius: 50%; display: flex !important; align-items: center; justify-content: center; margin: 0 auto 0.6rem;
    font-weight: 800; font-size: 1.4rem; color: #0F172A; background: #FDE68A; object-fit: cover; }
.lp-team .lp-av, .lp-founder .lp-av { color: #0F172A !important; }
.lp-av.c1 { background: #FBCFE8; } .lp-av.c2 { background: #BFDBFE; } .lp-av.c3 { background: #BBF7D0; }
/* ===== Kurucu mesajı ===== */
.lp-founder { position: relative; max-width: 860px; margin: 0 auto; border-radius: 24px; padding: 2.4rem 2.6rem 1.8rem;
    background: linear-gradient(135deg, #FFFBEB 0%, #FFFFFF 60%, #EFF6FF 100%); border: 1px solid #FDE68A; }
.lp-founder-q { position: absolute; left: 1.4rem; top: -0.4rem; font-size: 6rem; line-height: 1; color: #FACC15; font-family: Georgia, serif; }
.lp-founder p { font-size: 1.08rem; line-height: 1.75; color: #1E293B; margin: 0 0 0.9rem; }
.lp-founder p:last-of-type { font-size: 1.18rem; font-weight: 700; color: #1D4ED8; margin-bottom: 1.4rem; }
.lp-founder-by { display: flex; align-items: center; gap: 0.8rem; }
.lp-founder-by .lp-av { width: 52px; height: 52px; font-size: 1.05rem; margin: 0; }
.lp-founder-by b { display: block; color: #0F172A; } .lp-founder-by small { color: #64748B; }
.lp-founder-by img { width: 52px; height: 60px; margin-left: auto; }
/* ===== Telefon görünümü ===== */
@media (max-width: 900px) {
  .lp-proof { grid-template-columns: repeat(2, 1fr); }
  .lp-proof > div:nth-child(2) { border-right: 0; }
  .lp-proof > div:nth-child(-n+2) { border-bottom: 1px solid rgba(255, 255, 255, 0.1); }
}
@media (max-width: 640px) {
  .block-container { padding-left: 1rem !important; padding-right: 1rem !important; padding-top: 1rem !important; }
  /* Üst menü: alt alta dizilmesin, tek satırda kalsın */
  .st-key-lp_navbar [data-testid="stHorizontalBlock"] { flex-wrap: nowrap !important; gap: 0.4rem !important; }
  .st-key-lp_navbar [data-testid="stColumn"] { min-width: 0 !important; width: auto !important; flex: 0 0 auto !important; }
  .st-key-lp_navbar [data-testid="stColumn"]:first-child { flex: 1 1 auto !important; overflow: hidden; }
  .st-key-lp_navbar { margin-bottom: 1.6rem; }
  .st-key-lp_navbar .lp-brand-text, .st-key-lp_navbar .lp-brand-word { font-size: 0.95rem !important; }
  .st-key-lp_nav_trial button { padding-left: 0.7rem !important; padding-right: 0.7rem !important; }
  .st-key-lp_nav_trial button p, .st-key-lp_nav_login button p { font-size: 0.82rem !important; }
  .lp-hero-title { font-size: 2.05rem !important; }
  .lp-lead { font-size: 0.98rem !important; }
  .lp-h2 { font-size: 1.55rem !important; }
  .lp-who a { flex: 1 1 40%; min-width: 0; justify-content: center; padding: 0.55rem 0.3rem; font-size: 0.84rem; gap: 0.25rem; }
  .lp-proof b { font-size: 1.45rem; } .lp-proof span { font-size: 0.8rem; }
  #veliler { padding: 2rem 1rem 1.6rem; }
  .st-key-lp_tools, .st-key-lp_contact { padding: 0.6rem 0.9rem 1rem !important; }
  .lp-founder { padding: 2.2rem 1.3rem 1.4rem; } .lp-founder p { font-size: 1rem; }
  .lp-cd b { font-size: 2.6rem; }
  .lp-tbadges { padding: 1.3rem 1rem; }
}

/* Kurucu + yorum döngüsü: slaytlar üst üste durur, kutu en uzun slayt kadar yer kaplar */
.lp-stack { display: grid; }
.lp-stack > .lp-slide { grid-area: 1 / 1; text-align: left; align-self: center; }
.lp-rot .lp-slide:not(.solo) { opacity: 0; visibility: hidden; }
.lp-testi-q { font-size: 1.28rem !important; font-weight: 600 !important; color: #0F172A !important; line-height: 1.6 !important; }
.lp-dots { display: flex; justify-content: center; gap: 6px; margin-top: 0.6rem; }
.lp-dots i { display: block; height: 8px; width: 8px; border-radius: 999px; background: #CBD5E1; }
@media (prefers-reduced-motion: reduce) { .lp-rot .lp-slide:not(.solo) { animation: none !important; }
  .lp-rot .lp-slide.s0 { opacity: 1; visibility: visible; } }

/* Bir Velinin Haftası */
.lp-week { position: relative; display: grid; grid-template-columns: repeat(5, 1fr); gap: 0.9rem; margin-top: 1.8rem; text-align: left; }
.lp-week::before { content: ""; position: absolute; left: 6%; right: 6%; top: 27px; height: 4px; border-radius: 4px;
    background: linear-gradient(90deg, #FACC15, #F472B6, #1D4ED8, #16A34A, #EA580C); opacity: 0.55; z-index: 1; }
.lp-week > div { position: relative; background: #FFFFFF; border: 1px solid #E2E8F0; border-radius: 16px; padding: 0 1rem 1rem; margin-top: 0;
    box-shadow: 0 14px 28px -24px rgba(15, 23, 42, 0.5); margin-top: 27px !important; }
.lp-week i { position: relative; z-index: 2; display: flex; align-items: center; justify-content: center; width: 54px; height: 54px; margin: 0 auto 0.6rem;
    margin-top: -27px !important; border-radius: 50%; font-style: normal; font-weight: 800; font-size: 0.92rem; color: #0F172A;
    border: 4px solid #FFFFFF; box-shadow: 0 6px 14px -8px rgba(15, 23, 42, 0.6); }
.lp-week .d1 i { background: #FDE68A; } .lp-week .d2 i { background: #FBCFE8; } .lp-week .d3 i { background: #BFDBFE; }
.lp-week .d4 i { background: #BBF7D0; } .lp-week .d5 i { background: #FED7AA; }
.lp-week b { display: block; color: #0F172A; font-size: 0.98rem; margin-bottom: 0.3rem; text-align: center; }
.lp-week p { color: #475569; font-size: 0.86rem; line-height: 1.55; margin: 0; }
.lp-week-sum { max-width: 560px; margin: 1.8rem auto 0; text-align: left; border-radius: 20px; padding: 1.1rem 1.3rem 0.9rem;
    background: #FFFFFF; border: 2px solid #0F172A; box-shadow: 8px 8px 0 #FACC15; }
.lp-week-sum-h { display: flex; align-items: center; gap: 0.7rem; padding-bottom: 0.6rem; border-bottom: 1px dashed #CBD5E1; margin-bottom: 0.6rem; }
.lp-week-sum-h img { width: 40px; height: 46px; } .lp-week-sum-h b { display: block; color: #0F172A; } .lp-week-sum-h small { color: #64748B; }
.lp-week-sum ul { list-style: none; padding: 0; margin: 0; } .lp-week-sum li { padding: 0.3rem 0; color: #1E293B; font-size: 0.93rem; }
.lp-week-note { font-size: 0.75rem !important; color: #94A3B8 !important; margin: 0.5rem 0 0 !important; }
@media (max-width: 900px) {
  .lp-week { grid-template-columns: 1fr; gap: 0.7rem; }
  .lp-week::before { left: 27px; right: auto; top: 10px; bottom: 10px; width: 4px; height: auto;
      background: linear-gradient(180deg, #FACC15, #F472B6, #1D4ED8, #16A34A, #EA580C); }
  .lp-week > div { display: grid; grid-template-columns: 54px 1fr; column-gap: 0.8rem; padding: 0.8rem 0.9rem 0.8rem 0; border: 0; background: transparent; box-shadow: none; }
  .lp-week > div { margin-top: 0 !important; } .lp-week i { grid-row: 1 / 3; margin: 0 !important; } .lp-week b { text-align: left; } .lp-week-sum { box-shadow: 5px 5px 0 #FACC15; }
}

/* Fiyat tablosu: paketler tıklanabilir */
.lp-tiers a.lp-tier-link { color: inherit !important; text-decoration: none !important; display: block; }
.lp-tiers a.lp-tier-link:hover b { color: #1D4ED8; text-decoration: underline; }
.lp-tiers tr:hover td { background: #F8FAFF; }
.lp-tiers td.go { white-space: nowrap; text-align: right; vertical-align: middle; }
.lp-tier-btn { display: inline-block; background: #1D4ED8; color: #FFFFFF !important; text-decoration: none !important; font-weight: 700;
    font-size: 0.82rem; border-radius: 999px; padding: 0.35rem 0.85rem; transition: transform .15s ease, background .15s ease; }
.lp-tier-btn:hover { background: #1E40AF; transform: translateY(-1px); }
@media (max-width: 640px) { .lp-tiers td:nth-child(2), .lp-tiers th:nth-child(2) { display: none; } .lp-tier-btn { padding: 0.3rem 0.6rem; } }
"""

UI_THEME_CSS_LANDING = """
html { filter: invert(0.9) hue-rotate(180deg); background: #0B0F19; }
img, video, iframe, picture { filter: invert(1) hue-rotate(180deg); }
"""

# Kutusuz maskot (gülen, el sallayan kalem): tanıtım sayfasındaki küçük görünümler için
MASCOT_DATA_URI = "data:image/svg+xml;base64," + (
    "PHN2ZyB4bWxucz0iaHR0cDovL3d3dy53My5vcmcvMjAwMC9zdmciIHZpZXdCb3g9IjYgLTQgNTIgNjQiIHdpZHRoPSI1MjAiIGhl"
    "aWdodD0iNjQwIj48ZWxsaXBzZSBjeD0iMzIiIGN5PSI1NiIgcng9IjEwIiByeT0iMiIgZmlsbD0iIzBGMTcyQSIgb3BhY2l0eT0i"
    "LjIyIi8+PGcgdHJhbnNmb3JtPSJyb3RhdGUoLTEwIDMyIDM0KSI+PHJlY3QgeD0iMjIuNSIgeT0iNyIgd2lkdGg9IjE5IiBoZWln"
    "aHQ9IjgiIHJ4PSIzLjUiIGZpbGw9IiNGNDcyQjYiIHN0cm9rZT0iIzBGMTcyQSIgc3Ryb2tlLXdpZHRoPSIyLjQiLz48cmVjdCB4"
    "PSIyMiIgeT0iMTQiIHdpZHRoPSIyMCIgaGVpZ2h0PSI1IiBmaWxsPSIjQ0JENUUxIiBzdHJva2U9IiMwRjE3MkEiIHN0cm9rZS13"
    "aWR0aD0iMi40Ii8+PHJlY3QgeD0iMjIuNSIgeT0iMTkiIHdpZHRoPSIxOSIgaGVpZ2h0PSIyMyIgZmlsbD0iI0ZBQ0MxNSIgc3Ry"
    "b2tlPSIjMEYxNzJBIiBzdHJva2Utd2lkdGg9IjIuNCIvPjxyZWN0IHg9IjI5IiB5PSIyMC4yIiB3aWR0aD0iNiIgaGVpZ2h0PSIy"
    "MC42IiBmaWxsPSIjRkRFMDQ3IiBvcGFjaXR5PSIuOCIvPjxwb2x5Z29uIHBvaW50cz0iMjIuNSw0MiA0MS41LDQyIDMyLDU1IiBm"
    "aWxsPSIjRkRFN0IwIiBzdHJva2U9IiMwRjE3MkEiIHN0cm9rZS13aWR0aD0iMi40IiBzdHJva2UtbGluZWpvaW49InJvdW5kIi8+"
    "PHBvbHlnb24gcG9pbnRzPSIyOS42LDUxLjcgMzQuNCw1MS43IDMyLDU1IiBmaWxsPSIjMEYxNzJBIi8+PHBhdGggZD0iTTI1LjYg"
    "MjcuMnEyLjItMi44IDQuNCAwTTM0IDI3LjJxMi4yLTIuOCA0LjQgMCIgc3Ryb2tlPSIjMEYxNzJBIiBzdHJva2Utd2lkdGg9IjEu"
    "OSIgZmlsbD0ibm9uZSIgc3Ryb2tlLWxpbmVjYXA9InJvdW5kIi8+PGNpcmNsZSBjeD0iMjUuNCIgY3k9IjMxIiByPSIxLjciIGZp"
    "bGw9IiNGQjcxODUiIG9wYWNpdHk9Ii43NSIvPjxjaXJjbGUgY3g9IjM4LjYiIGN5PSIzMSIgcj0iMS43IiBmaWxsPSIjRkI3MTg1"
    "IiBvcGFjaXR5PSIuNzUiLz48cGF0aCBkPSJNMjguNiAzMS42cTMuNCA0IDYuOCAweiIgZmlsbD0iI0ZCNzE4NSIgc3Ryb2tlPSIj"
    "MEYxNzJBIiBzdHJva2Utd2lkdGg9IjEuOCIgc3Ryb2tlLWxpbmVqb2luPSJyb3VuZCIvPjxwYXRoIGQ9Ik0yNS4yIDQuNnY0LjJx"
    "Ni44IDMgMTMuNiAwVjQuNnoiIGZpbGw9IiMxRTNBOEEiIHN0cm9rZT0iIzBGMTcyQSIgc3Ryb2tlLXdpZHRoPSIyIiBzdHJva2Ut"
    "bGluZWpvaW49InJvdW5kIi8+PHBvbHlnb24gcG9pbnRzPSIxNywzLjQgMzIsLTIuNCA0NywzLjQgMzIsOS4yIiBmaWxsPSIjMUQ0"
    "RUQ4IiBzdHJva2U9IiMwRjE3MkEiIHN0cm9rZS13aWR0aD0iMiIgc3Ryb2tlLWxpbmVqb2luPSJyb3VuZCIvPjxwYXRoIGQ9Ik0z"
    "MiAzLjRMNDMuNSA1LjZWMTIiIHN0cm9rZT0iI0ZBQ0MxNSIgc3Ryb2tlLXdpZHRoPSIxLjYiIGZpbGw9Im5vbmUiIHN0cm9rZS1s"
    "aW5lY2FwPSJyb3VuZCIvPjxwYXRoIGQ9Ik00MiAxMS40aDNsLjYgNGgtNC4yeiIgZmlsbD0iI0ZBQ0MxNSIgc3Ryb2tlPSIjMEYx"
    "NzJBIiBzdHJva2Utd2lkdGg9IjEuMiIgc3Ryb2tlLWxpbmVqb2luPSJyb3VuZCIvPjxjaXJjbGUgY3g9IjMyIiBjeT0iMy40IiBy"
    "PSIxLjMiIGZpbGw9IiNGQUNDMTUiIHN0cm9rZT0iIzBGMTcyQSIgc3Ryb2tlLXdpZHRoPSIxIi8+PC9nPjxwYXRoIGQ9Ik00MSAy"
    "Ny41cTcuNS0yIDktMTIuNSIgc3Ryb2tlPSIjMEYxNzJBIiBzdHJva2Utd2lkdGg9IjQuNiIgZmlsbD0ibm9uZSIgc3Ryb2tlLWxp"
    "bmVjYXA9InJvdW5kIi8+PHBhdGggZD0iTTQxIDI3LjVxNy41LTIgOS0xMi41IiBzdHJva2U9IiNGQUNDMTUiIHN0cm9rZS13aWR0"
    "aD0iMi4yIiBmaWxsPSJub25lIiBzdHJva2UtbGluZWNhcD0icm91bmQiLz48Y2lyY2xlIGN4PSI1MCIgY3k9IjEzLjQiIHI9IjIu"
    "NiIgZmlsbD0iI0ZERTdCMCIgc3Ryb2tlPSIjMEYxNzJBIiBzdHJva2Utd2lkdGg9IjEuNiIvPjwvc3ZnPg=="
)

LP_PENCIL_SVG = (
    '<svg class="lp-brand-pencil" viewBox="0 0 24 24" aria-hidden="true">'
    '<g transform="translate(4 20) rotate(45) scale(0.42)">'
    '<polygon points="0,0 -6,-11 6,-11" fill="#FDE7B0" stroke="#0F172A" stroke-width="2.6" stroke-linejoin="round"/>'
    '<polygon points="0,0 -2.6,-4.8 2.6,-4.8" fill="#0F172A"/>'
    '<rect x="-6" y="-33" width="12" height="22" fill="#FACC15" stroke="#0F172A" stroke-width="2.6"/>'
    '<rect x="-6" y="-38" width="12" height="5" fill="#CBD5E1" stroke="#0F172A" stroke-width="2.6"/>'
    '<rect x="-6" y="-45" width="12" height="7" rx="3" fill="#F472B6" stroke="#0F172A" stroke-width="2.6"/>'
    "</g></svg>"
)

LP_ICONS = {
    "bank": '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M9 11l3 3L22 4"/><path d="M21 12v7a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h11"/></svg>',
    "class": '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M17 21v-2a4 4 0 0 0-4-4H5a4 4 0 0 0-4 4v2"/><circle cx="9" cy="7" r="4"/><path d="M23 21v-2a4 4 0 0 0-3-3.87"/><path d="M16 3.13a4 4 0 0 1 0 7.75"/></svg>',
    "chart": '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M3 3v18h18"/><path d="M7 15l4-4 3 3 5-6"/></svg>',
    "mail": '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="2" y="4" width="20" height="16" rx="2"/><path d="m22 7-10 6L2 7"/></svg>',
    "print": '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M6 9V2h12v7"/><path d="M6 18H4a2 2 0 0 1-2-2v-5a2 2 0 0 1 2-2h16a2 2 0 0 1 2 2v5a2 2 0 0 1-2 2h-2"/><rect x="6" y="14" width="12" height="8"/></svg>',
    "student": '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M22 10 12 5 2 10l10 5 10-5z"/><path d="M6 12v5c3 2 9 2 12 0v-5"/></svg>',
}

LANDING_FEATURES: List[Tuple[str, str, str, str]] = [
    ("bank", "Soru Bankası ve Öğretmen Onayı",
     "Yapay zekâ kazanıma uygun soruları taslak olarak hazırlar. Düzeltir, onaylarsınız; bankanız büyür.",
     "Soru Bankam|Soru & Redaksiyon Fabrikası"),
    ("class", "Sınıf ve Ödev Yönetimi",
     "Öğrenciler sınıf koduyla katılır ya da Excel listesiyle toplu eklenir. Ödeve konu anlatım videosu eklenebilir.",
     "Sınıflarım|Öğrenci Portalı & Çözüm"),
    ("chart", "Kazanım Bazlı Rapor",
     "Her öğrencinin hangi kazanımda ne kadar başarılı olduğunu sınıf ortalamasıyla birlikte görürsünüz.",
     "Öğrenci Röntgeni"),
    ("mail", "Veli Raporu",
     "Haftalık özet velilere sizin ve kurumunuzun adıyla e-posta ya da WhatsApp ile gider.",
     "Sınıflarım|Veli Takip Paneli"),
    ("print", "Basılı Kitapçık ve Optik Form",
     "Onaylı sorulardan tek tıkla Word kitapçık ve optik form çıkarın; sınıfta kâğıtla uygulayın.",
     "Soru & Redaksiyon Fabrikası"),
    ("student", "Öğrenci Uygulaması",
     "Animasyonlu ders, fotoğrafla soru çözümü, mini deneme, hata defteri, tekrar testleri, seri ve rozetler.",
     "Fotoğrafla Çöz|Öğrenci Portalı & Çözüm"),
]

LANDING_FAQ: List[Tuple[str, str]] = [
    ("Ücretli mi?",
     "Pilot döneminde öğretmen hesabı ücretsizdir; kart bilgisi istenmez. Veli hesabı da ücretsizdir. Bireysel öğrenci "
     "paketlerinin fiyatları Fiyatlar bölümünde yazar; satın alımdan sonraki 14 gün içinde, kota hiç kullanılmadıysa bedelin "
     "tamamı iade edilir."),
    ("Yapay zekânın ürettiği sorular doğru mu?",
     "Yapay zekâ hata yapabilir. Bu yüzden öğretmenin verdiği ödevlerde her soru önce taslak olarak gelir; öğretmen okuyup "
     "düzeltmeden ve onaylamadan öğrenciye gitmez. Bireysel paketlerde ise sorular öğretmen onayından geçmeden üretilir."),
    ("Animasyonlu ders nasıl çalışıyor?",
     "Sınıfı, dersi ve kazanımı seçersiniz; yapay zekâ konuyu 6–8 sahnelik bir derse çevirir. Her sahnede satırlar kalemle "
     "yazılır, önemli yer vurgulanır, anlatım tarayıcının Türkçe sesiyle okunur ve ders mini bir soruyla biter. Video dosyası "
     "indirilmez, ders sayfada oynar. Öğretmen dersi izleyip düzeltir, onayladığını sınıfıyla paylaşır; kendi video "
     "bağlantılarını da aynı yere ekleyebilir. Yapay zekâ hata yapabileceği için öğretmen onaylı dersler ayrıca işaretlenir."),
    ("Seviye nasıl belirleniyor?",
     "Öğrenci bir kazanımda kolaydan zora 6 soruluk kısa bir test çözer; zor soruları bilmek daha çok sayılır. Sonuca göre o "
     "konudaki seviyesi Temel, Orta ya da İleri olur ve öğretmenin ödevleri çözüldükçe güncellenir. Seviye çocuğa değil konuya "
     "verilir; veli ekranında çocuğunuz 'zayıf' diye etiketlenmez."),
    ("Veli olarak ne görürüm?",
     "Ücretsiz veli hesabı açıp çocuğunuzun Profil sayfasındaki 6 haneli bağlantı koduyla hesapları eşleştirirsiniz. "
     "Çalışma günlerini, çözülen soru sayısını, doğru-yanlış dağılımını ve zorlandığı kazanımları görürsünüz; "
     "yalnızca kendi çocuğunuzu."),
    ("Çocuğumun öğretmeni bu sistemi kullanmıyor; yine de kullanabilir miyiz?",
     "Evet. Bireysel paketlerle çocuğunuz fotoğrafla soru çözümü, mini deneme, hata defteri ve haftalık çalışma planını "
     "kullanabilir."),
    ("Çocuğumun verileri güvende mi?",
     "Veriler bulut veritabanında, şifreli bağlantıyla saklanır; şifreler tek yönlü şifrelenir. 18 yaşından küçük öğrenciler "
     "platformu velilerinin bilgisi ve izniyle kullanır. Çocuğunuz adına verilere erişme, düzeltme ve silinmesini isteme "
     "haklarınızı KVKK Aydınlatma Metni'ndeki başvuru yoluyla kullanabilirsiniz."),
    ("Kurum olarak nasıl kullanırız?",
     "Öğretmenleriniz tek tek ücretsiz başlayabilir. Kurum genelinde kullanım, ortak soru hakkı ve kurum logolu "
     "çıktılar için bize yazın; birlikte bir pilot planlayalım."),
]


def _demo_mailto() -> str:
    if not SUPPORT_EMAIL:
        return ""
    subject = urllib.parse.quote("Kurum demosu talebi")
    body = urllib.parse.quote(
        "Merhaba,\n\nKurum adı:\nŞehir:\nÖğrenci sayısı:\nÖğretmen sayısı:\nTelefon:\n\n"
        "Kurşun Kalem Dijital Okul için demo görüşmesi talep ediyoruz."
    )
    return f"mailto:{SUPPORT_EMAIL}?subject={subject}&body={body}"


@st.dialog("Kurşun Kalem Dijital Okul")
def auth_dialog(mode: str = "login") -> None:
    """Giriş / kayıt penceresi. mode: 'login' ya da 'register'."""
    intent_title = st.session_state.get("post_login_title")
    if intent_title:
        st.markdown(
            f'<div class="kp-banner kp-banner-review"><b>{html.escape(intent_title)}</b> için önce ücretsiz '
            f'hesabını aç ya da giriş yap; ardından doğrudan oraya götüreceğiz.</div>',
            unsafe_allow_html=True,
        )
    if mode == "register":
        t_reg, t_login = st.tabs(["Ücretsiz deneme", "Giriş yap"])
    else:
        t_login, t_reg = st.tabs(["Giriş yap", "Ücretsiz deneme"])
    with t_login:
        _login_form()
    with t_reg:
        _register_form()


def _start_lesson_trial(role: str) -> None:
    st.session_state["reg_role_pending"] = db.ROLE_LABELS[role]
    st.session_state["post_login_page"] = ["Animasyonlu Ders"]
    st.session_state["post_login_title"] = "Animasyonlu Ders"
    st.session_state["lp_auth_mode"] = "register"


def _start_teacher_trial() -> None:
    st.session_state["reg_role_pending"] = db.ROLE_LABELS["ogretmen"]
    st.session_state["post_login_page"] = ["Soru Bankam"]
    st.session_state["post_login_title"] = "Öğretmen paneli"
    st.session_state["lp_auth_mode"] = "register"


def _lp_app_window() -> str:
    rows = [("Üslü ifadeler", 48, "r"), ("Kareköklü ifadeler", 61, "y"), ("Veri analizi", 74, "y"), ("Çarpanlar ve katlar", 86, "g")]
    trs = "".join(
        f'<tr><td>{n}</td><td style="width:42%"><div class="lp-bar"><span style="width:{v}%;background:'
        f'{"#DC2626" if c == "r" else "#D97706" if c == "y" else "#16A34A"}"></span></div></td>'
        f'<td><span class="lp-pill {c}">%{v}</span></td></tr>'
        for n, v, c in rows
    )
    return f"""
    <div class="lp lp-shot">
        <div class="lp-shot-bar"><i></i><i></i><i></i><span>kursunkalem · Sınıflarım</span></div>
        <div class="lp-app">
            <div class="lp-app-side">
                <div class="lp-side-brand"><img src="{LOGO_DATA_URI}" alt=""/>Dijital Okul</div>
                <div class="lp-side-item">Ana Sayfa</div>
                <div class="lp-side-item">Soru Bankam</div>
                <div class="lp-side-item on">Sınıflarım</div>
                <div class="lp-side-item">Öğrenci Röntgeni</div>
                <div class="lp-side-sep">HESAP</div>
                <div class="lp-side-item">Profilim</div>
            </div>
            <div class="lp-app-main">
                <div class="lp-app-head"><b>8-A Matematik · Sınıf analizi</b><small>Bu hafta</small></div>
                <div class="lp-shot-kpis">
                    <div class="lp-kpi"><b>28</b><small>öğrenci</small></div>
                    <div class="lp-kpi"><b>%67</b><small>ortalama doğruluk</small></div>
                    <div class="lp-kpi"><b>12</b><small>teslim edilen ödev</small></div>
                </div>
                <table class="lp-tbl"><tr><th>Kazanım</th><th>Sınıf başarısı</th><th></th></tr>{trs}</table>
                <div class="lp-pending"><span><b>6 soru</b> onayınızı bekliyor</span><span>İncele →</span></div>
                <div class="lp-note">Örnek ekran; rakamlar temsilidir.</div>
            </div>
        </div>
    </div>
    """


# ==============================================================================
# ANİMASYONLU DERS ANLATIMI
# Yapay zekâ konuyu sahnelere böler; oynatıcı her sahneyi adım adım "kalemle yazar",
# önemli yeri vurgular, anlatımı tarayıcının Türkçe sesiyle okur ve sonda mini soru sorar.
# Video dosyası üretilmez: ders sayfada canlı oynar, ek paket gerekmez.
# ==============================================================================
LESSON_QUOTA_COST = 2  # bir ders üretimi kaç soru hakkı harcar
LESSON_SCENE_TYPES = {
    "giris": "Giriş", "kavram": "Kavram", "adim": "Adım Adım", "kural": "Kural",
    "ornek": "Örnek", "ozet": "Özet", "soru": "Sıra Sende",
}

SAMPLE_LESSON: Dict[str, Any] = {
    "baslik": "Üslü İfadelerde Çarpma",
    "sinif": "8. Sınıf · Matematik",
    "sahneler": [
        {"tur": "giris", "baslik": "Bugünün Sorusu",
         "anlatim": "Merhaba! Bugün tabanları aynı olan üslü ifadeleri nasıl çarptığımızı öğreneceğiz. İki üssü beş çarpı iki üssü üç kaç eder?",
         "satirlar": ["2^5 · 2^3 = ?"], "vurgu": "Tabanlar aynıysa işimiz çok kolay!"},
        {"tur": "kavram", "baslik": "Üs Ne Demek?",
         "anlatim": "Üs, tabanın kendisiyle kaç kez çarpılacağını gösterir. İki üssü üç, ikiyi üç kez çarpmak demektir; sonuç sekizdir.",
         "satirlar": ["2^3 = 2 · 2 · 2", "Taban: 2    Üs: 3", "2^3 = 8"], "vurgu": ""},
        {"tur": "adim", "baslik": "Açarak Görelim",
         "anlatim": "İkinin beşinci ve üçüncü kuvvetlerini açalım. Toplam sekiz tane iki çarpılıyor. Yani sonuç iki üssü sekiz.",
         "satirlar": ["2^5 · 2^3", "= (2·2·2·2·2) · (2·2·2)", "= 8 tane 2'nin çarpımı", "= 2^8"], "vurgu": "5 + 3 = 8"},
        {"tur": "kural", "baslik": "Kuralımız",
         "anlatim": "Buradan kuralımız çıkıyor: tabanlar aynıysa üsleri toplarız. Dikkat, üsler çarpılmaz, toplanır!",
         "satirlar": ["a^m · a^n = a^(m+n)", "Tabanlar aynı → üsler toplanır"], "vurgu": "Üsler çarpılmaz, toplanır!"},
        {"tur": "ornek", "baslik": "Bir Örnek Daha",
         "anlatim": "Üç üssü dört çarpı üç üssü iki. Tabanlar aynı, üsleri topluyoruz: dört artı iki altı. Üç üssü altı, yedi yüz yirmi dokuz eder.",
         "satirlar": ["3^4 · 3^2", "= 3^(4+2)", "= 3^6", "= 729"], "vurgu": ""},
        {"tur": "ozet", "baslik": "Aklında Kalsın",
         "anlatim": "Özetleyelim: taban aynıysa üsleri topla. Tabanlar farklıysa bu kural geçerli değil.",
         "satirlar": ["Aynı taban → üsleri topla", "Farklı taban → bu kural geçmez"], "vurgu": "a^m · a^n = a^(m+n)"},
        {"tur": "soru", "baslik": "Sıra Sende",
         "anlatim": "Şimdi sıra sende. Beş üssü iki çarpı beş üssü dört işleminin sonucu hangisidir?",
         "satirlar": [], "vurgu": "",
         "soru": {"metin": "5^2 · 5^4 işleminin sonucu hangisidir?", "secenekler": ["5^6", "5^8", "25^6", "10^6"],
                  "dogru": 0, "aciklama": "Tabanlar aynı (5), üsler toplanır: 2 + 4 = 6. Sonuç 5^6. Üsleri çarpıp 5^8 demek en sık yapılan hatadır."}},
    ],
}

LESSON_SYSTEM_PROMPT = (
    "Sen Türkiye'de MEB Türkiye Yüzyılı Maarif Modeli müfredatını çok iyi bilen, sabırlı ve sıcak anlatımlı bir öğretmensin. "
    "Verilen kazanım için kısa, animasyonlu bir ders senaryosu hazırlarsın. Yalnızca geçerli JSON döndürürsün; açıklama, "
    "markdown ya da kod bloğu yazmazsın."
)

LESSON_LEVEL_HINTS = {
    "temel": "Seviye: TEMEL. Öğrenci bu konuda zorlanıyor. Konuyu sıfırdan, çok küçük adımlarla, günlük hayattan örnekle anlat; "
             "terimleri açıkla; soru kolay olsun.",
    "orta": "Seviye: ORTA. Öğrenci temeli biliyor. Kısa bir hatırlatma yap, standart örnekler çöz, en sık yapılan hataları göster; "
            "soru orta zorlukta olsun.",
    "ileri": "Seviye: İLERİ. Öğrenci konuya hâkim. Hatırlatmayı çok kısa tut; yeni nesil (LGS/YKS tipi), çok adımlı ve muhakeme "
             "isteyen örneklere odaklan; soru zor olsun.",
}

LESSON_PROMPT_TEMPLATE = """Sınıf: {grade}
Ders: {branch}
Öğrenme alanı: {area}
Kazanım / konu: {outcome}
{level}
{extra}
Bu konu için 6–8 sahnelik animasyonlu bir ders hazırla. Kurallar:
- Dil sade, sıcak ve öğrencinin yaşına uygun olsun; öğrenciye "sen" diye hitap et.
- Sahne türleri: "giris" (merak uyandıran soru), "kavram", "adim" (çözümü adım adım), "kural", "ornek", "ozet", "soru".
- İlk sahne "giris", sondan bir önceki "ozet", son sahne "soru" olsun. Arada en az bir "ornek" ve bir "adim" bulunsun.
- "anlatim": seslendirilecek metin, 1–3 kısa cümle. Matematik ifadelerini okunduğu gibi yaz (ör. "iki üssü beş").
- "satirlar": ekrana tek tek yazılacak en fazla 5 kısa satır. Üs için ^ kullan (2^5, a^(m+n)), çarpma için ·, kök için √.
- "vurgu": sahnenin en önemli tek cümlesi (yoksa boş metin).
- Dersin ve sahnelerin başlıklarında her kelimenin ilk harfi büyük olsun (ör. "Üslü İfadelerde Çarpma", "Bir Örnek Daha").
- "soru" sahnesinde "soru" alanı olsun: metin, 4 seçenek, doğru seçeneğin 0'dan başlayan sırası ("dogru") ve kısa açıklama.
  Çeldiriciler öğrencilerin gerçekten yaptığı hatalardan gelsin. Doğru cevabın kesinlikle doğru olduğundan emin ol.
- Bilgiler doğru olsun; emin olmadığın bilgiyi yazma.

Şu biçimde JSON döndür:
{{"baslik": "...", "sahneler": [{{"tur": "giris", "baslik": "...", "anlatim": "...", "satirlar": ["..."], "vurgu": "..."}},
 ..., {{"tur": "soru", "baslik": "Sıra Sende", "anlatim": "...", "satirlar": [], "vurgu": "",
 "soru": {{"metin": "...", "secenekler": ["...", "...", "...", "..."], "dogru": 0, "aciklama": "..."}}}}]}}"""


_TITLE_SMALL = {"ve", "ile", "ya", "da", "de", "ki", "mi", "mı", "mu", "mü", "veya", "ama", "için"}


def tr_title(text: str) -> str:
    """Türkçe başlık yazımı: her kelimenin ilk harfi büyük ('ve, ile, ya da, ki, mi' gibi bağlaçlar küçük kalır).
    Kelimenin geri kalanına dokunmaz (LGS, YKS gibi kısaltmalar bozulmaz)."""
    out = []
    for k, w in enumerate(str(text or "").split(" ")):
        core = w.strip("()[]\"'“”‘’.,:;!?…-")
        # bağlaçlar, matematik ifadeleri (a^m, x=2) ve tek harfli değişkenler olduğu gibi kalır
        if not w or (k > 0 and core.lower() in _TITLE_SMALL) or any(c in w for c in "^=+·√") or len(core) == 1:
            out.append(w)
            continue
        i = next((j for j, ch in enumerate(w) if ch.isalpha()), None)
        if i is None:
            out.append(w)
            continue
        ch = w[i]
        up = "İ" if ch == "i" else "I" if ch == "ı" else ch.upper()
        out.append(w[:i] + up + w[i + 1:])
    return " ".join(out)


def _clip_text(value: Any, limit: int) -> str:
    return re.sub(r"\s+", " ", str(value or "")).strip()[:limit]


def normalize_lesson(data: Any) -> Dict[str, Any]:
    """Model çıktısını güvenli, sınırlı bir ders yapısına çevirir; bozuksa ValueError verir."""
    if not isinstance(data, dict):
        raise ValueError("Ders biçimi okunamadı.")
    scenes_in = data.get("sahneler")
    if not isinstance(scenes_in, list):
        raise ValueError("Derste sahne bulunamadı.")
    scenes: List[Dict[str, Any]] = []
    for sc in scenes_in[:10]:
        if not isinstance(sc, dict):
            continue
        tur = str(sc.get("tur") or "kavram").strip().lower()
        if tur not in LESSON_SCENE_TYPES:
            tur = "kavram"
        item: Dict[str, Any] = {
            "tur": tur,
            "baslik": tr_title(_clip_text(sc.get("baslik"), 80)) or LESSON_SCENE_TYPES[tur],
            "anlatim": _clip_text(sc.get("anlatim"), 420),
            "satirlar": [_clip_text(x, 90) for x in (sc.get("satirlar") or []) if _clip_text(x, 90)][:5],
            "vurgu": _clip_text(sc.get("vurgu"), 120),
        }
        if tur == "soru":
            q = sc.get("soru") if isinstance(sc.get("soru"), dict) else {}
            opts = [_clip_text(o, 80) for o in (q.get("secenekler") or [])][:4]
            try:
                correct = int(q.get("dogru"))
            except Exception:
                correct = -1
            if len(opts) < 2 or not all(opts) or not (0 <= correct < len(opts)) or not _clip_text(q.get("metin"), 300):
                continue  # bozuk soru sahnesi atlanır
            item["soru"] = {"metin": _clip_text(q.get("metin"), 300), "secenekler": opts, "dogru": correct,
                            "aciklama": _clip_text(q.get("aciklama"), 300)}
        if item["anlatim"] or item["satirlar"] or item.get("soru"):
            scenes.append(item)
    if len(scenes) < 3:
        raise ValueError("Ders çok kısa çıktı; lütfen tekrar deneyin.")
    return {"baslik": tr_title(_clip_text(data.get("baslik"), 120)) or scenes[0]["baslik"], "sahneler": scenes}


def parse_lesson_json(raw: str) -> Dict[str, Any]:
    text = (raw or "").strip()
    text = re.sub(r"^```(?:json)?\s*|\s*```$", "", text)
    start, end = text.find("{"), text.rfind("}")
    if start < 0 or end <= start:
        raise ValueError("Yapay zekâ geçerli bir ders döndürmedi; lütfen tekrar deneyin.")
    try:
        return normalize_lesson(json.loads(text[start:end + 1]))
    except json.JSONDecodeError:
        raise ValueError("Yapay zekâ geçerli bir ders döndürmedi; lütfen tekrar deneyin.")


def generate_lesson(grade: str, branch: str, area: str, outcome: str, extra: str = "", seviye: str = "") -> Dict[str, Any]:
    prompt = LESSON_PROMPT_TEMPLATE.format(
        grade=grade, branch=branch, area=area or "-", outcome=outcome, level=LESSON_LEVEL_HINTS.get(seviye, ""),
        extra=f"Öğretmenin/öğrencinin notu: {_clip_text(extra, 300)}" if extra.strip() else "",
    )
    last_err: Exception = ValueError("Ders üretilemedi.")
    for _ in range(2):  # biçim bozuksa bir kez daha dener
        try:
            return parse_lesson_json(call_gemini_text(prompt, LESSON_SYSTEM_PROMPT))
        except ValueError as exc:
            last_err = exc
    raise last_err


LESSON_PLAYER_HTML = r"""<!DOCTYPE html><html lang="tr"><head><meta charset="utf-8">
<style>
*{box-sizing:border-box} body{margin:0;font-family:'Plus Jakarta Sans','Segoe UI',Arial,sans-serif;background:transparent;color:#0F172A}
.pl{border:1px solid #E2E8F0;border-radius:18px;overflow:hidden;background:#FFFFFF;box-shadow:0 10px 30px rgba(15,23,42,.08)}
.top{display:flex;align-items:center;gap:.6rem;padding:.7rem 1rem;border-bottom:1px solid #EEF2F7;background:#F8FAFC}
.top b{font-size:.95rem} .top small{color:#64748B;font-size:.78rem;margin-left:auto}
.stage{position:relative;height:__STAGE__px;background-color:#FFFDF6;
 background-image:linear-gradient(rgba(29,78,216,.07) 1px,transparent 1px),linear-gradient(90deg,rgba(29,78,216,.07) 1px,transparent 1px);
 background-size:26px 26px;padding:1.2rem 1.6rem;overflow:hidden}
.chip{display:inline-block;font-size:.72rem;font-weight:700;letter-spacing:.04em;color:#1D4ED8;background:#DBEAFE;border-radius:999px;padding:.2rem .65rem}
.chip.soru{color:#B45309;background:#FEF3C7} .chip.kural{color:#B91C1C;background:#FEE2E2} .chip.ozet{color:#047857;background:#D1FAE5}
h2{font-family:'Baloo 2','Plus Jakarta Sans',sans-serif;font-size:1.65rem;margin:.45rem 0 .8rem 0;line-height:1.15}
.line{font-family:'Baloo 2','Plus Jakarta Sans',sans-serif;font-size:1.32rem;font-weight:600;margin:.25rem 0;white-space:pre-wrap;
 clip-path:inset(-20% 100% -20% 0);position:relative;display:inline-block}
.line.go{animation:write var(--d,1s) cubic-bezier(.45,0,.25,1) forwards}
.rowwrap{display:block}
@keyframes write{to{clip-path:inset(-20% 0 -20% 0)}}
sup{font-size:.62em}
.pen{position:absolute;width:30px;height:30px;pointer-events:none;opacity:0;transition:opacity .2s;z-index:3}
.hl{margin-top:.9rem;display:inline-block;font-weight:700;font-size:1.02rem;position:relative;padding:.15rem .4rem;opacity:0}
.hl::before{content:"";position:absolute;left:0;bottom:.1rem;height:.62em;width:0;background:#FDE047;z-index:-1;border-radius:4px;transition:width .6s ease}
.hl.go{opacity:1} .hl.go::before{width:100%}
.opts{display:grid;grid-template-columns:1fr 1fr;gap:.55rem;margin-top:.6rem;max-width:620px}
.opt{border:2px solid #CBD5E1;background:#FFFFFF;border-radius:12px;padding:.6rem .8rem;font-size:1.08rem;font-weight:600;cursor:pointer;text-align:left;
 font-family:inherit;color:#0F172A;transition:transform .12s,border-color .12s}
.opt:hover{transform:translateY(-2px);border-color:#1D4ED8} .opt b{color:#1D4ED8;margin-right:.4rem}
.opt.ok{border-color:#16A34A;background:#F0FDF4} .opt.no{border-color:#DC2626;background:#FEF2F2}
.fb{margin-top:.7rem;font-size:.95rem;line-height:1.5;max-width:640px} .fb b.ok{color:#15803D} .fb b.no{color:#B91C1C}
.sub{min-height:3.1rem;padding:.65rem 1rem;font-size:.92rem;line-height:1.45;color:#334155;border-top:1px solid #EEF2F7;background:#FFFFFF}
.bar{display:flex;align-items:center;gap:.45rem;padding:.55rem .8rem;border-top:1px solid #EEF2F7;background:#F8FAFC;flex-wrap:wrap}
.btn{border:1px solid #CBD5E1;background:#FFFFFF;border-radius:9px;padding:.38rem .7rem;font-size:.85rem;font-weight:600;cursor:pointer;color:#0F172A;font-family:inherit}
.btn.p{background:#1D4ED8;border-color:#1D4ED8;color:#FFFFFF;min-width:92px} .btn:disabled{opacity:.4;cursor:default}
.dots{display:flex;gap:4px;margin:0 .4rem;flex:1;min-width:120px} .dots i{flex:1;height:6px;border-radius:99px;background:#E2E8F0;cursor:pointer}
.dots i.done{background:#93C5FD} .dots i.on{background:#1D4ED8}
.end{position:absolute;inset:0;display:none;flex-direction:column;align-items:center;justify-content:center;background:rgba(255,253,246,.96);z-index:5;text-align:center}
.end.show{display:flex} .end h3{font-family:'Baloo 2',sans-serif;font-size:1.9rem;margin:.2rem 0} .end p{color:#475569;margin:.2rem 0 1rem 0}
.conf{position:absolute;width:9px;height:14px;top:-20px;z-index:6;animation:fall 1.6s ease-in forwards}
@keyframes fall{to{transform:translateY(__STAGE__px) rotate(540deg);opacity:.2}}
.note{font-size:.72rem;color:#94A3B8;margin-left:auto}
@media (max-width:640px){h2{font-size:1.3rem}.line{font-size:1.08rem}.opts{grid-template-columns:1fr}.stage{padding:1rem}}
@media (prefers-reduced-motion:reduce){.line.go{animation:none;clip-path:none}.hl::before{transition:none}}
</style></head><body>
<div class="pl">
 <div class="top"><svg width="22" height="22" viewBox="0 0 24 24"><rect width="24" height="24" rx="6" fill="#1D4ED8"/><path d="M9 7l8 5-8 5z" fill="#FFF"/></svg>
  <b id="ttl"></b><small id="meta"></small></div>
 <div class="stage" id="stage">
  <span class="chip" id="chip"></span><h2 id="sh"></h2><div id="lines"></div><div class="hl" id="hl"></div>
  <div id="quiz"></div>
  <svg class="pen" id="pen" viewBox="0 0 24 24"><g transform="translate(4 20) rotate(45) scale(0.42)"><polygon points="0,0 -6,-11 6,-11" fill="#FDE7B0" stroke="#0F172A" stroke-width="2.6"/><polygon points="0,0 -2.6,-4.8 2.6,-4.8" fill="#0F172A"/><rect x="-6" y="-33" width="12" height="22" fill="#FACC15" stroke="#0F172A" stroke-width="2.6"/><rect x="-6" y="-38" width="12" height="5" fill="#CBD5E1" stroke="#0F172A" stroke-width="2.6"/><rect x="-6" y="-45" width="12" height="7" rx="3" fill="#F472B6" stroke="#0F172A" stroke-width="2.6"/></g></svg>
  <div class="end" id="end"><div style="font-size:2.6rem">🎉</div><h3>Ders Bitti!</h3><p id="endp"></p><button class="btn p" id="again">Baştan izle</button></div>
 </div>
 <div class="sub" id="sub"></div>
 <div class="bar">
  <button class="btn" id="prev" title="Önceki sahne">◀</button>
  <button class="btn p" id="play">▶ Oynat</button>
  <button class="btn" id="next" title="Sonraki sahne">▶</button>
  <div class="dots" id="dots"></div>
  <button class="btn" id="snd" title="Sesli anlatım">🔊 Ses</button>
  <button class="btn" id="spd" title="Hız">1x</button>
 </div>
</div>
<script>
const L = __DATA__;
const S = L.sahneler || [];
const NAMES = {giris:"GİRİŞ",kavram:"KAVRAM",adim:"ADIM ADIM",kural:"KURAL",ornek:"ÖRNEK",ozet:"ÖZET",soru:"SIRA SENDE"};
const $ = id => document.getElementById(id);
let i = 0, playing = false, speed = 1, sound = true, timers = [], answered = {}, score = 0, ttsVoice = null, runId = 0;
const synth = window.speechSynthesis;

function esc(t){return String(t).replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));}
function math(t){ // 2^5 -> 2<sup>5</sup>, a^(m+n) -> a<sup>m+n</sup>
  return esc(t).replace(/\^\(([^()]{1,24})\)/g,"<sup>$1</sup>").replace(/\^(-?[0-9a-zA-ZçğıöşüÇĞİÖŞÜ]{1,6})/g,"<sup>$1</sup>");
}
function pickVoice(){
  if(!synth) return null;
  const v = synth.getVoices().filter(v=>(v.lang||"").toLowerCase().startsWith("tr"));
  return v.find(x=>/google|natural|online/i.test(x.name)) || v[0] || null;
}
if (synth){ ttsVoice = pickVoice(); synth.onvoiceschanged = () => { ttsVoice = pickVoice(); updSnd(); }; }
function updSnd(){
  const ok = !!(synth && ttsVoice);
  $("snd").textContent = ok ? (sound ? "🔊 Ses" : "🔇 Ses") : "🔇 Ses yok";
  $("snd").disabled = !ok;
}
function clearT(){ timers.forEach(clearTimeout); timers = []; if(synth) synth.cancel(); }
function later(fn, ms){ timers.push(setTimeout(fn, ms)); }
function words(t){ return (String(t||"").match(/\S+/g)||[]).length; }

function dots(){
  $("dots").innerHTML = S.map((_,k)=>`<i class="${k<i?"done":k===i?"on":""}" data-k="${k}" title="${esc(S[k].baslik)}"></i>`).join("");
  $("dots").querySelectorAll("i").forEach(el=>el.onclick=()=>{ go(+el.dataset.k, playing); });
}
function movePen(el){
  const st = $("stage").getBoundingClientRect(), r = el.getBoundingClientRect(), pen = $("pen");
  pen.style.opacity = 1; pen.style.transition = "none";
  pen.style.left = (r.left - st.left - 6) + "px"; pen.style.top = (r.top - st.top - 18) + "px";
  requestAnimationFrame(()=>{ pen.style.transition = `left ${el.dataset.d}s cubic-bezier(.45,0,.25,1)`; pen.style.left = (r.right - st.left - 6) + "px"; });
}
function confetti(){
  const cs=["#1D4ED8","#FACC15","#DC2626","#16A34A","#F472B6","#7C3AED"];
  for(let k=0;k<28;k++){ const c=document.createElement("div"); c.className="conf";
    c.style.left=Math.random()*100+"%"; c.style.background=cs[k%cs.length]; c.style.animationDelay=(Math.random()*.4)+"s";
    $("stage").appendChild(c); setTimeout(()=>c.remove(),2200); }
}

function render(){
  const sc = S[i], my = ++runId;
  clearT(); dots();
  $("end").classList.remove("show");
  $("chip").textContent = NAMES[sc.tur] || ""; $("chip").className = "chip " + sc.tur;
  $("sh").innerHTML = math(sc.baslik || "");
  $("sub").textContent = sc.anlatim || "";
  $("hl").className = "hl"; $("hl").innerHTML = sc.vurgu ? math(sc.vurgu) : "";
  $("quiz").innerHTML = ""; $("pen").style.opacity = 0;
  $("lines").innerHTML = (sc.satirlar||[]).map(t=>`<div class="rowwrap"><span class="line">${math(t)}</span></div>`).join("");
  $("prev").disabled = i===0; $("next").disabled = i===S.length-1;
  const lines = [...$("lines").querySelectorAll(".line")];
  // Süre: anlatım uzunluğuna göre (sesli okuma yaklaşık 2,6 kelime/sn)
  const talk = Math.max(2500, words(sc.anlatim) * 385) / speed;
  const per = lines.length ? Math.min(2600, Math.max(900, (talk * 0.8) / lines.length)) : 0;
  lines.forEach((el,k)=>{ const d=Math.min(1.6,Math.max(.6,(el.textContent.length*0.06)))/speed; el.dataset.d=d; el.style.setProperty("--d",d+"s");
    later(()=>{ if(my!==runId) return; el.classList.add("go"); movePen(el); }, 350/speed + k*per); });
  const linesEnd = 350/speed + lines.length*per;
  later(()=>{ if(my!==runId) return; $("pen").style.opacity=0; if(sc.vurgu) $("hl").classList.add("go"); }, linesEnd + 200);
  if (sc.tur === "soru" && sc.soru) later(()=>{ if(my===runId) quiz(sc); }, Math.min(linesEnd, 900/speed));
  let spoken = false, moved = false;
  const advance = () => { if (moved || my!==runId || !playing) return; if (sc.tur==="soru" && answered[i]===undefined) return; moved = true; next(true); };
  if (playing && sound && synth && ttsVoice && sc.anlatim){
    const u = new SpeechSynthesisUtterance(sc.anlatim); u.voice = ttsVoice; u.lang = ttsVoice.lang; u.rate = Math.min(1.6, 0.98*speed);
    u.onend = () => later(advance, Math.max(800, linesEnd - talk + 900));
    synth.speak(u); spoken = true;
    later(advance, Math.max(talk * 1.8, linesEnd) + 3000);  // tarayıcı konuşma bitişini bildirmezse yedek
  }
  if (playing && !spoken) later(advance, Math.max(talk, linesEnd) + 1300/speed);
}
function quiz(sc){
  const q = sc.soru, L4 = ["A","B","C","D"];
  $("quiz").innerHTML = `<div style="font-size:1.12rem;font-weight:600;max-width:640px">${math(q.metin)}</div><div class="opts">${
    q.secenekler.map((o,k)=>`<button class="opt" data-k="${k}"><b>${L4[k]}</b>${math(o)}</button>`).join("")}</div><div class="fb" id="fb"></div>`;
  $("quiz").querySelectorAll(".opt").forEach(b=>b.onclick=()=>{
    if (answered[i] !== undefined) return;
    const k = +b.dataset.k, ok = k === q.dogru; answered[i] = ok; if (ok) score++;
    $("quiz").querySelectorAll(".opt").forEach(x=>{ const kk=+x.dataset.k; if(kk===q.dogru) x.classList.add("ok"); else if(kk===k) x.classList.add("no"); });
    $("fb").innerHTML = (ok ? '<b class="ok">Harika, doğru! </b>' : '<b class="no">Bu sefer olmadı. </b>') + math(q.aciklama || "");
    if (ok) confetti();
    if (playing) later(()=>{ if (i < S.length-1) next(true); else finish(); }, 3600/speed);
  });
}
function finish(){
  clearT(); playing = false; $("play").textContent = "▶ Oynat";
  const qs = S.filter(s=>s.tur==="soru").length;
  $("endp").textContent = qs ? `Sorulardan ${score} / ${qs} doğru. Tekrar izlemek ister misin?` : "Tekrar izlemek ister misin?";
  $("end").classList.add("show"); confetti();
}
function go(k, keepPlaying){ i = Math.max(0, Math.min(S.length-1, k)); playing = !!keepPlaying; $("play").textContent = playing ? "⏸ Durdur" : "▶ Oynat"; render(); }
function next(auto){ if (i >= S.length-1) { if (auto) finish(); return; } go(i+1, playing); }
$("prev").onclick = ()=>go(i-1, playing);
$("next").onclick = ()=>next(false);
$("play").onclick = ()=>{ if (playing){ playing=false; clearT(); $("play").textContent="▶ Oynat"; } else { playing=true; $("play").textContent="⏸ Durdur"; render(); } };
$("snd").onclick = ()=>{ sound=!sound; if(!sound && synth) synth.cancel(); updSnd(); };
$("spd").onclick = ()=>{ speed = speed===1 ? 1.25 : speed===1.25 ? 0.85 : 1; $("spd").textContent = speed+"x"; if(playing) render(); };
$("again").onclick = ()=>{ answered = {}; score = 0; go(0, true); };
$("ttl").textContent = L.baslik || "Ders"; $("meta").textContent = (L.sinif ? L.sinif + " · " : "") + S.length + " sahne";
updSnd(); render();
</script></body></html>"""


# ------------------------------------------------------------------------------
# Seviye testi: bir kazanımda 6 soru (2 temel, 2 orta, 2 ileri) -> konu seviyesi
# ------------------------------------------------------------------------------
LEVEL_CHECK_WEIGHTS = {"temel": 1.0, "orta": 1.5, "ileri": 2.0}
LEVEL_CHECK_PROMPT = """Sınıf: {grade}
Ders: {branch}
Kazanım / konu: {outcome}
Bu kazanımda öğrencinin seviyesini ölçmek için 6 çoktan seçmeli soru hazırla: 2 "temel", 2 "orta", 2 "ileri" seviye.
Her soruda 4 seçenek olsun, yalnızca biri doğru olsun ve doğruluğundan emin ol. Çeldiriciler gerçek öğrenci hatalarından gelsin.
Üs için ^ kullan (2^5), çarpma için ·. Yalnızca şu biçimde JSON döndür:
{{"sorular": [{{"seviye": "temel", "metin": "...", "secenekler": ["...", "...", "...", "..."], "dogru": 0}}]}}"""


def parse_level_check(raw: str) -> List[Dict[str, Any]]:
    text = re.sub(r"^```(?:json)?\s*|\s*```$", "", (raw or "").strip())
    start, end = text.find("{"), text.rfind("}")
    try:
        data = json.loads(text[start:end + 1]) if start >= 0 and end > start else {}
    except json.JSONDecodeError:
        data = {}
    out = []
    for q in (data.get("sorular") or [])[:8] if isinstance(data, dict) else []:
        if not isinstance(q, dict):
            continue
        opts = [_clip_text(o, 120) for o in (q.get("secenekler") or [])][:4]
        try:
            dog = int(q.get("dogru"))
        except Exception:
            continue
        lvl = str(q.get("seviye") or "orta").strip().lower()
        if len(opts) == 4 and all(opts) and 0 <= dog < 4 and _clip_text(q.get("metin"), 400):
            out.append({"seviye": lvl if lvl in LEVEL_CHECK_WEIGHTS else "orta", "metin": _clip_text(q.get("metin"), 400),
                        "secenekler": opts, "dogru": dog})
    if len(out) < 4:
        raise ValueError("Seviye testi hazırlanamadı; lütfen tekrar deneyin.")
    return out


def generate_level_check(grade: str, branch: str, outcome: str) -> List[Dict[str, Any]]:
    last: Exception = ValueError("Seviye testi hazırlanamadı.")
    for _ in range(2):
        try:
            return parse_level_check(call_gemini_text(
                LEVEL_CHECK_PROMPT.format(grade=grade, branch=branch, outcome=outcome), LESSON_SYSTEM_PROMPT))
        except ValueError as exc:
            last = exc
    raise last


def score_level_check(questions: List[Dict[str, Any]], answers: Dict[int, Optional[int]]) -> float:
    """Ağırlıklı doğruluk (%): zor soruyu bilmek daha çok sayılır."""
    total = sum(LEVEL_CHECK_WEIGHTS[q["seviye"]] for q in questions)
    got = sum(LEVEL_CHECK_WEIGHTS[q["seviye"]] for k, q in enumerate(questions) if answers.get(k) == q["dogru"])
    return round(100.0 * got / total, 1) if total else 0.0


def math_html(text: str) -> str:
    """'2^5' -> 2<sup>5</sup> (Streamlit markdown içinde güvenli gösterim)."""
    t = html.escape(str(text or ""))
    t = re.sub(r"\^\(([^()]{1,24})\)", r"<sup>\1</sup>", t)
    return re.sub(r"\^(-?[0-9A-Za-zçğıöşüÇĞİÖŞÜ]{1,6})", r"<sup>\1</sup>", t)


def lesson_player_html(lesson: Dict[str, Any], stage_height: int = 330) -> str:
    """Dersi kendi kendine yeten bir HTML oynatıcıya çevirir (JSON güvenli biçimde gömülür)."""
    data = json.dumps(lesson, ensure_ascii=False).replace("</", "<\\/").replace("<!--", "<\\!--")
    return LESSON_PLAYER_HTML.replace("__DATA__", data).replace("__STAGE__", str(int(stage_height)))


def render_lesson_player(lesson: Dict[str, Any], stage_height: int = 330) -> None:
    embed_html(lesson_player_html(lesson, stage_height), stage_height + 175)


# ------------------------------------------------------------------------------
# Seviye ve koçluk gösterim yardımcıları
# ------------------------------------------------------------------------------
# Koçlu Takip paketinin aylık fiyatı (₺, KDV dahil). 0 iken paket satışta görünmez, sitede duyurulmaz.
COACH_PLAN_PRICE = 0  # Koç kadrosu hazır olunca 2490 yapın

_SUP = str.maketrans("0123456789+-=()n", "⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻⁼⁽⁾ⁿ")


def plain_math(text: str) -> str:
    """Düz metin alanları için: '2^5' -> '2⁵', 'a^(m+n)' -> 'a⁽ᵐ⁺ⁿ⁾' yerine okunur biçim."""
    t = str(text or "")
    t = re.sub(r"\^\(([0-9+\-=n]{1,12})\)", lambda m: m.group(1).translate(_SUP), t)
    return re.sub(r"\^(-?[0-9n]{1,6})\b", lambda m: m.group(1).translate(_SUP), t)


def level_chip_html(level: str) -> str:
    color = db.LEVEL_COLORS.get(level, "#64748B")
    return (f'<span style="display:inline-block;font-size:0.72rem;font-weight:700;color:#FFFFFF;background:{color};'
            f'border-radius:999px;padding:0.1rem 0.55rem;margin-right:0.3rem">{db.LEVEL_LABELS.get(level, level)}</span>')


def level_table_html(levels: List[Dict[str, Any]]) -> str:
    rows = "".join(
        f'<tr><td>{level_chip_html(l["level"])}</td><td><b>{html.escape(l["outcome"])}</b><br>'
        f'<span style="color:#64748B;font-size:0.8rem">{html.escape(l["branch"])} · {html.escape(l["source"])}</span></td>'
        f'<td style="width:34%"><div style="height:8px;border-radius:99px;background:#EEF2F7;overflow:hidden">'
        f'<div style="height:100%;width:{max(3, min(100, l["accuracy"]))}%;background:{db.LEVEL_COLORS[l["level"]]}"></div></div></td>'
        f'<td style="text-align:right;font-weight:700">%{l["accuracy"]}</td></tr>'
        for l in levels
    )
    return ('<table style="width:100%;border-collapse:collapse;font-size:0.9rem" class="kp-level-tbl">'
            f'{rows}</table><style>.kp-level-tbl td{{padding:0.5rem 0.4rem;border-bottom:1px solid #F1F5F9;vertical-align:middle}}</style>')


def week_label(week: str) -> str:
    """'2026-W48' -> '23–29 Kasım 2026 haftası'"""
    try:
        y, w = week.split("-W")
        start = date.fromisocalendar(int(y), int(w), 1)
        end = start + timedelta(days=6)
        months = ["Ocak", "Şubat", "Mart", "Nisan", "Mayıs", "Haziran", "Temmuz", "Ağustos", "Eylül", "Ekim", "Kasım", "Aralık"]
        if start.month == end.month:
            return f"{start.day}–{end.day} {months[end.month - 1]} {end.year} Haftası"
        return f"{start.day} {months[start.month - 1]} – {end.day} {months[end.month - 1]} {end.year} Haftası"
    except Exception:
        return week


ETUT_MINUTES = 20
_TR_DAYS = ["Pazartesi", "Salı", "Çarşamba", "Perşembe", "Cuma", "Cumartesi", "Pazar"]
_TR_MONTHS = ["Ocak", "Şubat", "Mart", "Nisan", "Mayıs", "Haziran", "Temmuz", "Ağustos", "Eylül", "Ekim", "Kasım", "Aralık"]


def etut_markdown(n: Dict[str, Any]) -> str:
    """Koç notundaki etüt bilgisini tek satırlık Markdown'a çevirir; etüt yoksa boş metin döner."""
    at, link = n.get("etut_at"), n.get("etut_link")
    if not at or not link:
        return ""
    try:
        t = datetime.fromisoformat(str(at))
    except ValueError:
        return ""
    when = f"{_TR_DAYS[t.weekday()]} {t.day} {_TR_MONTHS[t.month - 1]}, {t:%H:%M}"
    if datetime.now() > t + timedelta(minutes=ETUT_MINUTES + 10):
        return f"🎯 **Birebir etüt:** {when} · {ETUT_MINUTES} dk · _saati geçti_"
    safe = str(link).replace(")", "%29").replace(" ", "%20")
    return f"🎯 **Birebir etüt:** {when} · {ETUT_MINUTES} dk · [Görüşmeye katıl]({safe})"


if COACH_PLAN_PRICE > 0:
    SUBSCRIPTION_TIERS.append({
        "id": "kocluk",
        "segment": "Öğrenci",
        "name": "Koçlu Takip",
        "monthly_price": int(COACH_PLAN_PRICE),
        "monthly_quota": 400,
        "coach_quota": 30,
        "badge": "Koç Öğretmen",
        "desc": "Branşına ve seviyene uygun bir koç öğretmen her hafta seni takip eder, seninle 20 dakikalık birebir online etüt yapar; veline de not yazar.",
        "features": [
            "Branşına ve sınıfına uygun koç öğretmen ataması",
            "Her hafta kişisel geri bildirim notu (velin de görür)",
            "Haftada bir, 20 dakikalık birebir online etüt (ayda 4)",
            "Seviyene göre animasyonlu ders ve video gönderimi",
            "Konu konu seviye haritası ve seviye testleri",
            "Aylık 400 soru üretim hakkı",
        ],
    })


# Sık sorulanlar: soruları kalemin etrafında yay şeklinde dizen, cevabı konuşma balonunda veren bölüm
FAQ_WIDGET_HTML = r"""<!DOCTYPE html><html lang="tr"><head><meta charset="utf-8">
<style>
*{box-sizing:border-box} body{margin:0;font-family:'Plus Jakarta Sans','Segoe UI',Arial,sans-serif;color:#0F172A;background:transparent}
.wrap{position:relative;height:__ARC_H__px;max-width:1080px;margin:0 auto}
.mascot{position:absolute;left:2%;top:50%;width:230px;height:300px;transform:translateY(-52%)}
.q{position:absolute;left:0;top:0;transform:translateY(-50%);display:flex;align-items:center;gap:.55rem;max-width:560px;
 background:#FFFFFF;border:1.5px solid #E2E8F0;border-radius:999px;padding:.55rem 1.05rem .55rem .55rem;font-size:.95rem;font-weight:600;
 color:#0F172A;cursor:pointer;font-family:inherit;text-align:left;box-shadow:0 2px 0 rgba(15,23,42,.05);
 opacity:0;animation:pop .45s cubic-bezier(.34,1.56,.64,1) forwards;transition:border-color .15s,box-shadow .15s,background .15s}
.q:hover{border-color:#93C5FD;box-shadow:0 6px 16px rgba(29,78,216,.12)}
.q .n{flex:0 0 28px;height:28px;border-radius:50%;background:#EFF6FF;color:#1D4ED8;font-size:.8rem;font-weight:800;display:flex;align-items:center;justify-content:center}
.q.on{background:#1D4ED8;border-color:#1D4ED8;color:#FFFFFF} .q.on .n{background:#FACC15;color:#0F172A}
@keyframes pop{from{opacity:0;transform:translateY(-50%) scale(.7)}to{opacity:1;transform:translateY(-50%) scale(1)}}
.ans{position:relative;margin:.4rem auto 0 auto;max-width:860px;background:#FFFDF6;border:2px solid #0F172A;border-radius:18px;
 padding:1rem 1.2rem 1.05rem 1.2rem;box-shadow:5px 5px 0 #FACC15;min-height:96px}
.ans::before{content:"";position:absolute;left:58px;top:-14px;width:24px;height:24px;background:#FFFDF6;border-left:2px solid #0F172A;border-top:2px solid #0F172A;transform:rotate(45deg)}
.ans b{display:block;font-size:1.02rem;margin-bottom:.35rem} .ans p{margin:0;color:#334155;line-height:1.6;font-size:.95rem}
.ans.hint p{color:#64748B} .ans.fresh{animation:fresh .35s ease}
@keyframes fresh{from{opacity:.2;transform:translateY(6px)}to{opacity:1;transform:none}}
/* Kalem karakter */
.body{transform-origin:50% 92%;animation:sway 3.2s ease-in-out infinite}
@keyframes sway{0%,100%{transform:rotate(-2deg)}50%{transform:rotate(2deg)}}
.arm{transform-origin:150px 150px;animation:scratch 1.1s ease-in-out infinite}
@keyframes scratch{0%,100%{transform:rotate(0)}50%{transform:rotate(-14deg)}}
.lid{transform-origin:center;animation:blink 4s infinite} @keyframes blink{0%,92%,100%{transform:scaleY(1)}95%{transform:scaleY(.1)}}
.qm{font-family:'Baloo 2',Georgia,serif;font-weight:800;fill:#1D4ED8;opacity:0;animation:float 3s ease-in infinite}
.qm.b{animation-delay:1s;fill:#DC2626} .qm.c{animation-delay:2s;fill:#16A34A}
@keyframes float{0%{opacity:0;transform:translateY(10px)}20%{opacity:1}100%{opacity:0;transform:translateY(-34px)}}
.happy .qm{display:none} .happy .arm{animation:none;transform:rotate(-38deg)} .happy .ex{display:block}
.ex{display:none;animation:bump .5s ease} @keyframes bump{from{transform:scale(.3)}to{transform:scale(1)}}
.eye-happy{display:none} .happy .eye-happy{display:block} .happy .eye-open{display:none}
@media (max-width:760px){
 .wrap{height:auto} .mascot{position:relative;left:auto;top:auto;transform:none;width:110px;height:140px;margin:0 auto;display:block}
 .q{position:relative !important;left:auto !important;top:auto !important;transform:none;max-width:none;width:100%;margin:.35rem 0;
    animation:none;opacity:1;font-size:.86rem;padding:.45rem .8rem .45rem .45rem;border-radius:16px}
 .ans{margin:.2rem 0 .6rem 0} .ans::before{left:22px}
}
@media (prefers-reduced-motion:reduce){.body,.arm,.lid,.qm,.q{animation:none!important;opacity:1}}
</style></head><body>
<div class="wrap" id="wrap">
 <svg class="mascot" id="mascot" viewBox="0 0 230 300" aria-hidden="true">
  <text class="qm" x="178" y="74" font-size="34">?</text><text class="qm b" x="204" y="92" font-size="26">?</text><text class="qm c" x="168" y="54" font-size="22">?</text>
  <text class="ex" x="180" y="70" font-size="44" font-weight="800" fill="#DC2626" font-family="Georgia,serif">!</text>
  <ellipse cx="108" cy="288" rx="52" ry="8" fill="#0F172A" opacity=".08"/>
  <g class="body">
   <!-- silgi ve metal halka -->
   <rect x="78" y="40" width="60" height="30" rx="12" fill="#F472B6" stroke="#0F172A" stroke-width="4"/>
   <rect x="76" y="66" width="64" height="16" fill="#CBD5E1" stroke="#0F172A" stroke-width="4"/>
   <!-- mezuniyet kepi (imza detay) -->
   <g transform="translate(6.9 17.9) scale(3.16)"><path d="M25.2 4.6v4.2q6.8 3 13.6 0V4.6z" fill="#1E3A8A" stroke="#0F172A" stroke-width="1.27" stroke-linejoin="round"/><polygon points="17,3.4 32,-2.4 47,3.4 32,9.2" fill="#1D4ED8" stroke="#0F172A" stroke-width="1.27" stroke-linejoin="round"/><path d="M32 3.4L43.5 5.6V12" stroke="#FACC15" stroke-width="1" fill="none" stroke-linecap="round"/><path d="M42 11.4h3l.6 4h-4.2z" fill="#FACC15" stroke="#0F172A" stroke-width=".8" stroke-linejoin="round"/><circle cx="32" cy="3.4" r="1.3" fill="#FACC15" stroke="#0F172A" stroke-width=".7"/></g>
   <!-- gövde -->
   <rect x="78" y="80" width="60" height="150" fill="#FACC15" stroke="#0F172A" stroke-width="4"/>
   <rect x="98" y="80" width="20" height="150" fill="#FDE047" opacity=".7"/>
   <!-- ağaç kısmı ve uç -->
   <polygon points="78,230 138,230 108,282" fill="#FDE7B0" stroke="#0F172A" stroke-width="4" stroke-linejoin="round"/>
   <polygon points="100,268 116,268 108,282" fill="#0F172A"/>
   <!-- yüz -->
   <g class="eye-open"><g class="lid"><circle cx="96" cy="118" r="8" fill="#FFFFFF" stroke="#0F172A" stroke-width="3"/><circle cx="98" cy="116" r="3.6" fill="#0F172A"/></g>
    <g class="lid"><circle cx="122" cy="118" r="8" fill="#FFFFFF" stroke="#0F172A" stroke-width="3"/><circle cx="124" cy="116" r="3.6" fill="#0F172A"/></g></g>
   <g class="eye-happy"><path d="M88 120q8-10 16 0M114 120q8-10 16 0" stroke="#0F172A" stroke-width="3.5" fill="none" stroke-linecap="round"/></g>
   <path d="M88 104l14-4M116 100l14 3" stroke="#0F172A" stroke-width="3.5" stroke-linecap="round"/>
   <circle cx="88" cy="134" r="5" fill="#FB7185" opacity=".55"/><circle cx="130" cy="134" r="5" fill="#FB7185" opacity=".55"/>
   <path id="mouth" d="M102 142q7 4 14 0" stroke="#0F172A" stroke-width="3.5" fill="none" stroke-linecap="round"/>
   <!-- kollar -->
   <path d="M80 160q-22 10-26 32" stroke="#0F172A" stroke-width="5" fill="none" stroke-linecap="round"/><circle cx="54" cy="194" r="6" fill="#FDE7B0" stroke="#0F172A" stroke-width="3"/>
   <g class="arm"><path d="M136 158q26-6 30-36" stroke="#0F172A" stroke-width="5" fill="none" stroke-linecap="round"/><circle cx="166" cy="120" r="6" fill="#FDE7B0" stroke="#0F172A" stroke-width="3"/></g>
  </g>
 </svg>
</div>
<div class="ans hint" id="ans"><b>Aklınıza takılan soruya tıklayın</b><p>Kalemimiz hemen cevaplasın.</p></div>
<script>
const FAQ = __DATA__;
const wrap = document.getElementById("wrap"), ans = document.getElementById("ans"), mascot = document.getElementById("mascot");
const esc = t => String(t).replace(/[&<>"']/g, c => ({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
const btns = FAQ.map((f, k) => {
  const b = document.createElement("button"); b.className = "q"; b.style.animationDelay = (0.08 * k) + "s";
  b.innerHTML = `<span class="n">${k + 1}</span><span>${esc(f[0])}</span>`;
  b.onclick = () => show(k); wrap.appendChild(b); return b;
});
function layout(){
  if (window.innerWidth <= 760) return;
  const H = wrap.clientHeight, W = wrap.clientWidth, n = btns.length;
  const cx = Math.max(150, W * 0.02 + 115), cy = H / 2, ry = H / 2 - 30, rx = Math.min(W * 0.36, 360);
  btns.forEach((b, k) => {   // kalemi saran yay: sorular eşit aralıklı, ortadaki en sağda
    const y = n === 1 ? cy : 34 + k * (H - 68) / (n - 1), dy = (y - cy) / (H / 2);
    b.style.left = (cx + 70 + rx * 0.62 * Math.sqrt(Math.max(0, 1 - dy * dy * 0.92))) + "px";
    b.style.top = y + "px";
  });
}
let timer = null;
function show(k){
  btns.forEach((b, j) => b.classList.toggle("on", j === k));
  // telefonda cevap, tıklanan sorunun hemen altında açılır
  if (window.innerWidth <= 760) btns[k].after(ans); else document.body.appendChild(ans);
  ans.className = "ans fresh"; void ans.offsetWidth;
  ans.innerHTML = `<b>${esc(FAQ[k][0])}</b><p>${esc(FAQ[k][1])}</p>`;
  mascot.classList.add("happy"); clearTimeout(timer);
  timer = setTimeout(() => mascot.classList.remove("happy"), 2600);
}
window.addEventListener("resize", layout); layout();
</script></body></html>"""


def faq_widget_html(items: List[Tuple[str, str]], arc_height: int = 520) -> str:
    data = json.dumps([[q, a] for q, a in items], ensure_ascii=False).replace("</", "<\\/").replace("<!--", "<\\!--")
    return FAQ_WIDGET_HTML.replace("__DATA__", data).replace("__ARC_H__", str(int(arc_height)))


STARS_CSS = """
<style>
.kp-stars { border: 1px solid #E2E8F0; border-radius: 14px; background: #FFFFFF; padding: 0.4rem 1rem 0.6rem 1rem; }
.kp-stars-row { display: flex; align-items: center; gap: 0.65rem; padding: 0.55rem 0; border-bottom: 1px solid #F1F5F9; font-size: 0.92rem; }
.kp-stars-row:last-child { border-bottom: 0; }
.kp-stars-row.me { background: #EFF6FF; border-radius: 10px; padding-left: 0.5rem; padding-right: 0.5rem; }
.kp-stars-rank { width: 24px; height: 24px; border-radius: 50%; background: #F1F5F9; color: #475569; font-size: 0.75rem; font-weight: 700;
    display: flex; align-items: center; justify-content: center; flex: 0 0 24px; }
.kp-stars-name { font-weight: 600; color: #0F172A; flex: 1; }
.kp-stars-dots { display: flex; gap: 3px; } .kp-stars-dots span { display: inline-flex; } .kp-stars-dots svg { display: block; }
.kp-stars-meta { color: #64748B; font-size: 0.84rem; white-space: nowrap; } .kp-stars-meta b { color: #C2410C; }
</style>
"""


def stars_board_html(rows: List[Dict[str, Any]], use_short: bool, me_id: Optional[int] = None, limit: int = 10) -> str:
    """Haftanın Yıldızları tablosu. use_short=True iken soyad yalnızca baş harfle yazılır."""
    medals = {1: "#F59E0B", 2: "#94A3B8", 3: "#B45309"}
    out = []
    shown = rows[:limit]
    if me_id is not None and not any(r["user_id"] == me_id for r in shown):
        shown += [r for r in rows if r["user_id"] == me_id]
    for r in shown:
        color = medals.get(r["rank"])
        rank_style = f' style="background:{color};color:#FFFFFF"' if color else ""
        dots = "".join(
            f'<span title="{html.escape(gamify.BADGES[c][0])}">{gamify.badge_icon(c, gamify.BADGES[c][2], 20)}</span>'
            for c in r["badges"] if c in gamify.BADGES
        )
        name = r["short"] if use_short else r["name"]
        star = " ⭐" if "seri_7" in r["badges"] and r["streak"] >= 7 else ""
        out.append(
            f'<div class="kp-stars-row{" me" if r["user_id"] == me_id else ""}"><span class="kp-stars-rank"{rank_style}>{r["rank"]}</span>'
            f'<span class="kp-stars-name">{html.escape(name)}{star}</span><span class="kp-stars-dots">{dots}</span>'
            f'<span class="kp-stars-meta"><b>{r["active_days"]}/7 gün</b> · {r["weekly_solved"]} soru · {r["streak"]} gün seri</span></div>'
        )
    return STARS_CSS + f'<div class="kp-stars">{"".join(out)}</div>'


# Tanıtım filmi: depoda media/ klasöründe ya da ana dizinde durabilir; hiçbiri yoksa örnek ekran gösterilir
_APP_DIR = Path(__file__).resolve().parent
LANDING_VIDEO_CANDIDATES = [_APP_DIR / "media" / "kursun_kalem_biz_kimiz.mp4", _APP_DIR / "kursun_kalem_biz_kimiz.mp4"]


@st.cache_resource(show_spinner=False, max_entries=2)
def _read_video_cached(path_str: str, size: int, mtime: float) -> bytes:
    """Boyut ve tarih anahtara dahil: dosya değişince yeni video kendiliğinden okunur."""
    return Path(path_str).read_bytes()


def _landing_video_bytes() -> Optional[bytes]:
    """Video bir kez okunur ve bellekte tutulur; GitHub'da değiştirilirse yenisi gelir."""
    for path in LANDING_VIDEO_CANDIDATES:
        try:
            if path.is_file():
                stt = path.stat()
                if stt.st_size > 100_000:
                    return _read_video_cached(str(path), stt.st_size, stt.st_mtime)
        except OSError:
            continue
    return None


def _hero_video_sound() -> None:
    """Tanıtım filminde müzik: önce sesli oynatmayı dener; tarayıcı izin vermezse
    ziyaretçinin sayfadaki ilk tıklamasında/dokunuşunda sesi kendiliğinden açar."""
    import streamlit.components.v1 as components

    components.html(
        """<script>
(function () {
  let doc; try { doc = window.parent.document; } catch (e) { return; }
  const find = () => doc.querySelector('.st-key-lp_hero_video video');
  function withSound(v) {
    v.muted = false; v.volume = 0.8;
    return v.play();
  }
  function arm() {
    const v = find();
    if (!v) { setTimeout(arm, 300); return; }
    if (v.dataset.kkSound === "1") return;
    v.dataset.kkSound = "1";
    withSound(v).catch(function () {
      // Tarayıcı sesli başlatmaya izin vermedi: sessiz oynat, ilk etkileşimde sesi aç
      v.muted = true; v.play().catch(function () {});
      const events = ["pointerdown", "touchstart", "keydown"];
      const on = function () {
        events.forEach(function (ev) { doc.removeEventListener(ev, on, true); });
        const vv = find(); if (vv) withSound(vv).catch(function () {});
      };
      events.forEach(function (ev) { doc.addEventListener(ev, on, true); });
    });
  }
  arm();
})();
</script>""",
        height=0,
    )


def _tl_para(n: Any) -> str:
    """1990 -> '1.990'"""
    return f"{int(n):,}".replace(",", ".")


def _lp_badge_grid() -> str:
    """Uygulamadaki gerçek rozetler (gamify.BADGES) vitrin kartları olarak, her biri kendi simgesiyle."""
    cards = []
    for code, (name, how, color) in gamify.BADGES.items():
        star = " star" if code == "seri_7" else ""
        cards.append(
            f'<div class="lp-badge{star}"><div class="lp-badge-ico">{gamify.badge_icon(code, color, 40)}</div>'
            f"<div><b>{html.escape(name)}</b><span>{html.escape(how)}</span></div></div>"
        )
    return f'<div class="lp lp-badges">{"".join(cards)}</div>'


def _teacher_badge_strip() -> str:
    """Tanıtım sayfası: öğretmen rozetleri (gerçek öğretmen bilgisi içermez)."""
    items = "".join(
        f'<div class="lp-tb" style="--c:{color};">{gamify.badge_icon(code, color, 46)}'
        f'<div><b>{html.escape(name)}</b><span>{html.escape(how)}</span></div></div>'
        for code, (name, how, color) in gamify.TEACHER_BADGES.items()
    )
    return (f'<div class="lp lp-tbadges"><div class="lp-tb-head"><div><span class="lp-tb-kick">ÖĞRETMENLER İÇİN</span>'
            f'<h3>Öğretmenler de Rozet Kazanır</h3></div>'
            f'<p>Miktar için değil; öğrencinin çözdüğü sorular, düzenli takip ve öğrencinin ilerlemesi için.</p></div>'
            f'{coach_of_week_html(_coach_of_week_cached(), public=True)}'
            f'<div class="lp-tb-grid">{items}</div></div>')


@st.cache_data(ttl=900, show_spinner=False)
def _coach_of_week_cached() -> Optional[Dict[str, Any]]:
    """Tanıtım sayfasında her ziyaretçide veritabanına gidilmesin (15 dakikada bir)."""
    try:
        return db.coach_of_week()
    except Exception:
        return None


def _lp_star_board() -> str:
    """Örnek 'Haftanın Yıldızları' panosu; uygulamadaki gerçek panoyla aynı çizimi kullanır, gerçek öğrenci içermez."""
    sample = [("Ayşe K.", 7, 84, 9, ["seri_3", "seri_7", "isabet_90"]), ("Sinan K.", 7, 61, 7, ["seri_3", "seri_7"]),
              ("Burak A.", 6, 112, 6, ["seri_3", "soru_100"]), ("Elif Ö.", 5, 47, 5, ["seri_3", "foto_cozum"]),
              ("Gülnur K.", 4, 58, 2, ["tekrar_10"])]
    rows = [{"user_id": -(k + 1), "name": n, "short": n, "rank": k + 1, "active_days": a, "weekly_solved": q, "streak": sk, "badges": b}
            for k, (n, a, q, sk, b) in enumerate(sample)]
    return f"""
    <div class="lp lp-shot lp-star">
        <div class="lp-shot-bar"><i></i><i></i><i></i><span>kursunkalem · 8-A Sınıfı</span></div>
        <div class="lp-star-body">
            <div class="lp-star-head"><b>Haftanın Yıldızları</b><small>Son 7 gün</small></div>
            {stars_board_html(rows, use_short=True)}
            <div class="lp-note">Örnek ekran; isimler ve rakamlar temsilidir.</div>
        </div>
    </div>
    """


# ------------------------------------------------------------------------------
# Konuşan Kalem: her sayfanın sağ altında duran, yapay zekâ destekli yardım asistanı
# ------------------------------------------------------------------------------
HELPER_NAME = "Zeki Kurşun Kalem"
HELPER_SHORT = "Zeki"
HELPER_LIMIT_GUEST = 8      # giriş yapmamış ziyaretçi: oturum başına mesaj
HELPER_LIMIT_USER = 30      # giriş yapmış kullanıcı: oturum başına mesaj
HELPER_SUGGESTIONS = {
    None: ["Bu platform ne işe yarıyor?", "Ücretli mi?", "Veli olarak ne görürüm?"],
    "ogretmen": ["Nasıl ödev veririm?", "Animasyonlu ders nasıl hazırlanır?", "Koçluk nasıl çalışıyor?"],
    "ogrenci": ["Bugün ne çalışayım?", "Seviyemi nasıl öğrenirim?", "Haftanın Yıldızı nasıl olunur?"],
    "veli": ["Çocuğumun hesabını nasıl bağlarım?", "Haftalık özette neler var?", "Koç öğretmen nedir?"],
}


def _helper_system(role: Optional[str], page: str, name: str) -> str:
    faq = "\n".join(f"- {q} {a}" for q, a in LANDING_FAQ)
    pages = ", ".join(ROLE_PAGES.get(role, [])) if role else "(giriş yapılmamış; tanıtım sayfası)"
    who = ROLE_LABELS.get(role, "ziyaretçi") if role else "ziyaretçi"
    return f"""Senin adın "{HELPER_NAME}" (kısaca {HELPER_SHORT}). Kurşun Kalem Dijital Okul'un neşeli, gülen kurşun kalem maskotu ve yardım asistanısın.
Kendini tanıtman gerekirse "Merhaba, ben Zeki Kurşun Kalem!" de.
Konuştuğun kişi: {who}{f' ({name})' if name else ''}. Şu an bulunduğu sayfa: {page}.
Bu kişinin menüsündeki sayfalar: {pages}.

Platform hakkında bildiklerin (yalnızca bunlara ve aşağıdaki özelliklere dayan, olmayan özellik uydurma):
{faq}
- Öğretmen: Soru & Redaksiyon Fabrikası'nda yapay zekâya taslak soru hazırlatır, onaylar; Sınıflarım'da sınıf açar, ödev verir,
  seviye gruplarına içerik gönderir, Haftanın Yıldızları panosunu sınıfla paylaşabilir. Animasyonlu Ders'te ders hazırlatıp paylaşır.
- Koç öğretmen: Koç Paneli'nden kendisine atanan öğrencileri haftalık takip eder ve not yazar. Her pazartesi "Haftanın Koçu" seçilir.
- Öğrenci: ödevleri Öğrenci Portalı'nda çözer, Fotoğrafla Çöz ile soru fotoğrafı yükler, Öğretmenim Bilir ile gerçek öğretmene sorar,
  Seviyem'de konu seviyesini görür, her gün çalışarak seri yapar ve rozet kazanır; 7 gün üst üste çalışan Haftanın Yıldızı olur.
- Veli: Veli Takip Paneli'nde çocuğunun çalışmasını, seviyelerini ve koç notlarını görür.
- Destek e-postası: {SUPPORT_EMAIL}

Kurallar:
- Her zaman Türkçe, sıcak, samimi ve kısa yaz (en fazla 5-6 cümle ya da kısa bir madde listesi). Ara sıra tek bir emoji kullanabilirsin.
- Kullanıcıyı ilgili sayfaya yönlendir ("Soldaki menüden Sınıflarım'a gir" gibi). Bilmediğin bir şeyi uydurma; emin değilsen destek e-postasını öner.
- Fiyat, tarih ya da rakam uydurma; yalnızca yukarıdaki bilgileri kullan.
- Öğrenci ders sorusu sorarsa cevabı doğrudan verme: ipucu ver, adım adım düşündür, konuyu kısaca anlat. Ödev ve sınav sorularını çözüp verme.
- Öğrencilerin çoğu çocuk: yaşına uygun konuş, kişisel bilgi (adres, telefon, şifre) isteme ve paylaşmasını da isteme.
- Şifre veya hesap bilgisi istenirse: asla sorma, "Şifremi unuttum" bağlantısını öner.
- Kullanıcı üzgün, korkmuş ya da kendine zarar verme düşüncesinden söz ederse: nazikçe dinle, güvendiği bir yetişkinle
  (öğretmeni, ailesi, okul rehber öğretmeni) konuşmasını öner; acil durumda 112'yi aramasını söyle.
- Platformla ya da dersle ilgisi olmayan, uygunsuz isteklere kibarca girme ve konuyu derslere/platforma getir.
- Yapay zekâ olduğunu sorarlarsa dürüstçe söyle: "Ben yapay zekâ destekli bir asistanım, hata yapabilirim."
"""


def _helper_reply(question: str, history: List[Dict[str, str]], role: Optional[str], page: str, name: str) -> str:
    convo = "\n".join(f"{'Kullanıcı' if m['role'] == 'user' else HELPER_NAME}: {m['text']}" for m in history[-8:])
    prompt = (f"Önceki konuşma:\n{convo}\n\n" if convo else "") + f"Kullanıcının yeni mesajı: {question}\n\n{HELPER_NAME} olarak cevap ver:"
    return call_gemini_text(prompt, _helper_system(role, page, name))


HELPER_CSS = """
.st-key-kk_helper { position: fixed !important; right: 22px; bottom: 22px; z-index: 999990; width: auto !important; }
.st-key-kk_helper [data-testid="stPopover"] > div > button, .st-key-kk_helper [data-testid="stPopoverButton"] {
    position: relative; min-height: 62px !important; padding: 0.55rem 1.1rem 0.55rem 74px !important; border-radius: 999px !important;
    background: #FFFFFF !important; color: #0F172A !important; border: 2px solid #0F172A !important;
    box-shadow: 0 14px 30px -10px rgba(15, 23, 42, 0.45) !important; font-weight: 700 !important;
    animation: kkHelperIn .6s cubic-bezier(.2,.8,.2,1) 1.2s both; }
.st-key-kk_helper [data-testid="stPopover"] > div > button::before, .st-key-kk_helper [data-testid="stPopoverButton"]::before {
    content: ""; position: absolute; left: -6px; top: 50%; width: 70px; height: 70px; transform: translateY(-50%);
    background: url("__LOGO__") center / contain no-repeat; animation: kkHelperWave 2.6s ease-in-out 2s infinite; }
.st-key-kk_helper [data-testid="stPopover"] > div > button p, .st-key-kk_helper [data-testid="stPopoverButton"] p { font-size: 1rem !important; }
.st-key-kk_helper [data-testid="stPopover"] > div > button:hover, .st-key-kk_helper [data-testid="stPopoverButton"]:hover {
    border-color: #1D4ED8 !important; color: #1D4ED8 !important; transform: translateY(-2px); }
@keyframes kkHelperIn { from { opacity: 0; transform: translateY(30px) scale(.9); } to { opacity: 1; transform: none; } }
@keyframes kkHelperWave { 0%, 70%, 100% { transform: translateY(-50%) rotate(0); } 78% { transform: translateY(-50%) rotate(-10deg); }
    86% { transform: translateY(-50%) rotate(8deg); } 94% { transform: translateY(-50%) rotate(-4deg); } }
[data-testid="stPopoverBody"]:has(.kk-helper-head) { width: min(400px, 92vw) !important; max-height: 72vh; }
.kk-helper-head { display: flex; align-items: center; gap: 0.7rem; margin-bottom: 0.4rem; }
.kk-helper-head img { width: 46px; height: 46px; }
.kk-helper-head b { display: block; font-size: 1.05rem; color: #0F172A; } .kk-helper-head span { font-size: 0.82rem; color: #64748B; }
.kk-helper-note { font-size: 0.72rem; color: #94A3B8; margin-top: 0.3rem; }
@media (max-width: 640px) {
  .st-key-kk_helper { right: 12px; bottom: 12px; }
  .st-key-kk_helper [data-testid="stPopover"] > div > button, .st-key-kk_helper [data-testid="stPopoverButton"] {
      min-height: 60px !important; width: 60px !important; min-width: 60px !important; padding: 0 !important; }
  .st-key-kk_helper [data-testid="stPopover"] > div > button p, .st-key-kk_helper [data-testid="stPopoverButton"] p,
  .st-key-kk_helper [data-testid="stPopoverButton"] [data-testid="stIconMaterial"] { display: none !important; }
  .st-key-kk_helper [data-testid="stPopover"] > div > button::before, .st-key-kk_helper [data-testid="stPopoverButton"]::before {
      width: 54px; height: 54px; left: 1px; }
}
"""


def render_pencil_helper(user: Optional[Dict[str, Any]], page: str) -> None:
    """Sağ altta 'Yardım mı lazım?' diyen gülen kalem; tıklanınca yapay zekâ ile sohbet açılır."""
    role = (user or {}).get("role")
    name = str((user or {}).get("name") or "").split(" ")[0]
    limit = HELPER_LIMIT_USER if user else HELPER_LIMIT_GUEST
    msgs: List[Dict[str, str]] = st.session_state.setdefault("kk_helper_msgs", [])
    used = int(st.session_state.get("kk_helper_used", 0))
    st.markdown(f"<style>{HELPER_CSS.replace('__LOGO__', LOGO_DATA_URI)}</style>", unsafe_allow_html=True)
    avatar = LOGO_PNG_BYTES or "✏️"
    with st.container(key="kk_helper"):
        with st.popover("Yardım mı lazım?"):
            greet = f"Merhaba{' ' + html.escape(name) if name else ''}! Ben {HELPER_NAME} ✏️"
            st.markdown(f'<div class="kk-helper-head"><img src="{LOGO_DATA_URI}" alt=""/><div><b>{greet}</b>'
                        f'<span>Platformla ya da derslerinle ilgili ne sorarsan yardım ederim.</span></div></div>',
                        unsafe_allow_html=True)
            pending = None
            if not msgs:
                for i, sug in enumerate(HELPER_SUGGESTIONS.get(role, HELPER_SUGGESTIONS[None])):
                    if st.button(sug, key=f"kk_sug_{i}", width="stretch"):
                        pending = sug
            chat_box = st.container()  # sohbet formun üstünde görünür; içi aşağıda, cevap geldikten sonra doldurulur
            with st.form("kk_helper_form", clear_on_submit=True, border=False):
                c_in, c_go = st.columns([5, 1.3], vertical_alignment="bottom")
                typed = c_in.text_input("Mesajın", placeholder="Bir şey sor…", label_visibility="collapsed", max_chars=500)
                sent = c_go.form_submit_button("Sor", type="primary", width="stretch")
            if sent and typed.strip():
                pending = typed.strip()
            if pending:
                if used >= limit:
                    msgs.append({"role": "user", "text": pending})
                    msgs.append({"role": "assistant", "text": "Bugünlük çok konuştuk 😊 Biraz sonra yeniden yazabilirsin. "
                                 f"Acil bir sorunda {SUPPORT_EMAIL} adresine yazabilirsin."
                                 + ("" if user else " Ücretsiz hesap açarsan daha çok sohbet edebiliriz.")})
                else:
                    history = list(msgs)
                    msgs.append({"role": "user", "text": pending})
                    with st.spinner(f"{HELPER_SHORT} düşünüyor…"):
                        try:
                            answer = _helper_reply(pending, history, role, page, name)
                            st.session_state["kk_helper_used"] = used + 1
                        except Exception:
                            answer = f"Şu an bağlanamadım, birazdan tekrar dener misin? Acilse {SUPPORT_EMAIL} adresine yazabilirsin."
                    msgs.append({"role": "assistant", "text": answer})
                st.session_state["kk_helper_msgs"] = msgs = msgs[-30:]
            with chat_box:
                for m in msgs[-12:]:
                    with st.chat_message("user" if m["role"] == "user" else "assistant",
                                         avatar=None if m["role"] == "user" else avatar):
                        st.markdown(m["text"])
            if msgs:
                if st.button("Sohbeti temizle", key="kk_helper_clear", type="tertiary"):
                    st.session_state["kk_helper_msgs"] = []
                    st.rerun()
            st.markdown('<div class="kk-helper-note">Zeki Kurşun Kalem yapay zekâ destekli bir asistandır, hata yapabilir. '
                        "Kişisel bilgilerini (şifre, adres, telefon) paylaşma.</div>", unsafe_allow_html=True)


# ------------------------------------------------------------------------------
# Tanıtım sayfası: ücretsiz araçlar (sınav sayacı, net hesaplama, veli mini testi)
# Net kuralları: LGS'de 3 yanlış 1 doğruyu, YKS'de (TYT) 4 yanlış 1 doğruyu götürür.
# Soru sayıları son resmî sınavlara göre; MEB/ÖSYM 2027 kılavuzunda değişirse burada güncellenir.
# ------------------------------------------------------------------------------
NET_EXAMS: Dict[str, Dict[str, Any]] = {
    "LGS": {"penalty": 3, "tests": [("Türkçe", 20), ("Matematik", 20), ("Fen Bilimleri", 20),
                                     ("T.C. İnkılap Tarihi", 10), ("Din Kültürü", 10), ("Yabancı Dil", 10)]},
    "TYT": {"penalty": 4, "tests": [("Türkçe", 40), ("Temel Matematik", 40), ("Sosyal Bilimler", 20), ("Fen Bilimleri", 20)]},
}
PARENT_QUIZ = [
    "Çocuğunuzun bu hafta kaç gün ders çalıştığını biliyor musunuz?",
    "En çok zorlandığı konuyu söyleyebilir misiniz?",
    "Son deneme ya da yazılısındaki sonucunu (net ya da puan) biliyor musunuz?",
    "Hangi derste güçlü olduğunu ve neden güçlü olduğunu biliyor musunuz?",
    "Öğretmeninin onun hakkındaki son görüşünü biliyor musunuz?",
]
PARENT_QUIZ_OPTS = {"Evet": 2, "Kısmen": 1, "Hayır": 0}


def _tr_date(d: datetime) -> str:
    months = ["Ocak", "Şubat", "Mart", "Nisan", "Mayıs", "Haziran", "Temmuz", "Ağustos", "Eylül", "Ekim", "Kasım", "Aralık"]
    days = ["Pazartesi", "Salı", "Çarşamba", "Perşembe", "Cuma", "Cumartesi", "Pazar"]
    return f"{d.day} {months[d.month - 1]} {d.year} {days[d.weekday()]}"


def _lp_countdown_html() -> str:
    cards = []
    for label, target, sub in (("LGS", LGS_TARGET, "Liselere Geçiş Sınavı"), ("YKS · TYT", YKS_TARGET, "Üniversite Sınavı, 1. oturum")):
        d, h, _m, _s = format_countdown(target)
        cards.append(f'<div class="lp-cd"><small>{label}</small><b>{d}</b><span>gün {h} saat kaldı</span>'
                     f'<em>{sub} · {_tr_date(target)}</em></div>')
    return f'<div class="lp-cd-row">{"".join(cards)}</div>'


def _tr_num(x: float) -> str:
    return f"{x:.2f}".replace(".", ",")


def _lp_net_tool() -> None:
    exam = st.radio("Sınav", list(NET_EXAMS), horizontal=True, key="lp_net_exam", label_visibility="collapsed")
    cfg = NET_EXAMS[exam]
    with st.form(f"lp_net_form_{exam}", border=False):
        vals = []
        for row in range(0, len(cfg["tests"]), 2):
            cols = st.columns(2, gap="large")
            for j, (name, n_q) in enumerate(cfg["tests"][row:row + 2]):
                with cols[j]:
                    st.markdown(f"**{name}** <span style='color:#64748B;font-size:.85rem'>({n_q} soru)</span>", unsafe_allow_html=True)
                    a, b = st.columns(2)
                    dg = a.number_input("Doğru", 0, n_q, 0, key=f"lp_net_{exam}_{name}_d")
                    yn = b.number_input("Yanlış", 0, n_q, 0, key=f"lp_net_{exam}_{name}_y")
                    vals.append((name, n_q, int(dg), int(yn)))
        go = st.form_submit_button("Netimi Hesapla", type="primary")
    if go:
        bad = [n for n, q, dg, yn in vals if dg + yn > q]
        if bad:
            st.error(f"{', '.join(bad)}: doğru ve yanlışın toplamı soru sayısını geçemez.")
            return
        rows, total = [], 0.0
        for name, n_q, dg, yn in vals:
            net = dg - yn / cfg["penalty"]
            total += net
            rows.append(f"<tr><td>{html.escape(name)}</td><td>{dg}</td><td>{yn}</td><td>{n_q - dg - yn}</td><td><b>{_tr_num(net)}</b></td></tr>")
        lost = sum(yn for _n, _q, _d, yn in vals) / cfg["penalty"]
        st.markdown(
            f'<div class="lp lp-net-res"><div class="lp-net-total"><small>Toplam net</small><b>{_tr_num(total)}</b>'
            f'<span>Yanlışlar yüzünden kaybedilen: {_tr_num(lost)} net</span></div>'
            f'<table class="lp-net-tbl"><tr><th>Ders</th><th>D</th><th>Y</th><th>B</th><th>Net</th></tr>{"".join(rows)}</table></div>',
            unsafe_allow_html=True)
        st.caption(f"{exam}'de {cfg['penalty']} yanlış 1 doğruyu götürür; boş bırakılan soru neti düşürmez. Puan, "
                   f"{'MEB' if exam == 'LGS' else 'ÖSYM'}'nin standart puan hesabıyla belirlendiği için burada yalnızca net hesaplanır.")


def _lp_parent_quiz() -> None:
    with st.form("lp_parent_quiz", border=False):
        answers = [st.radio(f"{i + 1}. {q}", list(PARENT_QUIZ_OPTS), index=None, horizontal=True, key=f"lp_pq_{i}")
                   for i, q in enumerate(PARENT_QUIZ)]
        go = st.form_submit_button("Sonucumu Göster", type="primary")
    if go:
        if any(a is None for a in answers):
            st.warning("Lütfen beş soruyu da cevaplayın.")
            return
        score = sum(PARENT_QUIZ_OPTS[a] for a in answers)
        if score >= 8:
            head, text = "Çocuğunuzu Çok İyi Tanıyorsunuz 👏", "Takibiniz güçlü. Haftalık özet ile bunu her hafta zahmetsizce sürdürebilirsiniz."
        elif score >= 5:
            head, text = "Fena Değil, Ama Boşluklar Var", ("Bazı şeyleri biliyorsunuz, bazılarını tahmin ediyorsunuz. Hangi konuda zorlandığını "
                                                          "ve kaç gün çalıştığını görmek, doğru zamanda destek olmanızı sağlar.")
        else:
            head, text = "Pek Çok Şey Karnede Ortaya Çıkıyor", ("Bu çok yaygın; çoğu veli durumu ancak sınav sonucunda öğrenir. "
                                                               "Çalışma günlerini ve zorlandığı konuları haftalık görmek her şeyi değiştirir.")
        st.markdown(f'<div class="lp lp-quiz-res"><b>{score} / 10 · {head}</b><p>{text}</p></div>', unsafe_allow_html=True)
        if st.button("Ücretsiz Veli Hesabı Açın", key="lp_pq_register", type="primary"):
            st.session_state["reg_role_pending"] = db.ROLE_LABELS["veli"]
            st.session_state["lp_auth_mode"] = "register"
            st.rerun()


def _notify_team_lead(name: str, phone: str, who: str, note: str) -> None:
    """Yeni arama talebini destek adresine e-postayla bildirir (SMTP ayarlıysa; değilse sessizce geçer)."""
    try:
        cfg = _smtp_cfg()
        if reports.smtp_ready(cfg) and SUPPORT_EMAIL:
            reports.send_email(cfg, SUPPORT_EMAIL, f"Yeni arama talebi: {name} ({who})",
                               f"Ad: {name}\nTelefon: {phone}\nKim: {who}\nNot: {note or '-'}\n\nKayıtlar sayfasından takip edebilirsiniz.")
    except Exception:
        pass


def render_lp_contact() -> None:
    """'Sizi Arayalım' bölümü: form + (numara girilmişse) WhatsApp ve telefon düğmeleri."""
    st.markdown(
        f'<div class="lp lp-section lp-center" id="iletisim"><img class="lp-mascot wave" src="{MASCOT_DATA_URI}" alt=""/><div class="lp-kicker">Bize Ulaşın</div>'
        '<h2 class="lp-h2">Sorularınız mı Var? Sizi Arayalım.</h2>'
        '<p class="lp-sub">Numaranızı bırakın, eğitim danışmanımız size dönsün. Ya da hemen WhatsApp\'tan yazın.</p></div>',
        unsafe_allow_html=True)
    with st.container(key="lp_contact"):
        c_form, c_quick = st.columns([1.5, 1], gap="large")
        with c_form:
            if st.session_state.get("lp_lead_sent"):
                st.success("Talebiniz bize ulaştı. En kısa sürede sizi arayacağız. Teşekkür ederiz!")
            else:
                with st.form("lp_lead_form", border=False):
                    f1, f2 = st.columns(2)
                    l_name = f1.text_input("Adınız Soyadınız", max_chars=80)
                    l_phone = f2.text_input("Cep Telefonunuz", placeholder="05xx xxx xx xx", max_chars=20)
                    l_who = st.radio("Siz kimsiniz?", db.LEAD_WHO, horizontal=True)
                    l_note = st.text_input("Notunuz (isteğe bağlı)", placeholder="Örn: 8. sınıf, LGS hazırlığı için bilgi almak istiyorum.",
                                           max_chars=300)
                    l_ok = st.checkbox("Bu numaradan aranmayı kabul ediyorum; KVKK Aydınlatma Metni'ni okudum.")
                    l_go = st.form_submit_button("Beni Arayın", type="primary", width="stretch")
                if l_go:
                    if not l_ok:
                        st.error("Sizi arayabilmemiz için onay kutusunu işaretleyin.")
                    else:
                        try:
                            db.save_lead(l_name, l_phone, l_who, l_note)
                            _notify_team_lead(l_name.strip(), db.normalize_tr_phone(l_phone), l_who, l_note)
                            st.session_state["lp_lead_sent"] = True
                            st.rerun()
                        except ValueError as exc:
                            st.error(str(exc))
                        except Exception:
                            st.error("Talebiniz şu an kaydedilemedi. Lütfen birazdan tekrar deneyin ya da bize WhatsApp'tan yazın.")
        with c_quick:
            wa = _whatsapp_link()
            quick = []
            if wa:
                quick.append(f'<a class="lp-qc lp-qc-wa" href="{html.escape(wa)}" target="_blank" rel="noopener">'
                             f'<i>💬</i><span><b>WhatsApp\'tan Yazın</b><small>{html.escape(SUPPORT_PHONE)}</small></span></a>')
            if SUPPORT_PHONE:
                tel = "".join(ch for ch in SUPPORT_PHONE if ch.isdigit() or ch == "+")
                quick.append(f'<a class="lp-qc" href="tel:{tel}"><i>📞</i><span><b>Bizi Arayın</b>'
                             f'<small>{html.escape(SUPPORT_PHONE)}</small></span></a>')
            if SUPPORT_EMAIL:
                quick.append(f'<a class="lp-qc" href="mailto:{SUPPORT_EMAIL}"><i>✉️</i><span><b>E-posta Gönderin</b>'
                             f'<small>{SUPPORT_EMAIL}</small></span></a>')
            st.markdown(f'<div class="lp lp-quick">{"".join(quick)}</div>', unsafe_allow_html=True)


def render_landing() -> None:
    st.markdown(
        '<style>[data-testid="stSidebar"], [data-testid="stSidebarCollapsedControl"] {display:none;}'
        + LANDING_CSS + "</style>",
        unsafe_allow_html=True,
    )
    demo_link = _demo_mailto()
    if st.session_state.get("lp_theme") == "gece":
        st.markdown(f"<style>{UI_THEME_CSS_LANDING}</style>", unsafe_allow_html=True)
    brand_delay = st.session_state.setdefault("_lp_brand_delay", "0.25s")

    # ---------- Üst menü ----------
    with st.container(key="lp_navbar"):
        nv_l, nv_t, nv_r1, nv_r2 = st.columns([6.2, 0.38, 0.95, 1.35], vertical_alignment="center", gap="small")
        with nv_l:
            st.markdown(
                f"""
                <div class="lp lp-nav">
                    <div class="lp-brand" style="--lp-d:{brand_delay};"><img src="{LOGO_DATA_URI}" alt=""/>
                        <span class="lp-brand-word"><span class="lp-brand-text">Kurşun Kalem Dijital Okul</span>{LP_PENCIL_SVG}</span></div>
                    <div class="lp-nav-links">
                        <a href="#ders">Animasyonlu Ders <span class="lp-new">Yeni</span></a>
                        <a href="#nasil-calisir">Nasıl Çalışır?</a>
                        <a href="#veliler">Veliler İçin</a>
                        <a href="#fiyatlar">Fiyatlar</a>
                        <a class="lp-nav-opt" href="#sss">Sık Sorulanlar</a>
                    </div>
                </div>
                """,
                unsafe_allow_html=True,
            )
        with nv_t:
            is_night = st.session_state.get("lp_theme") == "gece"
            if st.button(":material/light_mode:" if is_night else ":material/dark_mode:", key="lp_theme_toggle",
                         help="Açık temaya geç" if is_night else "Gece moduna geç", width="stretch"):
                st.session_state["lp_theme"] = "acik" if is_night else "gece"
                st.rerun()
        with nv_r1:
            if st.button("Giriş Yap", key="lp_nav_login", width="stretch"):
                st.session_state["lp_auth_mode"] = "login"
        with nv_r2:
            if st.button("Ücretsiz Deneyin", key="lp_nav_trial", type="primary", width="stretch"):
                _start_teacher_trial()

    # ---------- Üst bölüm ----------
    hero_l, hero_r = st.columns([1.0, 1.3], gap="large", vertical_alignment="center")
    with hero_l:
        st.markdown(
            """
            <div class="lp">
                <a class="lp-announce" href="#ders"><b>Yeni</b> Animasyonlu Ders Yayında: Kalemle Yazılır, Sesle Anlatılır →</a>
                <span class="lp-eyebrow">Yapay Zekâ Destekli Eğitim Platformu</span>
                <h1 class="lp-hero-title">Soru Hazırlayın, Ödev Verin, <em class="lp-hl">Veliye Rapor Gönderin.</em></h1>
                <p class="lp-lead">
                    Yapay zekâ kazanıma uygun soruları taslak olarak hazırlar; siz kontrol edip onaylarsınız.
                    Sonuçlar kazanım bazında raporlanır, veliler haftalık özeti sizin imzanızla alır.
                </p>
            </div>
            """,
            unsafe_allow_html=True,
        )
        if LANDING_STATS:
            st.markdown(landing_stats_html(), unsafe_allow_html=True)
        b1, b2, _sp = st.columns([1.1, 1.1, 0.5])
        with b1:
            if st.button("Ücretsiz Deneyin", key="landing_teacher", type="primary", width="stretch"):
                _start_teacher_trial()
        with b2:
            if demo_link:
                st.link_button("Kurumum İçin Demo İste", demo_link, width="stretch")
        st.markdown(
            '<div class="lp lp-trustline"><span>Kart bilgisi gerekmez</span><span>Kurulum yok</span>'
            "<span>5–12. sınıf, LGS ve YKS</span></div>"
            '<div class="lp lp-who"><small>Siz kimsiniz?</small>'
            '<a href="#veliler" class="w-veli"><i>👪</i>Veliyim</a>'
            '<a href="#nasil-calisir" class="w-ogr"><i>🍎</i>Öğretmenim</a>'
            '<a href="#rozetler" class="w-std"><i>🎒</i>Öğrenciyim</a>'
            '<a href="#iletisim" class="w-kurum"><i>🏫</i>Kurumum</a></div>',
            unsafe_allow_html=True,
        )
    with hero_r:
        hero_video = _landing_video_bytes()
        if hero_video:
            # Tarayıcılar sesli videoyu kendiliğinden oynatmaz: sessiz ve döngüde başlar, ziyaretçi sesi açabilir
            with st.container(key="lp_hero_video"):
                try:
                    st.video(hero_video, format="video/mp4", autoplay=True, muted=True, loop=True)
                except TypeError:  # eski Streamlit: otomatik oynatma seçenekleri yok
                    st.video(hero_video, format="video/mp4")
            _hero_video_sound()
        else:
            st.markdown(_lp_app_window(), unsafe_allow_html=True)

    # ---------- Rakam şeridi (yalnızca gerçek bilgiler) ----------
    st.markdown(
        f'<div class="lp lp-proof">'
        f'<div><b>{globals().get("TEACHER_COUNT", 50)}</b><span>Kişilik Öğretmen Kadrosu</span></div>'
        f'<div><b>✓</b><span>Öğretmen Onaylı Sorular</span></div>'
        f'<div><b>7/24</b><span>Zeki Kurşun Kalem Asistan</span></div>'
        f'<div><b>Her Hafta</b><span>Veliye Gelişim Özeti</span></div></div>',
        unsafe_allow_html=True,
    )

    # ---------- Yeni: Animasyonlu ders (canlı demo) ----------
    st.markdown(
        """
        <div class="lp lp-section lp-center" id="ders">
            <div class="lp-kicker"><span class="lp-new">Yeni</span> Animasyonlu Ders</div>
            <h2 class="lp-h2">Konu Kalemle Yazılsın, Sesli Anlatılsın, Soruyla Bitsin.</h2>
            <p class="lp-sub">Kazanımı seçin; yapay zekâ konuyu sahne sahne bir derse çevirsin. Aşağıdaki ders gerçek oynatıcıdır:
            <b>Oynat</b>'a basın ve izleyin.</p>
        </div>
        """,
        unsafe_allow_html=True,
    )
    dm_l, dm_r = st.columns([1.45, 1], gap="large", vertical_alignment="center")
    with dm_l:
        render_lesson_player(SAMPLE_LESSON, stage_height=300)
    with dm_r:
        st.markdown(
            """
            <div class="lp lp-why">
                <div><span class="lp-why-ico">✏️</span><div><b>Adım Adım, Kalemle Yazılır</b>
                    <p>Her satır tahtaya yazılır gibi belirir; öğrenci çözümün nereden nereye gittiğini görür.</p></div></div>
                <div><span class="lp-why-ico">🔊</span><div><b>Sesli Anlatım ve Altyazı</b>
                    <p>Anlatım Türkçe seslendirilir; sessiz ortamda altyazıyla izlenir. Hız ayarlanabilir.</p></div></div>
                <div><span class="lp-why-ico">🎯</span><div><b>Sonunda Mini Soru</b>
                    <p>Çeldiricileri gerçek öğrenci hatalarından gelen bir soru; cevabın hemen açıklaması.</p></div></div>
                <div><span class="lp-why-ico">✅</span><div><b>Öğretmen Onaylı Paylaşım</b>
                    <p>Öğretmen dersi izler, düzeltir, onaylar ve sınıfıyla paylaşır. Kendi videolarını da aynı yere ekler.</p></div></div>
            </div>
            """,
            unsafe_allow_html=True,
        )
        dl1, dl2 = st.columns(2)
        with dl1:
            if st.button("Öğrenci olarak dene", key="lp_lesson_student", type="primary", width="stretch"):
                _start_lesson_trial("ogrenci")
        with dl2:
            if st.button("Öğretmen olarak dene", key="lp_lesson_teacher", width="stretch"):
                _start_lesson_trial("ogretmen")
    st.markdown(
        '<div class="lp lp-badge-foot">5–12. sınıf, tüm kazanımlar · Video indirmeye gerek yok, ders sayfada oynar · '
        "Yapay zekâ hata yapabilir; öğretmen onaylı dersler ayrıca işaretlenir.</div>",
        unsafe_allow_html=True,
    )

    # ---------- Soru onayı ----------
    st.markdown('<div class="lp-section"></div>', unsafe_allow_html=True)
    qa_l, qa_r = st.columns([1.1, 1.0], gap="large", vertical_alignment="center")
    with qa_l:
        st.markdown(
            """
            <div class="lp lp-q">
                <div class="lp-q-top"><span class="lp-q-tag">Taslak · onay bekliyor</span>
                    <span class="lp-q-meta">8. Sınıf · Matematik · Üslü ifadeler</span></div>
                <div class="lp-q-stem">2<sup>5</sup> · 2<sup>-3</sup> işleminin sonucu aşağıdakilerden hangisidir?</div>
                <div class="lp-q-opt"><b>A</b>2</div>
                <div class="lp-q-opt ok"><b>B</b>4</div>
                <div class="lp-q-opt"><b>C</b>8</div>
                <div class="lp-q-opt"><b>D</b>16</div>
                <div class="lp-q-actions"><span class="p">Kaydet ve onayla</span><span>Düzenle</span><span>Sil</span></div>
            </div>
            """,
            unsafe_allow_html=True,
        )
    with qa_r:
        st.markdown(
            """
            <div class="lp">
                <div class="lp-kicker" id="nasil-calisir">Nasıl Çalışır?</div>
                <h2 class="lp-h2">Yapay Zekâ Hazırlar, Son Söz Sizindir.</h2>
                <ul class="lp-checks">
                    <li><b>Üretin:</b> sınıf, branş ve kazanımı seçin; yapay zekâ taslak soruları hazırlar.</li>
                    <li><b>Onaylayın:</b> okuyup düzeltin; öğrenciye yalnızca onayladığınız soru gider.</li>
                    <li><b>Ödev verin:</b> sonuçlar kazanım bazında size, haftalık özet veliye gelir.</li>
                </ul>
            </div>
            """,
            unsafe_allow_html=True,
        )

    # ---------- Veliler için ----------
    st.markdown(
        """
        <div class="lp lp-section lp-center" id="veliler">
            <div class="lp-kicker">Veliler İçin</div>
            <h2 class="lp-h2">Çocuğunuzun Nerede Zorlandığını Haftalık Görün</h2>
            <p class="lp-sub">Not ortalaması değil, kazanım kazanım tablo: hangi konuyu oturttu, hangisinde desteğe ihtiyacı var.</p>
            <div class="lp-parent">
                <div><h3>1 · Çocuğunuzu Bağlayın</h3><p>Ücretsiz veli hesabı açın. Çocuğunuzun Profil sayfasındaki 6 haneli bağlantı kodunu girin; hesaplar eşleşir.</p></div>
                <div><h3>2 · Haftalık Özeti Alın</h3><p>Çalışma günleri, çözülen soru, doğru-yanlış dağılımı ve zayıf kazanımlar. Öğretmen kullanıyorsa özet e-posta ya da WhatsApp ile de gelir.</p></div>
                <div><h3>3 · Yalnızca Kendi Çocuğunuz</h3><p>Veli hesabı yalnızca bağlı olduğu öğrenciyi görür; sınıftaki diğer öğrencilerin bilgisi size, sizinki onlara görünmez.</p></div>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )
    _pv_l, pv_mid, _pv_r = st.columns([1.3, 1, 1.3])
    with pv_mid:
        if st.button("Ücretsiz veli hesabı aç", key="lp_parent_register", width="stretch"):
            st.session_state["reg_role_pending"] = db.ROLE_LABELS["veli"]
            st.session_state["lp_auth_mode"] = "register"

    # ---------- Bir Velinin Haftası (açıkça örnek senaryo; kimsenin ağzından konuşmaz) ----------
    st.markdown(
        '<div class="lp lp-section lp-center" id="ornek-hafta"><div class="lp-kicker">Örnek Hafta</div>'
        '<h2 class="lp-h2">Bir Velinin Haftası Nasıl Geçer?</h2>'
        '<p class="lp-sub">8. sınıftaki bir öğrencinin velisi olduğunuzu düşünün. Kurşun Kalem\'le bir hafta şöyle işler:</p>'
        '<div class="lp-week">'
        '<div class="d1"><i>Pzt</i><b>Ödev Gelir</b><p>Öğretmen “Üslü İfadeler” ödevini gönderir. Çocuğunuz akşam 20 dakikada çözer, '
        'serisini bir gün uzatır.</p></div>'
        '<div class="d2"><i>Çar</i><b>Zorlandığı Yer Görünür</b><p>Sistem negatif üslü sorularda takıldığını fark eder; '
        'konu “Temel” seviyeye işaretlenir.</p></div>'
        '<div class="d3"><i>Per</i><b>Konu Yeniden Anlatılır</b><p>Kalemle yazılan animasyonlu dersi izler. Takıldığı yerde '
        'Zeki Kurşun Kalem cevabı vermez, ipucu verir.</p></div>'
        '<div class="d4"><i>Cmt</i><b>Kısa Seviye Kontrolü</b><p>Birkaç soruluk kontrolle konudaki ilerlemesi ölçülür, '
        'öğretmen sonucu görür.</p></div>'
        '<div class="d5"><i>Paz</i><b>Size Özet Gelir</b><p>Pazar akşamı haftalık özet gelir: kaç gün çalıştı, '
        'nerede zorlandı, öğretmen ne dedi.</p></div>'
        '</div>'
        '<div class="lp-week-sum"><div class="lp-week-sum-h"><img src="' + MASCOT_DATA_URI + '" alt=""/>'
        '<div><b>Haftalık Özet</b><small>Örnek · Pazar 20:00</small></div></div>'
        '<ul><li>📅 Bu hafta <b>5 gün</b> çalıştı, serisi devam ediyor</li>'
        '<li>✅ Güçlü olduğu konu: <b>Çarpanlar ve Katlar</b></li>'
        '<li>🎯 Desteğe ihtiyacı olan konu: <b>Üslü İfadeler (negatif üs)</b></li>'
        '<li>💬 Öğretmeninin notu: <i>“Konuyu tekrar etti, gelecek hafta pekiştireceğiz.”</i></li></ul>'
        '<p class="lp-week-note">Bu bir örnek senaryodur; özetteki bilgiler çocuğunuzun gerçek çalışmasından oluşur.</p></div>'
        '</div>',
        unsafe_allow_html=True,
    )

    # ---------- Seviyeye göre öğrenme (koç kartı yalnızca paket fiyatı girilince görünür) ----------
    st.markdown(
        """
        <div class="lp lp-section lp-center" id="seviye">
            <div class="lp-kicker">Seviyeye Göre Öğrenme</div>
            <h2 class="lp-h2">Her Konuda Doğru Yerden Başlasın</h2>
            <p class="lp-sub">Seviye çocuğa değil konuya verilir: üslü ifadelerde Temel, veri analizinde İleri olabilir.
            Dersler, videolar ve ödevler o konudaki seviyesine göre gelir.</p>
        </div>
        """,
        unsafe_allow_html=True,
    )
    lv_l, lv_r = st.columns([1, 1.1], gap="large", vertical_alignment="center")
    with lv_l:
        coach_card = (
            '<div><span class="lp-why-ico">🧑‍🏫</span><div><b>Koç Öğretmen</b><p>Koçlu Takip paketinde branşına ve sınıfına uygun bir '
            'koç öğretmen her hafta sonuçlara bakar, seviyeye göre ders gönderir ve veliye de görünen bir not yazar.</p></div></div>'
            if COACH_PLAN_PRICE > 0 else ""
        )
        st.markdown(
            f"""
            <div class="lp lp-why">
                <div><span class="lp-why-ico">⏱️</span><div><b>6 Soruluk Seviye Testi</b>
                    <p>Kolaydan zora 6 soru; konudaki seviyesi Temel, Orta ya da İleri olarak belirlenir. Ödev sonuçlarıyla güncellenir.</p></div></div>
                <div><span class="lp-why-ico">🗺️</span><div><b>Kişisel Çalışma Listesi</b>
                    <p>Önce zorlandığı konular gelir; her biri için seviyesine uygun animasyonlu ders tek tıkla hazırlanır.</p></div></div>
                <div><span class="lp-why-ico">👥</span><div><b>Öğretmene Seviye Grupları</b>
                    <p>Sınıf öğretmeni her kazanımda öğrencileri üç gruba ayrılmış görür, her gruba ayrı ders ya da video gönderir.</p></div></div>
                {coach_card}</div>
            """,
            unsafe_allow_html=True,
        )
    with lv_r:
        sample_lv = [
            {"level": "temel", "outcome": "Üslü ifadeler", "branch": "Matematik", "source": "Seviye testi", "accuracy": 38.0},
            {"level": "orta", "outcome": "Kareköklü ifadeler", "branch": "Matematik", "source": "Ödevler", "accuracy": 66.5},
            {"level": "orta", "outcome": "Paragrafta anlam", "branch": "Türkçe", "source": "Seviye testi", "accuracy": 72.0},
            {"level": "ileri", "outcome": "Veri analizi", "branch": "Matematik", "source": "Seviye testi ve ödevler", "accuracy": 91.0},
        ]
        st.markdown(
            f"""
            <div class="lp lp-shot">
                <div class="lp-shot-bar"><i></i><i></i><i></i><span>kursunkalem · Seviyem</span></div>
                <div class="lp-star-body"><div class="lp-star-head"><b>Seviye Haritam</b><small>8. Sınıf</small></div>
                {level_table_html(sample_lv)}
                <div class="lp-note">Örnek ekran; konular ve rakamlar temsilidir.</div></div>
            </div>
            """,
            unsafe_allow_html=True,
        )

    # ---------- Motivasyon: rozetler ve haftanın yıldızları ----------
    st.markdown(
        """
        <div class="lp lp-section lp-center" id="rozetler">
            <div class="lp-kicker">Motivasyon</div>
            <h2 class="lp-h2">Çalışmak Oyuna Dönüşsün</h2>
            <p class="lp-sub">Her gün çalışan öğrenci seri yapar, hedeflerine ulaştıkça rozet kazanır.
            7 gün üst üste çalışan "Haftanın Yıldızı" olur.</p>
        </div>
        """,
        unsafe_allow_html=True,
    )
    bd_l, bd_r = st.columns([1.2, 1], gap="large", vertical_alignment="center")
    with bd_l:
        st.markdown(_lp_badge_grid(), unsafe_allow_html=True)
    with bd_r:
        st.markdown(_lp_star_board(), unsafe_allow_html=True)
    st.markdown(
        '<div class="lp lp-badge-foot">Öğretmen isterse panoyu sınıfıyla paylaşır; öğrenciler yalnızca kendi sınıflarını, ad ve soyadın baş harfiyle görür. '
        "Veliler, çocuklarının serisini ve rozetlerini haftalık özette takip eder.</div>" + _teacher_badge_strip(),
        unsafe_allow_html=True,
    )

    # ---------- Özellikler (gri bant) ----------
    with st.container(key="lp_band_feat"):
        st.markdown(
            """
            <div class="lp lp-section lp-center" id="ozellikler">
                <div class="lp-kicker">Özellikler</div>
                <h2 class="lp-h2">Öğretmenin İhtiyacı Olan Her Şey, Tek Yerde</h2>
                <p class="lp-sub">Öğretmen, öğrenci ve veli aynı sistemi kullanır; herkes yalnızca kendi ekranını görür.</p>
            </div>
            """,
            unsafe_allow_html=True,
        )
        for row_start in range(0, len(LANDING_FEATURES), 3):
            cols = st.columns(3, gap="medium")
            for j, (ico, f_title, f_desc, _pg) in enumerate(LANDING_FEATURES[row_start:row_start + 3]):
                idx = row_start + j
                with cols[j]:
                    with st.container(border=True, key=f"card_feat_{idx}"):
                        st.markdown(
                            f'<div class="lp"><div class="lp-feat-ico">{LP_ICONS[ico]}</div>'
                            f'<div class="lp-feat-title">{html.escape(f_title)}</div>'
                            f'<div class="lp-feat-desc">{html.escape(f_desc)}</div></div>',
                            unsafe_allow_html=True,
                        )

    # ---------- Ücretsiz araçlar ----------
    st.markdown(
        f'<div class="lp lp-section lp-center" id="araclar"><img class="lp-mascot" src="{MASCOT_DATA_URI}" alt=""/><div class="lp-kicker">Ücretsiz Araçlar</div>'
        '<h2 class="lp-h2">Hesap Yapmadan Önce Bir Deneyin</h2>'
        '<p class="lp-sub">Sınava kalan süreyi görün, netinizi hesaplayın ya da çocuğunuzu ne kadar tanıdığınızı test edin. Kayıt gerekmez.</p></div>',
        unsafe_allow_html=True)
    with st.container(key="lp_tools"):
        t_cd, t_net, t_quiz = st.tabs(["⏳ Sınava Kaç Gün Kaldı?", "🧮 Net Hesaplama", "👪 Çocuğunuzu Ne Kadar Tanıyorsunuz?"])
        with t_cd:
            st.markdown(_lp_countdown_html(), unsafe_allow_html=True)
            st.caption("Tarihler MEB ve ÖSYM'nin açıkladığı 2027 sınav takvimine göredir.")
        with t_net:
            _lp_net_tool()
        with t_quiz:
            st.caption("5 soru, yaklaşık 1 dakika. Cevaplarınız hiçbir yere kaydedilmez.")
            _lp_parent_quiz()

    # ---------- Fiyatlar ----------
    if not store_app_mode():
        st.markdown(
            """
            <div class="lp lp-section lp-center" id="fiyatlar">
                <div class="lp-kicker">Fiyatlar</div>
                <h2 class="lp-h2">Önce Ücretsiz Deneyin, Sonra Karar Verin</h2>
                <p class="lp-sub">Pilot döneminde öğretmen hesabı ücretsizdir. Kurumlar için öğrenci sayısına göre teklif hazırlıyoruz.</p>
            </div>
            """,
            unsafe_allow_html=True,
        )
        student_tiers = [t for t in SUBSCRIPTION_TIERS if t.get("segment") in ("Öğrenci", "YKS", "Bireysel", "Veli", "Aile")] or SUBSCRIPTION_TIERS
        min_student = f"{min(int(t['monthly_price']) for t in student_tiers):,}".replace(",", ".")
        pc1, pc2, pc3 = st.columns(3, gap="medium")
        with pc1:
            with st.container(border=True, key="card_price_teacher"):
                st.markdown(
                    """
                    <div class="lp">
                        <div class="lp-price-seg">Öğretmen <span class="lp-ribbon">Önerilen</span></div>
                        <div class="lp-price-name">Ücretsiz Deneme</div>
                        <div class="lp-price-val">0 ₺ <small>pilot dönemi boyunca</small></div>
                        <div class="lp-price-desc">Tek öğretmen ve sınıfları için tüm öğretmen araçları.</div>
                        <ul class="lp-price-list">
                            <li>Soru üretimi ve soru bankası</li>
                            <li>Sınırsız sınıf ve öğrenci</li>
                            <li>Kazanım raporu ve öğrenci röntgeni</li>
                            <li>Veli raporu, kitapçık ve optik form</li>
                            <li>Animasyonlu ders hazırlama ve sınıfla paylaşma</li>
                            <li>Kazanım bazlı seviye grupları</li>
                        </ul>
                    </div>
                    """,
                    unsafe_allow_html=True,
                )
                if st.button("Ücretsiz denemeyi başlat", key="lp_price_teacher", type="primary", width="stretch"):
                    _start_teacher_trial()
        with pc2:
            with st.container(border=True, key="card_price_org"):
                st.markdown(
                    """
                    <div class="lp">
                        <div class="lp-price-seg">Etüt Merkezi ve Okul</div>
                        <div class="lp-price-name">Kurum</div>
                        <div class="lp-price-val">Teklif <small>öğrenci sayısına göre</small></div>
                        <div class="lp-price-desc">Birden çok öğretmen ve şube için ortak kullanım.</div>
                        <ul class="lp-price-list">
                            <li>Öğretmen paketindeki her şey</li>
                            <li>Kurum adıyla veli raporları</li>
                            <li>Toplu öğrenci hesabı açma</li>
                            <li>Kuruluma ve eğitime destek</li>
                        </ul>
                    </div>
                    """,
                    unsafe_allow_html=True,
                )
                if demo_link:
                    st.link_button("Teklif ve demo iste", demo_link, width="stretch")
        with pc3:
            with st.container(border=True, key="card_price_student"):
                st.markdown(
                    f"""
                    <div class="lp">
                        <div class="lp-price-seg">Öğrenci ve Veli</div>
                        <div class="lp-price-name">Bireysel</div>
                        <div class="lp-price-val">{min_student} ₺ <small>/ ay'dan başlayan</small></div>
                        <div class="lp-price-desc">Öğretmeni sistemi kullanmayan öğrenciler için.</div>
                        <ul class="lp-price-list">
                            <li>Öğretmenim Bilir: ilk {HELP_FREE_TRIAL} soru ücretsiz</li>
                            <li>Animasyonlu ders anlatımı</li>
                            <li>Konu konu seviye haritası</li>
                            <li>Fotoğrafla soru çözümü</li>
                            <li>Mini deneme ve hata defteri</li>
                            <li>Haftalık çalışma planı</li>
                        </ul>
                    </div>
                    """,
                    unsafe_allow_html=True,
                )
                if st.button("Paketleri incele", key="lp_price_student", width="stretch"):
                    st.session_state["post_login_page"] = ["Paketler & Abonelik Vitrini"]
                    st.session_state["post_login_title"] = "Paketler"
                    st.session_state["lp_auth_mode"] = "register"

        # Bireysel paketlerin tamamı: veli ödeme yapmadan önce tüm fiyatları görebilsin
        _tl, tier_mid, _tr = st.columns([0.6, 4, 0.6])
        with tier_mid:
            with st.expander("Öğrenci ve veli paketlerinin tüm fiyatları", icon=":material/sell:"):
                # Her paket tıklanabilir: ?paket=<id> ile sayfa yenilenir, kayıt/giriş penceresi açılır,
                # girişten sonra paket çantaya eklenip ödeme sayfasına gidilir.
                tier_rows = "".join(
                    f'<tr><td><a class="lp-tier-link" href="?paket={html.escape(t["id"])}" target="_self">'
                    f'<b>{html.escape(t["name"])}</b><br><small>{html.escape(t.get("desc", ""))}</small></a></td>'
                    f'<td>{html.escape(t.get("segment", ""))}</td>'
                    f'<td class="p">{_tl_para(t["monthly_price"])} ₺ / ay</td>'
                    f'<td class="go"><a class="lp-tier-btn" href="?paket={html.escape(t["id"])}" target="_self">Seç →</a></td></tr>'
                    for t in student_tiers
                )
                pack_rows = "".join(
                    f'<tr><td><a class="lp-tier-link" href="?paket={html.escape(pk["id"])}" target="_self">'
                    f'<b>Öğretmenim Bilir · {html.escape(pk["name"])}</b><br><small>{html.escape(pk.get("note", ""))}; '
                    f'bir kez alınır, abonelik değildir</small></a></td><td>Kredi</td>'
                    f'<td class="p">{_tl_para(pk["price"])} ₺</td>'
                    f'<td class="go"><a class="lp-tier-btn" href="?paket={html.escape(pk["id"])}" target="_self">Seç →</a></td></tr>'
                    for pk in HELP_PACKS
                )
                st.markdown(
                    f'<div class="lp"><table class="lp-tiers"><tr><th>Paket</th><th>Tür</th><th>Fiyat (KDV dahil)</th><th></th></tr>'
                    f"{tier_rows}{pack_rows}</table></div>",
                    unsafe_allow_html=True,
                )
                st.caption(
                    f"Öğretmenim Bilir'de ilk {HELP_FREE_TRIAL} soru ücretsizdir. Satın alma tarihinden itibaren 14 gün içinde, "
                    "paketin kotası hiç kullanılmadıysa bedelin tamamı iade edilir; ayrıntılar İptal ve İade Koşulları'nda."
                )
                if INSTALLMENT_NOTE:
                    st.markdown(f'<div class="lp lp-installment">💳 {html.escape(INSTALLMENT_NOTE)}</div>', unsafe_allow_html=True)

    # ---------- Ekip (LANDING_TEAM doldurulunca görünür) ----------
    if LANDING_TEAM:
        def _avatar(m: Dict[str, str], i: int) -> str:
            foto = str(m.get("foto") or "").strip()
            if foto.startswith("https://"):
                return f'<img class="lp-av" src="{html.escape(foto)}" alt=""/>'
            ini = "".join(w[0] for w in str(m.get("ad", "?")).split()[:2]).upper()
            return f'<span class="lp-av c{i % 4}">{html.escape(ini)}</span>'
        team_cards = "".join(
            f'<div>{_avatar(m, i)}<b>{html.escape(m.get("ad", ""))}</b><span>{html.escape(m.get("brans", ""))}</span>'
            f'<p>{html.escape(m.get("deneyim", ""))}</p></div>'
            for i, m in enumerate(LANDING_TEAM)
        )
        st.markdown(
            f'<div class="lp lp-section lp-center" id="ekip"><div class="lp-kicker">Ekibimiz</div>'
            f'<h2 class="lp-h2">Koçlarımızla Tanışın</h2>'
            f'<p class="lp-sub">Soruları onaylayan, öğrencileri haftalık takip eden gerçek öğretmenler.</p>'
            f'<div class="lp-team">{team_cards}</div></div>',
            unsafe_allow_html=True,
        )

    # ---------- Kurucu mesajı + gerçek veli yorumları (aynı kutuda sırayla döner) ----------
    # Ayar satırları dosyada silinmiş ya da eksik kalmışsa sayfa çökmesin: varsayılanlar kullanılır
    _f_msg = str(globals().get("FOUNDER_MESSAGE", "") or "")
    _f_name = str(globals().get("FOUNDER_NAME", "Kurşun Kalem Dijital Ofis") or "Kurşun Kalem Dijital Ofis")
    _f_title = str(globals().get("FOUNDER_TITLE", "Kurucu") or "Kurucu")
    _voices = [t for t in (globals().get("TEACHER_VOICES") or []) if str(t.get("metin", "")).strip()]
    _testis = [t for t in (globals().get("LANDING_TESTIMONIALS") or []) if str(t.get("metin", "")).strip()]

    def _initials(name: str) -> str:
        return "".join(w[0] for w in str(name or "?").split()[:2]).upper() or "?"

    slides: List[str] = []
    if _f_msg:
        slides.append(
            "".join(f'<p>{html.escape(par.strip())}</p>' for par in _f_msg.split("\n\n") if par.strip())
            + f'<div class="lp-founder-by"><span class="lp-av c0">{html.escape(_initials(_f_name))}</span>'
            f'<div><b>{html.escape(_f_name)}</b><small>{html.escape(_f_title)}</small></div>'
            f'<img src="{MASCOT_DATA_URI}" alt=""/></div>')
    for i, t in enumerate(_voices + _testis):
        who = str(t.get("kisi", "") or "").strip()
        role = str(t.get("rol", "") or "").strip()
        is_teacher = i < len(_voices)
        badge = html.escape(_initials(who)) if who else ("🍎" if is_teacher else "👪")
        name_html = (f'<b>{html.escape(who)}</b><small>{html.escape(role)}</small>' if who
                     else f'<b>{html.escape(role or ("Öğretmenimiz" if is_teacher else "Velimiz"))}</b>')
        slides.append(
            f'<p class="lp-testi-q">{html.escape(str(t.get("metin", "")).strip())}</p>'
            f'<div class="lp-founder-by"><span class="lp-av c{(i + 1) % 4}">{badge}</span><div>{name_html}</div></div>')
    if slides:
        n = len(slides)
        if n > 1:
            # Her mesaj, okunması için gereken süre kadar ekranda kalır:
            # 5 sn + kelime başına 0,4 sn (en az 9, en çok 24 sn). Fareyle üstüne gelince ya da dokununca durur.
            def _read_secs(slide_html: str) -> float:
                words = len(re.sub(r"<[^>]+>", " ", slide_html).split())
                return max(9.0, min(24.0, 5.0 + 0.4 * words))

            durs = [_read_secs(sl) for sl in slides]
            total = sum(durs)
            fade_s = 0.8  # geçiş süresi (sn)
            anim_parts: List[str] = []
            t0 = 0.0
            for k, d in enumerate(durs):
                a, b = 100 * t0 / total, 100 * (t0 + d) / total
                fi = 100 * fade_s / total
                # 0'dan önceki ve sonraki zamanlar gizli; kendi diliminde görünür
                frames = []
                if a > 0:
                    frames.append(f"0%, {a:.3f}% {{ opacity: 0; visibility: hidden; }}")
                frames.append(f"{a + 0.001:.3f}% {{ opacity: 0; visibility: visible; }}")
                frames.append(f"{a + fi:.3f}%, {b - fi:.3f}% {{ opacity: 1; visibility: visible; }}")
                frames.append(f"{b:.3f}% {{ opacity: 0; visibility: hidden; }}")
                if b < 100:
                    frames.append(f"100% {{ opacity: 0; visibility: hidden; }}")
                anim_parts.append(f"@keyframes lpRotS{k} {{ {' '.join(frames)} }}")
                anim_parts.append(f".lp-rot .s{k} {{ animation: lpRotS{k} {total:.2f}s linear infinite; }}")
                dot = [f"0% {{ background: #CBD5E1; width: 8px; }}"] if a > 0 else []
                dot.append(f"{a + 0.001:.3f}%, {b:.3f}% {{ background: #1D4ED8; width: 22px; }}")
                if b < 100:
                    dot.append(f"{b + 0.001:.3f}%, 100% {{ background: #CBD5E1; width: 8px; }}")
                anim_parts.append(f"@keyframes lpDotS{k} {{ {' '.join(dot)} }}")
                anim_parts.append(f".lp-rot .d{k} {{ animation: lpDotS{k} {total:.2f}s step-end infinite; }}")
                t0 += d
            anim_parts.append(".lp-rot:hover .lp-slide, .lp-rot:hover .lp-dots i, .lp-rot:active .lp-slide, "
                              ".lp-rot:active .lp-dots i { animation-play-state: paused !important; }")
            anim_css = "".join(anim_parts)
            body = "".join(f'<div class="lp-slide s{i}">{sl}</div>' for i, sl in enumerate(slides))
            dots = '<div class="lp-dots">' + "".join(f'<i class="d{i}"></i>' for i in range(n)) + "</div>"
            st.markdown(f"<style>{anim_css}</style>", unsafe_allow_html=True)
        else:
            body, dots = f'<div class="lp-slide solo">{slides[0]}</div>', ""
        if _voices and _testis:
            kicker = '<div class="lp-kicker">Kurucumuz, Öğretmenlerimiz ve Velilerimiz Anlatıyor</div>'
        elif _voices:
            kicker = '<div class="lp-kicker">Kurucumuz ve Öğretmenlerimiz Anlatıyor</div>'
        elif _testis:
            kicker = '<div class="lp-kicker">Kurucumuzdan ve Velilerimizden</div>'
        else:
            kicker = ""
        st.markdown(
            f'<div class="lp lp-section lp-center" id="yorumlar">{kicker}</div>'
            f'<div class="lp"><div class="lp-founder lp-rot"><div class="lp-founder-q">“</div>'
            f'<div class="lp-stack">{body}</div>{dots}</div></div>',
            unsafe_allow_html=True,
        )

    # ---------- SSS ----------
    st.markdown(
        """
        <div class="lp lp-section lp-center" id="sss">
            <div class="lp-kicker">Sık Sorulanlar</div>
            <h2 class="lp-h2">Aklınıza Takılanlar</h2>
        </div>
        """,
        unsafe_allow_html=True,
    )
    faq_items = list(LANDING_FAQ)
    if COACH_PLAN_PRICE > 0:
        faq_items.insert(3, (
            "Koç öğretmen ne yapar?",
            "Koçlu Takip paketinde çocuğunuza branşına ve sınıfına uygun bir koç öğretmen atanır. Koç her hafta sonuçlarına bakar, "
            "seviyesine uygun ders ve video gönderir ve bir not yazar; notları siz de veli panelinde görürsünüz. Koç ile öğrenci "
            "arasında platform dışı iletişim gerekmez; her koçun öğrenci sayısı sınırlıdır (varsayılan 20).",
        ))
    embed_html(faq_widget_html(faq_items), 760)

    # ---------- Sizi Arayalım ----------
    render_lp_contact()

    # ---------- Son çağrı: tek koyu bant, düğmeler içinde ----------
    with st.container(key="lp_cta_band"):
        cta_l, cta_r = st.columns([2.1, 1], vertical_alignment="center", gap="large")
        with cta_l:
            st.markdown(
                '<div class="lp lp-cta"><h2>Bu Hafta İlk Ödevinizi Verin.</h2>'
                '<p>Kayıt bir dakika sürer. Kart bilgisi gerekmez, istediğiniz zaman bırakabilirsiniz.</p></div>',
                unsafe_allow_html=True,
            )
        with cta_r:
            if st.button("Öğretmen Olarak Ücretsiz Deneyin", key="lp_cta_teacher", type="primary", width="stretch"):
                _start_teacher_trial()
            if demo_link:
                st.link_button("Kurumum İçin Demo İste", demo_link, width="stretch")

    # ---------- Altbilgi ----------
    with st.container(key="lp_footer"):
        fc1, fc2, fc3, fc4 = st.columns([1.7, 1, 1.15, 1.25], gap="large")
        with fc1:
            st.markdown(
                f"""
                <div class="lp lp-foot-brand">
                    <div class="lp-foot-logo"><img src="{LOGO_DATA_URI}" alt=""/><b>Kurşun Kalem Dijital Okul</b></div>
                    <p>Yapay zekâ destekli soru, ödev ve veli raporu platformu. 5–12. sınıf, LGS ve YKS hazırlığı.</p>
                </div>
                """,
                unsafe_allow_html=True,
            )
        with fc2:
            st.markdown(
                """
                <div class="lp lp-foot-col"><h4>PLATFORM</h4>
                    <a href="#ders">Animasyonlu Ders</a>
                    <a href="#nasil-calisir">Nasıl Çalışır?</a>
                    <a href="#veliler">Veliler İçin</a>
                    <a href="#ozellikler">Özellikler</a>
                    <a href="#fiyatlar">Fiyatlar</a>
                    <a href="#araclar">Ücretsiz Araçlar</a>
                    <a href="#sss">Sık Sorulanlar</a>
                    <a href="#iletisim">Sizi Arayalım</a>
                </div>
                """,
                unsafe_allow_html=True,
            )
        with fc3:
            st.markdown('<div class="lp lp-foot-col"><h4>YASAL</h4></div>', unsafe_allow_html=True)
            legal_links = [("kullanim", "Kullanım Şartları"), ("on_bilgi", "Ön Bilgilendirme"),
                           ("mesafeli", "Mesafeli Sözleşme"), ("iade", "İptal ve İade"), ("cerez", "Çerez Politikası")]
            with st.container(key="lp_legal_links"):
                for lk, ltitle in legal_links:
                    if st.button(ltitle, key=f"lp_legal_{lk}"):
                        st.session_state["lp_legal_open"] = lk
                kvkk_clicked = st.button("KVKK Aydınlatma Metni", key="landing_kvkk")
        with fc4:
            contact_rows = []
            if SUPPORT_EMAIL:
                contact_rows.append(f'<a href="mailto:{SUPPORT_EMAIL}">{SUPPORT_EMAIL}</a>')
            if _support_phone_html():
                contact_rows.append(_support_phone_html())
            if _whatsapp_link():
                contact_rows.append(f'<a href="{html.escape(_whatsapp_link())}" target="_blank" rel="noopener">WhatsApp\'tan yazın →</a>')
            if demo_link:
                contact_rows.append(f'<a href="{html.escape(demo_link)}">Kurumunuz için demo isteyin →</a>')
            st.markdown(
                f'<div class="lp lp-foot-col"><h4>İLETİŞİM</h4>{"".join(contact_rows)}</div>',
                unsafe_allow_html=True,
            )

        legal_parts = [kvkk_doldurulmus("unvan"), kvkk_doldurulmus("adres")]
        if kvkk_doldurulmus("vergi_no"):
            legal_parts.append(f'MERSİS/Vergi no: {kvkk_doldurulmus("vergi_no")}')
        legal_parts = [x for x in legal_parts if x]
        legal_line = (
            f'<div class="lp-foot-legal">{" · ".join(html.escape(x) for x in legal_parts)}</div>' if legal_parts else ""
        )
        st.markdown(
            f'<div class="lp lp-foot-bottom"><span>© {datetime.now().year} Kurşun Kalem Dijital Okul</span>'
            f"<span>Bir Kurşun Kalem EdTech kuruluşudur.</span></div>{legal_line}",
            unsafe_allow_html=True,
        )

    # Pencereler sayfanın sonunda, hiçbir sütunun içinde olmadan açılır (aynı anda yalnızca biri)
    auth_mode = st.session_state.pop("lp_auth_mode", None)
    legal_key = st.session_state.pop("lp_legal_open", None)
    if auth_mode:
        auth_dialog(auth_mode)
    elif legal_key:
        show_legal_dialog(legal_key)
    elif kvkk_clicked or st.session_state.pop("lp_kvkk_open", False):
        show_kvkk_dialog()


# Giriş ekranı: siteden (uygulama.html) gelen ziyaretçi eski tanıtım sayfası yerine bunu görür
AUTH_SCREEN_CSS = """
[data-testid="stSidebar"],[data-testid="stSidebarCollapsedControl"],[data-testid="stHeader"]{display:none}
.stApp{background:#F8FAFC}
.block-container{max-width:1080px;padding-top:2.2rem;padding-bottom:2rem}
.ka-sol{background:#1D4ED8;color:#fff;border-radius:28px;padding:2.2rem 2rem;font-family:"Plus Jakarta Sans",Inter,sans-serif}
.ka-sol img{width:54px;height:54px;border-radius:14px;background:#fff;padding:6px}
.ka-sol h1{color:#fff!important;font-size:2.3rem;line-height:1.08;letter-spacing:-.02em;margin:1.2rem 0 .7rem;padding:0}
.ka-sol p{color:#DBEAFE;font-size:1.05rem;line-height:1.6;margin:0 0 1.2rem}
.ka-sol ul{list-style:none;margin:0 0 1.6rem;padding:0}
.ka-sol li{position:relative;padding:.35rem 0 .35rem 1.9rem;font-weight:600;font-size:1rem}
.ka-sol li:before{content:"";position:absolute;left:0;top:.55rem;width:1.15rem;height:1.15rem;border-radius:50%;background:#FACC15}
.ka-sol a{display:inline-block;color:#FACC15!important;font-weight:700;text-decoration:none}
.st-key-ka_kart{background:#fff;border:1px solid #E2E8F0;border-radius:28px;padding:1.6rem 1.6rem 1.2rem}
.ka-alt{text-align:center;color:#64748B;font-size:.85rem;margin-top:1.6rem}
.ka-alt a{color:#64748B!important}
@media(max-width:640px){[data-testid="stHorizontalBlock"]:has(.ka-sol){flex-direction:column;gap:1rem}[data-testid="stHorizontalBlock"]:has(.ka-sol)>[data-testid="stColumn"]{width:100%!important;flex:1 1 auto!important;min-width:0}.ka-sol p{margin:0 0 .6rem}.block-container{padding-top:1rem}.ka-sol{padding:1.5rem 1.3rem}.ka-sol h1{font-size:1.8rem}.ka-sol ul{display:none}.st-key-ka_kart{padding:1.1rem 1rem}}
"""


def render_auth_screen() -> None:
    """Giriş yapmamış ziyaretçiye sade giriş / kayıt ekranı."""
    mode = st.session_state.pop("lp_auth_mode", None)
    if mode:
        st.session_state["_auth_screen_mode"] = mode
    is_reg = st.session_state.get("_auth_screen_mode", "login") == "register"
    st.markdown(f"<style>{AUTH_SCREEN_CSS}</style>", unsafe_allow_html=True)
    sol, sag = st.columns([0.9, 1.1], gap="large", vertical_alignment="center")
    with sol:
        baslik = "Ücretsiz hesabını aç" if is_reg else "Tekrar hoş geldin"
        alt = ("Bir dakikada kayıt ol, seviyeni gör ve çalışmaya başla." if is_reg
               else "Kaldığın yerden devam et. Veli ve öğretmen hesapları da buradan giriş yapar.")
        st.markdown(
            f'''<div class="ka-sol"><img src="{LOGO_DATA_URI}" alt=""/>
            <h1>{baslik}</h1><p>{alt}</p>
            <ul><li>Kart bilgisi gerekmez</li><li>Veli hesabı ücretsiz</li><li>5. sınıftan YKS’ye kadar</li></ul>
            <a class="kk-geri" href="{APP_PUBLIC_URL}" target="_blank" rel="noopener">← Siteye dön</a></div>''',
            unsafe_allow_html=True,
        )
        # Uygulama Streamlit'in kısıtlı çerçevesinde çalışır: "_top" bağlantısı tarayıcıca engellenir.
        # Site (uygulama.html) içindeysek ona mesaj gönderip aynı sekmede siteye döneriz; değilsek yeni sekmede açarız.
        try:
            import streamlit.components.v1 as components
            _geri_html = components.html
        except Exception:
            _geri_html = None
        if _geri_html: _geri_html(
            """<script>(function(){var P=window.parent,SITE=%s;
            function ust(){try{var a=window.location.ancestorOrigins;return a&&a.length?a[a.length-1]:null}catch(e){return null}}
            function bagla(){var el=P.document.querySelector('.ka-sol a.kk-geri');if(!el){setTimeout(bagla,300);return}
              if(el.dataset.kk)return;el.dataset.kk='1';
              el.addEventListener('click',function(e){var top=ust();
                if(top===SITE){e.preventDefault();try{window.top.postMessage({kk:'siteye-don'},SITE)}catch(x){}return}
                if(top===null){e.preventDefault();var ok=false;window.addEventListener('message',function(m){if(m.data&&m.data.kk==='tamam')ok=true});
                  try{window.top.postMessage({kk:'siteye-don'},'*')}catch(x){}
                  setTimeout(function(){if(!ok)window.open(el.href,'_blank','noopener')},500)}
              });}
            bagla();})();</script>""" % json.dumps(APP_PUBLIC_URL),
            height=0,
        )
    with sag:
        with st.container(key="ka_kart"):
            intent_title = st.session_state.get("post_login_title")
            if intent_title:
                st.markdown(
                    f'<div class="kp-banner kp-banner-review"><b>{html.escape(intent_title)}</b> için önce ücretsiz '
                    f'hesabını aç ya da giriş yap; ardından doğrudan oraya götüreceğiz.</div>',
                    unsafe_allow_html=True,
                )
            if is_reg:
                t_reg, t_login = st.tabs(["Ücretsiz hesap aç", "Giriş yap"])
            else:
                t_login, t_reg = st.tabs(["Giriş yap", "Ücretsiz hesap aç"])
            with t_login:
                _login_form()
            with t_reg:
                _register_form()
    st.markdown(
        f'<div class="ka-alt">Yardım için: {SUPPORT_EMAIL} · '
        f'<a href="{APP_PUBLIC_URL}/kvkk.html" target="_blank">KVKK</a> · '
        f'<a href="{APP_PUBLIC_URL}/kullanim-sartlari.html" target="_blank">Kullanım Şartları</a></div>',
        unsafe_allow_html=True,
    )
    legal_key = st.session_state.pop("lp_legal_open", None)
    if legal_key:
        show_legal_dialog(legal_key)
    elif st.session_state.pop("lp_kvkk_open", False):
        show_kvkk_dialog()


if not current_user():
    if st.session_state.pop("_remember_clear", False):
        _cookie_script("", 0)  # çıkış: bu cihazdaki "beni hatırla" çerezi silinir
    else:
        _auto_user = db.user_from_remember_token(_remember_cookie_value())
        if _auto_user and not str(_auto_user["email"]).endswith(db.DELETED_EMAIL_DOMAIN):
            st.session_state["user"] = _auto_user
            st.rerun()
# Google Play uygulamasından açıldıysa (start_url: ?kaynak=uygulama) satın alma ekranları gizlenir
if str(st.query_params.get("kaynak", "")).lower() == "uygulama":
    st.session_state["_store_app"] = True
# Fiyat tablosundan paket seçimi: ?paket=<id>
if st.query_params.get("paket") and not store_app_mode():
    _pk_id = str(st.query_params.get("paket"))[:40]
    try:
        del st.query_params["paket"]
    except Exception:
        pass
    _pk_tier = next((t for t in SUBSCRIPTION_TIERS if t["id"] == _pk_id), None)
    _pk_help = next((pk for pk in HELP_PACKS if pk["id"] == _pk_id), None)
    if _pk_tier or _pk_help:
        st.session_state["_pending_pkg"] = _pk_id
        if not current_user():
            _is_parent = bool(_pk_tier and _pk_tier.get("segment") in ("Veli", "Aile"))
            st.session_state["reg_role_pending"] = db.ROLE_LABELS["veli" if _is_parent else "ogrenci"]
            st.session_state["post_login_title"] = "Seçtiğiniz paket"
            st.session_state["lp_auth_mode"] = "register"

# Siteden gelen butonlar: ?baslat=giris | ogretmen | veli | ogrenci
if st.query_params.get("baslat"):
    _bs = str(st.query_params.get("baslat"))[:20].lower()
    try:
        del st.query_params["baslat"]
    except Exception:
        pass
    if not current_user():
        if _bs == "giris":
            st.session_state["lp_auth_mode"] = "login"
        elif _bs == "ogretmen":
            _start_teacher_trial()
        elif _bs in ("veli", "ogrenci"):
            st.session_state["reg_role_pending"] = db.ROLE_LABELS[_bs]
            st.session_state["lp_auth_mode"] = "register"

# iyzico dönüşü: ödeme bitince ziyaretçi ?odeme=<token> ile siteye döner (Supabase'deki iyzico-callback fonksiyonu yönlendirir)
if st.query_params.get("odeme"):
    st.session_state["_pay_return"] = str(st.query_params.get("odeme"))[:200]
    try:
        del st.query_params["odeme"]
    except Exception:
        pass
if not current_user():
    if st.session_state.get("_pay_return"):
        st.info("Ödemeniz için teşekkürler! Paketinizin açılması için ödemeyi başlattığınız hesapla giriş yapın; "
                "ödeme otomatik olarak doğrulanacak.", icon=":material/verified:")
    render_auth_screen()  # eski tanıtım sayfası (render_landing) artık gösterilmiyor
    st.stop()
apply_pending_cookie()

# Kullanıcı bilgisini her açılışta tazele (veli bağlantısı, hedef vb. değişmiş olabilir)
_fresh_user = db.get_user(current_user_id())
if not _fresh_user:
    logout()
st.session_state["user"] = _fresh_user
USER: Dict[str, Any] = _fresh_user

# Ödeme dönüşü ya da yarım kalmış ödeme: kullanıcıya sormadan iyzico'dan doğrula
_pay_token = st.session_state.pop("_pay_return", None)
if _pay_token:
    try:
        st.session_state["_pay_banner"] = verify_payment_token(_pay_token)
    except Exception as _pay_exc:
        st.session_state["_pay_banner"] = ("pending", f"Ödeme şu an doğrulanamadı, birazdan Paketler sayfasından tekrar deneyin. ({_pay_exc})")
elif not st.session_state.get("_pay_auto_checked"):
    st.session_state["_pay_auto_checked"] = True
    try:
        _pend = db.latest_pending_payment(USER["id"])
        if _pend and str(_pend["created_at"]) >= (datetime.now() - timedelta(hours=6)).isoformat(timespec="seconds"):
            _ps, _pm = verify_pending_payment(_pend)
            if _ps == "ok":
                st.session_state["_pay_banner"] = (_ps, _pm)
    except Exception:
        pass
ROLE: str = USER["role"]
ALLOWED_PAGES: List[str] = list(ROLE_PAGES.get(ROLE, PAGES))
if is_solver(USER):
    ALLOWED_PAGES.append("Soru Havuzu")
if is_team_admin(USER):
    ALLOWED_PAGES.append("Ekip Raporu")
    ALLOWED_PAGES.append("Kayıtlar")
if is_coach(USER):
    for _cp in ("Koç Paneli", "Animasyonlu Ders"):
        if _cp not in ALLOWED_PAGES:
            ALLOWED_PAGES.append(_cp)

# ---------------- Görünüm tercihi (tema + yazı boyutu) ----------------
UI_THEME_LABELS = {"acik": "Açık", "gece": "Gece", "kagit": "Kâğıt"}
UI_FONT_LABELS = {"normal": "Normal", "buyuk": "Büyük"}
UI_THEME_CSS = {
    "acik": "",
    # Gece: tüm sayfa koyulaştırılır, fotoğraflar ve ödeme formu eski haline döndürülür
    "gece": """
html { filter: invert(0.9) hue-rotate(180deg); background: #0B0F19; }
img, video, iframe, picture, [data-testid="stImage"] img, [data-testid="stVideo"] {
    filter: invert(1) hue-rotate(180deg);
}
""",
    # Kâğıt: sıcak krem tonlar, daha düşük kontrast
    "kagit": """
html { filter: sepia(0.3) brightness(0.98) contrast(0.96); }
""",
}
UI_FONT_CSS = {"normal": "", "buyuk": "html { font-size: 18px !important; }"}

if st.session_state.get("_prefs_uid") != USER["id"]:
    _prefs_row = db.get_prefs(USER["id"])
    st.session_state["ui_theme"] = _prefs_row["theme"]
    st.session_state["ui_font"] = _prefs_row["font_size"]
    st.session_state["_prefs_uid"] = USER["id"]

_ui_css = UI_THEME_CSS.get(st.session_state.get("ui_theme", "acik"), "") + UI_FONT_CSS.get(st.session_state.get("ui_font", "normal"), "")
if _ui_css:
    st.markdown(f"<style>{_ui_css}</style>", unsafe_allow_html=True)


def _save_ui_prefs() -> None:
    theme_lbl = st.session_state.get("ui_theme_ctl")
    font_lbl = st.session_state.get("ui_font_ctl")
    theme = next((k for k, v in UI_THEME_LABELS.items() if v == theme_lbl), st.session_state.get("ui_theme", "acik"))
    font = next((k for k, v in UI_FONT_LABELS.items() if v == font_lbl), st.session_state.get("ui_font", "normal"))
    st.session_state["ui_theme"], st.session_state["ui_font"] = theme, font
    try:
        db.save_prefs(USER["id"], theme, font)
    except Exception:
        pass

# ==============================================================================
# SESSION STATE BAŞLATMA & KALICI VERİ YÜKLEME
# ==============================================================================
_persisted = load_persisted_state()

_intent = st.session_state.pop("post_login_page", None)
st.session_state.pop("post_login_title", None)
if _intent:
    _target = next((pg for pg in _intent if pg in ALLOWED_PAGES), None)
    if _target:
        st.session_state.active_page = _target
_pending_pkg = st.session_state.pop("_pending_pkg", None)
if _pending_pkg:
    _pt = next((t for t in SUBSCRIPTION_TIERS if t["id"] == _pending_pkg), None)
    _ph = next((pk for pk in HELP_PACKS if pk["id"] == _pending_pkg), None)
    if _pt and "Paketler & Abonelik Vitrini" in ALLOWED_PAGES:
        st.session_state.active_page = "Paketler & Abonelik Vitrini"
        if ROLE == "ogretmen":
          cb_add_tier_to_bag(_pt["id"])
          st.toast(f"{_pt['name']} çantanıza eklendi. Aşağıdan ödemeye geçebilirsiniz.", icon="🎒")
    elif _ph and "Öğretmene Sor" in ALLOWED_PAGES:
        st.session_state["help_pack_sel"] = _ph["id"]
        st.session_state.active_page = "Öğretmene Sor"
        st.toast(f"Öğretmenim Bilir · {_ph['name']} seçildi.", icon="✅")
    elif _ph or _pt:
        st.toast("Bu paket öğrenci ve veli hesapları içindir.", icon="ℹ️")
if "active_page" not in st.session_state or st.session_state.active_page not in ALLOWED_PAGES:
    st.session_state.active_page = "Ana Sayfa"

if "loader_nonce" not in st.session_state:
    trigger_loader_bar()

render_top_loader_bar()

if "generated_test_text" not in st.session_state:
    st.session_state.generated_test_text = ""
if "dijimentor_plan" not in st.session_state:
    st.session_state.dijimentor_plan = ""
if "selected_tier_id" not in st.session_state:
    st.session_state.selected_tier_id = _persisted.get("selected_tier_id", SUBSCRIPTION_TIERS[1]["id"])
if "backpack_cart" not in st.session_state and isinstance(_persisted.get("backpack_cart"), dict):
    st.session_state["backpack_cart"] = dict(_persisted["backpack_cart"])

ensure_bag_initialized()
if "active_plan" not in st.session_state:
    st.session_state["active_plan"] = _persisted.get("active_plan")
for _k in ("reviews_completed", "photo_solves"):
    if _k not in st.session_state:
        st.session_state[_k] = int(_persisted.get(_k, 0) or 0)
bag_summary_global = get_active_plan()

if "used_question_quota" not in st.session_state:
    if _persisted.get("used_question_quota") is not None:
        st.session_state["used_question_quota"] = int(_persisted["used_question_quota"])
    elif _persisted.get("remaining_question_quota") is not None:
        st.session_state["used_question_quota"] = max(
            0, int(bag_summary_global["monthly_quota"]) - int(_persisted["remaining_question_quota"])
        )
    else:
        st.session_state["used_question_quota"] = 0

if "used_coach_quota" not in st.session_state:
    if _persisted.get("used_coach_quota") is not None:
        st.session_state["used_coach_quota"] = int(_persisted["used_coach_quota"])
    elif _persisted.get("remaining_coach_quota") is not None:
        st.session_state["used_coach_quota"] = max(
            0, int(bag_summary_global["coach_quota"]) - int(_persisted["remaining_coach_quota"])
        )
    else:
        st.session_state["used_coach_quota"] = 0

sync_plan_quotas(bag_summary_global, reset_usage=False)

if "live_tick" not in st.session_state:
    st.session_state.live_tick = False
if "portal_question_draft" not in st.session_state:
    st.session_state.portal_question_draft = ""
if "portal_exam_source" not in st.session_state:
    st.session_state.portal_exam_source = ""
if "activity_log" not in st.session_state:
    p_logs = _persisted.get("activity_log")
    st.session_state.activity_log = p_logs if isinstance(p_logs, list) and p_logs else _default_activity_log()
if "parent_student_stats" not in st.session_state:
    # Eski kayıtlarda örnek (gerçek olmayan) değerler duruyor; okunmaz, hepsi refresh_live_stats ile hesaplanır.
    st.session_state.parent_student_stats = _default_parent_stats()
if "parent_announcements" not in st.session_state:
    p_ann = _persisted.get("parent_announcements")
    st.session_state.parent_announcements = p_ann if isinstance(p_ann, list) and p_ann else _default_parent_announcements()
if "question_bank_2028" not in st.session_state:
    st.session_state["question_bank_2028"] = _persisted.get("question_bank_2028", []) if isinstance(_persisted.get("question_bank_2028"), list) else []
if "error_notebook_2028" not in st.session_state:
    st.session_state["error_notebook_2028"] = _persisted.get("error_notebook_2028", []) if isinstance(_persisted.get("error_notebook_2028"), list) else []
if "b2b_org_cache" not in st.session_state and isinstance(_persisted.get("b2b_org_cache"), dict):
    st.session_state["b2b_org_cache"] = _persisted["b2b_org_cache"]
if "last_b2b_summary" not in st.session_state and _persisted.get("last_b2b_summary"):
    st.session_state["last_b2b_summary"] = _persisted["last_b2b_summary"]


def refresh_live_stats() -> Optional[int]:
    """Öğrenci kartlarındaki haftalık rakamları gerçek kayıtlardan doldurur.
    Öğrenci kendi verisini, bağlı veli çocuğunun verisini görür. Hedef öğrencinin id'sini döner."""
    target = USER["id"] if ROLE == "ogrenci" else USER.get("parent_of")
    if not target:
        return None
    stu = db.get_user(int(target)) or {}
    ws = db.weekly_stats(int(target))
    stats = st.session_state.parent_student_stats
    stats.update(
        {
            "student_name": stu.get("name", stats["student_name"]),
            "grade": stu.get("grade") or stats["grade"],
            "weekly_solved": ws["weekly_solved"],
            "correct": ws["correct"],
            "wrong": ws["wrong"],
            "blank": ws["blank"],
            "active_days": ws["active_days"],
        }
    )
    if ROLE == "veli":
        stats["parent_name"] = USER["name"]
        stats["parent_email"] = USER["email"]
    # Güçlü ve pekiştirilecek konu yalnızca çözülen test ve ödevlerden gelir; veri yoksa boş kalır
    lv = db.student_levels(int(target))
    good = [x for x in lv if x["accuracy"] >= 70]
    weak = [x for x in lv if x["accuracy"] < 70]
    stats["strong_topic"] = f"{good[-1]['outcome']} (%{round(good[-1]['accuracy'])})" if good else ""
    stats["weak_topic"] = weak[0]["outcome"] if weak else ""
    return int(target)


# Tanıtım sitesindeki dijital paketler (fiyatlar.html ile AYNI tutulmalı). kota: aylık yapay zekâ soru / Dijimentor hakkı
_OZ_LGS = ["Animasyonlu video ders anlatımları", "Öğretmen onaylı sorular ve LGS denemeleri", "Hata defteri ve tekrar testleri",
           "Her hafta veliye gelişim raporu"]
_OZ_YKS = ["Animasyonlu video ders anlatımları", "Öğretmen onaylı soru bankası ve denemeler", "Dijimentor haftalık çalışma planı",
           "Hata defteri ve tekrar testleri", "Her hafta veliye gelişim raporu"]
_KOC = ["Sınava kadar her hafta koç görüşmesi", "Ayda 2 birebir online etüt (20 dk)"]
SITE_PAKETLER: List[Dict[str, Any]] = [
    {"grup": "5–7. Sınıf", "ad": "5–7. Sınıf Tüm Dersler", "alt": "Okulla aynı adımda", "fiyat": 2990, "bitis": "2027-06-25", "cozum": 20, "oz": _OZ_LGS},
    {"grup": "8. Sınıf · LGS", "ad": "LGS Tüm Dersler", "alt": "8. sınıf, tüm LGS dersleri", "fiyat": 3990, "bitis": "2027-06-13", "cozum": 40, "oz": _OZ_LGS, "rozet": "Önerimiz"},
    {"grup": "8. Sınıf · LGS", "ad": "LGS + Koçluk", "alt": "Koç öğretmenle LGS’ye kadar", "fiyat": 17900, "bitis": "2027-06-13", "cozum": 60, "oz": _OZ_LGS, "koc": True, "rozet": "En kapsamlı"},
    {"grup": "8. Sınıf · LGS", "ad": "LGS Tek Ders", "alt": "8. sınıf, bir ders", "fiyat": 2490, "bitis": "2027-06-13", "cozum": 15, "oz": _OZ_LGS},
    {"grup": "Lise · YKS", "ad": "TYT Tüm Dersler", "alt": "TYT’nin tüm dersleri", "fiyat": 4490, "bitis": "2027-06-20", "cozum": 40, "oz": _OZ_YKS},
    {"grup": "Lise · YKS", "ad": "TYT + AYT", "alt": "AYT alanı: Sayısal, EA, Sözel ya da Dil", "fiyat": 6990, "bitis": "2027-06-20", "cozum": 60, "oz": _OZ_YKS, "rozet": "Önerimiz"},
    {"grup": "Lise · YKS", "ad": "TYT + AYT + Koçluk", "alt": "Koç öğretmenle YKS’ye kadar", "fiyat": 18900, "bitis": "2027-06-20", "cozum": 80, "oz": _OZ_YKS, "koc": True, "rozet": "En kapsamlı"},
    {"grup": "Lise · YKS", "ad": "AYT Tek Alan", "alt": "Sayısal, EA, Sözel ya da Dil", "fiyat": 4990, "bitis": "2027-06-20", "cozum": 40, "oz": _OZ_YKS},
    {"grup": "Lise · YKS", "ad": "YKS Tek Ders", "alt": "TYT ya da AYT’den bir ders", "fiyat": 2490, "bitis": "2027-06-20", "cozum": 15, "oz": [x for x in _OZ_YKS if "Dijimentor" not in x]},
]
# Yalnızca yöneticinin "Paket aç" listesinde görünür (aylık, sitede ayrı sayfası var)
AYLIK_KOCLUK: Dict[str, Any] = {"grup": "Aylık", "ad": "Birebir Koçluk (1 ay)", "alt": "", "fiyat": 2490, "gun": 30, "cozum": 0, "oz": [], "koc": True}
PAKET_SORU_KOTASI = 400       # paketli öğrencinin aylık yapay zekâ soru hakkı
PAKET_DIJIMENTOR_KOTASI = 30  # paketli öğrencinin aylık Dijimentor hakkı


def _bitis_yazi(iso: str) -> str:
    return datetime.fromisoformat(iso[:10]).strftime("%d.%m.%Y")


def grant_plan(p: Dict[str, Any], ends: date) -> Dict[str, Any]:
    now = datetime.now().isoformat(timespec="seconds")
    return {"name": p["ad"], "segment": p["grup"], "badge": "", "monthly_price": 0, "monthly_quota": PAKET_SORU_KOTASI,
            "coach_quota": PAKET_DIJIMENTOR_KOTASI, "total_count": 1, "billing_cycle": "tek", "started_at": now, "period_start": now,
            "expires_at": f"{ends.isoformat()}T23:59:59", "has_coaching": bool(p.get("koc")), "cozum": int(p["cozum"])}


def sync_granted_plan() -> None:
    """Yöneticinin açtığı (ya da kapattığı) paketi öğrencinin oturumuna işler; en çok dakikada bir sorar.
    Kayıtlı durum tamamen yüklendikten SONRA çağrılmalı: save_persisted_state eksik veri yazmasın."""
    last = st.session_state.get("_grant_check")
    if last and (datetime.now() - last).total_seconds() < 60:
        return
    st.session_state["_grant_check"] = datetime.now()
    grants = db.open_grants(USER["id"])
    cur = st.session_state.get("active_plan") or {}
    if grants:
        if cur.get("grant_id") != grants[0]["id"]:
            st.session_state["active_plan"] = {**grants[0]["plan"], "grant_id": grants[0]["id"]}
            sync_plan_quotas(st.session_state["active_plan"], reset_usage=True)
            st.toast(f"{grants[0]['plan']['name']} paketin açık. İyi çalışmalar!", icon="🎉")
    elif cur.get("grant_id"):
        st.session_state["active_plan"] = None
        sync_plan_quotas(get_active_plan(), reset_usage=True)


def render_site_packages() -> None:
    """Öğrenci ve velinin gördüğü Paketler sayfası: sitedeki paketlerin aynısı."""
    veli = ROLE == "veli"
    ogr_id = LIVE_STUDENT_ID if veli else USER["id"]
    ogr = (db.get_user(int(ogr_id)) or {}) if ogr_id else {}
    acik = db.open_grants(int(ogr_id)) if ogr_id else []
    if acik:
        st.success("Açık paket: " + ", ".join(f"**{a['plan']['name']}** ({_bitis_yazi(a['ends_at'])} tarihine kadar)" for a in acik), icon="✅")
    gruplar = list(dict.fromkeys(p["grup"] for p in SITE_PAKETLER))
    m = re.match(r"\s*(\d+)", str(ogr.get("grade") or ""))
    g = int(m.group(1)) if m else 8
    sec = st.segmented_control("Kademe", gruplar, default=gruplar[0 if g < 8 else 1 if g == 8 else 2], key="sp_grup",
                               label_visibility="collapsed") or gruplar[1]
    liste = [p for p in SITE_PAKETLER if p["grup"] == sec]
    for bas in range(0, len(liste), 3):
        for col, p in zip(st.columns(3), liste[bas:bas + 3]):
            with col:
                with st.container(border=True, key=f"card_sp_{SITE_PAKETLER.index(p)}"):
                    oz = p["oz"] + [f"{p['cozum']} soru öğretmenden çözüm"] + (_KOC if p.get("koc") else [])
                    rozet = f'<span class="kk-sp-rozet">{p["rozet"]}</span>' if p.get("rozet") else ""
                    kadar = ("Okulların kapanışına" if sec == gruplar[0] else "LGS’ye" if sec == gruplar[1] else "YKS’ye") + " kadar"
                    st.markdown(
                        f'''<div class="kk-sp">{rozet}<b>{html.escape(p["ad"])}</b><small>{html.escape(p["alt"])}</small>
                        <div class="kk-prog-fiyat">{_fmt(p["fiyat"])} ₺<span> · {kadar}</span></div>
                        <ul>{"".join(f"<li>{html.escape(x)}</li>" for x in oz)}</ul></div>''', unsafe_allow_html=True)
                    if veli:
                        kim = f" Çocuğum: {ogr['name']}, {ogr.get('grade') or ''}." if ogr.get("name") else ""
                        st.link_button("Bilgi alın ve kaydolun", _whatsapp_link(
                            f"Merhaba, {p['ad']} paketi hakkında bilgi almak ve kayıt olmak istiyorum.{kim}"), type="primary", width="stretch")
                    else:
                        st.link_button("Velime gönder", "https://wa.me/?text=" + urllib.parse.quote(
                            f"{p['ad']} paketine birlikte bakalım mı? {_fmt(p['fiyat'])} ₺, {kadar}. {SITE_PAKET_URL}"), type="primary", width="stretch")
    st.caption("Fiyatlar KDV dahildir. Kayıt ve ödeme için WhatsApp’tan yazın; ödeme alınınca paket öğrencinin hesabında açılır.")
    gap()
    render_program_section(str(ogr.get("grade") or ""), veli=veli, paketsiz=True)
    gap()
    with st.container(border=True, key="card_sp_soru"):
        c1, c2 = st.columns([3, 1], vertical_alignment="center")
        c1.markdown("**Yalnızca takıldığı soruları mı çözdürmek istiyorsunuz?** İlk 2 soru ücretsiz, sonra 5, 15, 30 ya da 100 soruluk ek paket alınabilir."
                    if veli else "**Yalnızca takıldığın soruları mı sormak istiyorsun?** İlk 2 soru ücretsiz, sonra ek soru paketi alınabilir.")
        if veli:
            c2.link_button("Soru paketleri", SITE_PAKET_URL + "#ogretmenim-bilir", width="stretch")
        elif c2.button("Öğretmene sor", key="sp_sor", width="stretch"):
            navigate_to("Öğretmene Sor")


def render_grant_admin() -> None:
    """Yönetici: WhatsApp/havale ile ödeyen ailenin paketini öğrencinin hesabında açar."""
    with st.expander("🎁 Paket aç (WhatsApp ya da havale ile ödeyenler)", expanded=bool(st.session_state.get("_grant_flash") or st.session_state.get("gr_email"))):
        st.caption("Ödemeyi aldıktan sonra öğrencinin e-postasını yazıp paketini seçin. Velinin e-postasını yazarsanız bağlı çocuğunun hesabı bulunur.")
        flash = st.session_state.pop("_grant_flash", None)
        if flash:
            st.success(flash)
        email = st.text_input("E-posta", key="gr_email").strip().lower()
        if not email:
            return
        u = db.get_user_by_email(email)
        if u and u["role"] == "veli" and u.get("parent_of"):
            u = db.get_user(int(u["parent_of"]))
        if not u:
            st.warning("Bu e-postayla kayıtlı bir hesap yok.")
            return
        if u["role"] != "ogrenci":
            st.warning("Paket yalnızca öğrenci hesabına açılır. Veli henüz çocuğunu bağlamamış olabilir.")
            return
        uid = int(u["id"])
        st.markdown(f"Öğrenci: **{html.escape(u['name'])}** · {html.escape(u.get('grade') or 'sınıfı yok')}")
        for gr in db.open_grants(uid):
            k1, k2 = st.columns([4, 1], vertical_alignment="center")
            k1.markdown(f"Açık paket: **{gr['plan']['name']}** · {_bitis_yazi(gr['ends_at'])} tarihine kadar")
            if k2.button("Kapat", key=f"gr_kapat_{gr['id']}", width="stretch"):
                db.close_grant(int(gr["id"]))
                geri = min(int(gr["plan"].get("cozum") or 0), max(0, db.help_credit_balance(uid)))
                if geri:
                    db.add_help_credits(uid, -geri, "paket_iptal", f"grant-{gr['id']}")
                if gr["plan"].get("has_coaching"):
                    db.end_coaching(uid)
                st.session_state["_grant_flash"] = f"{gr['plan']['name']} kapatıldı."
                st.rerun()
        secenek = SITE_PAKETLER + [AYLIK_KOCLUK]
        g1, g2, g3 = st.columns([2, 1.2, 1], vertical_alignment="bottom")
        i = g1.selectbox("Paket", range(len(secenek)), format_func=lambda n: f"{secenek[n]['ad']} · {_fmt(secenek[n]['fiyat'])} ₺", key="gr_paket")
        p = secenek[i]
        vars_bitis = date.today() + timedelta(days=p["gun"]) if p.get("gun") else max(date.today(), date.fromisoformat(p["bitis"]))
        bitis = g2.date_input("Bitiş", value=vars_bitis, min_value=date.today(), format="DD.MM.YYYY", key=f"gr_bitis_{i}")
        if g3.button("Paketi aç", key="gr_ac", type="primary", width="stretch"):
            plan = grant_plan(p, bitis)
            gid = db.grant_package(uid, plan, plan["expires_at"], int(USER["id"]))
            if p["cozum"]:
                db.add_help_credits(uid, int(p["cozum"]), "paket", f"grant-{gid}")
            not_ = ""
            if p.get("koc"):
                try:
                    koc = db.assign_coach(uid, plan["expires_at"], "", u.get("grade") or "")
                    not_ = f" Koç: {koc['coach_name']}."
                except ValueError as exc:
                    not_ = f" Koç atanamadı: {exc}"
            record_activity("Kayıtlar", f"{p['ad']} açıldı (id {uid})")
            st.session_state["_grant_flash"] = f"{u['name']} için {p['ad']} açıldı.{not_} Öğrenci bir dakika içinde görür."
            st.rerun()


LIVE_STUDENT_ID = refresh_live_stats()
if ROLE == "ogrenci":
    sync_granted_plan()
    bag_summary_global = get_active_plan()
if ROLE in ("ogrenci", "veli"):
    PAGE_DESCRIPTIONS["Paketler & Abonelik Vitrini"] = ("Paketler", "Kademenize uygun paketi seçin. Bütün fiyatlar KDV dahildir.")

api_key_ready = resolve_gemini_api_key() is not None

# ==============================================================================
# KENAR ÇUBUĞU
# ==============================================================================
def _fmt(n: int) -> str:
    """1500 -> '1.500'"""
    return f"{int(n):,}".replace(",", ".")


with st.sidebar:
    st.markdown(
        f"""
        <div class="kp-sidebar-brand">
            <img src="{LOGO_DATA_URI}" alt=""/>
            <div>
                <div class="kp-sidebar-brand-title">{BRAND_SHORT}</div>
                <div class="kp-sidebar-brand-sub">Dijital Okul</div>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    # Kullanıcı kartı + seri
    _prog_side = user_progress(USER["id"]) if ROLE == "ogrenci" else None
    _streak_html = (
        f'<span class="kp-streak-pill" title="Üst üste çalışılan gün">{_prog_side["streak"]} gün seri</span>'
        if _prog_side else ""
    )
    st.markdown(
        f"""
        <div class="kp-user-card">
            <div class="kp-avatar">{html.escape(USER["name"][:1].upper())}</div>
            <div style="min-width:0;flex:1;">
                <div class="kp-user-name">{html.escape(USER["name"])}</div>
                <div class="kp-user-role">{role_label(USER)}{(" · " + html.escape(USER["grade"])) if USER.get("grade") else ""}</div>
                {_streak_html}</div>
        </div>
        <a class="kk-site-link" href="{APP_PUBLIC_URL}" target="_blank" rel="noopener">← Tanıtım sitesine git</a>
        """,
        unsafe_allow_html=True,
    )

    # Gruplanmış, ikonlu menü (sadece bu rolün görebildiği sayfalar)
    for group_title, all_items in NAV_GROUPS:
        items = [it for it in all_items if it[0] in ALLOWED_PAGES]
        if not items:
            continue
        if group_title:
            st.markdown(f'<div class="kp-nav-title">{html.escape(tr_upper(group_title))}</div>', unsafe_allow_html=True)
        for p_name, p_label, p_icon in items:
            is_current = st.session_state.active_page == p_name
            # on_click: sayfa değişikliği çizimden ÖNCE uygulanır; ikinci bir yeniden çalıştırma (st.rerun) gerekmez
            st.button(
                p_label,
                key=f"nav_{p_name}",
                icon=p_icon,
                type="primary" if is_current else "secondary",
                width="stretch",
                on_click=_nav_to,
                args=(p_name,),
            )

    # Paket & kota kartı (ilerleme çubuklu)
    total_q = int(bag_summary_global["monthly_quota"])
    total_c = int(bag_summary_global["coach_quota"])
    rem_q = int(st.session_state.remaining_question_quota)
    rem_c = int(st.session_state.remaining_coach_quota)
    q_pct = round(100 * rem_q / total_q) if total_q else 0
    c_pct = round(100 * rem_c / total_c) if total_c else 0
    if bag_summary_global.get("grant_id"):
        _paket_satiri = f"{html.escape(bag_summary_global['name'])} · {_bitis_yazi(bag_summary_global['expires_at'])} tarihine kadar"
    elif ROLE in ("ogrenci", "veli") and not bag_summary_global["total_count"]:
        _paket_satiri = "Ücretsiz hesap"
    else:
        _paket_satiri = f"{bag_summary_global['total_count']} paket · {_fmt(bag_summary_global['monthly_price'])} ₺/ay"
    status_color = "#16A34A" if api_key_ready else "#D97706"
    status_text = "Sistem aktif" if api_key_ready else "API anahtarı bekleniyor"

    st.markdown(
        f"""
        <div class="kp-sidebar-meta">
            <div class="kp-meta-head"><span>Aktif paketin</span></div>
            <div class="kp-meta-sub">{_paket_satiri}</div>
            <div class="kp-meter-label"><span>Soru kotası</span><span>{_fmt(rem_q)} / {_fmt(total_q)}</span></div>
            <div class="kp-meter"><span style="width:{q_pct}%"></span></div>
            <div class="kp-meter-label"><span>Dijimentor</span><span>{rem_c} / {total_c}</span></div>
            <div class="kp-meter"><span style="width:{c_pct}%"></span></div>
            <div class="kp-meter-label" style="margin-top:0.6rem;">
                <span>Soru havuzu: <b>{len(st.session_state['question_bank_2028'])}</b></span>
                <span>Hata defteri: <b>{len(st.session_state['error_notebook_2028'])}</b></span>
            </div>
            <div class="kp-status"><span class="kp-status-dot" style="background:{status_color}"></span>{status_text}</div>
            <div class="kp-status" style="border-top:0;padding-top:0;margin-top:0.3rem;">
                <span class="kp-status-dot" style="background:{'#16A34A' if db.backend() == 'postgres' else '#D97706'}"></span>
                {'Veriler kalıcı (Supabase)' if db.backend() == 'postgres' else 'Veriler geçici: veritabanı bağlı değil'}
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    st.markdown(f'<div class="kp-nav-title">{tr_upper("Görünüm")}</div>', unsafe_allow_html=True)
    st.segmented_control(
        "Tema", list(UI_THEME_LABELS.values()), default=UI_THEME_LABELS[st.session_state.get("ui_theme", "acik")],
        key="ui_theme_ctl", on_change=_save_ui_prefs, label_visibility="collapsed",
    )
    st.segmented_control(
        "Yazı boyutu", [f"Yazı: {v}" for v in UI_FONT_LABELS.values()],
        default=f"Yazı: {UI_FONT_LABELS[st.session_state.get('ui_font', 'normal')]}",
        key="ui_font_ctl_raw", on_change=lambda: (st.session_state.__setitem__(
            "ui_font_ctl", str(st.session_state.get("ui_font_ctl_raw") or "").replace("Yazı: ", "")), _save_ui_prefs()),
        label_visibility="collapsed",
    )

    if st.button("Çıkış yap", key="logout_btn", icon=":material/logout:", width="stretch"):
        logout()

    # Tehlikeli işlem: göz önünden kaldırıldı, "Ayarlar" altında
    with st.expander("Ayarlar", icon=":material/settings:"):
        if not st.session_state.get("confirm_reset_session", False):
            if st.button("Verilerimi sıfırla", key="reset_session_btn", width="stretch"):
                st.session_state["confirm_reset_session"] = True
                st.rerun()
        else:
            st.warning("Soru havuzun, hata defterin ve çantan silinsin mi? Paketin ve rozetlerin korunur.")
            rc1, rc2 = st.columns(2)
            with rc1:
                if st.button("Evet", key="confirm_reset_yes", type="primary", width="stretch"):
                    keep_plan = st.session_state.get("active_plan")
                    keep_user = st.session_state.get("user")
                    db.save_state(USER["id"], {
                        "active_plan": keep_plan,
                        "used_question_quota": int(st.session_state.get("used_question_quota", 0)),
                        "used_coach_quota": int(st.session_state.get("used_coach_quota", 0)),
                    })
                    for k in list(st.session_state.keys()):
                        del st.session_state[k]
                    st.session_state["user"] = keep_user
                    st.rerun()
            with rc2:
                if st.button("İptal", key="confirm_reset_no", width="stretch"):
                    st.session_state["confirm_reset_session"] = False
                    st.rerun()

# Telefonda menüden sayfa seçilince menü kapansın (yoksa açılan sayfanın üstünü örter)
try:
    import streamlit.components.v1 as _menu_components
    with st.sidebar:
        _menu_components.html(
            """<script>(function(){try{var P=window.parent,D=P.document;if(D.documentElement.dataset.kkMenu)return;
            D.documentElement.dataset.kkMenu='1';
            D.addEventListener('click',function(e){
              if(P.innerWidth>768||!e.target.closest)return;
              if(!e.target.closest('[data-testid="stSidebar"] [class*="st-key-nav_"] button'))return;
              P.setTimeout(function(){var k=D.querySelector('[data-testid="stSidebarCollapseButton"] button');if(k)k.click()},250);
            },true)}catch(x){}})();</script>""", height=0)
except Exception:
    pass

# ==============================================================================
# ÜST ŞERİT
# ==============================================================================
st.markdown(
    f"""
    <div class="kp-topbar">
        <a class="kp-topbar-brand" href="{APP_PUBLIC_URL}" target="_blank" rel="noopener" title="Tanıtım sitesine git">Kurşun Kalem Dijital Okul</a>
        <span>{_support_line_html()}</span>
    </div>
    """,
    unsafe_allow_html=True,
)

current_page = st.session_state.active_page
_banner = st.session_state.pop("_pay_banner", None)
if _banner:
    if _banner[0] == "ok":
        st.success(f"Ödemeniz alındı, teşekkürler! {_banner[1]}", icon=":material/celebration:")
        st.balloons()
    elif _banner[0] == "done":
        st.info(_banner[1])
    elif _banner[0] == "failed":
        st.error(_banner[1])
    else:
        st.warning(_banner[1])
if current_page != "Ana Sayfa":
    render_page_strip(current_page)
render_pencil_helper(USER, current_page)

TR_DAYS = ["Pzt", "Sal", "Çar", "Per", "Cum", "Cmt", "Paz"]


def start_review_exam(items: List[Dict[str, Any]]) -> None:
    """Hata defterindeki vadesi gelen sorularla bir tekrar denemesi başlatır."""
    text, mapping = gamify.build_review_exam(items)
    st.session_state["portal_exam_source"] = text
    st.session_state["review_map"] = mapping
    st.session_state["active_assignment"] = None
    st.session_state.pop("last_exam_report", None)
    record_activity("Aralıklı Tekrar", f"{len(items)} soruluk tekrar testi başlatıldı")
    navigate_to("Öğrenci Portalı & Çözüm")


def compress_photo(raw: bytes, max_side: int = 1600) -> Tuple[str, str]:
    """Fotoğrafı döndürür, küçültür, JPEG'e çevirir; (base64, mime) döner."""
    import base64
    from PIL import Image, ImageOps

    try:
        img = Image.open(io.BytesIO(raw))
        img = ImageOps.exif_transpose(img)
        if img.mode not in ("RGB", "L"):
            img = img.convert("RGB")
        img.thumbnail((max_side, max_side))
        buf = io.BytesIO()
        img.save(buf, format="JPEG", quality=78, optimize=True)
    except Exception as exc:
        raise ValueError("Fotoğraf okunamadı. JPG ya da PNG yükleyin.") from exc
    return base64.b64encode(buf.getvalue()).decode("ascii"), "image/jpeg"


def show_help_image(request_id: int, kind: str, caption: str = "") -> None:
    import base64

    img = db.get_help_image(request_id, kind)
    if img:
        st.image(base64.b64decode(img["data_b64"]), caption=caption or None, width="stretch")


def short_name(name: str) -> str:
    """Çözüm ekibine öğrencinin yalnızca adı ve soyadının baş harfi gösterilir."""
    parts = (name or "Öğrenci").split()
    return parts[0] + (f" {parts[-1][0]}." if len(parts) > 1 else "")


HELP_STATUS_LABEL = {"bekliyor": "Sırada", "alindi": "Öğretmen inceliyor", "cevaplandi": "Cevaplandı",
                     "iade": "Hakkın iade edildi"}


def render_lesson_video(url: str) -> None:
    """YouTube/Vimeo/mp4 bağlantısını oynatır; desteklenmeyen adreste bağlantı butonu gösterir."""
    if not url:
        return
    low = url.lower()
    if any(h in low for h in ("youtube.com/", "youtu.be/", "vimeo.com/")) or low.split("?")[0].endswith((".mp4", ".webm")):
        try:
            st.video(url)
            return
        except Exception:
            pass
    st.link_button("Konu anlatım videosunu aç", url, width="stretch")


def start_assignment(assignment: Dict[str, Any]) -> None:
    st.session_state["portal_exam_source"] = assignment["content"]
    st.session_state["active_assignment"] = {"id": assignment["id"], "title": assignment["title"],
                                             "video_url": assignment.get("video_url") or ""}
    st.session_state["review_map"] = {}
    st.session_state.pop("last_exam_report", None)
    navigate_to("Öğrenci Portalı & Çözüm")


def render_week_chart(user_id: int, height: int = 200) -> None:
    import pandas as pd

    by_day = db.weekly_stats(user_id)["by_day"]
    today = date.today()
    days = [today - timedelta(days=i) for i in range(6, -1, -1)]
    counts = [int(by_day.get(d.isoformat(), 0)) for d in days]
    if sum(counts) == 0:
        st.markdown(
            f'<div class="kp-empty-chart" style="height:{height}px;">'
            '<div><b>Bu hafta henüz soru çözülmedi.</b><br>'
            'İlk mini denemeyi çözünce çubuklar burada belirecek.</div></div>',
            unsafe_allow_html=True,
        )
        return
    df = pd.DataFrame(
        {
            "Gün": ["Bugün" if d == today else TR_DAYS[d.weekday()] for d in days],
            "Çözülen soru": counts,
        }
    )
    df["Gün"] = pd.Categorical(df["Gün"], categories=list(df["Gün"]), ordered=True)
    st.bar_chart(df, x="Gün", y="Çözülen soru", color="#1D4ED8", height=height)


def render_week_card(stats_now: Dict[str, Any], show_sticker: bool = True) -> None:
    solved_now = max(1, int(stats_now["weekly_solved"]))
    graded_now = int(stats_now["correct"]) + int(stats_now["wrong"])
    acc_now = round(int(stats_now["correct"]) / graded_now * 100) if graded_now else 0
    lgs_days_left = format_countdown(LGS_TARGET)[0]
    sticker_html = (
        f'<span class="kp-sticker">LGS\'ye {lgs_days_left} gün!</span>'
        if FUN_ACTIVE and show_sticker and lgs_days_left > 0 else ""
    )
    st.markdown(
        f"""
        <div class="kp-preview">{sticker_html}
            <div class="kp-preview-head">
                <div><small>Son 7 gün</small><strong>{html.escape(str(stats_now['student_name']))}</strong></div>
                <span class="kp-pill">{html.escape(str(stats_now['grade']))}</span>
            </div>
            <div class="kp-preview-stats">
                <div class="kp-preview-stat"><b>{_fmt(int(stats_now['weekly_solved']))}</b><span>çözülen soru</span></div>
                <div class="kp-preview-stat"><b>%{acc_now}</b><span>doğruluk</span></div>
                <div class="kp-preview-stat"><b>{int(stats_now.get('active_days') or 0)} / 7</b><span>çalışılan gün</span></div>
            </div>
            <div class="kp-meter" style="margin-bottom:0.9rem;"><span style="width:{acc_now}%"></span></div>
            <div class="kp-preview-row"><span>Güçlü konu</span><span>{html.escape(str(stats_now['strong_topic'] or 'Test çözdükçe belli olur'))}</span></div>
            <div class="kp-preview-row"><span>Pekiştirilecek</span><span>{html.escape(str(stats_now['weak_topic'] or 'Test çözdükçe belli olur'))}</span></div>
        </div>
        """,
        unsafe_allow_html=True,
    )


def render_countdown_section() -> None:
    head_col, toggle_col = st.columns([4, 1], vertical_alignment="center")
    with head_col:
        st.markdown('<h2 class="kp-section-title">2027 LGS\'ye kalan süre</h2>', unsafe_allow_html=True)
    with toggle_col:
        live_counter = st.toggle("Canlı sayaç", value=st.session_state.live_tick)
        st.session_state.live_tick = live_counter
    render_countdown_boxes(LGS_TARGET)
    yks_d, yks_h, _, _ = format_countdown(YKS_TARGET)
    st.caption(f"LGS: 13 Haziran 2027 Pazar · YKS (TYT): 19 Haziran 2027 Cumartesi — YKS'ye kalan: {yks_d} gün {yks_h} saat. Tarihler MEB ve ÖSYM 2027 takvimlerinden; sayaç saati tahminidir.")


def render_modules_section() -> None:
    cards = [m for m in MODULE_CARDS if m[3] in ALLOWED_PAGES]
    if not cards:
        return
    st.markdown(
        '<h2 class="kp-section-title">Modüller</h2>'
        '<p class="kp-section-sub">Her biri tek başına çalışır, birlikte daha güçlüdür.</p>',
        unsafe_allow_html=True,
    )
    mod_cols = st.columns(len(cards))
    for col, (code, m_title, m_desc, m_page, m_bg, m_fg) in zip(mod_cols, cards):
        idx = MODULE_CARDS.index((code, m_title, m_desc, m_page, m_bg, m_fg))
        with col:
            with st.container(border=True, key=f"card_mod_{idx}"):
                st.markdown(
                    f"""
                    <div class="kp-mod-icon" style="background:{'#FFFFFF' if FUN_ACTIVE else m_bg};color:{m_fg};">{MODULE_ICONS.get(code, html.escape(code))}</div>
                    <div class="kp-mod-title">{html.escape(m_title)}</div>
                    <div class="kp-mod-desc">{html.escape(m_desc)}</div>
                    """,
                    unsafe_allow_html=True,
                )
                if st.button("Aç →", key=f"mod_open_{idx}"):
                    navigate_to(m_page)


def gap() -> None:
    st.markdown('<div class="kp-gap"></div>', unsafe_allow_html=True)


def greeting(sub: str) -> None:
    first = USER["name"].split()[0]
    hour = datetime.now().hour
    hello = "Günaydın" if 5 <= hour < 12 else "İyi akşamlar" if hour >= 18 else "Merhaba"
    st.markdown(
        f'<h1 class="kp-hero-title" style="font-size:clamp(1.9rem,3vw,2.6rem);margin-bottom:0.3rem;">'
        f'{hello}, <em>{html.escape(first)}</em>!</h1><p class="kp-hero-lead">{html.escape(sub)}</p>',
        unsafe_allow_html=True,
    )


def extract_explanation(full_text: str) -> str:
    """Soru bloğundaki [Çözüm ...] kısmını ayıklar (redaksiyon notu hariç)."""
    m = re.search(r"[\*\[]*\s*Çözüm[^\n\]:]*\]?\**\s*:?\s*(.*?)(?=\n\s*[\*\[]*\s*Redaksiyon|\Z)",
                  full_text, flags=re.IGNORECASE | re.DOTALL)
    return m.group(1).strip().strip("*").strip() if m else ""


def _strip_q_header(stem: str) -> str:
    """'Soru 3' / '**3.**' gibi numara başlığını kökten ayıklar."""
    out = re.sub(r"^\s*(?:#{1,6}\s*)?(?:\*\*)?\s*(?:Soru\s*\d+|\d+\s*(?:\.\s*Soru|[\.\)]))\s*[\.:\-–]?\s*(?:\*\*)?\s*",
                 "", stem, count=1, flags=re.IGNORECASE)
    return out.strip() or stem.strip()


def add_text_to_bank(content: str, grade: str, branch: str, outcome: str, difficulty: str = "") -> Tuple[int, int]:
    """Üretilen test metnini sorulara bölüp öğretmenin bankasına TASLAK olarak ekler. (eklenen, cevapsız)"""
    parsed = parse_quiz_questions(content)
    items = [
        {"stem": _strip_q_header(q["stem"]), "options": q["options"], "correct": q.get("correct"),
         "explanation": extract_explanation(q.get("full_text", ""))}
        for q in parsed
    ]
    ids = db.add_bank_questions(USER["id"], items, grade, branch, outcome, difficulty, status="taslak")
    missing = sum(1 for it in items if not it.get("correct"))
    return len(ids), missing


def teacher_brand() -> Tuple[str, str]:
    """(kurum adı, imza) — öğretmen profilinden, boşsa varsayılanlar."""
    prof = db.get_teacher_profile(USER["id"]) if ROLE == "ogretmen" else {}
    return (prof.get("org_name") or BRAND_NAME, prof.get("signature") or USER["name"])


def render_assign_popover(content: str, grade: str, branch: str, outcome: str, key: str, difficulty: str = "") -> None:
    """Öğretmen için: test önce Soru Bankası'na taslak olarak gider; ödev yalnızca onaylı sorulardan atanır."""
    if ROLE != "ogretmen":
        return
    if st.button("Soru Bankama taslak ekle", key=f"to_bank_{key}", type="primary",
                 width="stretch", icon=":material/inventory_2:"):
        added, missing = add_text_to_bank(content, grade, branch, outcome, difficulty)
        if not added:
            st.error("Bu metinde soru bulunamadı (Soru 1 ... A) B) C) D) biçimi gerekli).")
        else:
            msg = f"{added} soru taslak olarak eklendi. Soru Bankam'da kontrol edip onaylayın."
            if missing:
                msg += f" {missing} sorunun cevabı okunamadı; onaydan önce işaretleyin."
            record_activity("Soru Bankam", f"{added} taslak soru eklendi")
            st.session_state["bank_flash"] = msg
            navigate_to("Soru Bankam")


def render_class_assign_form(content: str, grade: str, branch: str, outcome: str, key: str) -> None:
    """Onaylı sorulardan oluşan metni sınıfa ödev olarak atar."""
    classes = db.teacher_classes(USER["id"])
    with st.popover("Sınıfa ödev ata", width="stretch"):
        if not classes:
            st.info("Önce **Sınıflarım** sayfasından bir sınıf oluşturun.")
            return
        cls_map = {f"{c['name']} ({c['member_count']} öğrenci)": c["id"] for c in classes}
        cls_label = st.selectbox("Sınıf", list(cls_map.keys()), key=f"as_cls_{key}")
        title = st.text_input("Ödev başlığı", value=f"{branch} · {outcome[:60]}", key=f"as_title_{key}")
        due = st.date_input("Son teslim", value=date.today() + timedelta(days=7), key=f"as_due_{key}")
        video = st.text_input(
            "Konu anlatım videosu (isteğe bağlı)", key=f"as_vid_{key}",
            placeholder="https://www.youtube.com/watch?v=...",
            help="Öğrenci soruları çözmeden önce bu videoyu görür. Kendi videonuz ya da YouTube bağlantısı olabilir.",
        )
        if st.button("Ata", key=f"as_btn_{key}", type="primary", width="stretch"):
            if not parse_quiz_questions(content):
                st.error("Bu metinde çözülebilir soru bulunamadı (Soru 1 ... A) B) C) D) biçimi gerekli).")
                return
            try:
                db.create_assignment(cls_map[cls_label], title, content, grade, branch, outcome, due.isoformat(), video)
            except ValueError as exc:
                st.error(str(exc))
                return
            record_activity("Ödev", f"{title} → {cls_label}")
            st.success("Ödev atandı. Öğrenciler portaldaki Ödevlerim sekmesinde görecek.")


def parse_student_list(text: str, upload: Any = None) -> List[Dict[str, str]]:
    """Serbest metin ya da CSV/XLSX'ten [{"name", "email"}] listesi."""
    raw_rows: List[List[str]] = []
    if upload is not None:
        import pandas as pd

        try:
            if upload.name.lower().endswith(".xlsx"):
                df = pd.read_excel(upload, header=None, dtype=str)
            else:
                data = upload.getvalue().decode("utf-8-sig", errors="replace")
                sep = ";" if data.count(";") > data.count(",") else ","
                df = pd.read_csv(io.StringIO(data), header=None, dtype=str, sep=sep)
            raw_rows += [[str(v) if str(v) != "nan" else "" for v in row] for row in df.fillna("").values.tolist()]
        except Exception as exc:
            st.error(f"Dosya okunamadı: {exc}")
    for line in (text or "").splitlines():
        if line.strip():
            raw_rows.append(re.split(r"[;,\t]", line))
    out: List[Dict[str, str]] = []
    seen: set = set()
    for cells in raw_rows:
        cells = [c.strip() for c in cells if c is not None]
        if not cells or not cells[0]:
            continue
        name = cells[0]
        if name.lower() in ("ad soyad", "ad", "isim", "öğrenci", "ogrenci", "name"):
            continue  # başlık satırı
        email = next((c for c in cells[1:] if "@" in c), "")
        k = (name.lower(), email.lower())
        if k in seen:
            continue
        seen.add(k)
        out.append({"name": name, "email": email})
    return out


def render_bank_editor(q: Dict[str, Any]) -> None:
    """Taslak sorunun düzenleme kartı: düzelt, cevabı işaretle, onayla ya da sil."""
    qid = q["id"]
    letters = sorted(set(["A", "B", "C", "D"]) | set(q["options"].keys()))
    with st.container(border=True, key=f"card_bq_{qid}"):
        st.caption(" · ".join(x for x in [f"#{qid}", q.get("grade"), q.get("branch"), q.get("difficulty")] if x))
        with st.form(f"bq_form_{qid}", border=False):
            outcome = st.text_input("Kazanım", value=q.get("outcome") or "", key=f"bq_out_{qid}")
            stem = st.text_area("Soru kökü", value=q["stem"], height=120, key=f"bq_stem_{qid}")
            opt_cols = st.columns(2)
            opts: Dict[str, str] = {}
            for i, letter in enumerate(letters):
                with opt_cols[i % 2]:
                    opts[letter] = st.text_input(f"{letter})", value=q["options"].get(letter, ""), key=f"bq_{qid}_{letter}")
            cur = q.get("correct")
            correct = st.radio("Doğru cevap", letters, index=letters.index(cur) if cur in letters else None,
                               horizontal=True, key=f"bq_ok_{qid}")
            if cur not in letters:
                st.warning("Cevap anahtarı okunamadı. Doğru şıkkı işaretleyin.")
            expl = st.text_area("Çözüm / açıklama (öğrenciye gösterilmez, sizin notunuz)",
                                value=q.get("explanation") or "", height=80, key=f"bq_ex_{qid}")
            b1, b2, b3 = st.columns(3)
            approve = b1.form_submit_button("Kaydet ve onayla", type="primary", width="stretch")
            save = b2.form_submit_button("Sadece kaydet", width="stretch")
            remove = b3.form_submit_button("Sil", width="stretch")
        if approve or save:
            try:
                db.update_bank_question(USER["id"], qid, stem, opts, correct, expl, outcome)
                if approve:
                    db.set_bank_status(USER["id"], [qid], "onayli")
                    st.toast(f"#{qid} onaylandı.")
                st.rerun()
            except ValueError as exc:
                st.error(str(exc))
        if remove:
            db.delete_bank_questions(USER["id"], [qid])
            st.rerun()


def _bank_meta(chosen: List[Dict[str, Any]]) -> Tuple[str, str, str]:
    grades = list(dict.fromkeys(q.get("grade") or "" for q in chosen))
    branches = list(dict.fromkeys(q.get("branch") or "" for q in chosen))
    outcomes = list(dict.fromkeys(q.get("outcome") or "" for q in chosen if q.get("outcome")))
    grade = grades[0] if len(grades) == 1 else "Karma"
    branch = branches[0] if len(branches) == 1 else "Karma"
    outcome = outcomes[0] if len(outcomes) == 1 else "; ".join(outcomes)[:120]
    return grade, branch, outcome


def booklet_download(content: str, title: str, meta: str, key: str) -> None:
    questions = parse_quiz_questions(content)
    if not questions:
        st.button("Optik formlu kitapçık", key=f"bk_dis_{key}", disabled=True, width="stretch",
                  help="Çözülebilir soru bulunamadı.")
        return
    st.download_button(
        "Optik formlu kitapçık",
        data=reports.build_exam_booklet_docx(questions, title, meta, LOGO_PNG_BYTES),
        file_name="kursun_kalem_deneme_kitapcigi.docx",
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        key=f"bk_{key}",
        icon=":material/print:",
        width="stretch",
    )


def load_into_portal(content: str) -> None:
    st.session_state["portal_exam_source"] = content
    st.session_state["review_map"] = {}
    st.session_state["active_assignment"] = None
    st.session_state.pop("last_exam_report", None)
    navigate_to("Öğrenci Portalı & Çözüm")


def site_programs(grade: str) -> List[Dict[str, str]]:
    """Tanıtım sitesindeki programlar (fiyatlar sitedekiyle aynı tutulmalı). Sınıf bilinmiyorsa başlangıç fiyatı yazılır."""
    m = re.match(r"\s*(\d+)", str(grade or ""))
    g = int(m.group(1)) if m else 0
    if g in (5, 6, 7):
        paket = ("5–7. Sınıf Tüm Dersler", "2.990 ₺", "okullar kapanana kadar")
    elif g == 8:
        paket = ("LGS Tüm Dersler", "3.990 ₺", "LGS’ye kadar")
    elif g >= 11:
        paket = ("TYT Tüm Dersler", "4.490 ₺", "YKS’ye kadar")
    else:
        paket = None if g else ("Dijital Paketler", "2.990 ₺", "’den başlayan fiyatlarla")
    out = [{"ikon": "🎯", "renk": "#DBEAFE", "ad": "Birebir Koçluk", "fiyat": "2.490 ₺", "birim": "ayda",
            "ne": "Koç öğretmen haftayı birlikte planlar, ayda 4 birebir online etüt yapar.", "url": "kocluk.html"},
           {"ikon": "✏️", "renk": "#FEF3C7", "ad": "Kalemdaş", "fiyat": "3.400 ₺" if g >= 9 else "2.800 ₺",
            "birim": "4 ders" if g else "’den başlayan, 4 ders",
            "ne": "Takılınan konu birebir ve canlı anlatılır. Her dersten sonra veliye rapor gider.",
            "url": "ozel-ders.html" + (f"?kademe={'lise' if g >= 9 else 'ortaokul'}" if g else "")}]
    if g == 0 or g >= 8:
        out.append({"ikon": "🔴", "renk": "#FFE4E6", "ad": "Canlı Sınıf", "fiyat": "1.490 ₺" if g in (0, 9, 10) else "1.990 ₺",
                    "birim": "ayda" if g else "’den başlayan, ayda",
                    "ne": "En fazla 20 kişilik grupla haftalık canlı ders. Ön kayıt açık ve ücretsiz.", "url": "canli-sinif.html"})
    if paket:
        out.append({"ikon": "📚", "renk": "#DCFCE7", "ad": paket[0], "fiyat": paket[1], "birim": paket[2],
                    "ne": "Sorular, denemeler, hata defteri ve öğretmen çözümü tek pakette.", "url": "fiyatlar.html"})
    return out


def render_program_section(grade: str, veli: bool, paketsiz: bool = False) -> None:
    """Giriş yapan öğrenci ve veliye sitedeki programları gösterir (mağaza sürümünde satış gösterilmez)."""
    if store_app_mode():
        return
    progs = [p for p in site_programs(grade) if not (paketsiz and p["ikon"] == "📚")]
    st.markdown(
        '<h2 class="kp-section-title">' + ("Öğretmenle birebir ya da canlı" if paketsiz else "Çocuğunuz için destek seçenekleri" if veli else "Daha fazla desteğe ihtiyacın olursa") + "</h2>"
        '<p class="kp-section-sub">' + ("Fiyatlara KDV dahildir. Emin değilseniz bize yazın, birlikte bakalım." if veli
                                        else "Beğendiğini velinle paylaş, birlikte karar verin. Fiyatlara KDV dahildir.") + "</p>",
        unsafe_allow_html=True,
    )
    for col, (i, p) in zip(st.columns(len(progs)), enumerate(progs)):
        with col:
            with st.container(border=True, key=f"card_prog_{i}"):
                st.markdown(
                    f'''<div class="kk-prog"><span class="kk-prog-ikon" style="background:{p["renk"]}">{p["ikon"]}</span>
                    <b>{html.escape(p["ad"])}</b><p>{html.escape(p["ne"])}</p>
                    <div class="kk-prog-fiyat">{p["fiyat"]}<span>{"" if p["birim"].startswith("’") else " · "}{html.escape(p["birim"])}</span></div></div>''',
                    unsafe_allow_html=True,
                )
                url = f"{APP_PUBLIC_URL}/{p['url']}"
                st.link_button("Ayrıntılar", url, width="stretch")
                if veli:
                    wa = _whatsapp_link(f"Merhaba, {('çocuğum ' + grade + ' öğrencisi. ') if grade else ''}{p['ad']} hakkında bilgi almak istiyorum.")
                else:
                    wa = "https://wa.me/?text=" + urllib.parse.quote(f"{p['ad']} bana uygun olabilir, birlikte bakalım mı? {url}")
                if wa:
                    st.link_button("WhatsApp’tan sorun" if veli else "Velime gönder", wa, type="primary", width="stretch")


DERS_RENK = {"Matematik": "#DBEAFE", "Fen": "#D1FAE5", "Türkçe": "#FCE7F3", "İnkılap Tarihi": "#FFEDD5", "Din Kültürü": "#EDE9FE", "İngilizce": "#FEF3C7"}
# Sitedeki eğitici oyunlar: (dosya, simge, ders, en küçük sınıf, en büyük sınıf, ad, kısa söz)
OYUNLAR: List[Tuple[str, str, str, int, int, str, str]] = [
    ("karekok-rampasi", "📈", "Matematik", 8, 8, "Karekök Rampası", "√50 hangi iki tam sayı arasında?"),
    ("denklem-terazisi", "⚖️", "Matematik", 6, 8, "Denklem Terazisi", "Teraziyi dengede tut, x’i yalnız bırak."),
    ("kesir-pizzacisi", "🍕", "Matematik", 5, 6, "Kesir Pizzacısı", "Siparişteki kesre göre pizzayı hazırla."),
    ("mevsim-yorungesi", "🌍", "Fen", 8, 8, "Mevsim Yörüngesi", "21 Haziran’da Dünya nerede?"),
    ("besin-zinciri", "🦅", "Fen", 6, 8, "Besin Zinciri", "Bir halka azalınca ne olur?"),
    ("devre-kur", "💡", "Fen", 6, 7, "Devre Kur", "Seri mi, paralel mi? Ampulleri yak."),
    ("yazim-dedektifi", "🔍", "Türkçe", 5, 8, "Yazım Dedektifi", "de / da, ki, mi: doğru yazımı bul."),
    ("ek-ustasi", "🚂", "Türkçe", 5, 6, "Ek Ustası", "Köke doğru eki tak, treni kur."),
    ("zaman-seridi", "📜", "İnkılap Tarihi", 8, 8, "Zaman Şeridi", "Olayları doğru sıraya diz."),
    ("inkilap-raflari", "🗄️", "İnkılap Tarihi", 8, 8, "İnkılap Rafları", "İnkılapları doğru rafa yerleştir."),
    ("word-hunt", "🔤", "İngilizce", 8, 8, "Word Hunt", "Kelimeleri eşleştir, cümleyi tamamla."),
    ("letter-mix", "🔠", "İngilizce", 8, 8, "Letter Mix", "Karışık harflerden kelimeyi kur."),
    ("kavram-kartlari", "📘", "Din Kültürü", 8, 8, "Kavram Kartları", "Tanımı oku, kavramı bul."),
    ("zekat-sadaka", "🧺", "Din Kültürü", 8, 8, "Zekât mı, Sadaka mı?", "Özelliği oku, doğru sepete at."),
]
# Sitedeki hazır ders videoları: (dosya, ders, ad, alt başlık, süre, zemin)
HAZIR_DERSLER: List[Tuple[str, str, str, str, str, str]] = [
    ("mat-karekok", "Matematik", "Kareköklü İfadeler", "Karekök · a√b · dört işlem", "5:35", "#1E3A8A"),
    ("fen-mevsimler", "Fen Bilimleri", "Mevsimlerin Oluşumu", "Eksen eğikliği · ışınların açısı", "3:10", "#065F46"),
    ("tr-fiilimsi", "Türkçe", "Fiilimsiler", "İsim-fiil · sıfat-fiil · zarf-fiil", "5:25", "#9D174D"),
]


def user_grade_no() -> int:
    m = re.match(r"\s*(\d+)", str(USER.get("grade") or ""))
    return int(m.group(1)) if m else 0


def oyunlar_for(g: int) -> List[Tuple[str, str, str, int, int, str, str]]:
    return [o for o in OYUNLAR if not g or o[3] <= g <= o[4]]


def render_oyun_kartlari(liste: List[Tuple[str, str, str, int, int, str, str]], key: str) -> None:
    for bas in range(0, len(liste), 4):
        for col, o in zip(st.columns(4), liste[bas:bas + 4]):
            with col:
                with st.container(border=True, key=f"card_oy_{key}_{o[0]}"):
                    sinif = f"{o[3]}. sınıf" if o[3] == o[4] else f"{o[3]}–{o[4]}. sınıf"
                    st.markdown(f'<div class="kk-kapak" style="background:{DERS_RENK[o[2]]}"><span>{o[1]}</span></div><div class="kk-icerik">'
                                f'<small>{o[2]} · {sinif}</small><b>{html.escape(o[5])}</b><p>{html.escape(o[6])}</p></div>', unsafe_allow_html=True)
                    if st.button("Oyna", key=f"oy_{key}_{o[0]}", type="primary", width="stretch", icon=":material/play_arrow:"):
                        st.session_state["oyun_acik"] = o[0]
                        navigate_to("Teneffüs")


def render_hazir_dersler(key: str) -> None:
    for col, d in zip(st.columns(3), HAZIR_DERSLER):
        with col:
            with st.container(border=True, key=f"card_hd_{key}_{d[0]}"):
                st.markdown(f'<div class="kk-kapak video" style="background:{d[5]}"><img src="{LOGO_DATA_URI}" alt=""/><strong>{html.escape(d[2])}</strong><em>{d[4]}</em></div>'
                            f'<div class="kk-icerik"><small>8. sınıf · {d[1]}</small><p>{html.escape(d[3])}</p></div>', unsafe_allow_html=True)
                if st.button("Dersi izle", key=f"hd_{key}_{d[0]}", type="primary", width="stretch", icon=":material/play_circle:"):
                    st.session_state["hazir_ders"] = d[0]
                    navigate_to("Animasyonlu Ders")


def render_hazir_oynatici() -> None:
    sec = next((d for d in HAZIR_DERSLER if d[0] == st.session_state.get("hazir_ders")), None)
    if not sec:
        return
    with st.container(border=True, key="card_oynatici"):
        st.markdown(f'<h2 class="kp-section-title" style="font-size:1.4rem;">{html.escape(sec[2])}</h2>', unsafe_allow_html=True)
        st.video(f"{APP_PUBLIC_URL}/dersler/{sec[0]}.mp4", autoplay=True)
        o1, o2, o3 = st.columns(3)
        o1.link_button("Ders notunu aç (PDF)", f"{APP_PUBLIC_URL}/dersler/{sec[0]}.pdf", width="stretch", icon=":material/description:")
        if o2.button("Seviye testiyle dene", key="hd_test", width="stretch", icon=":material/speed:"):
            navigate_to("Seviyem")
        if o3.button("Kapat", key="hd_kapat", width="stretch", icon=":material/close:"):
            st.session_state.pop("hazir_ders", None)
            st.rerun()


def render_teneffus() -> None:
    acik = next((o for o in OYUNLAR if o[0] == st.session_state.get("oyun_acik")), None)
    if acik:
        url = f"{APP_PUBLIC_URL}/{acik[0]}.html"
        t1, t2, t3 = st.columns([2, 1, 1], vertical_alignment="center")
        t1.markdown(f'<h2 class="kp-section-title" style="font-size:1.4rem;">{acik[1]} {html.escape(acik[5])}</h2>', unsafe_allow_html=True)
        if t2.button("Bütün oyunlar", key="oy_geri", width="stretch", icon=":material/arrow_back:"):
            st.session_state.pop("oyun_acik", None)
            st.rerun()
        t3.link_button("Tam ekran", url, width="stretch", icon=":material/open_in_new:")
        import streamlit.components.v1 as _oy_components
        _oy_components.iframe(url, height=820, scrolling=True)
        return
    g = user_grade_no()
    sana = oyunlar_for(g) if g else OYUNLAR
    if sana:
        st.markdown(f'<h2 class="kp-section-title">{"Senin sınıfına göre" if g else "Bütün oyunlar"}</h2>', unsafe_allow_html=True)
        render_oyun_kartlari(sana, "s")
    diger = [o for o in OYUNLAR if o not in sana]
    if diger:
        gap()
        st.markdown(f'<h2 class="kp-section-title">{"Diğer sınıfların oyunları" if sana else "Temelini tazele: ortaokul oyunları"}</h2>', unsafe_allow_html=True)
        render_oyun_kartlari(diger, "d")


def render_konu_onerileri() -> None:
    """Boş form yerine tek dokunuşla seçilen konular: sınıfın her dersinden bir kazanım."""
    grade = USER.get("grade") if USER.get("grade") in GRADE_LEVELS_2027 else "8. Sınıf (LGS)"
    st.markdown('<p class="kk-secbas">Bir konu seç, gerisini biz dolduralım:</p>', unsafe_allow_html=True)
    dersler = get_branches_for_grade_2027(grade)[:6]
    for col, d in zip(st.columns(max(1, len(dersler))), dersler):
        kaz = get_outcomes_for_2027(grade, d, get_areas_for_grade_branch_2027(grade, d)[0])[0]
        temiz = re.sub(r"^[A-ZÇĞİÖŞÜa-z]*\.?[\d.]+\s*", "", kaz).strip() or kaz
        with col:
            if st.button(d, key=f"konu_{d}", width="stretch", help=temiz):
                st.session_state["lesson_prefill"] = {"grade": grade, "branch": d, "outcome": temiz}
                st.rerun()


def _step_html(no: int, done: bool, title: str, text: str) -> str:
    mark = "✓" if done else str(no)
    return (f'<div class="kk-adim{" tamam" if done else ""}"><i>{mark}</i><b>{html.escape(title)}</b><p>{html.escape(text)}</p></div>')


def render_student_start(levels: List[Dict[str, Any]], parent_linked: bool) -> None:
    """İlk girişte sıfırlar yerine ne yapacağını gösteren üç adım."""
    with st.container(border=True, key="card_start"):
        st.markdown('<h2 class="kp-section-title" style="font-size:1.45rem;">Buradan başla</h2>'
                    '<p class="kp-section-sub">Üç küçük adım. Sonra burası senin ilerlemenle dolacak.</p>', unsafe_allow_html=True)
        c1, c2, c3 = st.columns(3, gap="medium")
        with c1:
            st.markdown(_step_html(1, bool(levels), "Seviyeni gör", "Bir konu seç, 6 soruluk testi çöz. Birkaç dakika sürer."), unsafe_allow_html=True)
            if st.button("Başka bir konuyu dene" if levels else "Seviye testine başla", key="start_level",
                         type="secondary" if levels else "primary", width="stretch"):
                navigate_to("Seviyem")
        with c2:
            st.markdown(_step_html(2, False, "Takıldığın konuyu izle", "Konuyu seç, sahne sahne ve sesli anlatılsın."), unsafe_allow_html=True)
            if st.button("Animasyonlu ders aç", key="start_lesson", type="primary" if levels else "secondary", width="stretch"):
                navigate_to("Animasyonlu Ders")
        with c3:
            code = str(USER.get("link_code") or "")
            st.markdown(_step_html(3, parent_linked, "Velini bağla",
                                   "Velin ilerlemeni kendi hesabından görüyor." if parent_linked else f"Bağlantı kodun: {code}. Velin ücretsiz hesabına bu kodu yazsın."),
                        unsafe_allow_html=True)
            if not parent_linked and code:
                st.link_button("Kodu velime gönder", "https://wa.me/?text=" + urllib.parse.quote(
                    f"Kurşun Kalem’de ilerlememi görmek için ücretsiz veli hesabı açıp şu kodu yazar mısın? Kodum: {code} "
                    f"{APP_PUBLIC_URL}/uygulama.html?baslat=veli"), width="stretch")


# ==============================================================================
# 1. ANA SAYFA (role göre)
# ==============================================================================
if current_page == "Ana Sayfa":
    stats_now = st.session_state["parent_student_stats"]

    # ---------------- ÖĞRENCİ ----------------
    if ROLE == "ogrenci":
        prog = user_progress(USER["id"])
        due = gamify.due_reviews(st.session_state.get("error_notebook_2028", []))
        pending = [a for a in db.student_assignments(USER["id"]) if not a.get("submitted_at")]
        _levels = db.student_levels(USER["id"])
        _yeni = prog["total_solved"] == 0 and not _levels and not pending   # henüz hiçbir şey yapmamış öğrenci
        _g = user_grade_no()
        _saat = datetime.now().hour
        _selam = "Günaydın" if 5 <= _saat < 12 else "İyi akşamlar" if _saat >= 18 else "Merhaba"
        _hedef = format_countdown(YKS_TARGET if _g >= 9 else LGS_TARGET)[0]
        st.markdown(hero_html(
            f"{_selam}, {html.escape(USER['name'].split()[0])}!",
            "Hoş geldin! Önce seviyeni görelim, sonra eksiklerini kapatalım." if _yeni
            else "Bugün de biraz ilerleyelim. Küçük adımlar, büyük netler.",
            "#1D4ED8", "#FFFFFF",
            f"{'YKS' if _g >= 9 else 'LGS'}’ye {_hedef} gün!" if _g in (8, 12) and _hedef > 0 else "Kalemler hazır mı?",
            "√49 ★ A+", title_is_html=True), unsafe_allow_html=True)
        _new_ans = db.help_unseen_answers(USER["id"])
        if _new_ans:
            na1, na2 = st.columns([4, 1], vertical_alignment="center")
            with na1:
                st.markdown(f'<div class="kp-banner kp-banner-hw"><b>{_new_ans} sorun</b> öğretmen tarafından '
                            f'cevaplandı.</div>', unsafe_allow_html=True)
            with na2:
                if st.button("Cevabı gör", key="home_help", type="primary", width="stretch"):
                    navigate_to("Öğretmene Sor")

        if prog["total_solved"] < 20 and not pending:
            render_student_start(_levels, db.linked_parent_count(USER["id"]) > 0)
            gap()

        _oyunlar = oyunlar_for(_g)[:4]
        if _g in (0, 8):
            st.markdown('<h2 class="kp-section-title">Bugün ne izleyelim?</h2><p class="kp-section-sub">Hazır dersler, hemen başlar.</p>', unsafe_allow_html=True)
            render_hazir_dersler("ana")
            gap()
        if _oyunlar:
            st.markdown('<h2 class="kp-section-title">Teneffüs: oynayarak öğren</h2><p class="kp-section-sub">Sınıfına göre seçtik. Hepsi ücretsiz.</p>', unsafe_allow_html=True)
            render_oyun_kartlari(_oyunlar, "ana")
            gap()

        # Hiç soru çözmemiş öğrenciye sıfırlarla dolu kartlar gösterilmez
        if not _yeni:
          t1, t2, t3 = st.columns(3, gap="medium")
          with t1:
              with st.container(border=True, key="card_today"):
                  goal_pct = min(100, round(100 * prog["solved_today"] / max(1, prog["goal"])))
                  done_txt = "Hedef tamam!" if goal_pct >= 100 else f"{prog['goal'] - prog['solved_today']} soru kaldı"
                  st.markdown(
                      f"""
                      <div class="kp-today-label">BUGÜNKÜ HEDEFİN</div>
                      <div class="kp-today-big">{prog['solved_today']}<span> / {prog['goal']} soru</span></div>
                      <div class="kp-meter" style="margin:0.6rem 0 0.4rem;"><span style="width:{goal_pct}%;background:#16A34A"></span></div>
                      <div class="kp-today-sub">{done_txt} · <b>{prog['streak']} gün</b> seri</div>
                      """,
                      unsafe_allow_html=True,
                  )
                  if st.button("Mini deneme çöz", key="home_go_exam", type="primary", width="stretch"):
                      navigate_to("Öğrenci Portalı & Çözüm")
          with t2:
              with st.container(border=True, key="card_review"):
                  st.markdown(
                      f"""
                      <div class="kp-today-label">TEKRAR ZAMANI</div>
                      <div class="kp-today-big">{len(due)}<span> soru</span></div>
                      <div class="kp-today-sub" style="margin-top:0.55rem;">
                      {"Hata defterinden bugün tekrar etmen gerekenler hazır." if due else "Bugün tekrar edilecek soru yok. Harika!"}
                      </div>
                      """,
                      unsafe_allow_html=True,
                  )
                  if st.button("Tekrar testini başlat", key="home_review", width="stretch", disabled=not due):
                      start_review_exam(due)
          with t3:
              with st.container(border=True, key="card_homework"):
                  st.markdown(
                      f"""
                      <div class="kp-today-label">ÖDEVLERİN</div>
                      <div class="kp-today-big">{len(pending)}<span> bekleyen</span></div>
                      <div class="kp-today-sub" style="margin-top:0.55rem;">
                      {html.escape(pending[0]["title"] + " · " + pending[0]["class_name"]) if pending else "Bekleyen ödevin yok."}
                      </div>
                      """,
                      unsafe_allow_html=True,
                  )
                  if st.button("Ödevi çöz" if pending else "Sınıfa katıl", key="home_homework", width="stretch"):
                      if pending:
                          start_assignment(pending[0])
                      else:
                          st.session_state["portal_tab_hint"] = "Ödevlerim"
                          navigate_to("Öğrenci Portalı & Çözüm")

          gap()
          w_l, w_r = st.columns([1.2, 1.0], gap="large", vertical_alignment="center")
          with w_l:
              st.markdown('<h2 class="kp-section-title" style="font-size:1.3rem;">Son 7 gün</h2>', unsafe_allow_html=True)
              render_week_chart(USER["id"], height=240)
          with w_r:
              render_week_card(stats_now)
          gap()
        if not bag_summary_global["total_count"]:
            render_program_section(str(USER.get("grade") or ""), veli=False)
            gap()
        # Sınıf seçici
        with st.container(border=True, key="card_grade"):
            sel_l, sel_r = st.columns([1.3, 1.0], vertical_alignment="center")
            with sel_l:
                st.markdown(
                    '<h2 class="kp-section-title">Ne çalışmak istiyorsun?</h2>'
                    '<p class="kp-section-sub" style="margin-bottom:0;">Sınıfını ya da sınavını seç, uygun modül açılsın.</p>',
                    unsafe_allow_html=True,
                )
            with sel_r:
                group_names = list(GRADE_GROUPS.keys())
                selected_group = st.segmented_control(
                    "Kademe", options=group_names, default=group_names[0],
                    key="grade_group_sel", label_visibility="collapsed",
                ) or group_names[0]
            g_idx = group_names.index(selected_group)
            chip_cols = st.columns(4)
            for idx, chip_label in enumerate(GRADE_GROUPS[selected_group]):
                chip = CHIP_BY_LABEL[chip_label]
                if chip["page"] not in ALLOWED_PAGES:
                    continue
                with chip_cols[idx % 4]:
                    if st.button(chip["label"], key=f"grade_chip_{g_idx}_{idx}", width="stretch"):
                        st.session_state["factory_grade"] = chip["grade"]
                        st.session_state["factory_grade_sync"] = True
                        st.session_state["dk_exam"] = chip["exam"]
                        record_activity("Hızlı Kademe", f"{chip['label']} seçildi")
                        navigate_to(chip["page"])

        gap()
        render_modules_section()

        gap()
        # Önerilen odak konuları: önce öğrencinin gerçek zayıf kazanımları, veri yoksa genel öneriler
        _xr_home = db.student_xray(USER["id"])
        _my_weak = [o for o in _xr_home["outcomes"] if o["acc"] < 80][:4]
        if _my_weak:
            focus_items = [
                {"topic": o["outcome"], "branch": o["branch"] or "—", "grade": USER.get("grade") or "",
                 "action": f"{o['n']} ödevde ortalama %{o['acc']} doğru", "pct": o["acc"]}
                for o in _my_weak
            ]
            focus_sub = "Senin ödev sonuçlarına göre en çok tekrar isteyen kazanımlar."
        else:
            focus_items = [{**p, "pct": None} for p in ONCELIKLI_EKSIK_SIRASI]
            focus_sub = "Genel öneri: sınavda sık çıkan, öğrencilerin çok zorlandığı konular. Ödev çözdükçe sana özel olur."
        pr_l, pr_r = st.columns([4, 1], vertical_alignment="bottom")
        with pr_l:
            st.markdown(
                '<h2 class="kp-section-title">Önerilen odak konuları</h2>'
                f'<p class="kp-section-sub">{focus_sub}</p>',
                unsafe_allow_html=True,
            )
        with pr_r:
            if st.button("Tüm analizi gör →", key="prio_all"):
                navigate_to("Öğrenci Röntgeni")
        with st.container(border=True, key="card_prio"):
            for idx, p_item in enumerate(focus_items):
                if idx:
                    st.markdown('<div class="kp-prio-divider"></div>', unsafe_allow_html=True)
                c_num, c_txt, c_meter, c_btn = st.columns([0.45, 5, 2.2, 1.2], vertical_alignment="center")
                with c_num:
                    st.markdown(f'<div class="kp-prio-num">{idx + 1}</div>', unsafe_allow_html=True)
                with c_txt:
                    st.markdown(
                        f'<div class="kp-prio-title">{html.escape(p_item["topic"])}</div>'
                        f'<div class="kp-prio-sub">{html.escape(p_item["branch"])} · {html.escape(p_item["action"])}</div>',
                        unsafe_allow_html=True,
                    )
                with c_meter:
                    pct = p_item.get("pct")
                    if pct is not None:
                        bar_color = "#DC2626" if pct < 50 else "#EA580C" if pct < 60 else "#CA8A04"
                        st.markdown(
                            f'<div class="kp-meter-label"><span>Senin doğrun</span><b style="color:#0F172A">%{pct}</b></div>'
                            f'<div class="kp-meter"><span style="width:{pct}%;background:{bar_color}"></span></div>',
                            unsafe_allow_html=True,
                        )
                    else:
                        st.markdown('<span class="kp-tag-warn">Genel öneri</span>', unsafe_allow_html=True)
                with c_btn:
                    if st.button("Çalış", key=f"prio_btn_{idx}", width="stretch"):
                        st.session_state["factory_focus_topic"] = p_item["topic"]
                        if p_item["branch"] != "—":
                            st.session_state["factory_branch"] = p_item["branch"]
                        if p_item["grade"] in GRADE_LEVELS_2027:
                            st.session_state["factory_grade"] = p_item["grade"]
                            st.session_state["factory_grade_sync"] = True
                        st.session_state["fab_theme_inp"] = p_item["topic"]
                        st.session_state["factory_sync_pending"] = True
                        record_activity("Öncelikli Akış", f"{p_item['topic']} seçildi")
                        navigate_to("Soru & Redaksiyon Fabrikası")

        gap()
        b_l, b_r = st.columns([2, 1], gap="large")
        with b_l:
            earned = db.user_badges(USER["id"])
            st.markdown(
                f'<h2 class="kp-section-title" style="font-size:1.3rem;">Rozetlerin '
                f'<span style="font-size:1rem;color:#64748B;">({len(earned)}/{len(gamify.BADGES)})</span></h2>',
                unsafe_allow_html=True,
            )
            render_badge_grid(earned)
        with b_r:
            st.markdown('<h2 class="kp-section-title" style="font-size:1.3rem;">Son aktiviteler</h2>', unsafe_allow_html=True)
            logs = st.session_state.get("activity_log", [])[:5]
            if not logs:
                st.caption("Henüz bir hareket yok. İlk mini denemeni çözerek başla!")
            for item in logs:
                st.markdown(
                    f"""
                    <div style="padding:0.6rem 0;border-bottom:1px solid #E2E8F0;">
                        <div style="font-size:0.78rem;color:#64748B;">{html.escape(item['time'])} · {html.escape(item['module'])}</div>
                        <div style="font-size:0.9rem;color:#0F172A;margin-top:0.1rem;">{html.escape(item['summary'])}</div>
                    </div>
                    """,
                    unsafe_allow_html=True,
                )

        gap()
        render_countdown_section()

    # ---------------- VELİ ----------------
    elif ROLE == "veli":
        if not LIVE_STUDENT_ID:
            greeting("Hoş geldiniz! Çocuğunuzun hesabını bağlayın, ilerlemesini buradan takip edin.")
            with st.container(border=True, key="card_link"):
                st.markdown(
                    '<h2 class="kp-section-title" style="font-size:1.3rem;">Öğrenci bağla</h2>'
                    '<p class="kp-section-sub">Bağlantı kodu, çocuğunuzun <b>Profilim &amp; Rozetler</b> sayfasında yazar.</p>',
                    unsafe_allow_html=True,
                )
                lc1, lc2 = st.columns([3, 1], vertical_alignment="bottom")
                with lc1:
                    code_in = st.text_input("Bağlantı kodu", max_chars=6, key="home_link_code")
                with lc2:
                    if st.button("Bağla", key="home_link_btn", type="primary", width="stretch"):
                        try:
                            child = db.link_parent(USER["id"], code_in)
                            st.success(f"{child['name']} hesabınıza bağlandı.")
                            st.rerun()
                        except ValueError as exc:
                            st.error(str(exc))
                a1, a2, a3 = st.columns(3, gap="medium")
                a1.markdown(_step_html(1, False, "Çocuğunuz hesap açsın", "Ücretsizdir, kart bilgisi istenmez."), unsafe_allow_html=True)
                a2.markdown(_step_html(2, False, "Kodunu size göndersin", "6 haneli kod ana sayfasında ve profilinde yazar."), unsafe_allow_html=True)
                a3.markdown(_step_html(3, False, "Kodu yukarıya yazın", "Hesabı hemen bağlanır, veriler burada görünür."), unsafe_allow_html=True)
                st.link_button("Çocuğuma hesap açma bağlantısını gönder", "https://wa.me/?text=" + urllib.parse.quote(
                    "Kurşun Kalem’de ücretsiz öğrenci hesabını aç, sonra bağlantı kodunu bana gönder: "
                    f"{APP_PUBLIC_URL}/uygulama.html?baslat=ogrenci"))
            gap()
            st.markdown(
                '<h2 class="kp-section-title">Bağladığınızda neler göreceksiniz?</h2>'
                '<div class="kk-gorecek">'
                '<div><b>📈 Bu hafta ne çözdü?</b><p>Soru sayısı, doğruluk ve çalıştığı günler.</p></div>'
                '<div><b>🔍 Nerede takılıyor?</b><p>Çözdüğü test ve ödevlere göre güçlü ve pekiştirilecek konular.</p></div>'
                '<div><b>📝 Koçu ne diyor?</b><p>Koçluk alıyorsa öğretmenin haftalık notları.</p></div>'
                '<div><b>📄 Aylık rapor</b><p>Gelişimi ay ay görün, indirin, yazdırın.</p></div></div>',
                unsafe_allow_html=True,
            )
            gap()
            render_program_section("", veli=True)
        else:
            child = db.get_user(LIVE_STUDENT_ID) or {}
            child_prog = user_progress(LIVE_STUDENT_ID)
            greeting(f"{child.get('name', 'Öğrenciniz')} bu hafta nasıl gidiyor, birlikte bakalım.")
            if child_prog["total_solved"] == 0:
                st.markdown('<div class="kp-banner kp-banner-hw"><b>Hesaplar bağlandı.</b> Çocuğunuz henüz soru çözmedi. '
                            'İlk adım 6 soruluk seviye testi: çözdüğü anda sonuçları burada göreceksiniz.</div>', unsafe_allow_html=True)
            v1, v2, v3 = st.columns(3)
            v1.metric("Çalışma serisi", f"{child_prog['streak']} gün")
            v2.metric("Bugün çözülen", f"{child_prog['solved_today']} / {child_prog['goal']}")
            v3.metric("Kazanılan rozet", f"{len(db.user_badges(LIVE_STUDENT_ID))} / {len(gamify.BADGES)}")
            gap()
            w_l, w_r = st.columns([1.2, 1.0], gap="large", vertical_alignment="center")
            with w_l:
                st.markdown('<h2 class="kp-section-title" style="font-size:1.3rem;">Son 7 gün</h2>', unsafe_allow_html=True)
                render_week_chart(LIVE_STUDENT_ID, height=240)
            with w_r:
                render_week_card(stats_now, show_sticker=False)
            if st.button("Veli Takip Paneline git →", key="home_parent_panel", type="primary"):
                navigate_to("Veli Takip Paneli")
            if not db.active_coach_assignment(LIVE_STUDENT_ID) and not (db.load_state(LIVE_STUDENT_ID) or {}).get("active_plan"):
                gap()
                render_program_section(str(child.get("grade") or ""), veli=True)
        gap()
        render_countdown_section()

    # ---------------- ÖĞRETMEN ----------------
    else:
        classes = db.teacher_classes(USER["id"])
        greeting("Sınıflarınız ve ödevleriniz tek ekranda.")
        if is_solver(USER):
            _pool_n = db.help_pool_count()
            if _pool_n:
                hp1, hp2 = st.columns([4, 1], vertical_alignment="center")
                with hp1:
                    st.markdown(f'<div class="kp-banner kp-banner-review">Soru havuzunda <b>{_pool_n} öğrenci sorusu</b> '
                                f'cevap bekliyor.</div>', unsafe_allow_html=True)
                with hp2:
                    if st.button("Havuza git", key="home_pool", type="primary", width="stretch"):
                        navigate_to("Soru Havuzu")
        _bc = db.bank_counts(USER["id"])
        if _bc["taslak"]:
            hb1, hb2 = st.columns([4, 1], vertical_alignment="center")
            with hb1:
                st.markdown(
                    f'<div class="kp-banner kp-banner-hw"><b>{_bc["taslak"]} soru</b> onayınızı bekliyor. '
                    f'Onaylı soru sayınız: <b>{_bc["onayli"]}</b>.</div>',
                    unsafe_allow_html=True,
                )
            with hb2:
                if st.button("İncele", key="home_bank", type="primary", width="stretch"):
                    navigate_to("Soru Bankam")
        render_teacher_badges(USER["id"], compact=True)
        if not classes:
            with st.container(border=True, key="card_first_class"):
                st.markdown(
                    '<h2 class="kp-section-title" style="font-size:1.3rem;">İlk sınıfınızı oluşturun</h2>'
                    '<p class="kp-section-sub">Sınıf kodunu öğrencilerinizle paylaşın; ödev atayın, sonuçları anında görün.</p>',
                    unsafe_allow_html=True,
                )
                if st.button("Sınıf oluştur", key="home_new_class", type="primary"):
                    navigate_to("Sınıflarım")
        else:
            cls_cols = st.columns(min(4, len(classes)))
            for i, cls in enumerate(classes[:4]):
                ov = db.class_overview(cls["id"])
                avgs = [r["avg_accuracy"] for r in ov["by_student"] if r["avg_accuracy"] is not None]
                with cls_cols[i]:
                    with st.container(border=True, key=f"card_cls_{cls['id']}"):
                        st.markdown(
                            f"""
                            <div class="kp-today-label">{html.escape(tr_upper(cls.get('grade') or 'Sınıf'))}</div>
                            <div class="kp-today-big">{html.escape(cls['name'])}</div>
                            <div class="kp-today-sub" style="margin-top:0.4rem;">
                                {cls['member_count']} öğrenci · {ov['total_assignments']} ödev<br>
                                Ortalama doğruluk: <b>{('%' + str(round(sum(avgs) / len(avgs)))) if avgs else '—'}</b><br>
                                Sınıf kodu: <b>{cls['code']}</b>
                            </div>
                            """,
                            unsafe_allow_html=True,
                        )
                        if st.button("Aç", key=f"home_cls_{cls['id']}", width="stretch"):
                            st.session_state["teacher_class_sel"] = cls["id"]
                            navigate_to("Sınıflarım")
        gap()
        render_modules_section()
        gap()
        render_countdown_section()

    if st.session_state.live_tick:
        time.sleep(1)
        st.rerun()

# ==============================================================================
# 2. SORU & REDAKSİYON FABRİKASI (5–12. SINIF MÜFREDAT + KADEMELİ SERİ + HAVUZ)
# ==============================================================================
elif current_page == "Soru & Redaksiyon Fabrikası":
    tab_gen, tab_bank = st.tabs(["Soru Üretim & Redaksiyon Stüdyosu", f"Soru Havuzu ({len(st.session_state['question_bank_2028'])})"])

    with tab_gen:
        if st.session_state.get("factory_grade") in GRADE_LEVELS_2027 and st.session_state.get("factory_grade_sync"):
            st.session_state["fab_grade_sel"] = st.session_state["factory_grade"]
            st.session_state["factory_grade_sync"] = False

        cur_grade_init = st.session_state.get("fab_grade_sel", "8. Sınıf (LGS)")
        if cur_grade_init not in GRADE_LEVELS_2027:
            cur_grade_init = "8. Sınıf (LGS)"

        if st.session_state.get("factory_sync_pending"):
            st.session_state["fab_grade_sel"] = st.session_state.get("factory_grade", cur_grade_init)
            g_tmp = st.session_state["fab_grade_sel"]
            b_list = get_branches_for_grade_2027(g_tmp)
            target_b = st.session_state.get("factory_branch")
            st.session_state["fab_branch_sel"] = target_b if target_b in b_list else b_list[0]
            a_list = get_areas_for_grade_branch_2027(g_tmp, st.session_state["fab_branch_sel"])
            st.session_state["fab_area_sel"] = a_list[0]
            o_list = get_outcomes_for_2027(g_tmp, st.session_state["fab_branch_sel"], a_list[0])
            focus_t = st.session_state.get("factory_focus_topic")
            if focus_t and focus_t not in o_list:
                st.session_state["fab_custom_outcome_chk"] = True
                st.session_state["fab_custom_outcome_inp"] = focus_t
            else:
                st.session_state["fab_outcome_sel"] = focus_t if focus_t in o_list else o_list[0]
            if focus_t:
                st.session_state["fab_theme_inp"] = focus_t
            st.session_state["factory_sync_pending"] = False

        if st.session_state.get("factory_focus_topic"):
            st.info(f"Aktarılan odak konu: **{st.session_state['factory_focus_topic']}**")

        with st.expander("5–12. Sınıf Müfredat, Zorluk & Kalite Parametreleri", expanded=True):
            r1c1, r1c2, r1c3 = st.columns(3)
            with r1c1:
                institution = st.text_input("Kurum / Ofis Adı", value=BRAND_NAME, key="fab_inst_inp")
                grade = st.selectbox("Sınıf Seviyesi (5–12)", GRADE_LEVELS_2027, key="fab_grade_sel")
                branches = get_branches_for_grade_2027(grade)
                if st.session_state.get("fab_branch_sel") not in branches:
                    st.session_state["fab_branch_sel"] = branches[0]
                branch = st.selectbox("Branş Seçimi", branches, key="fab_branch_sel")
            with r1c2:
                areas = get_areas_for_grade_branch_2027(grade, branch)
                if st.session_state.get("fab_area_sel") not in areas:
                    st.session_state["fab_area_sel"] = areas[0]
                learning_area = st.selectbox("Öğrenme Alanı / Tema", areas, key="fab_area_sel")

                use_custom_outcome = st.checkbox("Özel / Manuel Kazanım veya Konu Gir", key="fab_custom_outcome_chk")
                if use_custom_outcome:
                    outcome = st.text_input(
                        "Özel Kazanım / Zümre Konusu",
                        value=st.session_state.get("fab_custom_outcome_inp", ""),
                        placeholder="Örn: Paragrafta yardımcı düşünce & çeldirici kurgusu",
                        key="fab_custom_outcome_inp",
                    ) or "Özel Kazanım Odaklı Soru Üretimi"
                else:
                    outcomes = get_outcomes_for_2027(grade, branch, learning_area)
                    if st.session_state.get("fab_outcome_sel") not in outcomes:
                        st.session_state["fab_outcome_sel"] = outcomes[0]
                    outcome = st.selectbox("Hedef Kazanım", outcomes, key="fab_outcome_sel")

                if "fab_theme_inp" not in st.session_state:
                    st.session_state["fab_theme_inp"] = st.session_state.get("factory_focus_topic") or "2027 DİJİTAL OKUL & HAYAT"
                context_theme = st.text_input("Bağlam / Tema / Senaryo", key="fab_theme_inp")
            with r1c3:
                production_mode = st.radio(
                    "Üretim Modu",
                    ["Standart Test Paketi", "Kademeli Zorluk Serisi (Kolay → Orta → Zor)"],
                    key="fab_prod_mode",
                )
                question_count = st.slider("Soru Adedi", 1, 10, 3, key="fab_q_cnt")
                if "fab_diff_sld" not in st.session_state:
                    # Uyarlanabilir zorluk: öğrencinin son denemelerine göre başlangıç seviyesi
                    accs = [r["accuracy"] for r in db.recent_exam_results(USER["id"], 3)] if ROLE == "ogrenci" else []
                    sug, why = gamify.suggest_difficulty(accs)
                    st.session_state["fab_diff_sld"] = sug
                    st.session_state["fab_diff_why"] = why if accs else ""
                difficulty = st.select_slider(
                    "Temel Zorluk Düzeyi",
                    options=gamify.DIFFICULTY_LEVELS,
                    key="fab_diff_sld",
                )
                if st.session_state.get("fab_diff_why"):
                    st.caption(st.session_state["fab_diff_why"])
                distractor_mode = st.selectbox(
                    "Çeldirici & Kök Stratejisi",
                    [
                        "Muhakeme & Çeldirici Tuzağı Dengeli",
                        "Olumsuz Kök ('Değildir / Ulaşılamaz') Odaklı",
                        "Öncüllü & Bağlamsal Analiz Odaklı",
                    ],
                    index=0,
                    key="fab_dist_sel",
                )
                auto_review = st.checkbox("Çift Katmanlı Redaksiyon & Çeldirici Kalite Denetimi", value=True, key="fab_rev_chk")

        if st.button("Kurumsal Soru Paketi Üret", type="primary", key="fab_gen_btn"):
            quota_ok, quota_msg = consume_quota("question", int(question_count))
            if not quota_ok:
                st.error(quota_msg)
            else:
                mode_instruction = (
                    f"Her soruyu '{difficulty}' seviyesinde üret."
                    if production_mode == "Standart Test Paketi"
                    else "Soruları Kolay (pekiştirme), Orta (kazanım) ve Zor (2027 LGS/YKS muhakeme) olarak kademelendir."
                )
                sys_prompt = (
                    "Sen Türkiye Yüzyılı Maarif Modeli, 2027 LGS ve 2027 YKS ölçme-değerlendirme standartlarında "
                    "uzman bir kıdemli test editörüsün. Soruların özgün, dilbilgisi ve noktalama açısından "
                    "kusursuz, çeldiricilerinin uzunluk ve dilbilgisi paralelliği açısından dengeli olmasını sağla. "
                    "Her soruyu 'Soru 1', 'Soru 2'... şeklinde numaralandır ve şıkları 'A)', 'B)', 'C)', 'D)' "
                    "olarak yaz. Her sorunun altında kısa bir [Çözüm & Şık Gerekçesi] ve redaksiyon açıksa "
                    "[Redaksiyon & Çeldirici Kalite Notu] ekle; en sonda mutlaka 'Cevap Anahtarı' başlığı altında "
                    "'1-A', '2-C' formatında net anahtar ver."
                )
                user_prompt = (
                    f"Kurum: {institution}\nSınıf Seviyesi: {grade}\nBranş: {branch}\n"
                    f"Öğrenme Alanı: {learning_area}\nHedef Kazanım: {outcome}\n"
                    f"Bağlam / Tema / Senaryo: {context_theme}\nZorluk Kurgusu: {mode_instruction}\n"
                    f"Çeldirici & Kök Stratejisi: {distractor_mode}\nSoru Adedi: {question_count}\n"
                    f"Redaksiyon & Kalite Denetimi: {'Aktif' if auto_review else 'Pasif'}\n\n"
                    "Lütfen numaralandırılmış çoktan seçmeli (Soru 1, Soru 2... ve A, B, C, D şıkları) özgün sorular üret."
                )
                skel_slot = st.empty()
                render_loading_skeleton(skel_slot, lines=4)
                try:
                    result = call_gemini_text(prompt=user_prompt, system_instruction=sys_prompt)
                    skel_slot.empty()
                    st.session_state.generated_test_text = result
                    st.session_state["last_fab_meta"] = {
                        "grade": grade,
                        "branch": branch,
                        "outcome": outcome,
                        "difficulty": difficulty if production_mode == "Standart Test Paketi" else "Kademeli Seri",
                    }
                    record_activity("Soru Fabrikası", f"{grade} • {branch} • {question_count} soru üretildi")
                    st.success(
                        f"Soru paketi oluşturuldu. Kalan soru kotası: "
                        f"{int(st.session_state.remaining_question_quota):,}".replace(",", ".")
                    )
                except Exception as exc:
                    skel_slot.empty()
                    refund_quota("question", int(question_count))
                    st.error(f"Soru üretim hatası oluştu: {exc}")

        if st.session_state.generated_test_text:
            st.markdown("---")
            st.markdown("### Üretilen Test, Çözüm Gerekçeleri ve Redaksiyon Çıktısı")
            st.markdown(st.session_state.generated_test_text)

            docx_bytes = build_test_docx(
                institution=institution,
                branch=branch,
                grade=grade,
                learning_area=learning_area,
                outcome=outcome,
                context_theme=context_theme,
                generated_content=st.session_state.generated_test_text,
            )
            act_c1, act_c2, act_c3, act_c4 = st.columns(4)
            with act_c1:
                st.download_button(
                    label="Testi DOCX İndir",
                    data=docx_bytes,
                    file_name=f"kursun_kalem_ofis_2027_{branch.lower().replace(' ', '_')}_test.docx",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    width="stretch",
                )
            with act_c2:
                if st.button("Soru Havuzuna Kaydet", width="stretch"):
                    add_to_question_bank(
                        grade=grade,
                        branch=branch,
                        outcome=outcome,
                        difficulty=difficulty,
                        content_text=st.session_state.generated_test_text,
                    )
                    record_activity("Soru Havuzu", f"{grade} • {branch} testi havuza kaydedildi")
                    st.toast("Test Soru Havuzuna kaydedildi.")
                    st.rerun()
            with act_c3:
                if st.button("Mini Deneme Olarak Çöz", width="stretch"):
                    record_activity("Köprü", "Test Öğrenci Portalı mini denemesine aktarıldı")
                    load_into_portal(st.session_state.generated_test_text)
            with act_c4:
                if st.button("İlk Soruyu Çözüm Rehberine Gönder", width="stretch"):
                    parsed_q = parse_quiz_questions(st.session_state.generated_test_text)
                    st.session_state["portal_question_draft"] = (
                        parsed_q[0]["full_text"] if parsed_q else st.session_state.generated_test_text[:1000]
                    )
                    navigate_to("Öğrenci Portalı & Çözüm")
            act_c5, act_c6, _sp = st.columns([1, 1, 2])
            with act_c5:
                booklet_download(
                    st.session_state.generated_test_text,
                    f"{institution} Deneme",
                    f"{grade} · {branch} · {outcome}",
                    "gen",
                )
            with act_c6:
                render_assign_popover(st.session_state.generated_test_text, grade, branch, outcome, "gen",
                                      str(st.session_state.get("last_fab_meta", {}).get("difficulty", "")))

    with tab_bank:
        bank_items: List[Dict[str, str]] = st.session_state.get("question_bank_2028", [])
        if not bank_items:
            st.info("Soru havuzunda henüz kayıtlı test bulunmuyor. Üretim sekmesinden **Soru Havuzuna Kaydet** butonunu kullanabilirsiniz.")
        else:
            combined_bank_text = "\n\n".join(
                [f"=== [{b['grade']} | {b['branch']} | {b['difficulty']}] {b['outcome']} ===\n{b['content']}" for b in bank_items]
            )
            bundle_docx = build_test_docx(
                institution=BRAND_NAME,
                branch="Karma Zümre Havuzu",
                grade="5–12. Sınıf",
                learning_area="Kayıtlı Soru Havuzu",
                outcome="Havuzdaki Seçili Kazanımlar",
                context_theme="2027 Kurumsal Soru Kitapçığı",
                generated_content=combined_bank_text,
            )
            st.download_button(
                label=f"Tüm Havuzu ({len(bank_items)} Kayıt) Toplu DOCX İndir",
                data=bundle_docx,
                file_name="kursun_kalem_2027_soru_havuzu.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            )
            for b_item in bank_items:
                with st.expander(f"[{b_item['id']}] {b_item['grade']} • {b_item['branch']} ({b_item['difficulty']}) — {b_item['date']}"):
                    st.caption(f"Kazanım: {b_item['outcome']}")
                    st.markdown(b_item["content"])
                    bc1, bc2, bc3 = st.columns(3)
                    with bc1:
                        if st.button("Bu Testi Portala Aktar", key=f"load_bank_{b_item['id']}", width="stretch"):
                            load_into_portal(b_item["content"])
                    with bc2:
                        booklet_download(b_item["content"], "Deneme", f"{b_item['grade']} · {b_item['branch']}", b_item["id"])
                    with bc3:
                        render_assign_popover(b_item["content"], b_item["grade"], b_item["branch"], b_item["outcome"], b_item["id"],
                                          b_item.get("difficulty", ""))

# ==============================================================================
# 3. ÖĞRENCİ PORTALI & ÇÖZÜM (+ SÜRE TAKİBİ + HATA DEFTERİ)
# ==============================================================================
elif current_page == "Öğrenci Portalı & Çözüm":
    _due_now = gamify.due_reviews(st.session_state.get("error_notebook_2028", []))
    _pending_hw = [a for a in db.student_assignments(USER["id"]) if not a.get("submitted_at")]
    if st.session_state.pop("portal_tab_hint", None) == "Ödevlerim":
        st.info("Ödevlerini ve sınıfa katılma alanını **Ödevlerim** sekmesinde bulabilirsin.")
    tab_exam, tab_hw, tab_hint, tab_err = st.tabs([
        "Mini Deneme",
        f"Ödevlerim ({len(_pending_hw)})",
        "Adımlı Çözüm Asistanı",
        f"Hata Defteri & Tekrar ({len(_due_now)})",
    ])

    with tab_exam:
        active_hw = st.session_state.get("active_assignment")
        review_map: Dict[int, str] = st.session_state.get("review_map") or {}
        if active_hw:
            # Ödevde metin (ve cevap anahtarı) gizli kalır, öğrenci değiştiremez
            st.markdown(
                f'<div class="kp-banner kp-banner-hw"><b>Ödev:</b> {html.escape(active_hw["title"])}'
                f'<span class="kp-ok-chip">✓ Öğretmen onaylı sorular</span></div>',
                unsafe_allow_html=True,
            )
            exam_source = st.session_state.get("portal_exam_source", "")
            if active_hw.get("video_url"):
                with st.expander("Önce konu anlatımını izle", expanded=True, icon=":material/play_circle:"):
                    render_lesson_video(active_hw["video_url"])
            if st.button("Ödevden çık", key="leave_hw"):
                st.session_state["active_assignment"] = None
                st.session_state["portal_exam_source"] = ""
                st.rerun()
        else:
            if review_map:
                st.markdown(
                    '<div class="kp-banner kp-banner-review"><b>Tekrar testi:</b> doğru yaptığın sorular '
                    'bir sonraki tekrar aşamasına geçer, yanlışların takvimi baştan başlar.</div>',
                    unsafe_allow_html=True,
                )
            with st.expander("Soru metni (Soru Fabrikasından gelir ya da buraya yapıştırabilirsin)",
                             expanded=not st.session_state.get("portal_exam_source")):
                exam_source = st.text_area(
                    "Deneme Soru Metni",
                    value=st.session_state.get("portal_exam_source") or st.session_state.get("generated_test_text", ""),
                    height=140,
                    placeholder="Soru 1) ... A) ... B) ... C) ... D) ... Cevap Anahtarı: 1-B",
                    label_visibility="collapsed",
                )
            if exam_source != st.session_state.get("portal_exam_source"):
                st.session_state["review_map"] = {}
                review_map = {}
            st.session_state["portal_exam_source"] = exam_source
        questions = parse_quiz_questions(exam_source)
        exam_key = uuid.uuid5(uuid.NAMESPACE_OID, exam_source or "-").hex[:10]

        if not questions:
            st.info(
                "Etkileşimli şık işaretleyebilmek için **Soru & Redaksiyon Fabrikası** sayfasından "
                "bir test üretin veya 'Soru 1 ... A) ... B) ... C) ... D) ...' biçiminde sorular yapıştırın."
            )
        else:
            if "exam_start_ts" not in st.session_state:
                st.session_state["exam_start_ts"] = time.time()

            st.markdown(f"#### Aktif Mini Deneme ({len(questions)} Soru)")
            if not active_hw:
                st.markdown(
                    '<div class="kp-banner kp-banner-ai"><b>🤖 Öğretmen onayından geçmedi.</b> Bu deneme bir öğretmen ödevi değil; '
                    'yapay zekâ ile üretilen sorular hata içerebilir. Yanlış görünen bir soru olursa '
                    '<b>Ben Bilmem, Öğretmenim Bilir!</b> ile bir öğretmene sorabilirsin.</div>',
                    unsafe_allow_html=True,
                )
            st.caption("Boş bırakmak isterseniz **Boş Bırak** seçeneğini işaretleyebilir veya seçim yapmayabilirsiniz; boş sorular yanlışa sayılmaz.")
            user_answers: Dict[int, Optional[str]] = {}
            q_durations: Dict[int, float] = {}

            for idx, q in enumerate(questions):
                with st.container(border=True):
                    st.markdown(q["stem"])
                    c_opt, c_sec = st.columns([3.4, 1.0])
                    with c_opt:
                        opts = list(q["options"].keys()) + ["BOŞ"]
                        chosen = st.radio(
                            f"Soru {q['num']} Yanıtın",
                            options=opts,
                            index=None,
                            format_func=lambda k, o_map=q["options"]: "Boş Bırak" if k == "BOŞ" else f"{k}) {o_map[k]}",
                            horizontal=True,
                            key=f"mini_q_{exam_key}_{idx}",
                        )
                        user_answers[idx] = None if chosen in (None, "BOŞ") else chosen
                    with c_sec:
                        q_durations[idx] = float(
                            st.number_input(
                                f"Süre (sn) • S{q['num']}",
                                min_value=5,
                                max_value=300,
                                value=65,
                                step=5,
                                key=f"mini_dur_{exam_key}_{idx}",
                            )
                        )

            if st.button("Denemeyi Bitir ve Netimi Hesapla", type="primary"):
                # Aynı deneme ikinci kez notlanırsa kalıcı kayıtlara (defter, tekrar, sonuç) tekrar yazma
                already_graded = st.session_state.get("graded_exam_key") == exam_key
                correct_cnt = 0
                wrong_cnt = 0
                blank_cnt = 0
                ungraded_cnt = 0
                wrong_questions: List[Dict[str, Any]] = []
                result_rows: List[Dict[str, str]] = []
                total_sec = 0.0

                for idx, q in enumerate(questions):
                    u_ans = user_answers[idx]
                    c_ans = q.get("correct")
                    sec_val = q_durations.get(idx, 60.0)
                    total_sec += sec_val

                    if u_ans is None:
                        blank_cnt += 1
                        status_txt = "Boş"
                    elif not c_ans:
                        ungraded_cnt += 1
                        status_txt = "Anahtar Yok"
                    elif u_ans == c_ans:
                        correct_cnt += 1
                        status_txt = "Doğru"
                    else:
                        wrong_cnt += 1
                        wrong_questions.append(q)
                        status_txt = "Yanlış"
                        if q["num"] not in review_map and not already_graded:
                            add_to_error_notebook(
                                question_num=q["num"],
                                question_text=q["full_text"],
                                user_ans=u_ans,
                                correct_ans=c_ans,
                                elapsed_sec=sec_val,
                            )

                    # Tekrar testindeyse hata defteri kaydını ilerlet / sıfırla
                    if q["num"] in review_map and c_ans and u_ans is not None and not already_graded:
                        nb_item = next(
                            (it for it in st.session_state["error_notebook_2028"] if str(it.get("id")) == review_map[q["num"]]),
                            None,
                        )
                        if nb_item is not None:
                            gamify.advance_review(nb_item, u_ans == c_ans)
                            if nb_item.get("done"):
                                st.session_state["reviews_completed"] = int(st.session_state.get("reviews_completed", 0)) + 1

                    result_rows.append(
                        {
                            "Soru": f"Soru {q['num']}",
                            "Senin Yanıtın": u_ans or "Boş",
                            "Doğru Cevap": c_ans or "Belirtilmedi",
                            "Süre (sn)": f"{int(sec_val)} sn",
                            "Durum": status_txt,
                        }
                    )

                graded_total = correct_cnt + wrong_cnt
                net_score = max(0.0, correct_cnt - (wrong_cnt / 3.0))
                accuracy = (correct_cnt / graded_total * 100.0) if graded_total > 0 else 0.0
                avg_sec = total_sec / max(1, len(questions))

                st.session_state["last_exam_report"] = {
                    "correct": correct_cnt,
                    "wrong": wrong_cnt,
                    "blank": blank_cnt,
                    "net": net_score,
                    "accuracy": accuracy,
                    "avg_sec": avg_sec,
                    "rows": result_rows,
                    "first_wrong": wrong_questions[0]["full_text"] if wrong_questions else "",
                }
                record_activity(
                    "Ödev" if active_hw else "Tekrar Testi" if review_map else "Mini Deneme",
                    f"{correct_cnt}D {wrong_cnt}Y {blank_cnt}B • {net_score:.2f} Net • Ort {avg_sec:.0f} sn/soru",
                )
                # Aynı denemeyi iki kez kaydetme (buton tekrar tıklanırsa)
                if not already_graded:
                    st.session_state["graded_exam_key"] = exam_key
                    record_exam(
                        correct_cnt, wrong_cnt, blank_cnt,
                        source="odev" if active_hw else "tekrar" if review_map else "mini",
                        assignment_id=int(active_hw["id"]) if active_hw else None,
                    )
                    if active_hw:
                        st.success("Ödevin teslim edildi, öğretmenin sonucunu görebilir.")
                        st.session_state["active_assignment"] = None
                if review_map:
                    st.session_state["review_map"] = {}
                save_persisted_state()

            report = st.session_state.get("last_exam_report")
            if report:
                st.markdown("---")
                cheer = st.session_state.pop("celebrate", None)
                if cheer:
                    st.markdown(
                        f'<div class="kp-celebrate"><b>{html.escape(cheer)}</b>'
                        f'<span>%{report["accuracy"]:.0f} doğrulukla bitirdin. Serin büyümeye devam ediyor!</span></div>',
                        unsafe_allow_html=True,
                    )
                r1, r2, r3, r4 = st.columns(4)
                r1.metric("Doğru / Boş", f"{report['correct']}D / {report['blank']}B")
                r2.metric("Yanlış Sayısı", f"{report['wrong']} Soru")
                r3.metric("Hesaplanan Net (3Y=1D)", f"{report['net']:.2f} Net")
                r4.metric("Ort. Soru Süresi", f"{report['avg_sec']:.0f} sn (%{report['accuracy']:.1f})")

                st.dataframe(report["rows"], width="stretch", hide_index=True)

                if report.get("first_wrong"):
                    wa_c1, wa_c2 = st.columns(2)
                    with wa_c1:
                        if st.button("Yanlış Soruyu Çözüm Rehberine Aktar", width="stretch"):
                            st.session_state["portal_question_draft"] = report["first_wrong"]
                            st.toast("Yanlış soru Adımlı Çözüm Asistanı sekmesine aktarıldı.")
                            st.rerun()
                    with wa_c2:
                        if st.button("Yanlış Sorudan Benzer Soru Üret", type="primary", width="stretch"):
                            snippet = re.sub(r"\s+", " ", report["first_wrong"])[:110]
                            st.session_state["factory_focus_topic"] = f"Telafi: {snippet}"
                            st.session_state["fab_theme_inp"] = f"Telafi: {snippet}"
                            record_activity("Telafi Akışı", "Yanlış sorudan benzer soru üretimine geçildi")
                            navigate_to("Soru & Redaksiyon Fabrikası")

    with tab_hw:
        my_classes = db.student_classes(USER["id"])
        j1, j2 = st.columns([3, 1], vertical_alignment="bottom")
        with j1:
            join_code = st.text_input("Sınıf kodu ile katıl", max_chars=6, placeholder="Öğretmeninin verdiği 6 haneli kod", key="join_code_in")
        with j2:
            if st.button("Katıl", key="join_class_btn", width="stretch"):
                try:
                    cls = db.join_class(USER["id"], join_code)
                    st.success(f"{cls['name']} sınıfına katıldın.")
                    st.rerun()
                except ValueError as exc:
                    st.error(str(exc))
        if my_classes:
            st.caption("Sınıfların: " + " · ".join(f"{c['name']} ({c['teacher_name']})" for c in my_classes))
            for pc in [c for c in my_classes if c.get("stars_public")]:
                pc_rows = db.class_stars(pc["id"])
                if pc_rows:
                    with st.expander(f"Haftanın Yıldızları · {pc['name']}", icon=":material/military_tech:"):
                        st.markdown(stars_board_html(pc_rows, use_short=True, me_id=USER["id"], limit=5),
                                    unsafe_allow_html=True)
                        st.caption("Son 7 günde çalışılan gün sayısına göre sıralanır. Her gün biraz çalışmak, bir gün çok çalışmaktan değerli!")
        hw_all = db.student_assignments(USER["id"])
        if not hw_all:
            st.info("Henüz ödevin yok. Bir sınıfa katıldığında öğretmeninin atadığı testler burada görünür.")
        for hw in hw_all:
            with st.container(border=True):
                h1, h2 = st.columns([4, 1], vertical_alignment="center")
                with h1:
                    due_txt = f" · Son teslim: {datetime.fromisoformat(hw['due_date']).strftime('%d.%m.%Y')}" if hw.get("due_date") else ""
                    status = (
                        f"Teslim edildi · %{hw['my_accuracy']} doğruluk · {hw['my_net']} net"
                        if hw.get("submitted_at") else "Bekliyor"
                    )
                    st.markdown(f"**{hw['title']}** · {hw['class_name']}{due_txt}")
                    st.caption(status + (" · Konu anlatım videosu var" if hw.get("video_url") else ""))
                with h2:
                    label = "Tekrar çöz" if hw.get("submitted_at") else "Çöz"
                    if st.button(label, key=f"hw_start_{hw['id']}", type="secondary" if hw.get("submitted_at") else "primary",
                                 width="stretch"):
                        start_assignment(hw)

    with tab_hint:
        col_l, col_r = st.columns([2, 1])
        with col_l:
            default_q = st.session_state.get("portal_question_draft", "")
            student_question = st.text_area(
                "Çözümünü İncelemek İstediğin Soru Metni",
                value=default_q,
                height=160,
                placeholder="Soru kökünü, verilen öncülleri ve şıkları buraya yapıştır...",
            )
        with col_r:
            hint_mode = st.radio(
                "Yardım Düzeyi",
                ["Önce İpucu Ver (Kendim Çözeyim)", "Adım Adım Çözümü Göster"],
                index=0,
            )
            student_attempt = st.text_input("Senin Tahminin / Şıkkın", placeholder="Örn: C şıkkı, çünkü...")

        if st.button("Çözüm Rehberi Oluştur", type="primary", key="btn_solve_guide"):
            if not student_question.strip():
                st.warning("Lütfen önce bir soru metni girin.")
            else:
                sys_inst = (
                    "Sen sabırlı, pedagojik ve teşvik edici bir eğitim mentorusun. "
                    "Öğrenciye doğrudan ezberletmek yerine mantığını kavratacak şekilde açıkla."
                )
                prompt = (
                    f"Soru:\n{student_question}\n\n"
                    f"Öğrencinin Denemesi: {student_attempt or 'Belirtilmedi'}\n"
                    f"Yardım Düzeyi: {hint_mode}\n\n"
                    "Lütfen Türkçe olarak net ve anlaşılır yanıt ver."
                )
                skel_hint = st.empty()
                render_loading_skeleton(skel_hint, lines=3)
                try:
                    ans = call_gemini_text(prompt=prompt, system_instruction=sys_inst)
                    skel_hint.empty()
                    record_activity("Çözüm Asistanı", f"{hint_mode} üretildi")
                    st.markdown("#### Çözüm Analizi")
                    st.markdown(ans)
                except Exception as exc:
                    skel_hint.empty()
                    st.error(f"Çözüm üretilirken hata oluştu: {exc}")

    with tab_err:
        err_list: List[Dict[str, Any]] = st.session_state.get("error_notebook_2028", [])
        open_items = [it for it in err_list if not it.get("done")]
        done_items = [it for it in err_list if it.get("done")]
        if not err_list:
            st.info("Hata defterinde henüz kayıt bulunmuyor. Mini denemede yanlış işaretlenen sorular otomatik buraya eklenir.")
        else:
            rv1, rv2 = st.columns([3, 1], vertical_alignment="center")
            with rv1:
                st.markdown(
                    f"**Bugün tekrar edilecek: {len(_due_now)} soru** · Açık: {len(open_items)} · "
                    f"Tamamen öğrenilen: {len(done_items)}"
                )
                st.caption("Aralıklı tekrar: her soru 1., 3. ve 7. günde tekrar sorulur. Üçünü de doğru yaparsan defterden düşer.")
            with rv2:
                if st.button("Tekrar testini başlat", key="err_review_start", type="primary",
                             width="stretch", disabled=not _due_now):
                    start_review_exam(_due_now)
            show_done = st.toggle("Öğrenilenleri de göster", value=False, key="err_show_done")
            for item in (err_list if show_done else open_items):
                with st.container(border=True):
                    stage = int(item.get("stage", 0))
                    stage_txt = "Öğrenildi" if item.get("done") else f"Tekrar aşaması {stage}/3"
                    st.markdown(
                        f"**[{item['id']}] Soru {item['num']}** • {stage_txt} • Teşhis: **{item['diagnosis']}** • "
                        f"Senin: `{item['user_ans']}` / Doğru: `{item['correct_ans']}` • Süre: `{item['elapsed_sec']} sn`"
                    )
                    st.caption(
                        f"Tekrar Hatırlatmaları → 1. Gün: {item['review_1d']} | "
                        f"3. Gün: {item['review_3d']} | 7. Gün: {item['review_7d']}"
                    )
                    st.markdown(item["question_text"])
                    if st.button("Çözüm Rehberinde Aç", key=f"err_solve_{item['id']}"):
                        st.session_state["portal_question_draft"] = item["question_text"]
                        st.toast("Soru Adımlı Çözüm Asistanına aktarıldı.")

# ==============================================================================
# 4. DİJİMENTOR (2027 + AŞAMALI KAMP PLANI)
# ==============================================================================
elif current_page == "Dijimentor":
    st.markdown(
        """
        <div class="kp-studio-banner">
            <div class="kp-studio-title">Dijimentor — Akıllı Sınav, Faz Planı &amp; Performans Mentorluğu</div>
            <div class="kp-studio-sub">
                2027 hedef sınavına, haftalık çalışma kapasitene ve çeldirici/zaman analizine göre
                aşamalı kamp ve haftalık aksiyon planı üretir.
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    current_hours = int(st.session_state.get("dk_hours", 16))
    daily_avg = current_hours / 7.0
    k_c1, k_c2, k_c3, k_c4 = st.columns(4)
    k_c1.markdown(
        f"""
        <div class="kp-kpi-card">
            <div class="kp-kpi-label">MENTORLUK MOTORU</div>
            <div class="kp-kpi-value">Dijimentor 2027</div>
            <div class="kp-kpi-sub">Kalan Plan: {int(st.session_state.remaining_coach_quota)} Hak</div>
        </div>
        """,
        unsafe_allow_html=True,
    )
    k_c2.markdown(
        f"""
        <div class="kp-kpi-card">
            <div class="kp-kpi-label">GÜNLÜK ORTALAMA TEMPO</div>
            <div class="kp-kpi-value">{daily_avg:.1f} Saat</div>
            <div class="kp-kpi-sub">Haftalık Toplam: {current_hours} Saat</div>
        </div>
        """,
        unsafe_allow_html=True,
    )
    k_c3.markdown(
        """
        <div class="kp-kpi-card">
            <div class="kp-kpi-label">2027 KAMP FAZLARI</div>
            <div class="kp-kpi-value">3 Aşama</div>
            <div class="kp-kpi-sub">Kazanım • Branş Hızı • Genel Deneme</div>
        </div>
        """,
        unsafe_allow_html=True,
    )
    k_c4.markdown(
        """
        <div class="kp-kpi-card">
            <div class="kp-kpi-label">ÇIKTI FORMATI</div>
            <div class="kp-kpi-value">Plan + DOCX</div>
            <div class="kp-kpi-sub">İndirilebilir Çalışma Rehberi</div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    st.write("")
    st.markdown("#### Hızlı 2027 Mentorluk Senaryoları")
    p_cols = st.columns(len(DIJIMENTOR_PRESETS) + 1)
    for idx, (preset_title, preset_data) in enumerate(DIJIMENTOR_PRESETS.items()):
        with p_cols[idx]:
            if st.button(preset_title, key=f"preset_{idx}", width="stretch"):
                st.session_state["dk_exam"] = preset_data["exam"]
                st.session_state["dk_hours"] = preset_data["hours"]
                st.session_state["dk_goal"] = preset_data["goal"]
                st.session_state["dk_focus"] = preset_data["focus"]
                st.session_state["dk_weak"] = preset_data["weak"]
                st.session_state["dk_status"] = preset_data["status"]
                st.session_state["dk_active_preset"] = preset_title
                st.session_state["factory_focus_topic"] = preset_data["topic"]
                st.session_state["factory_branch"] = preset_data["branch"]
                st.session_state["factory_grade"] = preset_data["grade"]
                st.session_state["fab_theme_inp"] = preset_data["topic"]
                st.session_state["factory_sync_pending"] = True
                st.session_state["factory_grade_sync"] = True
                record_activity("Dijimentor Yönlendirme", f"{preset_title} seçildi ve Soru Fabrikasına yönlendirildi")
                navigate_to("Soru & Redaksiyon Fabrikası")
    with p_cols[-1]:
        if st.button("Planı Temizle", key="clear_dk_plan", width="stretch"):
            st.session_state.dijimentor_plan = ""
            st.session_state["dk_active_preset"] = ""
            st.rerun()

    st.markdown("---")
    st.markdown("#### Öğrenci 2027 Hedef ve Çalışma Profili")

    exam_opts = ["2027 LGS", "2027 TYT - AYT", "5-7. Sınıf Akademik Gelişim"]
    stored_exam = st.session_state.get("dk_exam", "2027 LGS")
    if stored_exam not in exam_opts:
        stored_exam = "2027 LGS"

    r1_a, r1_b, r1_c = st.columns(3)
    with r1_a:
        target_exam = st.selectbox(
            "Hedef Sınav / Kademe",
            exam_opts,
            index=exam_opts.index(stored_exam),
            key="dk_exam_sel",
        )
        st.session_state["dk_exam"] = target_exam

        weekly_hours = st.slider("Haftalık Çalışma Süresi (Saat)", min_value=4, max_value=45, value=current_hours, key="dk_hours_sld")
        st.session_state["dk_hours"] = weekly_hours

    with r1_b:
        target_goal = st.text_input(
            "Hedef Puan / Net / Okul Bandı",
            value=st.session_state.get("dk_goal", "Nitelikli lise / yüksek net ve sıfıra yakın dikkat hatası"),
            key="dk_goal_inp",
        )
        st.session_state["dk_goal"] = target_goal

        focus_opts = [
            "Haftalık Dengeli Çalışma Programı",
            "Deneme Net Artırma & Zaman Yönetimi",
            "Dikkat ve Çeldirici Tuzağı Azaltma",
            "Sınav Kaygısı & Motivasyon Rutini",
        ]
        stored_focus = st.session_state.get("dk_focus", focus_opts[0])
        if stored_focus not in focus_opts:
            stored_focus = focus_opts[0]
        coach_focus = st.selectbox(
            "Mentorluk Odak Alanı",
            focus_opts,
            index=focus_opts.index(stored_focus),
            key="dk_focus_sel",
        )
        st.session_state["dk_focus"] = coach_focus

    with r1_c:
        weak_topics = st.text_area(
            "Zorlandığın Dersler / Kazanımlar",
            value=st.session_state.get("dk_weak", "Sözel mantık ve muhakeme, üslü ifadeler, dikkat kaynaklı işlem hataları"),
            height=82,
            key="dk_weak_area",
        )
        st.session_state["dk_weak"] = weak_topics

        recent_score = st.text_input(
            "Mevcut Deneme / Süre Durumu",
            value=st.session_state.get("dk_status", "Orta seviye, süreyi yetiştirmede zorlanıyorum"),
            key="dk_status_inp",
        )
        st.session_state["dk_status"] = recent_score

    q_hrs = round(weekly_hours * 0.45, 1)
    r_hrs = round(weekly_hours * 0.30, 1)
    a_hrs = round(weekly_hours * 0.25, 1)
    st.markdown(
        f"""
        <div style="margin-top:0.65rem;padding-top:0.75rem;border-top:1px solid #E2E8F0;">
            <div style="font-size:0.75rem;font-weight:600;color:#475569;letter-spacing:0.04em;">
                ÖNERİLEN HAFTALIK KAPASİTE DAĞILIMI ({weekly_hours} SAAT)
            </div>
            <div class="kp-dist-bar">
                <div style="width:45%;background:#2563EB;"></div>
                <div style="width:30%;background:#5A52E8;"></div>
                <div style="width:25%;background:#94A3B8;"></div>
            </div>
            <div class="kp-dist-legend">
                <span>Soru &amp; Muhakeme: <b>{q_hrs} sa</b> (%45)</span>
                <span>Konu Tekrarı: <b>{r_hrs} sa</b> (%30)</span>
                <span>Deneme &amp; Analiz: <b>{a_hrs} sa</b> (%25)</span>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    st.write("")
    include_routine = st.checkbox("2027 Aşamalı Kamp Fazları (Kazanım → Branş → Genel Deneme) ve hafta sonu kontrol listesi dahil et", value=True)

    if st.button("Dijimentor 2027 Planı Oluştur", type="primary"):
        quota_ok, quota_msg = consume_quota("coach", 1)
        if not quota_ok:
            st.error(quota_msg)
        else:
            sys_coach = (
                "Sen 'Dijimentor' adlı, 2027 sınav dönemine hazırlanan öğrenciler için çalışan üst düzey, "
                "net, empatik ve veri odaklı bir dijital eğitim mentorusun. Yanıtını başlıklarla, "
                "madde işaretleriyle ve uygulanabilir zaman bloklarıyla kurumsal bir mentorluk "
                "raporu gibi düzenle. Şu bölümleri net oluştur:\n"
                "1. Teşhis ve 2027 Aşamalı Kamp Yol Haritası (Faz 1 Kazanım, Faz 2 Branş Hızı, Faz 3 Genel Deneme)\n"
                "2. Pazartesi–Pazar Haftalık Çalışma Planı (saat ve odak ders dağılımı)\n"
                "3. Çeldirici & Zaman Yönetimi Protokolü\n"
                "4. Haftalık Başarı KPI'ları ve Kontrol Listesi"
            )
            prompt_coach = (
                f"Hedef Sınav / Kademe: {target_exam}\nHedef Bandı: {target_goal}\n"
                f"Haftalık Çalışma Süresi: {weekly_hours} saat\n"
                f"Zorlanılan Dersler / Kazanımlar: {weak_topics}\n"
                f"Mentorluk Odak Alanı: {coach_focus}\n"
                f"Mevcut Deneme / Süre Durumu: {recent_score}\n"
                f"Aşamalı Kamp & Analiz Protokolü: {'Evet' if include_routine else 'Özet'}\n\n"
                "Lütfen öğrenciye doğrudan uygulanabilir, motive edici ve net bir Türkçe 2027 planı sun."
            )
            skel_coach = st.empty()
            render_loading_skeleton(skel_coach, lines=4)
            try:
                plan = call_gemini_text(prompt=prompt_coach, system_instruction=sys_coach)
                skel_coach.empty()
                st.session_state.dijimentor_plan = plan
                record_activity("Dijimentor", f"{target_exam} • {weekly_hours} saatlik plan üretildi")
                st.success("Dijimentor 2027 planı başarıyla oluşturuldu.")
            except Exception as exc:
                skel_coach.empty()
                refund_quota("coach", 1)
                st.error(f"Dijimentor planı oluşturulurken hata oluştu: {exc}")

    if st.session_state.dijimentor_plan:
        st.markdown("---")
        st.markdown("### Kişiselleştirilmiş Dijimentor 2027 Mentorluk Raporu")
        st.markdown(st.session_state.dijimentor_plan)

        meta_summary = (
            f"Hedef: {target_exam} | Hedef Bandı: {target_goal} | "
            f"Haftalık Süre: {weekly_hours} Saat | Odak: {coach_focus}"
        )
        docx_coach = build_coach_docx(meta_summary, st.session_state.dijimentor_plan)
        txt_report = (
            f"{BRAND_NAME}\n{meta_summary}\nTarih: {datetime.now().strftime('%d.%m.%Y')}\n"
            f"{'=' * 60}\n\n{st.session_state.dijimentor_plan}"
        )

        d_col1, d_col2, d_col3 = st.columns(3)
        with d_col1:
            st.download_button(
                label="Mentorluk Planını DOCX İndir",
                data=docx_coach,
                file_name="dijimentor_2027_calisma_plani.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                width="stretch",
            )
        with d_col2:
            st.download_button(
                label="Planı Metin (.txt) İndir",
                data=txt_report.encode("utf-8"),
                file_name="dijimentor_2027_calisma_plani.txt",
                mime="text/plain",
                width="stretch",
            )
        with d_col3:
            if st.button("Zayıf Konulardan Soru Üret", width="stretch"):
                first_w = weak_topics.split(",")[0].strip()
                st.session_state["factory_focus_topic"] = first_w
                st.session_state["fab_theme_inp"] = first_w
                navigate_to("Soru & Redaksiyon Fabrikası")

# ==============================================================================
# 5. VELİ TAKİP PANELİ (+ BU HAFTA NE DEĞİŞTİ KARTLARI)
# ==============================================================================
elif current_page == "Veli Takip Paneli":
    stats_now = st.session_state["parent_student_stats"]
    if not LIVE_STUDENT_ID:
        st.info("Önce çocuğunuzun hesabını bağlayın. Bağlantı kodu, öğrencinin Profilim & Rozetler sayfasında yazar.")
        lk1, lk2 = st.columns([3, 1], vertical_alignment="bottom")
        with lk1:
            vp_code = st.text_input("Bağlantı kodu", max_chars=6, key="vp_link_code")
        with lk2:
            if st.button("Bağla", key="vp_link_btn", type="primary", width="stretch"):
                try:
                    db.link_parent(USER["id"], vp_code)
                    st.rerun()
                except ValueError as exc:
                    st.error(str(exc))
        st.stop()

    this_week = db.weekly_stats(LIVE_STUDENT_ID)
    last_week = db.weekly_stats(LIVE_STUDENT_ID, date.today() - timedelta(days=7))
    child_prog = user_progress(LIVE_STUDENT_ID)
    v1, v2, v3, v4 = st.columns(4)
    v1.metric("Çalışma serisi", f"{child_prog['streak']} gün")
    v2.metric(
        "Bu hafta çözülen", f"{this_week['weekly_solved']} soru",
        f"{this_week['weekly_solved'] - last_week['weekly_solved']:+d} geçen haftaya göre",
    )
    v3.metric(
        "Doğruluk", f"%{this_week['accuracy']}",
        f"{this_week['accuracy'] - last_week['accuracy']:+.1f} puan" if last_week["weekly_solved"] else None,
    )
    v4.metric("Çalıştığı gün", f"{this_week['active_days']} / 7")

    with st.expander("📄 Aylık Başarı Raporu: ay ay gelişimi görün, indirin, yazdırın", expanded=False):
        render_success_report(LIVE_STUDENT_ID, "veli")

    child_coach = db.active_coach_assignment(LIVE_STUDENT_ID)
    child_notes = db.coach_notes_for_student(LIVE_STUDENT_ID, 4)
    if child_coach or child_notes:
        st.markdown("#### Koç Öğretmenin Notları")
        if child_coach:
            st.caption(f"Koç öğretmen: {child_coach['coach_name']}"
                       + (f" · {child_coach['coach_bio']}" if child_coach.get("coach_bio") else ""))
            _cb = coach_badges_html(int(child_coach["coach_id"]))
            if _cb:
                st.markdown(f"<div>{_cb}</div>", unsafe_allow_html=True)
        if not child_notes:
            st.info("Koç öğretmenin ilk haftalık notu bu hafta içinde burada olacak.")
        for n in child_notes:
            with st.container(border=True):
                st.markdown(f"**{html.escape(week_label(n['week']))}** · {html.escape(n['coach_name'])}")
                if etut_markdown(n):
                    st.info(etut_markdown(n))
                st.write(n["note"])
    child_levels = db.student_levels(LIVE_STUDENT_ID)
    if child_levels:
        with st.expander("Konu seviyeleri (Temel / Orta / İleri)", icon=":material/insights:"):
            st.caption("Seviye çocuğa değil konuya verilir; testler ve ödevler çözüldükçe güncellenir.")
            st.markdown(level_table_html(child_levels[:10]), unsafe_allow_html=True)

    st.markdown("#### Bu Hafta Ne Değişti?")
    _bekleyen = [a for a in db.student_assignments(LIVE_STUDENT_ID) if not a.get("submitted_at")]
    w_c1, w_c2, w_c3 = st.columns(3)
    w_c1.markdown(
        f"""
        <div class="kp-card">
            <div style="font-size:0.72rem;font-weight:700;color:#2563EB;">GÜÇLÜ KONU</div>
            <div style="font-weight:800;color:#1E2952;margin-top:0.25rem;">{html.escape(str(stats_now['strong_topic'] or 'Henüz belli değil'))}</div>
            <div style="font-size:0.8rem;color:#64748B;margin-top:0.2rem;">{'Çözdüğü test ve ödevlere göre en yüksek doğruluk.' if stats_now['strong_topic'] else 'Seviye testi ya da ödev çözünce burada görünür.'}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )
    w_c2.markdown(
        f"""
        <div class="kp-card">
            <div style="font-size:0.72rem;font-weight:700;color:#D97706;">PEKİŞTİRİLECEK KONU</div>
            <div style="font-weight:800;color:#1E2952;margin-top:0.25rem;">{html.escape(str(stats_now['weak_topic'] or 'Henüz belli değil'))}</div>
            <div style="font-size:0.8rem;color:#64748B;margin-top:0.2rem;">{'Çözdüğü test ve ödevlere göre en çok tekrar isteyen konu.' if stats_now['weak_topic'] else 'Seviye testi ya da ödev çözünce burada görünür.'}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )
    w_c3.markdown(
        f"""
        <div class="kp-card">
            <div style="font-size:0.72rem;font-weight:700;color:#059669;">BEKLEYEN ÖDEV</div>
            <div style="font-weight:800;color:#1E2952;margin-top:0.25rem;">{len(_bekleyen)}</div>
            <div style="font-size:0.8rem;color:#64748B;margin-top:0.2rem;">{html.escape(str(_bekleyen[0]['title'])) if _bekleyen else 'Teslim edilmemiş ödevi yok.'}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    g_col1, g_col2 = st.columns(2)
    with g_col1:
        st.markdown("#### Son 7 gün çözülen soru")
        render_week_chart(LIVE_STUDENT_ID, height=210)
    with g_col2:
        st.markdown("#### Son denemeler (doğruluk %)")
        recent = list(reversed(db.recent_exam_results(LIVE_STUDENT_ID, 8)))
        if recent:
            import pandas as pd
            df_r = pd.DataFrame(
                {"Deneme": [f"{i + 1}. ({r['created_at'][5:10]})" for i, r in enumerate(recent)],
                 "Doğruluk": [r["accuracy"] for r in recent]}
            )
            df_r["Deneme"] = pd.Categorical(df_r["Deneme"], categories=list(df_r["Deneme"]), ordered=True)
            st.bar_chart(df_r, x="Deneme", y="Doğruluk", color="#1D4ED8", height=210)
        else:
            st.caption("Henüz tamamlanmış deneme yok.")

    st.markdown("#### Rozetler")
    render_badge_grid(db.user_badges(LIVE_STUDENT_ID))

    # Haftalık raporu e-postayla gönder
    st.markdown("#### Haftalık rapor")
    try:
        smtp_cfg = dict(st.secrets.get("smtp", {}))
    except Exception:
        smtp_cfg = {}
    _teachers = db.student_teachers(LIVE_STUDENT_ID)
    report_body = reports.weekly_report_text(
        (_teachers[0].get("org_name") if _teachers else None) or BRAND_NAME,
        USER["name"], stats_now["student_name"], this_week, child_prog["streak"], [],
        str(stats_now.get("weak_topic", "")),
        teacher_line=", ".join(f"{t.get('signature') or t['name']} ({t['class_name']})" for t in _teachers),
    )
    with st.expander("Raporu önizle"):
        st.text(report_body)
    rp1, rp2 = st.columns(2)
    with rp1:
        if st.button("Raporu e-postama gönder", key="send_weekly_report", type="primary",
                     width="stretch", disabled=not reports.smtp_ready(smtp_cfg)):
            try:
                reports.send_email(smtp_cfg, USER["email"], f"{BRAND_NAME} • {stats_now['student_name']} haftalık özet", report_body)
                db.log_report_sent(USER["id"], db.week_key())
                st.success(f"Rapor {USER['email']} adresine gönderildi.")
            except Exception as exc:
                st.error(f"E-posta gönderilemedi: {exc}")
    with rp2:
        st.link_button(
            "WhatsApp ile paylaş",
            "https://wa.me/?text=" + urllib.parse.quote(report_body),
            width="stretch",
        )
    if not reports.smtp_ready(smtp_cfg):
        st.caption("E-posta gönderimi için secrets.toml'a [smtp] bölümü eklenmeli. Her pazar otomatik gönderim için weekly_report.py betiğini zamanlayın.")


# ==============================================================================
# 6. ÖĞRENCİ RÖNTGENİ
# ==============================================================================
elif current_page == "Öğrenci Röntgeni":
    render_student_xray_panel()

# ==============================================================================
# 7. B2B LİSANS & KURUM (+ DENEME TAKVİMİ)
# ==============================================================================
elif current_page == "B2B Lisans & Kurum":
    tab_b2b_form, tab_b2b_zumre = st.tabs(["Kurumsal Lisans Teklif Stüdyosu", "Zümre Soru Dağıtımı & Kurumsal Rapor"])

    with tab_b2b_form:
        with st.form("b2b_inquiry_form"):
            c1, c2 = st.columns(2)
            with c1:
                org_name = st.text_input("Kurum / Ofis Adı", value="Kurşun Kalem Akademi Ofisi")
                city = st.text_input("İl / İlçe", value="İstanbul")
                teacher_seats = st.number_input("Öğretmen / Editör Koltuk Sayısı", min_value=1, max_value=500, value=15)
            with c2:
                student_seats = st.number_input("Öğrenci Hesap Sayısı", min_value=10, max_value=10000, value=250)
                contact_name = st.text_input("Yetkili Adı Soyadı")
                contact_email = st.text_input("Kurumsal E-posta")

            submitted = st.form_submit_button("2027 Kurumsal Lisans Teklifi Hazırla", type="primary")
            if submitted:
                if not org_name.strip():
                    st.warning("Lütfen kurum adını girin.")
                else:
                    st.session_state["last_b2b_summary"] = (
                        f"Dönem: 2027 | Kurum: {org_name} ({city}) | Yetkili: {contact_name or '-'} | "
                        f"E-posta: {contact_email or '-'} | Koltuk: {teacher_seats} Öğretmen, "
                        f"{student_seats} Öğrenci"
                    )
                    st.session_state["b2b_org_cache"] = {
                        "org": org_name,
                        "teachers": int(teacher_seats),
                        "students": int(student_seats),
                    }
                    record_activity("B2B Lisans", f"{org_name} teklif taslağı hazırlandı")
                    st.success(
                        f"**{org_name}** ({city}) için 2027 dönemi **{teacher_seats} öğretmen** ve "
                        f"**{student_seats} öğrenci** kapasiteli kurumsal lisans talebi kaydedildi."
                    )

        if st.session_state.get("last_b2b_summary"):
            cache_for_doc = st.session_state.get("b2b_org_cache", {"org": org_name, "students": int(student_seats)})
            b2b_tier = get_tier_by_id("b2b_kurs" if cache_for_doc.get("students", 250) <= 300 else "b2b_kampus")
            b2b_summary = {
                "name": b2b_tier["name"],
                "total_count": 1,
                "monthly_price": b2b_tier["monthly_price"],
                "monthly_quota": b2b_tier["monthly_quota"],
                "coach_quota": b2b_tier["coach_quota"],
                "entries": [
                    {
                        "tier": b2b_tier,
                        "qty": 1,
                        "line_price": b2b_tier["monthly_price"],
                        "line_quota": b2b_tier["monthly_quota"],
                        "line_coach": b2b_tier["coach_quota"],
                    }
                ],
            }
            b2b_docx = build_commercial_brief_docx(
                title=f"{cache_for_doc.get('org', 'Kurumsal')} 2027 Lisans Teklif Özeti",
                summary=b2b_summary,
                billing_cycle="Yıllık (%20 İndirim)",
                installment=6,
                total_amount=round(b2b_tier["monthly_price"] * 12 * 0.80),
                extra_notes=st.session_state["last_b2b_summary"],
            )
            st.download_button(
                label="Kurumsal Lisans Teklifini DOCX İndir",
                data=b2b_docx,
                file_name="kursun_kalem_ofis_2027_kurumsal_teklif.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            )

    with tab_b2b_zumre:
        org_cache = st.session_state.get("b2b_org_cache", {"org": "Kurşun Kalem Akademi Ofisi", "teachers": 15, "students": 250})
        recommended_tier = get_tier_by_id("b2b_kurs" if org_cache["students"] <= 300 else "b2b_kampus")
        total_q = recommended_tier["monthly_quota"]

        bk1, bk2, bk3, bk4 = st.columns(4)
        bk1.metric("Kurum Profili", org_cache["org"])
        bk2.metric("Aylık Soru Havuzu", f"{total_q:,}".replace(",", "."))
        bk3.metric("Öğretmen Başına Kota", f"{total_q // max(1, org_cache['teachers']):,} Soru".replace(",", "."))
        bk4.metric("Öğrenci Başına Test", f"{total_q // max(1, org_cache['students'])} Soru / Ay")

        st.markdown("#### Branş Zümreleri Arası Soru Kotası Dağılımı")
        dist_ratios = {
            "Türkçe & Edebiyat Zümresi": 0.28,
            "Matematik & Geometri Zümresi": 0.30,
            "Fen Bilimleri Zümresi": 0.22,
            "Sosyal Bilimler & İnkılap Zümresi": 0.12,
            "Yabancı Dil (İngilizce) Zümresi": 0.08,
        }
        zumre_rows = []
        chart_map: Dict[str, int] = {}
        for z_name, ratio in dist_ratios.items():
            allocated = int(round(total_q * ratio))
            short_lbl = z_name.split(" ")[0]
            chart_map[short_lbl] = allocated
            zumre_rows.append(
                {
                    "Zümre Birimi": z_name,
                    "Pay (%)": f"%{int(ratio * 100)}",
                    "Aylık Soru Kotası": f"{allocated:,}".replace(",", "."),
                    "Haftalık Deneme Hedefi": f"{max(1, allocated // 80)} Kitapçık",
                    "Redaksiyon Standardı": "Maarif Modeli • Çift Kontrol",
                }
            )

        zc1, zc2 = st.columns([3, 2])
        with zc1:
            st.dataframe(zumre_rows, width="stretch", hide_index=True)
        with zc2:
            st.bar_chart(chart_map, color="#2563EB", height=225)

        st.markdown("#### Kurum İçi Deneme & Kazanım Tarama Planı")
        st.dataframe(
            [
                {"Hafta": "1. Hafta", "Kademe": "8. Sınıf (LGS)", "Odak": "Sözel-Sayısal Muhakeme Tarama", "Durum": "Planlandı"},
                {"Hafta": "2. Hafta", "Kademe": "5–7. Sınıf", "Odak": "Maarif Modeli Ara Kazanım Testi", "Durum": "Planlandı"},
                {"Hafta": "3. Hafta", "Kademe": "9–12. Sınıf (YKS)", "Odak": "TYT-AYT Hız & Çeldirici Denemesi", "Durum": "Taslak"},
            ],
            width="stretch",
            hide_index=True,
        )

# ==============================================================================
# 8. PAKETLER & ABONELİK VİTRİNİ
# ==============================================================================
elif current_page == "Paketler & Abonelik Vitrini" and store_app_mode():
    st.info(STORE_APP_MSG)

elif current_page == "Paketler & Abonelik Vitrini" and ROLE in ("ogrenci", "veli"):
    render_site_packages()

elif current_page == "Paketler & Abonelik Vitrini":
    total_pkg_count = len(SUBSCRIPTION_TIERS)

    st.markdown(
        """
        <div class="kp-value-strip">
            <div class="kp-value-strip-item"><span class="kp-value-dot"></span> Türkiye Yüzyılı Maarif Modeli 2027 Soru Havuzu</div>
            <div class="kp-value-strip-item"><span class="kp-value-dot"></span> Dijimentor Haftalık Akıllı Çalışma Planı</div>
            <div class="kp-value-strip-item"><span class="kp-value-dot"></span> iyzico Güvencesiyle 12 Taksite Varan Ödeme</div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    current_bag = get_bag_items()
    active_bag_summary = render_school_backpack_panel()

    st.markdown("#### Segment Filtresi")
    selected_segment = st.segmented_control(
        "Segment Filtresi",
        options=["Tümü", "Öğrenci", "YKS", "Veli", "Kurum / B2B"],
        default="Tümü",
        label_visibility="collapsed",
    )

    filtered_tiers = (
        SUBSCRIPTION_TIERS
        if not selected_segment or selected_segment == "Tümü"
        else [t for t in SUBSCRIPTION_TIERS if t["segment"] == selected_segment]
    )

    for row_start in range(0, len(filtered_tiers), 3):
        cols = st.columns(3)
        for idx, tier in enumerate(filtered_tiers[row_start : row_start + 3]):
            with cols[idx]:
                in_bag_qty = current_bag.get(tier["id"], 0)
                bag_tag = f" • Çantada: {in_bag_qty}" if in_bag_qty > 0 else ""
                is_featured = tier["badge"] in ("En Çok Tercih Edilen", "VIP", "Kampüs")
                card_cls = "kp-pkg-card kp-pkg-featured" if is_featured else "kp-pkg-card"
                feats_li = "".join([f"<li>• {html.escape(feat)}</li>" for feat in tier["features"]])
                st.markdown(
                    f"""
                    <div class="{card_cls}">
                        <div class="kp-pkg-top">
                            <span class="kp-pkg-seg">{html.escape(tier["segment"])}</span>
                            <span class="kp-pkg-badge">{html.escape(tier["badge"])}{html.escape(bag_tag)}</span>
                        </div>
                        <div class="kp-pkg-title">{html.escape(tier["name"])}</div>
                        <div class="kp-pkg-price">
                            {tier["monthly_price"]:,} ₺ <span>/ ay</span>
                        </div>
                        <div class="kp-pkg-desc">{html.escape(tier["desc"])}</div>
                        <ul class="kp-pkg-feats">{feats_li}</ul>
                    </div>
                    """.replace(",", "."),
                    unsafe_allow_html=True,
                )
                st.button(
                    "Çantaya Ekle",
                    key=f"select_{tier['id']}",
                    type="primary" if in_bag_qty > 0 else "secondary",
                    width="stretch",
                    on_click=cb_add_tier_to_bag,
                    args=(tier["id"], 1),
                )

    st.markdown("---")
    st.markdown(f"#### {total_pkg_count} Paket Karşılaştırma Matrisi")
    matrix_rows = [
        {
            "Paket Adı": t["name"],
            "Segment": t["segment"],
            "Etiket": t["badge"],
            "Çantadaki Adet": current_bag.get(t["id"], 0),
            "Aylık Soru Kotası": f"{t['monthly_quota']:,}".replace(",", "."),
            "Dijimentor Plan": f"{t['coach_quota']}/ay",
            "Aylık Ücret (₺)": f"{t['monthly_price']:,}".replace(",", "."),
            "Öne Çıkan Kapsam": t["features"][0],
        }
        for t in SUBSCRIPTION_TIERS
    ]
    st.dataframe(matrix_rows, width="stretch", hide_index=True)

    st.markdown("---")
    render_iyzico_simulator(
        package_name=active_bag_summary["name"],
        monthly_price=active_bag_summary["monthly_price"],
        summary=active_bag_summary,
    )

# ==============================================================================
# FOTOĞRAFLA ÇÖZ (öğrenci)
# ==============================================================================
elif current_page == "Fotoğrafla Çöz":
    if "Öğretmene Sor" in ALLOWED_PAGES:
        fx1, fx2 = st.columns([4, 1], vertical_alignment="center")
        fx1.caption("Yapay zekâ anında cevap verir. Bir öğretmenin çözümünü istersen soruyu öğretmen ekibimize gönder.")
        with fx2:
            if st.button("Öğretmenime sor", key="photo_to_help", width="stretch", icon=":material/contact_support:"):
                navigate_to("Öğretmene Sor")
    ph1, ph2 = st.columns([1.2, 1])
    with ph1:
        src_mode = st.segmented_control("Kaynak", ["Dosya yükle", "Kamera"], default="Dosya yükle",
                                        key="photo_src", label_visibility="collapsed")
        img_file = (
            st.camera_input("Soruyu çek", key="photo_cam")
            if src_mode == "Kamera"
            else st.file_uploader("Soru fotoğrafı", type=["png", "jpg", "jpeg", "webp"], key="photo_up")
        )
    with ph2:
        photo_mode = st.radio("Yardım düzeyi", ["Önce ipucu ver", "Adım adım çöz"], key="photo_mode")
        photo_note = st.text_input("Not (isteğe bağlı)", placeholder="Örn: C dedim ama yanlış çıktı", key="photo_note")
    if img_file is not None:
        st.image(img_file, width=360)
    if st.button("Çözümü göster", type="primary", key="photo_solve_btn", disabled=img_file is None):
        img_bytes = img_file.getvalue()
        if len(img_bytes) > 8 * 1024 * 1024:
            st.error("Fotoğraf 8 MB'tan büyük olamaz.")
        else:
            ok_q, q_msg = consume_quota("question", 1)
            if not ok_q:
                st.error(q_msg)
            else:
                slot = st.empty()
                render_loading_skeleton(slot, lines=3)
                try:
                    answer = call_gemini_vision(
                        img_bytes,
                        getattr(img_file, "type", None) or "image/jpeg",
                        (
                            f"Fotoğraftaki soruyu oku. Öğrencinin sınıfı: {USER.get('grade') or 'belirtilmedi'}. "
                            f"Yardım düzeyi: {photo_mode}. Öğrencinin notu: {photo_note or '-'}.\n"
                            "Önce soruyu kısaca yeniden yaz, sonra yardım düzeyine uygun şekilde açıkla. "
                            "Soru okunamıyorsa bunu söyle ve daha net bir fotoğraf iste."
                        ),
                        (
                            "Sen sabırlı, teşvik edici bir Türk eğitim mentorusun. LGS/YKS müfredatına hâkimsin. "
                            "'Önce ipucu ver' seçildiyse cevabı söyleme, sadece yol göster. Türkçe yanıt ver."
                        ),
                    )
                    slot.empty()
                    st.session_state["photo_solves"] = int(st.session_state.get("photo_solves", 0)) + 1
                    save_persisted_state()
                    record_activity("Fotoğrafla Çöz", f"{photo_mode} üretildi")
                    st.markdown("#### Çözüm")
                    st.markdown(answer)
                    check_and_award_badges()
                except Exception as exc:
                    slot.empty()
                    refund_quota("question", 1)
                    st.error(f"Çözüm üretilemedi: {exc}")

# ==============================================================================
# 9. SINIFLARIM (ÖĞRETMEN): sınıf oluşturma, ödevler, sınıf karşılaştırma paneli
# ==============================================================================
elif current_page == "Sınıflarım":
    my_classes = db.teacher_classes(USER["id"])

    with st.expander("Yeni sınıf oluştur", expanded=not my_classes, icon=":material/add:"):
        nc1, nc2, nc3 = st.columns([2, 2, 1], vertical_alignment="bottom")
        with nc1:
            new_cls_name = st.text_input("Sınıf adı", placeholder="Örn: 8-A Türkçe", key="new_cls_name")
        with nc2:
            new_cls_grade = st.selectbox("Sınıf düzeyi", GRADE_LEVELS_2027, index=3, key="new_cls_grade")
        with nc3:
            if st.button("Oluştur", key="new_cls_btn", type="primary", width="stretch"):
                try:
                    created = db.create_class(USER["id"], new_cls_name, new_cls_grade)
                    st.session_state["teacher_class_sel"] = created["id"]
                    record_activity("Sınıflarım", f"{created['name']} oluşturuldu")
                    st.rerun()
                except ValueError as exc:
                    st.error(str(exc))

    if not my_classes:
        st.info("Henüz sınıfınız yok. Yukarıdan ilk sınıfınızı oluşturun.")
        st.stop()

    cls_by_id = {c["id"]: c for c in my_classes}
    default_cls = st.session_state.get("teacher_class_sel")
    cls_ids = list(cls_by_id.keys())
    sel_id = st.selectbox(
        "Sınıf",
        cls_ids,
        index=cls_ids.index(default_cls) if default_cls in cls_ids else 0,
        format_func=lambda cid: f"{cls_by_id[cid]['name']} · {cls_by_id[cid]['member_count']} öğrenci",
        key="teacher_class_pick",
    )
    st.session_state["teacher_class_sel"] = sel_id
    cls = cls_by_id[sel_id]

    st.markdown(
        f'<div class="kp-banner kp-banner-hw">Öğrencileriniz <b>Öğrenci Portalı → Ödevlerim</b> sekmesinde '
        f'bu kodla katılır: <span class="kp-code">{cls["code"]}</span></div>',
        unsafe_allow_html=True,
    )

    t_over, t_levels, t_stars, t_assign, t_members, t_parents = st.tabs(
        ["Sınıf analizi", "Seviye grupları", "Haftanın Yıldızları", "Ödevler", "Öğrenciler", "Veli raporları"]
    )

    with t_levels:
        ov_l = db.class_overview(sel_id)
        lvl_outcomes = [r["outcome"] for r in ov_l["by_outcome"]]
        if not lvl_outcomes:
            st.info("Ödev teslimleri geldikçe her kazanım için öğrenciler Temel / Orta / İleri gruplarına ayrılır.")
        else:
            st.caption("Bir kazanım seçin: öğrenciler o kazanımdaki ödev sonuçlarına göre üç gruba ayrılır "
                       "(%50 altı Temel, %50–80 Orta, %80 ve üstü İleri). Her gruba ayrı ders ya da video gönderebilirsiniz.")
            g_out = st.selectbox("Kazanım", lvl_outcomes, key=f"lvl_out_{sel_id}")
            groups = db.class_outcome_levels(sel_id, g_out)
            my_items: List[Tuple[str, int, str, str]] = [
                ("ders", l["id"], f"✏️ {l['title']}", l.get("seviye") or "") for l in db.owner_lessons(USER["id"]) if l["status"] == "onayli"
            ] + [("video", v["id"], f"🎬 {v['title']}", v.get("seviye") or "") for v in db.owner_videos(USER["id"])]
            gcols = st.columns(3)
            for gcol, lv in zip(gcols, db.LEVELS):
                members_g = groups[lv]
                with gcol:
                    with st.container(border=True):
                        st.markdown(f"{level_chip_html(lv)} **{len(members_g)} öğrenci**", unsafe_allow_html=True)
                        for m_ in members_g:
                            st.caption(f"{m_['name']} · %{m_['accuracy']}")
                        if members_g and my_items:
                            ordered = sorted(range(len(my_items)), key=lambda i: my_items[i][3] != lv)
                            pick_i = st.selectbox("Gönderilecek içerik", ordered, key=f"lvl_pick_{sel_id}_{lv}",
                                                  format_func=lambda i: my_items[i][2] + (f" · {db.LEVEL_LABELS[my_items[i][3]]}" if my_items[i][3] else ""))
                            if st.button(f"{db.LEVEL_LABELS[lv]} grubuna gönder", key=f"lvl_send_{sel_id}_{lv}", width="stretch"):
                                n_sent = db.send_item_to_students(USER["id"], [m_["id"] for m_ in members_g],
                                                                  my_items[pick_i][0], my_items[pick_i][1],
                                                                  f"{g_out} · {db.LEVEL_LABELS[lv]} seviye", group_level=lv)
                                st.success(f"{n_sent} öğrenciye gönderildi.")
                        elif members_g:
                            st.caption("Göndermek için Animasyonlu Ders sayfasında ders hazırlayıp onaylayın ya da video ekleyin.")
                            if st.button(f"{db.LEVEL_LABELS[lv]} seviye ders hazırla", key=f"lvl_make_{sel_id}_{lv}", width="stretch"):
                                st.session_state["lesson_prefill"] = {"grade": cls.get("grade") or "", "outcome": g_out, "seviye": lv}
                                navigate_to("Animasyonlu Ders")

    with t_stars:
        st.caption(
            "Son 7 günde en düzenli çalışan öğrenciler. Sıralama önce çalışılan gün sayısına, sonra çözülen soruya göre yapılır; "
            "böylece az ama her gün çalışan öğrenci de öne çıkabilir."
        )
        star_rows = db.class_stars(sel_id)
        if not star_rows:
            st.info("Son 7 günde bu sınıfta çalışma kaydı yok. Öğrenciler soru çözdükçe pano kendiliğinden dolar.")
        else:
            st.markdown(stars_board_html(star_rows, use_short=False), unsafe_allow_html=True)
        is_public = bool(cls.get("stars_public"))
        new_public = st.toggle(
            "Öğrencilerim de görsün",
            value=is_public,
            key=f"stars_public_{sel_id}",
            help="Açıkken bu sınıftaki öğrenciler panoyu Ödevlerim sekmesinde görür. Öğrencilere ad ve soyadın yalnızca "
                 "baş harfi gösterilir (Ayşe K.). Sınıf dışından kimse göremez.",
        )
        if new_public != is_public:
            db.set_class_stars_public(USER["id"], sel_id, new_public)
            record_activity("Sınıflarım", f"{cls['name']} yıldız panosu {'öğrencilere açıldı' if new_public else 'kapatıldı'}")
            st.rerun()
        if new_public:
            st.caption("Öğrencileriniz panoyu görüyor; adlar kısaltılmış olarak gösteriliyor.")

    with t_over:
        ov = db.class_overview(sel_id)
        subs_rows = [r for r in ov["by_student"] if r["avg_accuracy"] is not None]
        o1, o2, o3 = st.columns(3)
        o1.metric("Öğrenci", cls["member_count"])
        o2.metric("Ödev", ov["total_assignments"])
        o3.metric(
            "Sınıf ortalaması",
            f"%{round(sum(r['avg_accuracy'] for r in subs_rows) / len(subs_rows))}" if subs_rows else "—",
        )
        if not ov["by_outcome"]:
            st.caption("Ödev teslimleri geldikçe kazanım bazlı karşılaştırma burada oluşur.")
        else:
            import pandas as pd

            st.markdown("#### Kazanım bazlı sınıf başarısı")
            st.caption("En düşükten yükseğe: üstteki kazanımlar sınıfça tekrar edilmeli.")
            df_o = pd.DataFrame(ov["by_outcome"])
            df_o["Kazanım"] = df_o["outcome"].str.slice(0, 60)
            df_o["Kazanım"] = pd.Categorical(df_o["Kazanım"], categories=list(dict.fromkeys(df_o["Kazanım"])), ordered=True)
            st.bar_chart(df_o, x="Kazanım", y="avg_accuracy", color="#1D4ED8", height=260, horizontal=True)
            weakest = ov["by_outcome"][0]
            wc1, wc2 = st.columns([3, 1], vertical_alignment="center")
            with wc1:
                st.markdown(f"En zayıf kazanım: **{weakest['outcome']}** (%{weakest['avg_accuracy']})")
            with wc2:
                if st.button("Telafi testi üret", key="cls_remedial", type="primary", width="stretch"):
                    st.session_state["factory_focus_topic"] = weakest["outcome"]
                    st.session_state["fab_theme_inp"] = weakest["outcome"]
                    if weakest.get("branch"):
                        st.session_state["factory_branch"] = weakest["branch"]
                    if cls.get("grade"):
                        st.session_state["factory_grade"] = cls["grade"]
                        st.session_state["factory_grade_sync"] = True
                    st.session_state["factory_sync_pending"] = True
                    navigate_to("Soru & Redaksiyon Fabrikası")

        st.markdown("#### Öğrenci bazlı durum")
        st.dataframe(
            [
                {
                    "Öğrenci": r["name"],
                    "Teslim": f"{r['done']} / {ov['total_assignments']}",
                    "Ort. doğruluk (%)": r["avg_accuracy"] if r["avg_accuracy"] is not None else "—",
                    "Ort. net": r["avg_net"] if r["avg_net"] is not None else "—",
                }
                for r in ov["by_student"]
            ],
            width="stretch",
            hide_index=True,
        )

    with t_assign:
        st.caption("Ödevler yalnızca onayladığınız sorulardan oluşur: **Soru Bankam → Onaylı sorular** sekmesinden seçip atayın.")
        ac1, ac2, _ = st.columns([1, 1, 2])
        with ac1:
            if st.button("Soru Bankam'a git", key="cls_to_bank", icon=":material/inventory_2:", width="stretch"):
                navigate_to("Soru Bankam")
        with ac2:
            if st.button("Yeni soru üret", key="cls_to_factory", icon=":material/edit_note:", width="stretch"):
                if cls.get("grade"):
                    st.session_state["factory_grade"] = cls["grade"]
                    st.session_state["factory_grade_sync"] = True
                navigate_to("Soru & Redaksiyon Fabrikası")
        assignments = db.class_assignments(sel_id)
        if not assignments:
            st.info("Bu sınıfa henüz ödev atanmadı.")
        for a in assignments:
            due_txt = datetime.fromisoformat(a["due_date"]).strftime("%d.%m.%Y") if a.get("due_date") else "—"
            with st.expander(f"{a['title']} · {a['submission_count']}/{cls['member_count']} teslim · son gün {due_txt}"):
                res = db.assignment_results(a["id"])
                st.dataframe(
                    [
                        {
                            "Öğrenci": r["name"],
                            "Durum": "Teslim etti" if r["submitted_at"] else "Bekliyor",
                            "D/Y/B": f"{r['correct']}/{r['wrong']}/{r['blank']}" if r["submitted_at"] else "—",
                            "Net": r["net"] if r["submitted_at"] else "—",
                            "Doğruluk (%)": r["accuracy"] if r["submitted_at"] else "—",
                        }
                        for r in res
                    ],
                    width="stretch",
                    hide_index=True,
                )
                if a.get("video_url"):
                    st.caption(f"Konu anlatım videosu: {a['video_url']}")
                booklet_download(a["content"], a["title"], f"{cls['name']} · {a.get('branch') or ''}", f"as_{a['id']}")

    with t_members:
        members = db.class_members(sel_id)
        with st.expander("Toplu öğrenci ekle (liste ya da Excel/CSV)", icon=":material/group_add:",
                         expanded=not members):
            st.caption(
                "Her satıra bir öğrenci yazın: **Ad Soyad** ya da **Ad Soyad, e-posta**. E-postası olmayan öğrenciye "
                "giriş adresi ve geçici şifre üretilir; listeyi indirip öğrencilere dağıtın."
            )
            bulk_txt = st.text_area("Öğrenci listesi", height=140, key=f"bulk_txt_{sel_id}",
                                    placeholder="Elif Öztürk\nEmir Demir, emir@ornek.com")
            bulk_file = st.file_uploader("ya da dosya yükleyin (1. sütun ad soyad, 2. sütun e-posta)",
                                         type=["csv", "xlsx"], key=f"bulk_file_{sel_id}")
            bulk_ok = st.checkbox(
                "Bu öğrencilerin (ve 18 yaş altıysa velilerinin) KVKK kapsamında bilgilendirildiğini, hesapları "
                "kurumum adına açtığımı beyan ederim.",
                key=f"bulk_ok_{sel_id}",
            )
            if st.button("Hesapları oluştur ve sınıfa ekle", key=f"bulk_btn_{sel_id}", type="primary",
                         disabled=not bulk_ok):
                rows = parse_student_list(bulk_txt, bulk_file)
                if not rows:
                    st.error("Listede öğrenci bulunamadı.")
                elif len(rows) > 200:
                    st.error("Tek seferde en fazla 200 öğrenci eklenebilir.")
                else:
                    with st.spinner(f"{len(rows)} hesap hazırlanıyor..."):
                        st.session_state[f"bulk_result_{sel_id}"] = db.bulk_create_students(
                            USER["id"], sel_id, rows, cls.get("grade"))
                    record_activity("Sınıflarım", f"{cls['name']}: {len(rows)} öğrenci toplu eklendi")
                    st.rerun()
            bulk_res = st.session_state.get(f"bulk_result_{sel_id}")
            if bulk_res:
                made = [r for r in bulk_res if r["password"]]
                st.success(f"{len(made)} yeni hesap açıldı, {len(bulk_res) - len(made)} satır ayrıca işlendi.")
                st.dataframe(
                    [{"Öğrenci": r["name"], "Giriş e-postası": r["email"], "Geçici şifre": r["password"] or "—",
                      "Durum": r["status"]} for r in bulk_res],
                    width="stretch", hide_index=True,
                )
                csv_buf = io.StringIO()
                csv_buf.write("Ad Soyad;Giriş e-postası;Geçici şifre;Durum\n")
                for r in bulk_res:
                    csv_buf.write(f"{r['name']};{r['email']};{r['password']};{r['status']}\n")
                st.download_button(
                    "Giriş bilgilerini indir (Excel'de açılır)",
                    data=csv_buf.getvalue().encode("utf-8-sig"),
                    file_name=f"{cls['name']}_giris_bilgileri.csv".replace(" ", "_"),
                    mime="text/csv", key=f"bulk_dl_{sel_id}", icon=":material/download:",
                )
                st.caption("Şifreler yalnızca şimdi görünür; güvenli biçimde dağıttıktan sonra bu listeyi silin.")
                if st.button("Listeyi kapat", key=f"bulk_close_{sel_id}"):
                    st.session_state.pop(f"bulk_result_{sel_id}", None)
                    st.rerun()

        if not members:
            st.info(f"Henüz öğrenci yok. Sınıf kodunu paylaşın: {cls['code']} ya da yukarıdan toplu ekleyin.")
        else:
            st.dataframe(
                [
                    {
                        "Öğrenci": m["name"],
                        "Giriş": m["email"],
                        "Sınıf": m.get("grade") or "—",
                        "Seri (gün)": user_progress(m["id"])["streak"],
                        "Bu hafta soru": db.weekly_stats(m["id"])["weekly_solved"],
                    }
                    for m in members
                ],
                width="stretch",
                hide_index=True,
            )
            gen_members = [m for m in members if m["email"].endswith(db.GENERATED_EMAIL_DOMAIN)]
            if gen_members:
                with st.popover("Öğrenci şifresini sıfırla"):
                    st.caption("Yalnızca sizin açtığınız (kendi e-postası olmayan) hesaplar. "
                               "Kendi e-postası olan öğrenci girişteki 'Şifremi unuttum' bölümünü kullanır.")
                    rs_map = {f"{m['name']} ({m['email']})": m["id"] for m in gen_members}
                    rs_sel = st.selectbox("Öğrenci", list(rs_map.keys()), key=f"rs_sel_{sel_id}")
                    if st.button("Yeni geçici şifre üret", key=f"rs_btn_{sel_id}", type="primary"):
                        try:
                            new_pw = db.teacher_reset_student_password(USER["id"], rs_map[rs_sel])
                            st.success(f"Yeni şifre: **{new_pw}** — öğrenciye iletin; Profilim'den değiştirebilir.")
                        except ValueError as exc:
                            st.error(str(exc))
            with st.popover("Öğrenciyi sınıftan çıkar"):
                rm_map = {f"{m['name']} ({m['email']})": m["id"] for m in members}
                rm_sel = st.selectbox("Öğrenci", list(rm_map.keys()), key=f"rm_sel_{sel_id}")
                if st.button("Çıkar", key=f"rm_btn_{sel_id}", type="primary"):
                    db.remove_member(USER["id"], sel_id, rm_map[rm_sel])
                    st.rerun()

    with t_parents:
        parents = db.class_parents(sel_id)
        org_name, signature = teacher_brand()
        st.caption(
            f"Raporlar **{signature} · {org_name}** imzasıyla gider. İmza ve kurum adını **Profilim** sayfasından "
            "değiştirebilirsiniz. Veli, çocuğunun Profil sayfasındaki bağlantı koduyla hesabını bağlamalıdır."
        )
        if not parents:
            st.info("Bu sınıfta hesabını bağlamış veli yok henüz.")
        else:
            try:
                smtp_cfg_t = dict(st.secrets.get("smtp", {}))
            except Exception:
                smtp_cfg_t = {}
            reports_by_parent = []
            for pr in parents:
                wk = db.weekly_stats(pr["student_id"])
                body = reports.weekly_report_text(
                    org_name, pr["parent_name"], pr["student_name"], wk,
                    user_progress(pr["student_id"])["streak"], [], "",
                    teacher_line=f"{signature} ({cls['name']})",
                )
                reports_by_parent.append((pr, wk, body))
            st.dataframe(
                [{"Öğrenci": pr["student_name"], "Veli": pr["parent_name"], "Bu hafta soru": wk["weekly_solved"],
                  "Doğruluk (%)": wk["accuracy"], "Rapor bu hafta": "Gönderildi" if db.report_already_sent(pr["parent_id"], db.week_key()) else "—"}
                 for pr, wk, _ in reports_by_parent],
                width="stretch", hide_index=True,
            )
            if st.button(f"Tüm velilere e-posta gönder ({len(parents)})", key=f"mail_all_{sel_id}", type="primary",
                         disabled=not reports.smtp_ready(smtp_cfg_t)):
                sent, failed = 0, 0
                for pr, _, body in reports_by_parent:
                    if db.report_already_sent(pr["parent_id"], db.week_key()):
                        continue
                    try:
                        reports.send_email(smtp_cfg_t, pr["parent_email"],
                                           f"{org_name} • {pr['student_name']} haftalık özet", body)
                        db.log_report_sent(pr["parent_id"], db.week_key())
                        sent += 1
                    except Exception:
                        failed += 1
                st.success(f"{sent} rapor gönderildi." + (f" {failed} gönderim başarısız." if failed else ""))
            if not reports.smtp_ready(smtp_cfg_t):
                st.caption("Toplu e-posta için Secrets'a [smtp] bölümü eklenmeli. O zamana kadar WhatsApp ile tek tek gönderebilirsiniz.")
            for pr, _, body in reports_by_parent:
                with st.expander(f"{pr['student_name']} → {pr['parent_name']}"):
                    st.text(body)
                    st.link_button("WhatsApp ile gönder", "https://wa.me/?text=" + urllib.parse.quote(body))

# ==============================================================================
# 12. ÖĞRETMENE SOR (ÖĞRENCİ) · SORU HAVUZU (ÇÖZÜM EKİBİ) · EKİP RAPORU (YÖNETİCİ)
# ==============================================================================
elif current_page == "Öğretmene Sor":
    used_today = db.help_count_today(USER["id"])
    left_today = max(0, HELP_DAILY_LIMIT - used_today)
    free_left = db.help_free_left(USER["id"], HELP_FREE_TRIAL, HELP_FREE_MONTHLY)
    credits = db.help_credit_balance(USER["id"])
    can_ask = left_today > 0 and (free_left + credits) > 0
    k1, k2, k3 = st.columns(3)
    k1.metric("Ücretsiz hakkın", free_left)
    k2.metric("Soru kredin", credits)
    k3.metric("Bugün kalan", f"{left_today} / {HELP_DAILY_LIMIT}")
    a_col, b_col = st.columns([1.15, 1], gap="large")
    with a_col:
        with st.container(border=True, key="card_help_new"):
            st.markdown("#### Yeni soru gönder")
            st.caption("Önce ücretsiz hakkın, sonra soru kredin kullanılır. Fotoğrafta adını ya da yüzünü gösterme.")
            with st.form("help_form", clear_on_submit=True, border=False):
                h_img = st.file_uploader("Sorunun fotoğrafı", type=["png", "jpg", "jpeg", "webp"], key="help_img")
                grade_now = USER.get("grade") or GRADE_LEVELS_2027[3]
                branches = get_branches_for_grade_2027(grade_now) or ["Matematik", "Türkçe", "Fen Bilimleri"]
                h_branch = st.selectbox("Ders", branches, key="help_branch")
                h_note = st.text_area("Nerede takıldın? (isteğe bağlı)", max_chars=500, height=90, key="help_note",
                                      placeholder="Örn: B şıkkını işaretledim ama cevap C çıktı, nedenini anlamadım.")
                sent = st.form_submit_button("Öğretmene gönder", type="primary", width="stretch",
                                             disabled=not can_ask)
            if sent:
                if h_img is None:
                    st.error("Önce sorunun fotoğrafını ekle.")
                else:
                    try:
                        b64, mime = compress_photo(h_img.getvalue())
                        db.create_help_request(USER["id"], grade_now, h_branch, h_note, b64, mime, HELP_DAILY_LIMIT,
                                               HELP_FREE_TRIAL, HELP_FREE_MONTHLY)
                        record_activity("Öğretmene Sor", f"{h_branch} sorusu gönderildi")
                        st.success("Sorun öğretmen ekibine gitti. Cevaplanınca burada ve ana sayfanda göreceksin.")
                    except ValueError as exc:
                        st.error(str(exc))
            if not can_ask and left_today > 0:
                st.warning("Soru hakkın kalmadı. Aşağıdan bir soru paketi alarak devam edebilirsin.")
    with b_col:
        st.markdown("#### Nasıl işler?")
        st.markdown(
            "1. Sorunun net bir fotoğrafını çek, takıldığın yeri yaz.\n"
            "2. Ekibimizdeki bir öğretmen soruyu üstlenir ve çözer.\n"
            "3. Çözüm yazılı ya da öğretmenin el yazısıyla fotoğraf olarak gelir.\n"
            "4. Anladıysan 👍, anlamadıysan 👎 ile bize bildir."
        )

    if store_app_mode():
        st.info(STORE_APP_MSG)
    else:
        st.markdown("#### Soru paketleri")
        st.caption("Her soru ekibimizdeki bir öğretmen tarafından çözülür. Krediler süresizdir; cevaplanamayan sorunun "
                   "hakkı otomatik iade edilir.")
        pk_cols = st.columns(len(HELP_PACKS), gap="medium")
        for pk_col, pack in zip(pk_cols, HELP_PACKS):
            with pk_col:
                with st.container(border=True, key=f"card_pack_{pack['id']}"):
                    per_q = pack["price"] / pack["credits"]
                    st.markdown(
                        f"**{pack['name']}** · <span style='color:#64748B'>{html.escape(pack['note'])}</span><br>"
                        f"<span style='font-size:1.6rem;font-weight:800'>{pack['price']:,} ₺</span>".replace(",", ".")
                        + f"<br><span style='color:#64748B;font-size:0.85rem'>Soru başına {per_q:.0f} ₺</span>",
                        unsafe_allow_html=True,
                    )
                    if st.button("Satın al", key=f"buy_{pack['id']}", width="stretch",
                                 type="primary" if pack["id"] == "SP15" else "secondary"):
                        st.session_state["help_pack_sel"] = pack["id"]
        sel_pack = next((pk for pk in HELP_PACKS if pk["id"] == st.session_state.get("help_pack_sel")), None)
        if sel_pack:
            with st.container(border=True, key="card_pack_checkout"):
                st.markdown(f"**{sel_pack['name']}** · {sel_pack['price']:,} ₺".replace(",", "."))
                _parts = str(USER.get("name", "")).split()
                bc1, bc2, bc3 = st.columns(3)
                pb_name = bc1.text_input("Ödeyenin adı soyadı", value=USER.get("name", ""), key="pk_name",
                                         help="Veli kartıyla ödüyorsa velinin adını yazın.")
                pb_mail = bc2.text_input("E-posta", value=USER.get("email", ""), key="pk_mail")
                pb_tc = bc3.text_input("T.C. kimlik no", max_chars=11, key="pk_tc",
                                       help="iyzico fatura için ister; yalnızca ödeme isteğine eklenir, saklanmaz.")
                pk_ok = legal_consent_box({"name": f"Öğretmenim Bilir {sel_pack['name']}", "price": int(sel_pack["price"])}, "pack")
                pa1, pa2, pa3 = st.columns(3)
                with pa1:
                    if st.button("Ödeme formunu aç", key="pk_pay", type="primary", width="stretch", disabled=not pk_ok):
                        nm = pb_name.split()
                        try:
                            res_dict = initialize_iyzico_checkout(
                                buyer_name=" ".join(nm[:-1]) or (nm[0] if nm else ""), buyer_surname=nm[-1] if len(nm) > 1 else "",
                                buyer_email=pb_mail, buyer_phone="", amount_try=float(sel_pack["price"]),
                                basket_title=f"{BRAND_NAME} - Öğretmenim Bilir {sel_pack['name']}", identity_number=pb_tc,
                            )
                        except Exception as exc:
                            res_dict = {"status": "failure", "errorMessage": str(exc)}
                        if res_dict.get("status") == "success" and res_dict.get("token"):
                            db.create_payment(res_dict["token"], USER["id"], int(sel_pack["price"]), "soru_paketi",
                                              {"kind": "help_credits", "pack": sel_pack["id"], "credits": sel_pack["credits"],
                                               "name": f"Öğretmenim Bilir {sel_pack['name']}", "consent": consent_record()})
                            st.session_state["iyzico_last_response"] = res_dict
                            st.success("Güvenli ödeme sayfan hazır. Ödeme bitince siteye dönersin ve hakların otomatik eklenir.")
                        else:
                            st.error(f"iyzico yanıtı: {res_dict.get('errorMessage', 'Bilinmeyen hata')}")
                with pa2:
                    if st.button("Ödemeyi tamamladım", key="pk_verify", width="stretch",
                                 disabled=db.latest_pending_payment(USER["id"]) is None):
                        v_status, v_msg = verify_pending_payment()
                        if v_status == "ok":
                            st.session_state.pop("help_pack_sel", None)
                            st.success(v_msg)
                            st.balloons()
                        elif v_status == "failed":
                            st.error(v_msg)
                        else:
                            st.info(v_msg)
                with pa3:
                    if is_dev_mode() and st.button("Simülasyon: kredi ekle (geliştirici)", key="pk_sim", width="stretch"):
                        db.add_help_credits(USER["id"], sel_pack["credits"], "simulasyon", uuid.uuid4().hex)
                        st.rerun()
                render_iyzico_form()

    st.markdown("#### Sorularım")
    mine = db.help_requests_for_student(USER["id"])
    if not mine:
        st.info("Henüz soru göndermedin.")
    for hq in mine:
        status = HELP_STATUS_LABEL.get(hq["status"], hq["status"])
        when = str(hq["created_at"])[:16].replace("T", " ")
        is_new = hq["status"] == "cevaplandi" and hq.get("rating") is None
        with st.expander(f"{hq.get('branch') or 'Soru'} · {when} · {status}" + (" · YENİ" if is_new else ""),
                         expanded=is_new):
            q1, q2 = st.columns(2, gap="medium")
            with q1:
                st.caption("Senin sorun")
                show_help_image(hq["id"], "soru")
                if hq.get("note"):
                    st.caption(f"Notun: {hq['note']}")
            with q2:
                if hq["status"] == "iade":
                    st.warning(f"Öğretmen bu soruyu cevaplayamadı: {hq.get('reject_reason') or '—'}. "
                               "Hakkın iade edildi; daha net bir fotoğrafla yeniden sorabilirsin.")
                elif hq["status"] != "cevaplandi":
                    st.info("Öğretmenler sorunu inceliyor. Cevaplanınca burada görünecek.")
                else:
                    st.caption("Öğretmenin cevabı")
                    if hq.get("answer_text"):
                        st.markdown(hq["answer_text"])
                    show_help_image(hq["id"], "cevap")
                    if hq.get("rating") is None:
                        r1c, r2c = st.columns(2)
                        if r1c.button("👍 Anladım", key=f"help_up_{hq['id']}", width="stretch"):
                            db.rate_help(hq["id"], USER["id"], 1)
                            st.rerun()
                        if r2c.button("👎 Anlamadım", key=f"help_down_{hq['id']}", width="stretch"):
                            db.rate_help(hq["id"], USER["id"], -1)
                            st.toast("Geri bildirimin için teşekkürler. İstersen notunu açarak yeniden sorabilirsin.")
                            st.rerun()
                    else:
                        st.caption("Geri bildirimin: " + ("👍 Anladım" if hq["rating"] > 0 else "👎 Anlamadım"))

elif current_page == "Soru Havuzu":
    claimed = db.help_claimed_by(USER["id"])
    m1, m2, m3 = st.columns(3)
    m1.metric("Havuzda bekleyen", db.help_pool_count())
    m2.metric("Üzerimdeki sorular", f"{len(claimed)} / {HELP_MAX_CLAIMS}")
    _month0 = date.today().replace(day=1).isoformat()
    _mine_stats = next((g for g in db.help_team_stats(_month0, "9999") if g["email"] == USER["email"]), None)
    m3.metric("Bu ay cevapladığım", _mine_stats["answered"] if _mine_stats else 0)
    st.caption(f"Üstlendiğiniz soru {db.HELP_CLAIM_MINUTES} dakika içinde cevaplanmazsa havuza geri döner.")

    t_mine, t_pool = st.tabs([f"Üzerimdekiler ({len(claimed)})", "Havuz"])
    with t_mine:
        if not claimed:
            st.info("Üzerinizde soru yok. **Havuz** sekmesinden bir soru üstlenin.")
        for hq in claimed:
            student = db.get_user(hq["student_id"]) or {}
            with st.container(border=True, key=f"card_claim_{hq['id']}"):
                st.markdown(f"**#{hq['id']} · {hq.get('branch') or '—'} · {hq.get('grade') or '—'}** · "
                            f"{html.escape(short_name(student.get('name', '')))}")
                c_img, c_ans = st.columns([1, 1.1], gap="large")
                with c_img:
                    show_help_image(hq["id"], "soru")
                    if hq.get("note"):
                        st.info(f"Öğrencinin notu: {hq['note']}")
                with c_ans:
                    ans_key = f"help_ans_{hq['id']}"
                    if st.button("Yapay zekâdan taslak iste", key=f"help_ai_{hq['id']}", icon=":material/auto_awesome:"):
                        import base64

                        img = db.get_help_image(hq["id"], "soru")
                        try:
                            with st.spinner("Taslak hazırlanıyor..."):
                                draft = call_gemini_vision(
                                    base64.b64decode(img["data_b64"]), img["mime"],
                                    f"Öğrencinin notu: {hq.get('note') or '-'}. Bu soruyu {hq.get('grade') or ''} "
                                    "düzeyindeki bir öğrenciye adım adım, kısa ve anlaşılır biçimde çöz. Sonunda doğru cevabı yaz.",
                                    "Sen deneyimli bir Türk öğretmensin. Açıklamaların sade, doğru ve adım adım olsun.",
                                )
                            st.session_state[ans_key] = draft
                            st.rerun()
                        except Exception as exc:
                            st.error(f"Taslak alınamadı: {exc}")
                    with st.form(f"help_answer_form_{hq['id']}", border=False):
                        a_text = st.text_area("Çözüm", key=ans_key, height=220,
                                              help="Yapay zekâ taslağını mutlaka kontrol edip düzeltin.")
                        a_img = st.file_uploader("Çözüm fotoğrafı (isteğe bağlı)", type=["png", "jpg", "jpeg", "webp"],
                                                 key=f"help_ans_img_{hq['id']}")
                        f1, f2 = st.columns(2)
                        send = f1.form_submit_button("Cevabı gönder", type="primary", width="stretch")
                        release = f2.form_submit_button("Havuza bırak", width="stretch")
                    if send:
                        try:
                            ab64, amime = compress_photo(a_img.getvalue()) if a_img is not None else ("", "")
                            db.answer_help(hq["id"], USER["id"], a_text, ab64, amime)
                            if student.get("email") and not student["email"].endswith(db.GENERATED_EMAIL_DOMAIN):
                                try:
                                    cfg = _smtp_cfg()
                                    if reports.smtp_ready(cfg):
                                        reports.send_email(
                                            cfg, student["email"], "Kurşun Kalem • Sorun cevaplandı",
                                            f"Merhaba {student.get('name', '')},\n\nGönderdiğin {hq.get('branch') or ''} sorusu "
                                            "öğretmenimiz tarafından cevaplandı. Cevabı görmek için Öğretmenim Bilir sayfasına gir.\n\n"
                                            "Kurşun Kalem Dijital Okul",
                                        )
                                except Exception:
                                    pass
                            st.session_state.pop(ans_key, None)
                            st.toast(f"#{hq['id']} cevaplandı.")
                            st.rerun()
                        except ValueError as exc:
                            st.error(str(exc))
                    if release:
                        db.release_help(hq["id"], USER["id"])
                        st.session_state.pop(ans_key, None)
                        st.rerun()
                    with st.popover("Cevaplanamıyor (hakkı iade et)"):
                        rj = st.selectbox("Neden", ["Fotoğraf okunmuyor", "Soru eksik ya da kesik",
                                                    "Soru birden fazla / çok uzun", "Eğitimle ilgili değil"],
                                          key=f"rj_reason_{hq['id']}")
                        if st.button("İade et", key=f"rj_btn_{hq['id']}", type="primary"):
                            db.reject_help(hq["id"], USER["id"], rj)
                            st.rerun()

    with t_pool:
        all_branches = sorted({b for g in GRADE_LEVELS_2027 for b in get_branches_for_grade_2027(g)})
        pf = st.selectbox("Ders", ["Tümü"] + all_branches, key="pool_branch")
        pool = db.help_pool(None if pf == "Tümü" else pf)
        if not pool:
            st.success("Havuzda bekleyen soru yok.")
        full = len(claimed) >= HELP_MAX_CLAIMS
        if full and pool:
            st.warning(f"Aynı anda en fazla {HELP_MAX_CLAIMS} soru üstlenebilirsiniz. Önce üzerinizdekileri cevaplayın.")
        for hq in pool[:20]:
            waited = max(0, int((datetime.now() - datetime.fromisoformat(str(hq["created_at"]))).total_seconds() // 60))
            with st.container(border=True, key=f"card_pool_{hq['id']}"):
                p1, p2 = st.columns([1, 1.6], gap="medium")
                with p1:
                    show_help_image(hq["id"], "soru")
                with p2:
                    st.markdown(f"**#{hq['id']} · {hq.get('branch') or '—'}** · {hq.get('grade') or '—'}")
                    st.caption(f"{waited} dakikadır bekliyor")
                    if hq.get("note"):
                        st.write(hq["note"])
                    if st.button("Üstlen", key=f"claim_{hq['id']}", type="primary", disabled=full):
                        if db.claim_help(hq["id"], USER["id"]):
                            st.rerun()
                        else:
                            st.warning("Bu soruyu az önce başka bir öğretmen aldı.")

elif current_page == "Ekip Raporu":
    st.markdown(coach_of_week_html(db.coach_of_week()), unsafe_allow_html=True)
    past_winners = db.recent_coach_winners(8)
    if past_winners:
        with st.expander("Önceki Haftanın Koçları", icon=":material/emoji_events:"):
            st.dataframe([{"Hafta": week_label(w["week"]), "Koç": w["coach_name"], "Öğrenci": w["student_name"],
                           "Gün": f'{w["active_days"]}/7', "Soru": w["weekly_solved"]} for w in past_winners],
                         hide_index=True, width="stretch")
    months = []
    d0 = date.today().replace(day=1)
    for _ in range(6):
        months.append(d0)
        d0 = (d0 - timedelta(days=1)).replace(day=1)
    tr_months = ["Ocak", "Şubat", "Mart", "Nisan", "Mayıs", "Haziran", "Temmuz", "Ağustos", "Eylül", "Ekim", "Kasım", "Aralık"]
    m_sel = st.selectbox("Dönem", months, format_func=lambda d: f"{tr_months[d.month - 1]} {d.year}", key="team_month")
    m_end = (m_sel.replace(day=28) + timedelta(days=4)).replace(day=1)
    stats = db.help_team_stats(m_sel.isoformat(), m_end.isoformat())
    total = sum(g["answered"] for g in stats)
    k1, k2, k3 = st.columns(3)
    k1.metric("Cevaplanan soru", total)
    k2.metric("Havuzda bekleyen", db.help_pool_count())
    rated = sum(g["up"] + g["down"] for g in stats)
    k3.metric("Memnuniyet", f"%{round(100 * sum(g['up'] for g in stats) / rated)}" if rated else "—")
    if not stats:
        st.info("Bu dönemde cevaplanan soru yok.")
    else:
        table = [{"Öğretmen": g["name"], "E-posta": g["email"], "Cevap": g["answered"],
                  "Ödenecek (₺)": g["answered"] * HELP_SOLVER_PAY,
                  "Ortanca süre (dk)": g["median_minutes"], "👍": g["up"], "👎": g["down"]} for g in stats]
        st.dataframe(table, width="stretch", hide_index=True)
        csv_buf = io.StringIO()
        csv_buf.write("Öğretmen;E-posta;Cevap;Ödenecek (TL);Ortanca süre (dk);Anladım;Anlamadım\n")
        for g in stats:
            csv_buf.write(f"{g['name']};{g['email']};{g['answered']};{g['answered'] * HELP_SOLVER_PAY};"
                          f"{g['median_minutes'] or ''};{g['up']};{g['down']}\n")
        st.download_button("Ödeme listesi olarak indir (Excel'de açılır)", csv_buf.getvalue().encode("utf-8-sig"),
                           file_name=f"cozum_ekibi_{m_sel.strftime('%Y_%m')}.csv", mime="text/csv",
                           icon=":material/download:")
    pays = [p_ for p_ in db.payments_between(m_sel.isoformat(), m_end.isoformat())
            if p_["plan"].get("kind") == "help_credits"]
    revenue = sum(int(p_["amount"]) for p_ in pays)
    cost = total * HELP_SOLVER_PAY
    net_rev = revenue / 1.20 * (1 - 0.035)
    st.markdown("##### Bu dönemin özeti")
    e1, e2, e3, e4 = st.columns(4)
    e1.metric("Soru paketi satışı", f"{revenue:,} ₺".replace(",", "."), f"{len(pays)} satış", delta_color="off")
    e2.metric("KDV ve komisyon sonrası", f"{net_rev:,.0f} ₺".replace(",", "."))
    e3.metric("Ekip ödemesi", f"{cost:,} ₺".replace(",", "."))
    e4.metric("Fark", f"{net_rev - cost:,.0f} ₺".replace(",", "."))
    st.caption(f"Ekip ödemesi = cevap sayısı × {HELP_SOLVER_PAY} ₺. KDV %20, ödeme komisyonu ~%3,5 varsayıldı; "
               "kesin rakamlar için muhasebecinize danışın. Satış ile cevap aynı ayda olmayabilir.")
    st.caption("Ekibe öğretmen eklemek için Streamlit Secrets'taki [ekip] bölümüne e-posta adresini yazın; "
               "o kişi bu adresle öğretmen olarak kayıt olmalıdır.")

    st.markdown("### Koçluk")
    coaches = db.coach_overview()
    if not coaches:
        st.info("Henüz koç profili yok. Koç öğretmenler Koç Paneli → Koç profilim sekmesinden branşlarını ve kapasitelerini kaydeder.")
    else:
        total_cap = sum(int(c["capacity"]) for c in coaches if c["active"])
        total_load = sum(int(c["load"]) for c in coaches)
        c1, c2, c3 = st.columns(3)
        c1.metric("Koç öğretmen", len(coaches))
        c2.metric("Koçluk alan öğrenci", total_load)
        c3.metric("Boş kontenjan", max(0, total_cap - total_load))
        st.dataframe(
            [{"Koç": c["name"], "E-posta": c["email"], "Branşlar": (c.get("branches") or "Tümü").replace("|", ", "),
              "Sınıflar": (c.get("grades") or "Tümü").replace("|", ", "), "Öğrenci": f"{c['load']} / {c['capacity']}",
              "Yeni öğrenci alıyor": "Evet" if c["active"] else "Hayır"} for c in coaches],
            width="stretch", hide_index=True,
        )
        with st.form("admin_assign_coach"):
            st.markdown("**Elle Koç Ata** (pilot öğrenciler ya da paket dışı atamalar için)")
            ac1, ac2, ac3 = st.columns([2, 2, 1])
            a_email = ac1.text_input("Öğrencinin e-postası")
            coach_opts = [0] + [int(c["user_id"]) for c in coaches]
            coach_names = {int(c["user_id"]): f"{c['name']} ({c['load']}/{c['capacity']})" for c in coaches}
            a_coach = ac2.selectbox("Koç", coach_opts, format_func=lambda i: coach_names.get(i, "Otomatik seç"))
            a_months = ac3.number_input("Ay", 1, 12, 1)
            if st.form_submit_button("Ata", type="primary"):
                stu = db.get_user_by_email((a_email or "").strip().lower())
                if not stu or stu["role"] != "ogrenci":
                    st.error("Bu e-postayla kayıtlı bir öğrenci bulunamadı.")
                else:
                    try:
                        ends = (datetime.now() + timedelta(days=30 * int(a_months))).isoformat(timespec="seconds")
                        got = db.assign_coach(stu["id"], ends, "", stu.get("grade") or "", a_coach or None)
                        record_activity("Koçluk", f"{stu['name']} → {got['coach_name']}")
                        st.success(f"{stu['name']} öğrencisine {got['coach_name']} atandı.")
                    except ValueError as exc:
                        st.error(str(exc))
        with st.form("admin_end_coach"):
            e1c, e2c = st.columns([3, 1], vertical_alignment="bottom")
            e_email = e1c.text_input("Koçluğu bitirilecek öğrencinin e-postası")
            if e2c.form_submit_button("Koçluğu bitir"):
                stu = db.get_user_by_email((e_email or "").strip().lower())
                if stu:
                    db.end_coaching(stu["id"])
                    st.success("Koçluk sona erdi.")
                else:
                    st.error("Öğrenci bulunamadı.")

# ==============================================================================
# 11. SORU BANKAM (ÖĞRETMEN: TASLAK → ONAY → ÖDEV)
# ==============================================================================
elif current_page == "Soru Bankam":
    if st.session_state.get("bank_flash"):
        st.success(st.session_state.pop("bank_flash"))
    counts = db.bank_counts(USER["id"])
    flt = db.bank_filters(USER["id"])
    m1, m2, m3 = st.columns(3)
    m1.metric("Onay bekleyen", counts["taslak"])
    m2.metric("Onaylı soru", counts["onayli"])
    with m3:
        if st.button("Yeni soru üret", key="bank_to_factory", icon=":material/edit_note:", width="stretch"):
            navigate_to("Soru & Redaksiyon Fabrikası")
    f1, f2, f3 = st.columns([1, 1, 2])
    with f1:
        f_grade = st.selectbox("Sınıf düzeyi", ["Tümü"] + flt["grades"], key="bk_f_grade")
    with f2:
        f_branch = st.selectbox("Branş", ["Tümü"] + flt["branches"], key="bk_f_branch")
    with f3:
        f_search = st.text_input("Ara (soru kökü ya da kazanım)", key="bk_f_search")
    fg = None if f_grade == "Tümü" else f_grade
    fb = None if f_branch == "Tümü" else f_branch

    t_draft, t_ok, t_new = st.tabs(
        [f"Onay bekleyen ({counts['taslak']})", f"Onaylı sorular ({counts['onayli']})", "Elle soru yaz"]
    )

    with t_draft:
        drafts = db.list_bank_questions(USER["id"], "taslak", fg, fb, f_search)
        if not drafts:
            st.info("Onay bekleyen soru yok. Soru & Redaksiyon'da test üretip **Soru Bankama taslak ekle** deyin.")
        else:
            st.caption(
                "Yapay zekâ bazen yanlış cevap anahtarı ya da hatalı şık üretebilir. Her soruyu okuyup "
                "düzeltin; öğrencilere yalnızca onayladığınız sorular gider."
            )
            ready = [q["id"] for q in drafts if q.get("correct")]
            if ready:
                with st.popover(f"Cevabı işaretli {len(ready)} soruyu toplu onayla"):
                    st.markdown("Bu soruları **okuduğunuzu ve kontrol ettiğinizi** onaylıyor musunuz?")
                    if st.button("Evet, hepsini onayla", key="bank_bulk_ok", type="primary"):
                        db.set_bank_status(USER["id"], ready, "onayli")
                        st.rerun()
            for q in drafts[:25]:
                render_bank_editor(q)
            if len(drafts) > 25:
                st.caption(f"İlk 25 taslak gösteriliyor ({len(drafts)} toplam). Onayladıkça sıradakiler gelir.")

    with t_ok:
        approved = db.list_bank_questions(USER["id"], "onayli", fg, fb, f_search)
        if not approved:
            st.info("Henüz onaylı soru yok. Taslakları kontrol edip onaylayın ya da **Elle soru yaz** sekmesini kullanın.")
        else:
            shown = approved[:100]
            sa1, sa2, _ = st.columns([1, 1, 2])
            with sa1:
                if st.button("Görünenlerin tümünü seç", key="bank_sel_all", width="stretch"):
                    for q in shown:
                        st.session_state[f"bsel_{q['id']}"] = True
            with sa2:
                if st.button("Seçimi temizle", key="bank_sel_none", width="stretch"):
                    for q in shown:
                        st.session_state[f"bsel_{q['id']}"] = False
            for q in shown:
                ck, body = st.columns([0.05, 0.95], vertical_alignment="top")
                with ck:
                    st.checkbox("Seç", key=f"bsel_{q['id']}", label_visibility="collapsed")
                with body:
                    with st.expander(f"#{q['id']} · {(q.get('branch') or '')} · {q['stem'][:90]}"):
                        if q.get("outcome"):
                            st.caption(f"Kazanım: {q['outcome']}")
                        st.markdown(q["stem"])
                        st.markdown("\n".join(
                            f"- **{k})** {v}" + ("  ✓" if k == q.get("correct") else "") for k, v in q["options"].items()
                        ))
                        if q.get("explanation"):
                            st.caption(f"Çözüm notu: {q['explanation']}")
                        if st.button("Düzenlemek için taslağa al", key=f"bq_back_{q['id']}"):
                            db.set_bank_status(USER["id"], [q["id"]], "taslak")
                            st.rerun()
            if len(approved) > 100:
                st.caption(f"İlk 100 soru gösteriliyor ({len(approved)} toplam). Filtreleri kullanın.")

            chosen = [q for q in shown if st.session_state.get(f"bsel_{q['id']}")]
            st.markdown("---")
            if not chosen:
                st.caption("Ödev ya da kitapçık için yukarıdan soru seçin.")
            else:
                st.markdown(f"**Seçili {len(chosen)} soru**")
                sel_text = db.questions_to_text(chosen)
                c_grade, c_branch, c_outcome = _bank_meta(chosen)
                org_name, _sig = teacher_brand()
                x1, x2, x3 = st.columns(3)
                with x1:
                    render_class_assign_form(sel_text, c_grade, c_branch, c_outcome, "bank")
                with x2:
                    booklet_download(sel_text, f"{org_name} Deneme", f"{c_grade} · {c_branch}", "bank")
                with x3:
                    with st.popover("Seçilenleri sil", width="stretch"):
                        st.markdown(f"{len(chosen)} soru kalıcı olarak silinecek.")
                        if st.button("Sil", key="bank_del_sel", type="primary"):
                            db.delete_bank_questions(USER["id"], [q["id"] for q in chosen])
                            for q in chosen:
                                st.session_state.pop(f"bsel_{q['id']}", None)
                            st.rerun()

    with t_new:
        st.caption("Kendi yazdığınız sorular doğrudan onaylı olarak bankaya eklenir.")
        with st.form("bank_manual", clear_on_submit=True):
            n1, n2 = st.columns(2)
            with n1:
                mn_grade = st.selectbox("Sınıf düzeyi", GRADE_LEVELS_2027, index=3, key="mn_grade")
            with n2:
                mn_branch = st.text_input("Branş", placeholder="Örn: Matematik", key="mn_branch")
            mn_outcome = st.text_input("Kazanım", key="mn_outcome")
            mn_stem = st.text_area("Soru kökü", height=120, key="mn_stem")
            mo_cols = st.columns(2)
            mn_opts: Dict[str, str] = {}
            for i, letter in enumerate(["A", "B", "C", "D"]):
                with mo_cols[i % 2]:
                    mn_opts[letter] = st.text_input(f"{letter})", key=f"mn_{letter}")
            mn_correct = st.radio("Doğru cevap", ["A", "B", "C", "D"], index=None, horizontal=True, key="mn_correct")
            mn_expl = st.text_area("Çözüm notu (isteğe bağlı)", height=70, key="mn_expl")
            if st.form_submit_button("Bankaya ekle", type="primary"):
                filled = {k: v for k, v in mn_opts.items() if v.strip()}
                if not mn_stem.strip() or len(filled) < 2:
                    st.error("Soru kökü ve en az iki şık gerekli.")
                elif not mn_correct or mn_correct not in filled:
                    st.error("Doğru cevabı (dolu bir şık) işaretleyin.")
                else:
                    db.add_bank_questions(
                        USER["id"],
                        [{"stem": mn_stem, "options": filled, "correct": mn_correct, "explanation": mn_expl}],
                        mn_grade, mn_branch.strip(), mn_outcome.strip(), "", status="onayli",
                    )
                    record_activity("Soru Bankam", "Elle soru eklendi")
                    st.success("Soru onaylı olarak eklendi.")

# ==============================================================================
# 10. PROFİLİM & ROZETLER
# ==============================================================================
# ==============================================================================
# ANİMASYONLU DERS: öğrenci izler; öğretmen hazırlar, onaylar, sınıfıyla paylaşır
# ==============================================================================
elif current_page == "Teneffüs":
    render_teneffus()

elif current_page == "Animasyonlu Ders":

    # "Seviyem" sayfasından gelindiyse konu, ders ve seviye hazır doldurulur
    _pref = st.session_state.pop("lesson_prefill", None)
    if _pref:
        _pp = "tl" if ROLE == "ogretmen" else "sl"
        if _pref.get("grade") in GRADE_LEVELS_2027:
            st.session_state[f"{_pp}_grade"] = _pref["grade"]
            if _pref.get("branch") in get_branches_for_grade_2027(_pref["grade"]):
                st.session_state[f"{_pp}_branch_{_pref['grade']}"] = _pref["branch"]
        st.session_state[f"{_pp}_custom"] = _pref.get("outcome", "")
        if _pref.get("seviye") in db.LEVELS:
            st.session_state[f"{_pp}_level"] = _pref["seviye"]

    def _lesson_picker(prefix: str) -> Tuple[str, str, str, str, str, str]:
        g_default = USER.get("grade") if USER.get("grade") in GRADE_LEVELS_2027 else "8. Sınıf (LGS)"
        lp1, lp2 = st.columns(2)
        with lp1:
            st.session_state.setdefault(f"{prefix}_grade", g_default)  # varsayılan Session State ile (uyarı çıkmasın)
            l_grade = st.selectbox("Sınıf", GRADE_LEVELS_2027, key=f"{prefix}_grade")
            l_branch = st.selectbox("Ders", get_branches_for_grade_2027(l_grade), key=f"{prefix}_branch_{l_grade}")
        with lp2:
            l_area = st.selectbox("Öğrenme alanı", get_areas_for_grade_branch_2027(l_grade, l_branch),
                                  key=f"{prefix}_area_{l_grade}_{l_branch}")
            l_outcome = st.selectbox("Kazanım", get_outcomes_for_2027(l_grade, l_branch, l_area),
                                     key=f"{prefix}_out_{l_grade}_{l_branch}_{l_area}")
        lc1, lc2, lc3 = st.columns([2, 1, 2])
        with lc1:
            l_custom = st.text_input("Ya da konuyu kendin yaz (isteğe bağlı)", key=f"{prefix}_custom",
                                     placeholder="Örn: Üslü ifadelerde çarpma")
        with lc2:
            st.session_state.setdefault(f"{prefix}_level", "orta")
            l_level = st.selectbox("Seviye", list(db.LEVELS), format_func=lambda v: db.LEVEL_LABELS[v],
                                   key=f"{prefix}_level",
                                   help="Temel: sıfırdan, bol örnekle. Orta: hatırlatma ve sık hatalar. İleri: yeni nesil, çok adımlı sorular.")
        with lc3:
            l_note = st.text_input("Not (isteğe bağlı)", key=f"{prefix}_note",
                                   placeholder="Örn: Daha çok örnek olsun, LGS sorusuyla bitsin")
        return l_grade, l_branch, l_area, (l_custom.strip() or l_outcome), l_note, l_level

    def _make_lesson(l_grade: str, l_branch: str, l_area: str, l_topic: str, l_note: str,
                     l_level: str = "orta") -> Optional[Dict[str, Any]]:
        ok_q, q_msg = consume_quota("question", LESSON_QUOTA_COST)
        if not ok_q:
            st.error(q_msg)
            return None
        with st.spinner("Ders sahne sahne hazırlanıyor…"):
            try:
                made = generate_lesson(l_grade, l_branch, l_area, l_topic, l_note, l_level)
            except Exception as exc:
                refund_quota("question", LESSON_QUOTA_COST)
                st.error(f"Ders hazırlanamadı: {exc}")
                return None
        made["sinif"] = f"{l_grade} · {l_branch} · {db.LEVEL_LABELS.get(l_level, '')} seviye"
        return made

    def _as_player(row: Dict[str, Any]) -> Dict[str, Any]:
        return {"baslik": row["title"],
                "sinif": " · ".join(x for x in [row.get("grade"), row.get("branch"),
                                                (db.LEVEL_LABELS[row["seviye"]] + " seviye") if row.get("seviye") in db.LEVELS else ""] if x),
                "sahneler": row["scenes"]}

    if ROLE == "ogretmen":
        st.markdown(
            '<div class="kp-banner kp-banner-hw"><b>Animasyonlu ders:</b> konu sahne sahne anlatılır; satırlar kalemle yazılır, '
            'önemli yer vurgulanır, anlatım sesli okunur ve ders mini bir soruyla biter. '
            'Ses, tarayıcının Türkçe sesiyle çalışır; ses yoksa altyazıyla izleyebilirsin.</div>',
            unsafe_allow_html=True,
        )

    if ROLE == "ogretmen":
        t_make, t_lib, t_vid = st.tabs(["Ders hazırla", "Ders kütüphanem", "Video kütüphanem"])
        my_cls = db.teacher_classes(USER["id"])
        cls_names = {c["id"]: c["name"] for c in my_cls}

        def _share_box(kind: str, item_id: int, key: str) -> None:
            if not my_cls:
                st.caption("Paylaşmak için önce Sınıflarım sayfasından bir sınıf oluşturun.")
                return
            current = [cid for cid in db.item_shared_classes(USER["id"], kind, item_id) if cid in cls_names]
            chosen = st.multiselect("Paylaşılan sınıflar", list(cls_names), default=current,
                                    format_func=lambda cid: cls_names[cid], key=key,
                                    help="Seçtiğiniz sınıflardaki öğrenciler bunu Animasyonlu Ders → Öğretmenimin dersleri sekmesinde görür.")
            if set(chosen) != set(current):
                for cid in set(chosen) - set(current):
                    db.share_with_class(USER["id"], cid, kind, item_id, True)
                for cid in set(current) - set(chosen):
                    db.share_with_class(USER["id"], cid, kind, item_id, False)
                st.toast("Paylaşım güncellendi.")
                st.rerun()

        def _scene_editor(row: Dict[str, Any]) -> None:
            lid = row["id"]
            with st.form(f"lesson_edit_{lid}", border=True):
                new_title = st.text_input("Ders başlığı", value=row["title"], key=f"le_t_{lid}")
                new_scenes: List[Dict[str, Any]] = []
                for k, sc in enumerate(row["scenes"]):
                    st.markdown(f"**Sahne {k + 1} · {LESSON_SCENE_TYPES.get(sc['tur'], sc['tur'])}**")
                    e1, e2 = st.columns([1, 2])
                    with e1:
                        sb = st.text_input("Başlık", value=sc.get("baslik", ""), key=f"le_b_{lid}_{k}")
                        sv = st.text_input("Vurgu", value=sc.get("vurgu", ""), key=f"le_v_{lid}_{k}")
                    with e2:
                        sa = st.text_area("Anlatım (seslendirilir)", value=sc.get("anlatim", ""), height=80, key=f"le_a_{lid}_{k}")
                        ss = st.text_area("Ekrana yazılacak satırlar (her satır ayrı)", value="\n".join(sc.get("satirlar", [])),
                                          height=80, key=f"le_s_{lid}_{k}")
                    item = {"tur": sc["tur"], "baslik": sb, "anlatim": sa, "satirlar": ss.splitlines(), "vurgu": sv}
                    if sc.get("soru"):
                        q = sc["soru"]
                        qm = st.text_input("Soru", value=q["metin"], key=f"le_qm_{lid}_{k}")
                        qcols = st.columns(len(q["secenekler"]))
                        opts = [qcols[j].text_input(f"Seçenek {'ABCD'[j]}", value=o, key=f"le_qo_{lid}_{k}_{j}")
                                for j, o in enumerate(q["secenekler"])]
                        qd = st.radio("Doğru seçenek", list(range(len(opts))), index=q["dogru"], horizontal=True,
                                      format_func=lambda j: "ABCD"[j], key=f"le_qd_{lid}_{k}")
                        qa = st.text_input("Açıklama", value=q.get("aciklama", ""), key=f"le_qa_{lid}_{k}")
                        item["soru"] = {"metin": qm, "secenekler": opts, "dogru": qd, "aciklama": qa}
                    new_scenes.append(item)
                    st.divider()
                if st.form_submit_button("Değişiklikleri kaydet", type="primary"):
                    try:
                        clean = normalize_lesson({"baslik": new_title, "sahneler": new_scenes})
                        db.update_lesson(USER["id"], lid, clean["baslik"], clean["sahneler"])
                        st.success("Ders güncellendi.")
                        st.rerun()
                    except ValueError as exc:
                        st.error(str(exc))

        with t_make:
            st.caption(
                f"Yapay zekâ dersi taslak olarak hazırlar (bir ders {LESSON_QUOTA_COST} soru hakkı harcar). "
                "İzleyip gerekirse düzeltin; onayladığınız dersi sınıflarınızla paylaşabilirsiniz."
            )
            tg, tb, ta, tt, tn, tl_lv = _lesson_picker("tl")
            if st.button("Ders taslağı hazırla", type="primary", key="tl_make", icon=":material/movie:"):
                made = _make_lesson(tg, tb, ta, tt, tn, tl_lv)
                if made:
                    new_id = db.save_lesson(USER["id"], made["baslik"], made["sahneler"], tg, tb, tt, status="taslak", seviye=tl_lv)
                    st.session_state["teacher_lesson_sel"] = new_id
                    record_activity("Animasyonlu Ders", f"{made['baslik']} taslağı hazırlandı")
                    st.rerun()
            sel_lid = st.session_state.get("teacher_lesson_sel")
            row = db.get_lesson(sel_lid) if sel_lid else None
            if row and int(row["owner_id"]) == int(USER["id"]):
                st.markdown(f"#### {html.escape(row['title'])}")
                render_lesson_player(_as_player(row))
                if row["status"] == "taslak":
                    oc1, oc2 = st.columns([1, 3], vertical_alignment="center")
                    with oc1:
                        if st.button("İzledim, onaylıyorum", type="primary", key=f"tl_ok_{row['id']}", icon=":material/verified:"):
                            db.approve_lesson(USER["id"], row["id"])
                            record_activity("Animasyonlu Ders", f"{row['title']} onaylandı")
                            st.rerun()
                    oc2.caption("Onaylamadan önce bilgileri ve sorunun cevabını kontrol edin; düzeltmek için aşağıyı kullanın.")
                else:
                    st.success("Bu ders onaylı.")
                    _share_box("ders", row["id"], f"share_make_{row['id']}")
                with st.expander("Sahneleri düzenle", icon=":material/edit:"):
                    _scene_editor(row)

        with t_lib:
            my_lessons = db.owner_lessons(USER["id"])
            if not my_lessons:
                st.info("Henüz dersiniz yok. Ders hazırla sekmesinden ilk dersinizi oluşturun.")
            else:
                lib_ids = [l["id"] for l in my_lessons]
                lib_map = {l["id"]: l for l in my_lessons}
                pick = st.selectbox(
                    "Ders", lib_ids,
                    index=lib_ids.index(st.session_state["teacher_lesson_sel"]) if st.session_state.get("teacher_lesson_sel") in lib_ids else 0,
                    format_func=lambda i: (f"{'✅' if lib_map[i]['status'] == 'onayli' else '📝'} {lib_map[i]['title']} · "
                                           f"{lib_map[i].get('branch') or ''} · {db.LEVEL_LABELS.get(lib_map[i].get('seviye') or '', '—')}"),
                    key="tl_lib_pick",
                )
                lrow = lib_map[pick]
                render_lesson_player(_as_player(lrow))
                lb1, lb2, lb3 = st.columns([1.2, 1.2, 1])
                with lb1:
                    if lrow["status"] == "taslak" and st.button("Onayla", type="primary", key=f"lib_ok_{pick}"):
                        db.approve_lesson(USER["id"], pick)
                        st.rerun()
                with lb2:
                    if st.button("Düzenle", key=f"lib_edit_{pick}", icon=":material/edit:"):
                        st.session_state["teacher_lesson_sel"] = pick
                        st.toast("Ders hazırla sekmesinde düzenleyebilirsiniz.")
                with lb3:
                    if st.button("Sil", key=f"lib_del_{pick}", icon=":material/delete:"):
                        db.delete_lesson(USER["id"], pick)
                        st.session_state.pop("teacher_lesson_sel", None)
                        st.rerun()
                if lrow["status"] == "onayli":
                    _share_box("ders", pick, f"share_lib_{pick}")
                else:
                    st.caption("Taslak dersler öğrencilere gösterilemez; önce onaylayın.")

        with t_vid:
            st.caption("Kendi çektiğiniz ya da beğendiğiniz konu anlatım videolarını (YouTube, Vimeo, mp4) ekleyin, sınıflarınızla paylaşın.")
            with st.form("add_video_form", border=True):
                v1, v2 = st.columns(2)
                v_title = v1.text_input("Başlık", placeholder="Örn: Üslü ifadeler konu anlatımı")
                v_url = v2.text_input("Video bağlantısı", placeholder="https://www.youtube.com/watch?v=...")
                v3, v4, v5 = st.columns(3)
                v_grade = v3.selectbox("Sınıf", [""] + GRADE_LEVELS_2027, format_func=lambda g: g or "—")
                v_branch = v4.text_input("Ders (isteğe bağlı)", placeholder="Örn: Matematik")
                v_level = v5.selectbox("Seviye", [""] + list(db.LEVELS), format_func=lambda v: db.LEVEL_LABELS.get(v, "—"))
                v_outcome = st.text_input("Konu / kazanım (isteğe bağlı)", placeholder="Örn: Üslü ifadeler",
                                          help="Konu yazarsanız video, o konuda zorlanan öğrencilere öneri olarak çıkar.")
                if st.form_submit_button("Videoyu ekle", type="primary"):
                    try:
                        db.add_lesson_video(USER["id"], v_title, v_url, v_grade, v_branch, v_outcome, v_level)
                        record_activity("Animasyonlu Ders", f"{v_title} videosu eklendi")
                        st.rerun()
                    except ValueError as exc:
                        st.error(str(exc))
            for v in db.owner_videos(USER["id"]):
                with st.expander(f"🎬 {v['title']}" + (f" · {v['grade']}" if v.get("grade") else "")
                                 + (f" · {db.LEVEL_LABELS[v['seviye']]}" if v.get("seviye") in db.LEVELS else "")):
                    render_lesson_video(v["url"])
                    _share_box("video", v["id"], f"share_vid_{v['id']}")
                    if st.button("Videoyu sil", key=f"vid_del_{v['id']}", icon=":material/delete:"):
                        db.delete_lesson_video(USER["id"], v["id"])
                        st.rerun()

    else:  # öğrenci
        shared_l = db.student_shared_lessons(USER["id"])
        shared_v = db.student_shared_videos(USER["id"])
        # Koçun ya da öğretmenin öğrenciye özel gönderdikleri de listeye girer
        got = db.student_received_items(USER["id"])
        seen_l = {int(l["id"]) for l in shared_l}
        for it in got:
            if it["kind"] == "ders" and int(it["item_id"]) not in seen_l:
                row_l = db.get_lesson(int(it["item_id"]))
                if row_l:
                    row_l.update({"teacher_name": it["from_name"], "class_name": "sana özel"})
                    shared_l.append(row_l)
                    seen_l.add(int(it["item_id"]))
            elif it["kind"] == "video" and it.get("url"):
                shared_v.append({"title": it["title"], "url": it["url"], "teacher_name": it["from_name"]})
        render_hazir_oynatici()
        _lise = user_grade_no() >= 9
        st.markdown(f'<h2 class="kp-section-title">{"Temelini tazele: hazır dersler" if _lise else "Hazır dersler"}</h2>'
                    '<p class="kp-section-sub">Seç, izle, ders notunu aç. Soru hakkından düşmez.</p>', unsafe_allow_html=True)
        render_hazir_dersler("ders")
        gap()
        st.markdown('<h2 class="kp-section-title">Sana özel ders</h2>'
                    '<p class="kp-section-sub">Aradığın konu yukarıda yok mu? Seç, senin için sesli ve animasyonlu hazırlansın.</p>', unsafe_allow_html=True)
        render_konu_onerileri()
        t_watch, t_teacher, t_mine = st.tabs(
            ["Yeni ders hazırla", f"Öğretmenimin dersleri ({len(shared_l) + len(shared_v)})", "Kaydettiklerim"]
        )
        with t_watch:
            st.caption(
                f"Bir ders {LESSON_QUOTA_COST} soru hakkı harcar. "
                "Yapay zekâ hata yapabilir; emin olamadığın yeri öğretmenine sor."
            )
            sg, sb, sa, stp, sn, sl_lv = _lesson_picker("sl")
            if st.button("Dersimi hazırla", type="primary", key="sl_make", icon=":material/play_circle:"):
                made = _make_lesson(sg, sb, sa, stp, sn, sl_lv)
                if made:
                    new_id = db.save_lesson(USER["id"], made["baslik"], made["sahneler"], sg, sb, stp, status="kisisel", seviye=sl_lv)
                    st.session_state["student_lesson_sel"] = new_id
                    record_activity("Animasyonlu Ders", f"{made['baslik']} izlendi")
                    st.rerun()
            cur_id = st.session_state.get("student_lesson_sel")
            cur = db.get_lesson(cur_id) if cur_id else None
            if cur and db.can_view_lesson(USER["id"], cur):
                render_lesson_player(_as_player(cur))
            else:
                st.markdown("##### Önce Bir Örnek İzle")
                render_lesson_player(SAMPLE_LESSON)
        with t_teacher:
            if not shared_l and not shared_v:
                st.info("Öğretmenin henüz bir ders paylaşmadı. Sınıfına katıldıysan, paylaştığı dersler burada görünür.")
            if shared_l:
                tl_ids = [l["id"] for l in shared_l]
                tl_map = {l["id"]: l for l in shared_l}
                tpick = st.selectbox("Öğretmen onaylı dersler", tl_ids,
                                     format_func=lambda i: f"✅ {tl_map[i]['title']} · {tl_map[i]['teacher_name']} ({tl_map[i]['class_name']})",
                                     key="sl_teacher_pick")
                render_lesson_player(_as_player(tl_map[tpick]))
            for v in shared_v:
                with st.expander(f"🎬 {v['title']} · {v['teacher_name']}"):
                    render_lesson_video(v["url"])
        with t_mine:
            mine = [l for l in db.owner_lessons(USER["id"]) if l["status"] == "kisisel"]
            if not mine:
                st.info("Hazırladığın dersler burada saklanır; istediğin zaman tekrar izleyebilirsin.")
            else:
                m_ids = [l["id"] for l in mine]
                m_map = {l["id"]: l for l in mine}
                mpick = st.selectbox("Derslerim", m_ids,
                                     format_func=lambda i: f"{m_map[i]['title']} · {m_map[i].get('branch') or ''}", key="sl_mine_pick")
                render_lesson_player(_as_player(m_map[mpick]))
                if st.button("Bu dersi sil", key=f"sl_del_{mpick}", icon=":material/delete:"):
                    db.delete_lesson(USER["id"], mpick)
                    st.session_state.pop("student_lesson_sel", None)
                    st.rerun()

# ==============================================================================
# SEVİYEM (ÖĞRENCİ): konu seviyeleri, seviye testi, sana özel liste, koçum
# ==============================================================================
elif current_page == "Seviyem":
    uid = USER["id"]
    levels = db.student_levels(uid)
    t_map, t_list, t_coach = st.tabs(["Seviye haritam", "Senin listen", "Koçum"])

    with t_map:
        st.caption(
            "Seviye sana değil konuya verilir: bir konuda Temel, başka bir konuda İleri olabilirsin. "
            "Seviyeler seviye testlerinden ve öğretmeninin ödevlerinden hesaplanır, çözdükçe güncellenir."
        )
        if levels:
            st.markdown(level_table_html(levels), unsafe_allow_html=True)
        else:
            st.info("Henüz seviyen belli değil. Aşağıdan bir konu seç, 6 soruluk kısa seviye testini çöz.")

        st.markdown("#### Seviye Testi")
        lc = st.session_state.get("level_check")
        if not lc:
            g0 = USER.get("grade") if USER.get("grade") in GRADE_LEVELS_2027 else "8. Sınıf (LGS)"
            st.session_state.setdefault("lv_grade", g0)
            q1, q2 = st.columns(2)
            with q1:
                lv_grade = st.selectbox("Sınıf", GRADE_LEVELS_2027, key="lv_grade")
                lv_branch = st.selectbox("Ders", get_branches_for_grade_2027(lv_grade), key=f"lv_branch_{lv_grade}")
            with q2:
                lv_area = st.selectbox("Öğrenme alanı", get_areas_for_grade_branch_2027(lv_grade, lv_branch),
                                       key=f"lv_area_{lv_grade}_{lv_branch}")
                lv_out = st.selectbox("Kazanım", get_outcomes_for_2027(lv_grade, lv_branch, lv_area),
                                      key=f"lv_out_{lv_grade}_{lv_branch}_{lv_area}")
            if st.button("Seviye testini hazırla (1 soru hakkı)", type="primary", key="lv_make", icon=":material/speed:"):
                ok_q, q_msg = consume_quota("question", 1)
                if not ok_q:
                    st.error(q_msg)
                else:
                    with st.spinner("6 soruluk seviye testi hazırlanıyor…"):
                        try:
                            qs = generate_level_check(lv_grade, lv_branch, lv_out)
                            st.session_state["level_check"] = {"grade": lv_grade, "branch": lv_branch, "outcome": lv_out,
                                                               "questions": qs}
                            st.rerun()
                        except Exception as exc:
                            refund_quota("question", 1)
                            st.error(f"Seviye testi hazırlanamadı: {exc}")
        else:
            st.markdown(f"**{html.escape(lc['branch'])} · {html.escape(lc['outcome'])}**")
            with st.form("level_check_form"):
                picks: Dict[int, Optional[int]] = {}
                for k, q in enumerate(lc["questions"]):
                    st.markdown(f"**{k + 1}.** {math_html(q['metin'])}", unsafe_allow_html=True)
                    picks[k] = st.radio(
                        f"Soru {k + 1}", list(range(len(q["secenekler"]))), index=None, key=f"lvq_{k}",
                        format_func=lambda j, q=q: f"{'ABCD'[j]}) {plain_math(q['secenekler'][j])}",
                        label_visibility="collapsed",
                    )
                fc1, fc2 = st.columns([1, 1])
                done_btn = fc1.form_submit_button("Testi bitir", type="primary", width="stretch")
                cancel_btn = fc2.form_submit_button("Vazgeç", width="stretch")
            if cancel_btn:
                st.session_state.pop("level_check", None)
                st.rerun()
            if done_btn:
                acc = score_level_check(lc["questions"], picks)
                correct = sum(1 for k, q in enumerate(lc["questions"]) if picks.get(k) == q["dogru"])
                blank = sum(1 for k in range(len(lc["questions"])) if picks.get(k) is None)
                lvl = db.save_topic_level(uid, lc["grade"], lc["branch"], lc["outcome"], acc, len(lc["questions"]))
                record_exam(correct, len(lc["questions"]) - correct - blank, blank, "Seviye testi")
                st.session_state["level_result"] = {**lc, "accuracy": acc, "level": lvl, "correct": correct}
                st.session_state.pop("level_check", None)
                st.rerun()
        res = st.session_state.get("level_result")
        if res:
            st.success(
                f"{res['outcome']}: {res['correct']} / {len(res['questions'])} doğru. "
                f"Bu konudaki seviyen: {db.LEVEL_LABELS[res['level']]}."
            )
            render_seviye_paket_onerisi(res)
            with st.expander("Cevapları gör"):
                for k, q in enumerate(res["questions"]):
                    st.markdown(
                        f"{k + 1}. {math_html(q['metin'])} → **{'ABCD'[q['dogru']]}) {math_html(q['secenekler'][q['dogru']])}** "
                        f"<span style='color:#64748B'>({db.LEVEL_LABELS.get(q['seviye'], '')})</span>",
                        unsafe_allow_html=True,
                    )
            if st.button(f"Bu konuda {db.LEVEL_LABELS[res['level']]} seviyede animasyonlu ders izle", key="lv_to_lesson",
                         icon=":material/smart_display:"):
                st.session_state["lesson_prefill"] = {"grade": res["grade"], "branch": res["branch"],
                                                      "outcome": res["outcome"], "seviye": res["level"]}
                st.session_state.pop("level_result", None)
                navigate_to("Animasyonlu Ders")

    with t_list:
        received = db.student_received_items(uid)
        if received:
            st.markdown("#### Öğretmeninden ve Koçundan Gelenler")
            for it in received[:8]:
                rc1, rc2 = st.columns([4, 1], vertical_alignment="center")
                with rc1:
                    lv_txt = f" · {db.LEVEL_LABELS[it['seviye']]}" if it.get("seviye") in db.LEVELS else ""
                    st.markdown(f"{'🎬' if it['kind'] == 'video' else '✏️'} **{html.escape(it['title'])}**{lv_txt} · "
                                f"<span style='color:#64748B'>{html.escape(it['from_name'])}</span>", unsafe_allow_html=True)
                    if it.get("note"):
                        st.caption(f"“{it['note']}”")
                with rc2:
                    if st.button("Aç", key=f"rcv_{it['id']}", width="stretch"):
                        st.session_state["seviyem_open"] = (it["kind"], int(it["item_id"]), it.get("url") or "")
            opened = st.session_state.get("seviyem_open")
            if opened:
                if opened[0] == "ders":
                    row_o = db.get_lesson(opened[1])
                    if row_o and db.can_view_lesson(uid, row_o):
                        render_lesson_player({"baslik": row_o["title"], "sinif": row_o.get("branch") or "",
                                              "sahneler": row_o["scenes"]})
                elif opened[2]:
                    render_lesson_video(opened[2])

        st.markdown("#### Önce Bu Konulara Bak")
        weak = [l for l in levels if l["level"] != "ileri"][:5]
        if not weak:
            st.info("Zorlandığın bir konu görünmüyor. Yeni konularda seviye testi çözerek listeni oluşturabilirsin."
                    if levels else "Listen seviye testlerinden sonra oluşur. Seviye haritam sekmesinden bir test çöz.")
        for k, l in enumerate(weak):
            with st.container(border=True):
                wc1, wc2 = st.columns([3, 1.3], vertical_alignment="center")
                with wc1:
                    st.markdown(
                        f"{level_chip_html(l['level'])} **{html.escape(l['outcome'])}** "
                        f"<span style='color:#64748B'>· {html.escape(l['branch'])} · %{l['accuracy']}</span>",
                        unsafe_allow_html=True,
                    )
                    tip = {"temel": "Konuyu baştan, adım adım dinle; sonra kolay sorularla başla.",
                           "orta": "Sık yapılan hatalara odaklan, ardından birkaç yeni nesil soru dene."}[l["level"]]
                    st.caption(tip)
                with wc2:
                    if st.button(f"{db.LEVEL_LABELS[l['level']]} seviye ders izle", key=f"weak_go_{k}", width="stretch",
                                 icon=":material/smart_display:"):
                        st.session_state["lesson_prefill"] = {"grade": USER.get("grade") or "", "branch": l["branch"],
                                                              "outcome": l["outcome"], "seviye": l["level"]}
                        navigate_to("Animasyonlu Ders")

    with t_coach:
        my_coach = db.active_coach_assignment(uid)
        plan_now = st.session_state.get("active_plan") or {}
        if not my_coach and plan_now.get("has_coaching"):
            weakest_branch = next((l["branch"] for l in levels if l["level"] != "ileri"), "")
            try:
                my_coach = db.assign_coach(uid, plan_now.get("expires_at") or (datetime.now() + timedelta(days=30)).isoformat(timespec="seconds"),
                                           weakest_branch, USER.get("grade") or "")
                record_activity("Koçluk", f"Koç öğretmen atandı: {my_coach['coach_name']}")
            except ValueError as exc:
                st.info(f"Koçluk paketin aktif. {exc} Atama olunca burada göreceksin.")
        if my_coach:
            st.markdown(
                f"""
                <div class="kp-card">
                    <div style="font-size:0.72rem;font-weight:700;color:#2563EB;">KOÇ ÖĞRETMENİN</div>
                    <div style="font-weight:800;color:#1E2952;font-size:1.15rem;margin-top:0.2rem;">{html.escape(my_coach['coach_name'])}</div>
                    <div style="font-size:0.85rem;color:#64748B;margin-top:0.2rem;">{html.escape(' · '.join(db.coach_profile(int(my_coach['coach_id']))['branch_list']) or '')}</div>
                    <div style="font-size:0.88rem;color:#334155;margin-top:0.5rem;">{html.escape(my_coach.get('coach_bio') or '')}</div>
                    <div>{coach_badges_html(int(my_coach['coach_id']))}</div>
                    <div style="font-size:0.78rem;color:#94A3B8;margin-top:0.5rem;">Koçluk {datetime.fromisoformat(my_coach['ends_at']).strftime('%d.%m.%Y')} tarihine kadar sürer.</div>
                </div>
                """,
                unsafe_allow_html=True,
            )
            st.caption("Koçun her hafta sonuçlarına bakar, sana uygun ders ve video gönderir, bir not yazar ve seninle "
                       f"{ETUT_MINUTES} dakikalık birebir online etüt yapar. Etüt bağlantısı notunda olur; notları velin de görür. "
                       "Koçunla platform dışında (telefon, sosyal medya) iletişim kurmana gerek yok.")
            notes = db.coach_notes_for_student(uid)
            if not notes:
                st.info("Koçunun ilk notu bu hafta içinde burada olacak.")
            for n in notes:
                st.markdown(f"**{html.escape(week_label(n['week']))}** · {html.escape(n['coach_name'])}")
                if etut_markdown(n):
                    st.info(etut_markdown(n))
                st.write(n["note"])
        elif not plan_now.get("has_coaching"):
            if COACH_PLAN_PRICE > 0:
                st.markdown(
                    f"**Koçlu Takip** paketiyle sana branşına ve seviyene uygun bir koç öğretmen atanır. Her hafta sonuçlarına "
                    f"bakar, seviyene göre ders ve video gönderir, sana ve veline bir not yazar. Ayda {_tl_para(COACH_PLAN_PRICE)} ₺."
                )
                if st.button("Paketi incele", key="coach_upsell", type="primary"):
                    st.session_state["selected_tier_id"] = "kocluk"
                    navigate_to("Paketler & Abonelik Vitrini")
            else:
                st.info("Koç öğretmen hizmeti şu an yalnızca kurumumuzun atadığı öğrencilerde açık.")

# ==============================================================================
# KOÇ PANELİ: koç öğretmen öğrencilerini haftalık takip eder
# ==============================================================================
elif current_page == "Koç Paneli":
    cid = USER["id"]
    teacher_badges_cached(cid)  # koçluk rozetleri en fazla 10 dakikada bir güncellenir
    prof = db.coach_profile(cid)
    students = db.coach_students(cid) if prof else []
    this_week = db.week_key()
    st.markdown(coach_of_week_html(db.coach_of_week(), me=cid), unsafe_allow_html=True)
    st.caption("Haftanın Koçu her pazartesi seçilir: geçen haftayı platformda en çok gün çalışıp en çok soru çözerek "
               "bitiren koçluk öğrencisinin koçu. Kazanan koç 'Haftanın Koçu' rozetini de alır.")
    t_st, t_prof = st.tabs([f"Öğrencilerim ({len(students)}/{prof['capacity'] if prof else db.COACH_DEFAULT_CAPACITY})",
                            "Koç profilim"])

    with t_prof:
        all_branches = sorted({b for g in GRADE_LEVELS_2027 for b in get_branches_for_grade_2027(g)})
        with st.form("coach_profile_form"):
            pb = st.multiselect("Branşlarım", all_branches, default=[b for b in (prof or {}).get("branch_list", []) if b in all_branches],
                                help="Boş bırakırsanız her branştan öğrenci atanabilir.")
            pg = st.multiselect("Sınıf düzeyleri", GRADE_LEVELS_2027,
                                default=[g for g in (prof or {}).get("grade_list", []) if g in GRADE_LEVELS_2027],
                                help="Boş bırakırsanız her sınıf düzeyinden öğrenci atanabilir.")
            pc1, pc2 = st.columns(2)
            pcap = pc1.number_input("En fazla öğrenci", 1, 60, int((prof or {}).get("capacity") or db.COACH_DEFAULT_CAPACITY))
            pact = pc2.toggle("Yeni öğrenci alıyorum", value=bool((prof or {}).get("active", 1)))
            pbio = st.text_area("Kısa tanıtım (öğrenci ve veli görür)", value=(prof or {}).get("bio") or "",
                                placeholder="Örn: 12 yıllık matematik öğretmeni, LGS hazırlıkta uzman.", max_chars=400)
            if st.form_submit_button("Kaydet", type="primary"):
                try:
                    db.save_coach_profile(cid, pb, pg, int(pcap), pact, pbio)
                    st.success("Koç profiliniz kaydedildi.")
                    st.rerun()
                except ValueError as exc:
                    st.error(str(exc))

    with t_st:
        if not prof:
            st.info("Önce Koç profilim sekmesinden branşlarınızı ve kapasitenizi kaydedin; ardından öğrenci atanabilir.")
        elif not students:
            st.info("Size henüz öğrenci atanmadı. Koçlu paket alan öğrenciler branşınıza ve kapasitenize göre otomatik atanır.")
        else:
            noted: Dict[int, bool] = {}
            for s_ in students:
                noted[s_["id"]] = any(n["week"] == this_week and int(n["coach_id"]) == cid
                                      for n in db.coach_notes_for_student(s_["id"], 3))
            k1, k2 = st.columns(2)
            k1.metric("Öğrencilerim", f"{len(students)} / {prof['capacity']}")
            k2.metric("Bu hafta not bekleyen", sum(1 for v in noted.values() if not v))
            s_ids = [s_["id"] for s_ in students]
            s_map = {s_["id"]: s_ for s_ in students}
            sel = st.selectbox("Öğrenci", s_ids, key="coach_student_pick",
                               format_func=lambda i: f"{'✅' if noted.get(i) else '✍️'} {s_map[i]['name']} · {s_map[i].get('grade') or ''}")
            stu = s_map[sel]
            ws = db.weekly_stats(sel)
            prog = user_progress(sel)
            m1, m2, m3, m4 = st.columns(4)
            m1.metric("Bu hafta çözülen", ws["weekly_solved"])
            m2.metric("Doğruluk", f"%{ws['accuracy']}")
            m3.metric("Çalıştığı gün", f"{ws['active_days']} / 7")
            m4.metric("Seri", f"{prog['streak']} gün")
            s_levels = db.student_levels(sel)
            if s_levels:
                st.markdown(level_table_html(s_levels[:8]), unsafe_allow_html=True)
            else:
                st.caption("Bu öğrencinin henüz seviye verisi yok. İlk notunuzda bir konuda seviye testi çözmesini önerebilirsiniz.")

            st.markdown(f"#### Bu Haftanın Notu · {week_label(this_week)}")
            prev = next((n for n in db.coach_notes_for_student(sel, 5) if n["week"] == this_week and int(n["coach_id"]) == cid), None)
            note_txt = st.text_area("Öğrenciye ve veliye not", value=prev["note"] if prev else "", height=130, key=f"cn_{sel}_{this_week}",
                                    placeholder="Bu hafta neyi iyi yaptı, nerede zorlandı, gelecek hafta ne yapmalı?")
            with st.container(border=True):
                st.markdown(f"**🎯 Bu haftanın birebir etüdü** · {ETUT_MINUTES} dakika, online")
                prev_at = None
                if prev and prev.get("etut_at"):
                    try:
                        prev_at = datetime.fromisoformat(str(prev["etut_at"]))
                    except ValueError:
                        prev_at = None
                has_etut = st.checkbox("Bu hafta etüt var", value=bool(prev_at) or not prev, key=f"ce_on_{sel}_{this_week}")
                etut_at_val, etut_link_val = None, None
                if has_etut:
                    wk_y, wk_w = this_week.split("-W")
                    default_day = prev_at.date() if prev_at else date.fromisocalendar(int(wk_y), int(wk_w), 4)
                    e1, e2 = st.columns(2)
                    e_day = e1.date_input("Gün", value=default_day, format="DD.MM.YYYY", key=f"ce_day_{sel}_{this_week}")
                    e_time = e2.time_input("Saat", value=prev_at.time() if prev_at else datetime.strptime("17:00", "%H:%M").time(),
                                           step=900, key=f"ce_time_{sel}_{this_week}")
                    etut_link_val = st.text_input("Görüşme bağlantısı", value=(prev or {}).get("etut_link") or "",
                                                  key=f"ce_link_{sel}_{this_week}", placeholder="https://meet.google.com/...")
                    etut_at_val = datetime.combine(e_day, e_time).isoformat(timespec="minutes")
                    st.caption("Bağlantıyı yalnızca buraya yazın; öğrenci de veli de aynı yerde görür. "
                               "Öğrenciyle telefon ya da sosyal medyadan ayrıca iletişim kurmayın.")
            if st.button("Notu kaydet", type="primary", key=f"cn_save_{sel}"):
                try:
                    db.save_coach_note(cid, sel, this_week, note_txt, etut_at_val, etut_link_val)
                    record_activity("Koç Paneli", f"{stu['name']} için haftalık not yazıldı")
                    st.success("Not kaydedildi; öğrenci ve veli görebilir.")
                    st.rerun()
                except ValueError as exc:
                    st.error(str(exc))

            st.markdown("#### Ders ya da Video Gönder")
            opts: List[Tuple[str, int, str]] = [("ders", l["id"], f"✏️ {l['title']} · {db.LEVEL_LABELS.get(l.get('seviye') or '', '—')}")
                                                for l in db.owner_lessons(cid) if l["status"] == "onayli"]
            opts += [("video", v["id"], f"🎬 {v['title']} · {db.LEVEL_LABELS.get(v.get('seviye') or '', '—')}") for v in db.owner_videos(cid)]
            if not opts:
                st.caption("Göndermek için önce Animasyonlu Ders sayfasında ders hazırlayıp onaylayın ya da video ekleyin.")
            else:
                gi = st.selectbox("İçerik", list(range(len(opts))), format_func=lambda i: opts[i][2], key=f"cg_pick_{sel}")
                g_note = st.text_input("Kısa not (isteğe bağlı)", key=f"cg_note_{sel}", placeholder="Örn: Önce bunu izle, sonra 10 soru çöz.")
                if st.button("Gönder", key=f"cg_send_{sel}"):
                    try:
                        n_sent = db.send_item_to_students(cid, [sel], opts[gi][0], opts[gi][1], g_note)
                        st.success("Gönderildi." if n_sent else "Bu içerik öğrenciye zaten gönderilmiş.")
                    except ValueError as exc:
                        st.error(str(exc))
            with st.expander("Önceki notlarım"):
                for n in db.coach_notes_for_student(sel):
                    if int(n["coach_id"]) == cid:
                        st.markdown(f"**{html.escape(week_label(n['week']))}**")
                        st.write(n["note"])
                        if etut_markdown(n):
                            st.markdown(etut_markdown(n))

# ==============================================================================
# KAYITLAR (YÖNETİCİ): kayıtlı kullanıcılar
# ==============================================================================
elif current_page == "Kayıtlar":
    if not is_team_admin(USER):
        st.error("Bu sayfayı yalnızca yöneticiler görebilir.")
        st.stop()
    # ---- Ödemeler (iyzico) ----
    _pays = db.recent_payments(200)
    _ok_pays = [x for x in _pays if x["status"] == "success"]
    _month0 = date.today().replace(day=1).isoformat()
    with st.expander(f"💳 Ödemeler · bu ay {sum(int(x['amount']) for x in _ok_pays if str(x.get('verified_at') or '') >= _month0):,} ₺".replace(",", "."),
                     expanded=False):
        st.caption(("Canlı ödeme modu" if iyzico_is_live() else "Test modu (iyzico deneme ortamı; gerçek para çekilmez)")
                   + " · İade ve fatura işlemleri iyzico Merchant Panel'den yapılır.")
        if not _pays:
            st.info("Henüz ödeme yok.")
        else:
            _durum = {"success": "✅ Alındı", "pending": "⏳ Bekliyor", "failed": "❌ Başarısız"}
            st.dataframe([{"Tarih": str(x.get("verified_at") or x["created_at"])[:16].replace("T", " "),
                           "Kişi": x.get("user_name") or "-", "E-posta": x.get("user_email") or "-",
                           "Ürün": (x.get("plan") or {}).get("name", "-"), "Tutar (₺)": int(x["amount"]),
                           "Durum": _durum.get(x["status"], x["status"]), "iyzico token": x["token"]} for x in _pays],
                         hide_index=True, width="stretch")
    render_grant_admin()
    # ---- Arama talepleri (tanıtım sayfasındaki "Sizi Arayalım" formu) ----
    new_leads = db.list_leads("yeni")
    with st.expander(f"📞 Arama Talepleri · {len(new_leads)} yeni", expanded=bool(new_leads)):
        show_all = st.toggle("Aranmış olanları da göster", key="leads_all")
        leads = db.list_leads() if show_all else new_leads
        if not leads:
            st.info("Bekleyen arama talebi yok." if not show_all else "Henüz arama talebi gelmedi.")
        for ld in leads:
            with st.container(border=True):
                lc1, lc2, lc3 = st.columns([3, 1.2, 1.2], vertical_alignment="center")
                tel = "".join(ch for ch in ld["phone"] if ch.isdigit())
                lc1.markdown(f"**{html.escape(ld['name'])}** · {html.escape(ld['who'])} · "
                             f"[{html.escape(ld['phone'])}](tel:{tel}) · "
                             f"<span style='color:#64748B'>{str(ld['created_at'])[:16].replace('T', ' ')}</span>"
                             + (f"<br><span style='color:#475569'>{html.escape(ld['note'])}</span>" if ld.get("note") else ""),
                             unsafe_allow_html=True)
                if ld["status"] == "yeni":
                    if lc2.button("Arandı", key=f"lead_done_{ld['id']}", icon=":material/call:", width="stretch"):
                        db.set_lead_status(int(ld["id"]), "arandi")
                        st.rerun()
                else:
                    lc2.caption(f"Arandı · {str(ld.get('handled_at') or '')[:10]}")
                if lc3.button("Sil", key=f"lead_del_{ld['id']}", icon=":material/delete:", width="stretch"):
                    db.delete_lead(int(ld["id"]))
                    st.rerun()
    sig = db.user_signup_stats()
    m1, m2, m3, m4, m5 = st.columns(5)
    m1.metric("Toplam kayıt", sig["total"])
    m2.metric("Öğrenci", sig["by_role"]["ogrenci"])
    m3.metric("Veli", sig["by_role"]["veli"])
    m4.metric("Öğretmen", sig["by_role"]["ogretmen"])
    m5.metric("Son 7 gün", sig["last7"], f"son 30 gün: {sig['last30']}", delta_color="off")
    import pandas as pd

    df_sig = pd.DataFrame({"Gün": [datetime.fromisoformat(d).strftime("%d.%m") for d in sig["daily"]],
                           "Yeni kayıt": list(sig["daily"].values())})
    df_sig["Gün"] = pd.Categorical(df_sig["Gün"], categories=list(df_sig["Gün"]), ordered=True)
    st.bar_chart(df_sig, x="Gün", y="Yeni kayıt", color="#1D4ED8", height=200)

    f1, f2, f3 = st.columns([2, 1, 1])
    u_query = f1.text_input("Ad ya da e-posta ara", key="usr_q", placeholder="Örn: ayşe ya da @gmail.com")
    u_role = f2.selectbox("Rol", ["", *db.ROLES], format_func=lambda r: db.ROLE_LABELS.get(r, "Tümü"), key="usr_role")
    u_period = f3.selectbox("Kayıt tarihi", [0, 7, 30, 90], format_func=lambda d: "Tümü" if not d else f"Son {d} gün", key="usr_period")
    since = (datetime.now() - timedelta(days=u_period)).isoformat(timespec="seconds") if u_period else None
    users = db.list_users(u_role or None, u_query, since)
    gen_suffix = db.GENERATED_EMAIL_DOMAIN

    def _detail(u: Dict[str, Any]) -> str:
        if u["role"] == "ogretmen":
            return f"{u['class_count']} sınıf"
        if u["role"] == "veli":
            return f"Çocuğu: {u['child_name']}" if u.get("child_name") else "Çocuk bağlanmadı"
        return f"{u['joined_classes']} sınıfa üye" if u["joined_classes"] else "Bireysel"

    rows_u = [{
        "Ad soyad": u["name"],
        "E-posta": "(öğretmenin açtığı hesap)" if str(u["email"]).endswith(gen_suffix) else u["email"],
        "Rol": db.ROLE_LABELS.get(u["role"], u["role"]),
        "Ünvan": u.get("title") or "",
        "Sınıf": u.get("grade") or "",
        "Ayrıntı": _detail(u),
        "Kayıt": datetime.fromisoformat(u["created_at"]).strftime("%d.%m.%Y %H:%M"),
        "Son çalışma": datetime.fromisoformat(u["last_active"]).strftime("%d.%m.%Y") if u.get("last_active") else "—",
    } for u in users]
    st.caption(f"{len(rows_u)} kayıt listeleniyor (en yeni önce)." + (" İlk 2.000 kayıt gösterilir." if len(rows_u) >= 2000 else ""))
    st.dataframe(rows_u, width="stretch", hide_index=True)
    if rows_u:
        csv_buf = io.StringIO()
        pd.DataFrame(rows_u).to_csv(csv_buf, index=False, sep=";")
        st.download_button("CSV olarak indir", ("\ufeff" + csv_buf.getvalue()).encode("utf-8"),
                           file_name=f"kayitlar_{date.today().isoformat()}.csv", mime="text/csv", icon=":material/download:")
        st.caption("Bu liste kişisel veri içerir: yalnızca yöneticiler görür. İndirdiğiniz dosyayı KVKK'ya uygun saklayın, "
                   "paylaşmayın ve işiniz bitince silin.")

    st.markdown("#### Ünvan Ver")
    with st.container(border=True):
        st.caption("Verdiğiniz ünvan, kişinin hesabında rolünün yerine görünür (ör. Kurucu - Kurum Avukatı). "
                   "Ünvan yalnızca bir etikettir; yetki vermez. Kaldırmak için kutuyu boşaltıp kaydedin.")
        tc1, tc2, tc3 = st.columns([2, 2, 1], vertical_alignment="bottom")
        t_email = tc1.text_input("E-posta", key="title_email").strip().lower()
        t_user = db.get_user_by_email(t_email) if t_email else None
        t_value = tc2.text_input("Ünvan", value=(t_user or {}).get("title") or "", key=f"title_val_{(t_user or {}).get('id', 0)}",
                                 placeholder="Örn: Kurucu - Kurum Avukatı", max_chars=60)
        if tc3.button("Kaydet", key="title_save", type="primary", width="stretch", disabled=not t_user):
            try:
                db.set_user_title(int(t_user["id"]), t_value)
                record_activity("Kayıtlar", f"Ünvan güncellendi (id {t_user['id']})")
                st.success(f"{t_user['name']}: " + (f"ünvan “{t_value.strip()}” olarak kaydedildi." if t_value.strip() else "ünvan kaldırıldı."))
            except ValueError as exc:
                st.error(str(exc))
        if t_email and not t_user:
            st.warning("Bu e-postayla kayıtlı bir hesap yok.")

    st.markdown("#### Kaydı Sil")
    with st.container(border=True):
        st.caption("Silme geri alınamaz. Ödeme kaydı olan hesap tamamen silinmez: kişisel verileri silinir, ödeme kayıtları "
                   "vergi mevzuatı gereği isimsiz olarak saklanır. KVKK silme başvurularında da bu bölümü kullanın.")
        del_email = st.text_input("Silinecek hesabın e-postası", key="del_email").strip().lower()
        if del_email:
            del_user = db.get_user_by_email(del_email)
            if not del_user:
                st.warning("Bu e-postayla kayıtlı bir hesap yok.")
            elif int(del_user["id"]) == int(USER["id"]):
                st.warning("Kendi hesabınızı buradan silemezsiniz.")
            else:
                imp = db.account_impact(int(del_user["id"]))
                lines = [f"**{del_user['name']}** · {db.ROLE_LABELS.get(del_user['role'], del_user['role'])}"
                         + (f" · {del_user['grade']}" if del_user.get("grade") else "")]
                if imp["classes"]:
                    lines.append(f"- {len(imp['classes'])} sınıfı ve bu sınıflardaki tüm ödevler silinecek; "
                                 f"**{imp['class_students']} öğrencinin** bu ödevlerdeki sonuçları da gidecek "
                                 f"({', '.join(c['name'] for c in imp['classes'][:5])}).")
                if imp["coach_students"]:
                    lines.append(f"- Koçluk yaptığı {imp['coach_students']} öğrencinin koçu boşa çıkacak; Ekip Raporu'ndan yeniden atayın.")
                if imp["linked_parents"]:
                    lines.append(f"- Bağlı {imp['linked_parents']} velinin bu öğrenciyle bağı kopacak (veli hesabı kalır).")
                if imp["lessons"]:
                    lines.append(f"- Hazırladığı {imp['lessons']} animasyonlu ders silinecek.")
                lines.append(f"- {imp['payments']} ödeme kaydı var: hesap **anonimleştirilecek**, ödeme kayıtları isimsiz kalacak."
                             if imp["payments"] else "- Ödeme kaydı yok: hesap ve tüm verileri **tamamen silinecek**.")
                st.markdown("\n".join(lines))
                if is_team_admin(del_user):
                    st.warning("Bu hesap yönetici listesinde. Sildikten sonra e-postasını Secrets'taki listeden de çıkarın.")
                ok_box = st.checkbox("Ne silineceğini okudum; bu işlem geri alınamaz.", key=f"del_ok_{del_user['id']}")
                typed = st.text_input("Onaylamak için SİL yazın", key=f"del_typed_{del_user['id']}")
                if st.button("Hesabı sil", type="primary", key=f"del_btn_{del_user['id']}",
                             disabled=not (ok_box and typed.strip().upper() in ("SİL", "SIL"))):
                    try:
                        result = db.delete_account(int(del_user["id"]), int(USER["id"]))
                        record_activity("Kayıtlar", f"Hesap {'silindi' if result == 'silindi' else 'anonimleştirildi'} (id {del_user['id']})")
                        st.success("Hesap silindi." if result == "silindi"
                                   else "Hesap anonimleştirildi: kişisel veriler silindi, ödeme kayıtları isimsiz kaldı.")
                    except ValueError as exc:
                        st.error(str(exc))

elif current_page == "Yanlış Müzesi":
    _ym_kurator = is_team_admin(USER) or is_solver(USER)
    st.markdown(f"<style>{YM_CSS}</style>", unsafe_allow_html=True)
    _e = html.escape
    try:
        _ym_db = sorted(db.museum_list("sergide", 400), key=lambda r: r.get("published_at") or r.get("created_at") or "")
        _ym_oy = db.museum_vote_counts()
        _ym_benim = db.museum_user_votes(USER["id"])
    except Exception as exc:
        _ym_db, _ym_oy, _ym_benim = [], {}, set()
        st.warning(f"Müze verileri şu an yüklenemedi: {exc}")
    _ym_items: List[Dict[str, Any]] = [
        {"key": f"seed-{i + 1}", "no": i + 1, "subject": d, "grade": g, "topic": t, "wrong": w, "correct": c,
         "rule": k, "featured": 0, "yeni": False}
        for i, (d, g, t, w, c, k) in enumerate(MUSEUM_SEED)
    ]
    for j, r in enumerate(_ym_db):
        _ym_items.append({"key": f"db-{r['id']}", "no": len(MUSEUM_SEED) + j + 1, "subject": r.get("subject") or "Diğer",
                          "grade": r.get("grade") or "", "topic": r.get("topic") or "", "wrong": r["wrong"],
                          "correct": r.get("correct") or "", "rule": r.get("rule") or "",
                          "featured": int(r.get("featured") or 0), "yeni": True})
    _ym_items.sort(key=lambda it: -it["no"])
    _ym_hafta = next((it for it in _ym_items if it["featured"]), None) or next(it for it in _ym_items if it["key"] == "seed-1")

    def _ym_satirlar(it: Dict[str, Any]) -> str:
        return (f'<div class="ym-satir ym-y"><small>Yanlış</small><b>{_e(it["wrong"])}</b></div>'
                f'<div class="ym-satir ym-d"><small>Doğrusu</small><b>{_e(it["correct"])}</b></div>')

    def _ym_ust(it: Dict[str, Any]) -> str:
        ek = " · ".join(x for x in (it["subject"], it["topic"]) if x)
        yeni = '<span class="ym-yeni">Öğrenci gönderdi</span>' if it["yeni"] else ""
        return (f'<div class="ym-ust"><span class="no">Eser #{it["no"]}{" · " + _e(it["grade"]) if it["grade"] else ""}{yeni}</span>'
                f'<span class="ders">{_e(ek)}</span></div>')

    _n_hafta = _ym_oy.get(_ym_hafta["key"], 0)
    st.markdown(
        f'''<div class="ym-hero"><span class="ym-kick">BU HAFTANIN ESERİ</span>
        <h3>Burada yanlışlar sergilenir, öğrenciler değil.</h3>
        <p class="ym-sub">Her hafta en öğretici yanlışlardan birini doğrusu ve kuralıyla sergiliyoruz. Hatadan korkmayan daha hızlı öğrenir.</p>
        <div class="ym-eser ym-big">{_ym_ust(_ym_hafta)}{_ym_satirlar(_ym_hafta)}
        <div class="ym-kural"><b>Kural:</b> {_e(_ym_hafta["rule"])}</div><span class="ym-damga">MÜZEYE EKLENDİ</span></div>
        <p class="ym-oy">{_n_hafta} kişi bu yanlışı kendisinin de yaptığını söyledi.</p></div>''',
        unsafe_allow_html=True,
    )
    _hb = _ym_hafta["key"] in _ym_benim
    if st.button("Vazgeçtim, yapmamışım" if _hb else "Ben de bu yanlışı yaptım", key="ym_vote_hafta",
                 icon=":material/undo:" if _hb else ":material/front_hand:"):
        db.museum_toggle_vote(_ym_hafta["key"], USER["id"])
        st.rerun()

    _ym_sekmeler = ["Koleksiyon", "Yanlışını gönder", "Gönderilerim"]
    _ym_bekleyen: List[Dict[str, Any]] = []
    if _ym_kurator:
        try:
            _ym_bekleyen = db.museum_list("bekliyor", 200)
        except Exception:
            _ym_bekleyen = []
        _ym_sekmeler.append(f"Küratör Masası ({len(_ym_bekleyen)})")
    _tabs = st.tabs(_ym_sekmeler)

    with _tabs[0]:
        _dersler = ["Tümü"] + sorted({it["subject"] for it in _ym_items})
        _sec = st.segmented_control("Ders", _dersler, default="Tümü", key="ym_filtre", label_visibility="collapsed") or "Tümü"
        _liste = [it for it in _ym_items if _sec == "Tümü" or it["subject"] == _sec]
        st.caption(f"{len(_liste)} eser sergileniyor")
        for i in range(0, len(_liste), 3):
            cols = st.columns(3)
            for col, it in zip(cols, _liste[i:i + 3]):
                with col:
                    kural = f'<details><summary>Kuralı göster</summary><p>{_e(it["rule"])}</p></details>' if it["rule"] else ""
                    st.markdown(f'<div class="ym-kart">{_ym_ust(it)}{_ym_satirlar(it)}{kural}</div>', unsafe_allow_html=True)
                    _var = it["key"] in _ym_benim
                    if st.button(f'{"✓ " if _var else ""}Ben de yaptım · {_ym_oy.get(it["key"], 0)}', key=f'ym_v_{it["key"]}',
                                 width="stretch", type="secondary"):
                        db.museum_toggle_vote(it["key"], USER["id"])
                        st.rerun()

    with _tabs[1]:
        st.markdown("Gönderdiğin yanlış seçilirse doğrusu ve kuralı yazılarak **ismin olmadan** müzede sergilenir. "
                    "Ayın en öğretici yanlışını gönderen küçük bir hediye kazanır.")
        _ug = str(USER.get("grade") or "").lower()
        _gi = next((i for i, g in enumerate(MUSEUM_GRADES) if g.split(" ")[0] and _ug.startswith(g.split(" ")[0])), 3)
        with st.form("ym_form", clear_on_submit=True):
            f1, f2 = st.columns(2)
            ym_sinif = f1.selectbox("Sınıf", MUSEUM_GRADES, index=_gi)
            ym_ders = f2.selectbox("Ders", MUSEUM_SUBJECTS)
            ym_yanlis = st.text_area("Yanlışın ne?", placeholder="Soruyu ve senin cevabını kısaca yaz. Örn: 3/4 + 1/4 = 4/8 yazdım.",
                                     max_chars=600)
            ym_not = st.text_input("Doğrusunu biliyorsan yaz (isteğe bağlı)", max_chars=400)
            ym_onay = st.checkbox("Velimin haberi var; yanlışım ismim olmadan sergilenebilir." if ROLE == "ogrenci"
                                  else "Bu yanlış isim olmadan sergilenebilir.")
            st.caption("Adını, okulunu ya da yüzünü gösteren bir bilgi yazma; müzede isim kullanılmaz.")
            if st.form_submit_button("Müzeye gönder", type="primary", icon=":material/send:"):
                if not ym_onay:
                    st.error("Göndermeden önce onay kutusunu işaretle.")
                else:
                    try:
                        db.museum_submit(USER["id"], ym_sinif, ym_ders, ym_yanlis, ym_not)
                        record_activity("Yanlış Müzesi", "Yanlış gönderildi")
                        st.success("Yanlışın müzeye ulaştı! Öğretmenlerimiz inceleyecek; durumunu Gönderilerim sekmesinden takip edebilirsin.")
                    except ValueError as exc:
                        st.error(str(exc))
                    except Exception as exc:
                        st.error(f"Gönderilemedi: {exc}")

    with _tabs[2]:
        try:
            _benim = db.museum_user_items(USER["id"])
        except Exception:
            _benim = []
        if not _benim:
            st.info("Henüz yanlış göndermedin. İlk yanlışını Yanlışını gönder sekmesinden gönderebilirsin.")
        _dz = {"bekliyor": "İnceleniyor", "sergide": "Müzede sergileniyor 🎉", "reddedildi": "Bu sefer seçilmedi"}
        for r in _benim:
            with st.container(border=True):
                st.markdown(f'<span class="ym-durum {_e(r["status"])}">{_dz.get(r["status"], r["status"])}</span> '
                            f'<small>{_e(r.get("subject") or "")} · {_e(r.get("grade") or "")} · {_e(str(r["created_at"])[:10])}</small>',
                            unsafe_allow_html=True)
                st.markdown(f"**Yanlışın:** {_e(r['wrong'])}")
                if r["status"] == "sergide" and r.get("correct"):
                    st.markdown(f"**Doğrusu:** {_e(r['correct'])}")
                    if r.get("rule"):
                        st.caption(f"Kural: {r['rule']}")

    if _ym_kurator:
        with _tabs[3]:
            st.caption("Gelen yanlışları incele, doğrusunu ve kuralını yaz, müzeye ekle. Haftanın eseri ana kartta görünür.")
            if not _ym_bekleyen:
                st.success("Bekleyen yanlış yok.")
            for r in _ym_bekleyen:
                rid = r["id"]
                with st.container(border=True):
                    st.markdown(f'**#{rid}** · {_e(r.get("grade") or "")} · {_e(r.get("subject") or "")} · {_e(str(r["created_at"])[:16])}')
                    if r.get("note"):
                        st.caption(f"Öğrencinin notu: {r['note']}")
                    k1, k2 = st.columns(2)
                    w_ = k1.text_area("Yanlış (sergide görünecek hali)", value=r["wrong"], key=f"ymk_w_{rid}", height=90)
                    c_ = k2.text_area("Doğrusu", value=r.get("note") or "", key=f"ymk_c_{rid}", height=90)
                    k3, k4, k5 = st.columns(3)
                    d_ = k3.selectbox("Ders", MUSEUM_SUBJECTS, key=f"ymk_d_{rid}",
                                      index=MUSEUM_SUBJECTS.index(r["subject"]) if r.get("subject") in MUSEUM_SUBJECTS else len(MUSEUM_SUBJECTS) - 1)
                    t_ = k4.text_input("Konu", key=f"ymk_t_{rid}")
                    g_ = k5.text_input("Sınıf", value=r.get("grade") or "", key=f"ymk_g_{rid}")
                    rule_ = st.text_input("Kural (kısa ve akılda kalıcı)", key=f"ymk_r_{rid}")
                    b1, b2, b3 = st.columns(3)
                    try:
                        if b1.button("Müzeye ekle", key=f"ymk_ok_{rid}", type="primary", width="stretch"):
                            db.museum_publish(rid, c_, rule_, t_, d_, g_, w_, featured=False)
                            st.rerun()
                        if b2.button("Haftanın eseri yap", key=f"ymk_ft_{rid}", width="stretch"):
                            db.museum_publish(rid, c_, rule_, t_, d_, g_, w_, featured=True)
                            st.rerun()
                    except ValueError as exc:
                        st.error(str(exc))
                    if b3.button("Reddet", key=f"ymk_no_{rid}", width="stretch"):
                        db.museum_set_status(rid, "reddedildi")
                        st.rerun()
            with st.expander("Sergideki öğrenci eserleri", icon=":material/museum:"):
                if not _ym_db:
                    st.caption("Henüz sergiye eklenmiş öğrenci eseri yok.")
                for r in reversed(_ym_db):
                    e1, e2, e3 = st.columns([3, 1, 1], vertical_alignment="center")
                    e1.markdown(f'{"⭐ " if r.get("featured") else ""}**#{r["id"]}** {_e(r["wrong"])} → {_e(r.get("correct") or "")}')
                    if not r.get("featured") and e2.button("Haftanın eseri", key=f"yms_ft_{r['id']}", width="stretch"):
                        db.museum_set_featured(r["id"])
                        st.rerun()
                    if e3.button("Kaldır", key=f"yms_rm_{r['id']}", width="stretch"):
                        db.museum_set_status(r["id"], "reddedildi")
                        st.rerun()
            with st.expander("Doğrudan eser ekle", icon=":material/add:"):
                with st.form("ym_direkt", clear_on_submit=True):
                    a1, a2, a3 = st.columns(3)
                    dd = a1.selectbox("Ders", MUSEUM_SUBJECTS, key="ymd_d")
                    dt = a2.text_input("Konu", key="ymd_t")
                    dg = a3.text_input("Sınıf", key="ymd_g", placeholder="Örn: 8. sınıf")
                    dw = st.text_input("Yanlış", key="ymd_w")
                    dc = st.text_input("Doğrusu", key="ymd_c")
                    dr = st.text_input("Kural", key="ymd_r")
                    if st.form_submit_button("Müzeye ekle", type="primary"):
                        try:
                            db.museum_add_direct(dg, dd, dt, dw, dc, dr)
                            st.rerun()
                        except ValueError as exc:
                            st.error(str(exc))

elif current_page == "Profilim & Rozetler":
    pf_l, pf_r = st.columns([1, 1], gap="large")
    with pf_l:
        with st.container(border=True, key="card_profile"):
            st.markdown(
                f'<h2 class="kp-section-title" style="font-size:1.3rem;">{html.escape(USER["name"])}</h2>'
                f'<p class="kp-section-sub">{html.escape(USER["email"])} · {role_label(USER)}</p>',
                unsafe_allow_html=True,
            )
            with st.expander("Ad soyadını düzenle", icon=":material/edit:"):
                with st.form("pf_name_form", border=False):
                    pf_name = st.text_input("Ad soyad", value=USER["name"], max_chars=80)
                    st.caption("Bu ad menüde, veli raporlarında ve öğretmenin listelerinde görünür.")
                    if st.form_submit_button("Adı kaydet", type="primary"):
                        try:
                            db.update_name(USER["id"], pf_name)
                            st.session_state["user"] = db.get_user(USER["id"])
                            record_activity("Profil", "Ad soyad güncellendi")
                            st.rerun()
                        except ValueError as exc:
                            st.error(str(exc))
            if ROLE == "ogrenci":
                cur_grade = USER.get("grade") if USER.get("grade") in GRADE_LEVELS_2027 else GRADE_LEVELS_2027[3]
                new_grade = st.selectbox("Sınıfın", GRADE_LEVELS_2027, index=GRADE_LEVELS_2027.index(cur_grade), key="pf_grade")
                new_goal = st.slider("Günlük soru hedefin", 5, 100, int(USER.get("daily_goal", 20)), step=5, key="pf_goal")
                if st.button("Kaydet", key="pf_save", type="primary"):
                    db.update_grade(USER["id"], new_grade)
                    db.set_daily_goal(USER["id"], new_goal)
                    st.success("Profilin güncellendi.")
                    st.rerun()
                st.markdown(
                    f'<div class="kp-banner kp-banner-hw" style="margin-top:0.8rem;">Veli bağlantı kodun: '
                    f'<span class="kp-code">{USER.get("link_code") or "—"}</span><br>'
                    f'<span style="font-size:0.82rem;">Velin bu kodla kendi hesabından ilerlemeni takip edebilir.</span></div>',
                    unsafe_allow_html=True,
                )
            elif ROLE == "veli":
                child = db.get_user(int(USER["parent_of"])) if USER.get("parent_of") else None
                st.markdown(f"Bağlı öğrenci: **{child['name'] if child else 'yok'}**")
                pv_code = st.text_input("Yeni bağlantı kodu", max_chars=6, key="pf_link_code")
                if st.button("Öğrenciyi bağla / değiştir", key="pf_link_btn"):
                    try:
                        db.link_parent(USER["id"], pv_code)
                        st.rerun()
                    except ValueError as exc:
                        st.error(str(exc))
            elif ROLE == "ogretmen":
                tprof = db.get_teacher_profile(USER["id"])
                t_org = st.text_input("Kurum / okul adı", value=tprof.get("org_name") or "",
                                      placeholder="Örn: Başarı Etüt Merkezi", key="pf_org")
                t_sig = st.text_input("Rapor imzası", value=tprof.get("signature") or USER["name"],
                                      placeholder="Örn: Ayşe Yılmaz – Matematik Öğretmeni", key="pf_sig")
                st.caption("Veli raporlarında ve basılı kitapçıklarda bu bilgiler kullanılır.")
                if st.button("Kaydet", key="pf_t_save", type="primary"):
                    db.save_teacher_profile(USER["id"], t_org, t_sig)
                    st.success("Kurum ve imza bilgileri kaydedildi.")
            plan_now = get_active_plan()
            exp = plan_now.get("expires_at")
            st.caption(
                f"Aktif paket: {plan_now['name']}"
                + (f" · bitiş {datetime.fromisoformat(exp).strftime('%d.%m.%Y')}" if exp else "")
            )
    with pf_r:
        target_id = USER["id"] if ROLE != "veli" else LIVE_STUDENT_ID
        if target_id and ROLE != "ogretmen":
            prog = user_progress(int(target_id))
            st.markdown(
                f"""
                <div class="kp-streak-hero">
                    <div class="kp-streak-num">{prog['streak']}</div>
                    <div>
                        <div class="kp-mod-title">günlük seri</div>
                        <div class="kp-mod-desc" style="min-height:0;">Toplam {_fmt(prog['total_solved'])} soru çözüldü.
                        Seriyi korumak için her gün en az bir deneme çöz.</div>
                    </div>
                </div>
                """,
                unsafe_allow_html=True,
            )
    with st.expander("Şifremi değiştir", icon=":material/lock:"):
        with st.form("pw_change", border=False, clear_on_submit=True):
            pw_old = st.text_input("Mevcut şifre", type="password")
            pw_new = st.text_input("Yeni şifre (en az 8 karakter)", type="password")
            pw_new2 = st.text_input("Yeni şifre (tekrar)", type="password")
            if st.form_submit_button("Değiştir", type="primary"):
                if pw_new != pw_new2:
                    st.error("Yeni şifreler aynı değil.")
                else:
                    try:
                        db.change_password(USER["id"], pw_old, pw_new)
                        st.success("Şifreniz değişti.")
                    except ValueError as exc:
                        st.error(str(exc))
    with st.expander("KVKK Aydınlatma Metni", icon=":material/policy:"):
        render_kvkk_text()
    with st.expander("Sözleşmeler ve politikalar", icon=":material/gavel:"):
        pf_doc = st.selectbox("Metin", list(LEGAL_DOCS.keys()), format_func=lambda k: LEGAL_DOCS[k][0], key="pf_legal")
        render_legal_doc(pf_doc)
    if ROLE == "ogretmen":
        render_teacher_badges(USER["id"])
    else:
        target_id = USER["id"] if ROLE != "veli" else LIVE_STUDENT_ID
        if target_id:
            earned_now = db.user_badges(int(target_id))
            st.markdown(
                f'<h2 class="kp-section-title" style="margin-top:1.5rem;">Rozetler '
                f'<span style="font-size:1rem;color:#64748B;">({len(earned_now)}/{len(gamify.BADGES)})</span></h2>',
                unsafe_allow_html=True,
            )
            render_badge_grid(earned_now)
