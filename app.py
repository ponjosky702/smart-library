"""Smart Library — колледж кітапханасын басқару жүйесі.

Іске қосу:            python app.py          (желіде, waitress сервері)
Әзірлеу режимі:       python app.py --dev    (тек осы компьютерде, debug)
"""
from __future__ import annotations

import logging
import os
import re
import secrets
import socket
import sqlite3
import sys
import threading
import time
import uuid
from datetime import date, datetime, timedelta
from io import BytesIO
from logging.handlers import RotatingFileHandler
from pathlib import Path
from urllib.parse import urlparse

import qrcode
from flask import (
    Flask, abort, flash, g, jsonify, redirect, render_template, request,
    send_file, send_from_directory, session, url_for,
)
from markupsafe import Markup, escape
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from werkzeug.security import check_password_hash, generate_password_hash

# ---------------------------------------------------------------------------
# Баптаулар / Настройки
# ---------------------------------------------------------------------------

BASE_DIR = Path(__file__).resolve().parent
DB_PATH = Path(os.environ.get("SMART_LIBRARY_DB", BASE_DIR / "smart_library.db"))
UPLOAD_FOLDER = BASE_DIR / "uploads" / "books"
BACKUP_DIR = BASE_DIR / "backups"
LOG_DIR = BASE_DIR / "logs"
for _folder in (UPLOAD_FOLDER, BACKUP_DIR, LOG_DIR):
    _folder.mkdir(parents=True, exist_ok=True)

DEFAULT_ADMIN_USERNAME = "admin"
DEFAULT_ADMIN_PASSWORD = os.environ.get("SMART_LIBRARY_ADMIN_PASSWORD", "Library2026!")

DEFAULT_LOAN_DAYS = 14          # әдепкі беру мерзімі
MAX_LOAN_DAYS = 90              # ең ұзақ беру мерзімі
EXTEND_DAYS = 7                 # «ұзарту» батырмасы қанша күн қосады
MAX_ACTIVE_LOANS = int(os.environ.get("SMART_LIBRARY_MAX_LOANS", 5))
PER_PAGE = 25
BACKUP_KEEP = 14                # неше күнгі резервтік көшірме сақталады
MAX_IMPORT_ROWS = 5000
# Excel-дегі тақырып жолдары кітап ретінде қосылмауы үшін
IMPORT_HEADER_WORDS = {"a", "№", "кітап атауы", "атауы", "кітаптың атауы", "название",
                       "название книги", "наименование", "title", "book title"}

READER_TYPES = ("Студент", "Оқытушы")
READER_STATUSES = ("active", "pending", "rejected", "blocked")
USERNAME_RE = re.compile(r"^[A-Za-z0-9_.-]{3,32}$")
PHONE_RE = re.compile(r"^[0-9+()\-\s]{5,20}$")

# ---------------------------------------------------------------------------
# Журнал / Логи
# ---------------------------------------------------------------------------

for _stream in (sys.stdout, sys.stderr):
    # Терминал болмаса (мысалы, файлға бағытталса) қазақ әріптері бұзылмасын
    try:
        if _stream is not None and not _stream.isatty():
            _stream.reconfigure(encoding="utf-8", errors="replace")
    except (AttributeError, ValueError):
        pass

log = logging.getLogger("smart_library")
if not log.handlers:
    log.setLevel(logging.INFO)
    _fmt = logging.Formatter("%(asctime)s [%(levelname)s] %(message)s")
    _file_handler = RotatingFileHandler(
        LOG_DIR / "app.log", maxBytes=1_000_000, backupCount=5, encoding="utf-8"
    )
    _file_handler.setFormatter(_fmt)
    log.addHandler(_file_handler)
    _console = logging.StreamHandler()
    _console.setFormatter(_fmt)
    log.addHandler(_console)


def load_secret_key() -> str:
    """Құпия кілтті ортадан немесе .secret_key файлынан алады (жоқ болса жасайды)."""
    env_key = os.environ.get("SMART_LIBRARY_SECRET_KEY")
    if env_key:
        return env_key
    key_file = BASE_DIR / ".secret_key"
    if key_file.exists():
        key = key_file.read_text(encoding="utf-8").strip()
        if key:
            return key
    key = secrets.token_hex(32)
    key_file.write_text(key, encoding="utf-8")
    return key


app = Flask(__name__)
app.config.update(
    SECRET_KEY=load_secret_key(),
    MAX_CONTENT_LENGTH=25 * 1024 * 1024,
    SESSION_COOKIE_HTTPONLY=True,
    SESSION_COOKIE_SAMESITE="Lax",
    PERMANENT_SESSION_LIFETIME=timedelta(hours=8),
)

# ---------------------------------------------------------------------------
# Тіл / Язык
# ---------------------------------------------------------------------------


def current_lang() -> str:
    lang = session.get("lang")
    return lang if lang in ("kk", "ru") else "kk"


def tr(kk: str, ru: str) -> str:
    """Қазақша немесе орысша мәтінді қайтарады."""
    return ru if current_lang() == "ru" else kk


READER_TYPE_LABELS = {
    "Студент": ("Студент", "Студент"),
    "Оқытушы": ("Оқытушы", "Преподаватель"),
}
STATUS_LABELS = {
    "active": ("Белсенді", "Активен"),
    "pending": ("Күтуде", "Ожидает"),
    "rejected": ("Қабылданбаған", "Отклонён"),
    "blocked": ("Бұғатталған", "Заблокирован"),
}
MONTHS = {
    "kk": ["Қаң", "Ақп", "Нау", "Сәу", "Мам", "Мау", "Шіл", "Там", "Қыр", "Қаз", "Қар", "Жел"],
    "ru": ["Янв", "Фев", "Мар", "Апр", "Май", "Июн", "Июл", "Авг", "Сен", "Окт", "Ноя", "Дек"],
}


def reader_type_label(value) -> str:
    kk, ru = READER_TYPE_LABELS.get(value or "Студент", (value, value))
    return tr(kk, ru)


def status_label(value) -> str:
    kk, ru = STATUS_LABELS.get(value or "pending", (value, value))
    return tr(kk, ru)


# ---------------------------------------------------------------------------
# Деректер базасы / База данных
# ---------------------------------------------------------------------------


def _ulower(value):
    """SQLite LIKE кириллицада регистрді ескереді — сондықтан Python lower()."""
    return value.lower() if isinstance(value, str) else value


def open_db() -> sqlite3.Connection:
    con = sqlite3.connect(DB_PATH, timeout=15)
    con.row_factory = sqlite3.Row
    con.execute("PRAGMA foreign_keys = ON")
    con.create_function("ulower", 1, _ulower, deterministic=True)
    return con


def db() -> sqlite3.Connection:
    if "db" not in g:
        g.db = open_db()
    return g.db


@app.teardown_appcontext
def close_db(_exc):
    con = g.pop("db", None)
    if con is not None:
        con.close()


def like(text: str) -> str:
    text = text.lower().replace("\\", "\\\\").replace("%", "\\%").replace("_", "\\_")
    return f"%{text}%"


def _columns(con, table):
    return {row[1] for row in con.execute(f"PRAGMA table_info({table})")}


def _add_column(con, table, column, declaration):
    if column not in _columns(con, table):
        con.execute(f"ALTER TABLE {table} ADD COLUMN {column} {declaration}")


def init_db():
    con = open_db()
    try:
        # DELETE режимі желілік дискілерде де (мысалы, PythonAnywhere) сенімді жұмыс істейді
        con.execute("PRAGMA journal_mode = DELETE")
        con.executescript("""
        CREATE TABLE IF NOT EXISTS books(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            title TEXT NOT NULL,
            author TEXT,
            category TEXT,
            year INTEGER,
            quantity INTEGER NOT NULL DEFAULT 1,
            created_at TEXT DEFAULT CURRENT_TIMESTAMP
        );
        CREATE TABLE IF NOT EXISTS readers(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL,
            group_name TEXT,
            phone TEXT,
            created_at TEXT DEFAULT CURRENT_TIMESTAMP
        );
        CREATE TABLE IF NOT EXISTS loans(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            book_id INTEGER NOT NULL REFERENCES books(id),
            reader_id INTEGER NOT NULL REFERENCES readers(id),
            issued_on TEXT NOT NULL,
            due_date TEXT NOT NULL,
            returned_on TEXT
        );
        CREATE TABLE IF NOT EXISTS book_reviews(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            book_id INTEGER NOT NULL REFERENCES books(id),
            reader_id INTEGER NOT NULL REFERENCES readers(id),
            rating INTEGER NOT NULL CHECK(rating BETWEEN 1 AND 5),
            comment TEXT,
            created_at TEXT DEFAULT CURRENT_TIMESTAMP,
            UNIQUE(book_id, reader_id)
        );
        CREATE TABLE IF NOT EXISTS admins(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            username TEXT UNIQUE NOT NULL,
            password_hash TEXT NOT NULL,
            last_login TEXT
        );
        """)
        # Ескі базаларға жетіспейтін бағандарды қосу (деректер сақталады)
        _add_column(con, "readers", "reader_type", "TEXT DEFAULT 'Студент'")
        _add_column(con, "readers", "username", "TEXT")
        _add_column(con, "readers", "password_hash", "TEXT")
        _add_column(con, "readers", "account_status", "TEXT DEFAULT 'pending'")
        _add_column(con, "books", "pdf_file", "TEXT")
        _add_column(con, "books", "is_textbook", "INTEGER DEFAULT 0")
        _add_column(con, "admins", "last_login", "TEXT")
        _add_column(con, "admins", "password_changed", "INTEGER DEFAULT 0")

        con.executescript("""
        CREATE INDEX IF NOT EXISTS idx_loans_book ON loans(book_id, returned_on);
        CREATE INDEX IF NOT EXISTS idx_loans_reader ON loans(reader_id, returned_on);
        CREATE INDEX IF NOT EXISTS idx_reviews_book ON book_reviews(book_id);
        """)
        try:
            con.execute(
                "CREATE UNIQUE INDEX IF NOT EXISTS idx_readers_username ON readers(username)"
            )
        except sqlite3.IntegrityError:
            log.warning("readers.username бағанында қайталанатын логиндер бар")

        if not con.execute("SELECT 1 FROM admins LIMIT 1").fetchone():
            con.execute(
                "INSERT INTO admins(username, password_hash, password_changed) VALUES(?,?,0)",
                (DEFAULT_ADMIN_USERNAME, generate_password_hash(DEFAULT_ADMIN_PASSWORD)),
            )
            log.info("Әдепкі әкімші аккаунты құрылды: %s", DEFAULT_ADMIN_USERNAME)
        con.commit()
    finally:
        con.close()


# ---------------------------------------------------------------------------
# Резервтік көшірме / Резервное копирование
# ---------------------------------------------------------------------------

_backup_lock = threading.Lock()
_last_backup_day = None


def backup_database(target: Path):
    src = open_db()
    dst = sqlite3.connect(target)
    try:
        src.backup(dst)
    finally:
        dst.close()
        src.close()


def maybe_daily_backup():
    """Күніне бір рет базаның көшірмесін backups/ бумасына сақтайды."""
    global _last_backup_day
    today = date.today()
    if _last_backup_day == today:
        return
    with _backup_lock:
        if _last_backup_day == today:
            return
        try:
            target = BACKUP_DIR / f"smart_library_{today:%Y-%m-%d}.db"
            if not target.exists():
                backup_database(target)
                log.info("Күнделікті резервтік көшірме: %s", target.name)
            daily = sorted(BACKUP_DIR.glob("smart_library_????-??-??.db"))
            for old in daily[:-BACKUP_KEEP]:
                old.unlink(missing_ok=True)
        except Exception:  # көшірме жасалмаса да сайт жұмыс істей береді
            log.exception("Резервтік көшірме жасалмады")
        _last_backup_day = today


# ---------------------------------------------------------------------------
# Кіру, рөлдер, CSRF / Авторизация, роли, CSRF
# ---------------------------------------------------------------------------

PUBLIC = "public"


def roles(*allowed):
    """Бетке кімнің кіре алатынын белгілейді: PUBLIC, "admin", "reader"."""
    def decorator(view):
        view.allowed_roles = set(allowed)
        return view
    return decorator


def start_session(role: str, user_id: int):
    lang = session.get("lang")
    session.clear()
    session.permanent = True
    session["role"] = role
    session["user_id"] = user_id
    if lang:
        session["lang"] = lang


def end_session():
    lang = session.get("lang")
    session.clear()
    if lang:
        session["lang"] = lang


def csrf_token() -> str:
    if "_csrf" not in session:
        session["_csrf"] = secrets.token_urlsafe(32)
    return session["_csrf"]


def csrf_field():
    return Markup(f'<input type="hidden" name="csrf_token" value="{csrf_token()}">')


def safe_next(target):
    if target and target.startswith("/") and not target.startswith("//") and "\\" not in target:
        return target
    return None


def safe_referrer():
    ref = request.referrer
    if not ref:
        return None
    parsed = urlparse(ref)
    if parsed.netloc and parsed.netloc != request.host:
        return None
    path = parsed.path or "/"
    return path + (f"?{parsed.query}" if parsed.query else "")


def back(default_endpoint: str, **kwargs):
    return redirect(safe_referrer() or url_for(default_endpoint, **kwargs))


class LoginLimiter:
    """10 минут ішінде 5 сәтсіз әрекеттен кейін уақытша бұғаттау."""

    def __init__(self, max_attempts=5, window=600):
        self.max_attempts = max_attempts
        self.window = window
        self.failures: dict[tuple, list[float]] = {}
        self.lock = threading.Lock()

    def key(self, kind, username):
        return kind, request.remote_addr, (username or "").lower()

    def _recent(self, key):
        now = time.time()
        items = [t for t in self.failures.get(key, []) if now - t < self.window]
        self.failures[key] = items
        return items

    def wait_seconds(self, key) -> int:
        with self.lock:
            items = self._recent(key)
            if len(items) >= self.max_attempts:
                return int(self.window - (time.time() - items[0])) + 1
            return 0

    def fail(self, key):
        with self.lock:
            self._recent(key).append(time.time())

    def reset(self, key):
        with self.lock:
            self.failures.pop(key, None)


limiter = LoginLimiter()


@app.before_request
def guard():
    maybe_daily_backup()

    # Ағымдағы пайдаланушыны жүктеу
    g.user, g.role = None, None
    role, user_id = session.get("role"), session.get("user_id")
    if role == "admin":
        g.user = db().execute("SELECT * FROM admins WHERE id = ?", (user_id,)).fetchone()
    elif role == "reader":
        reader = db().execute("SELECT * FROM readers WHERE id = ?", (user_id,)).fetchone()
        if reader and reader["account_status"] == "active":
            g.user = reader
    if g.user is not None:
        g.role = role
    elif role:
        end_session()

    # CSRF қорғанысы
    if request.method == "POST":
        sent = request.form.get("csrf_token") or request.headers.get("X-CSRF-Token", "")
        expected = session.get("_csrf", "")
        if not expected or not sent or not secrets.compare_digest(sent, expected):
            log.warning("CSRF тексерісі өтпеді: %s %s", request.remote_addr, request.path)
            flash(tr("Бет ескірген. Әрекетті қайталаңыз.",
                     "Страница устарела. Повторите действие."), "error")
            return back("index")

    endpoint = request.endpoint
    if endpoint is None or endpoint == "static":
        return None
    view = app.view_functions.get(endpoint)
    allowed = getattr(view, "allowed_roles", None)
    if allowed is None:
        abort(403)
    if PUBLIC in allowed or g.role in allowed:
        return None
    if g.role is None:
        flash(tr("Алдымен жүйеге кіріңіз.", "Сначала войдите в систему."), "info")
        target = "login" if "admin" in allowed and "reader" not in allowed else "reader_login"
        nxt = request.full_path.rstrip("?") if request.method == "GET" else None
        return redirect(url_for(target, next=nxt))
    abort(403)


@app.after_request
def security_headers(response):
    response.headers.setdefault("X-Content-Type-Options", "nosniff")
    response.headers.setdefault("X-Frame-Options", "SAMEORIGIN")
    response.headers.setdefault("Referrer-Policy", "same-origin")
    return response


@app.context_processor
def inject_globals():
    pending = 0
    if g.get("role") == "admin":
        pending = db().execute(
            "SELECT COUNT(*) FROM readers WHERE account_status = 'pending'"
        ).fetchone()[0]
    return {
        "tr": tr,
        "lang": current_lang(),
        "csrf_token": csrf_token,
        "csrf_field": csrf_field,
        "current_user": g.get("user"),
        "current_role": g.get("role"),
        "pending_count": pending,
        "today": date.today(),
        "reader_type_label": reader_type_label,
        "status_label": status_label,
        "READER_TYPES": READER_TYPES,
        "READER_STATUSES": READER_STATUSES,
        "MAX_LOAN_DAYS": MAX_LOAN_DAYS,
    }


@app.template_filter("fdate")
def format_date(value):
    if not value:
        return "—"
    text = str(value)
    try:
        return datetime.strptime(text[:10], "%Y-%m-%d").strftime("%d.%m.%Y")
    except ValueError:
        return text


# ---------------------------------------------------------------------------
# Көмекші функциялар / Вспомогательные функции
# ---------------------------------------------------------------------------


def parse_int(value, default=None, minimum=None, maximum=None):
    try:
        number = int(str(value).strip())
    except (TypeError, ValueError):
        return default
    if minimum is not None and number < minimum:
        return default
    if maximum is not None and number > maximum:
        return default
    return number


def parse_date(value):
    try:
        return date.fromisoformat(str(value).strip())
    except (TypeError, ValueError):
        return None


def paginate(total: int, page: int, per_page: int = PER_PAGE):
    pages = max(1, (total + per_page - 1) // per_page)
    page = min(max(1, page), pages)
    return {"page": page, "pages": pages, "total": total,
            "offset": (page - 1) * per_page, "limit": per_page}


BOOK_COLUMNS = """
    b.*,
    (SELECT COUNT(*) FROM loans l WHERE l.book_id = b.id AND l.returned_on IS NULL) AS on_loan,
    (SELECT ROUND(AVG(r.rating), 1) FROM book_reviews r WHERE r.book_id = b.id) AS avg_rating,
    (SELECT COUNT(*) FROM book_reviews r WHERE r.book_id = b.id) AS review_count
"""


def book_filters(q: str, category: str = ""):
    clauses, params = [], []
    if q:
        clauses.append("(ulower(b.title) LIKE ? ESCAPE '\\' OR ulower(b.author) LIKE ? ESCAPE '\\'"
                       " OR ulower(b.category) LIKE ? ESCAPE '\\')")
        params += [like(q)] * 3
    if category:
        clauses.append("b.category = ?")
        params.append(category)
    where = ("WHERE " + " AND ".join(clauses)) if clauses else ""
    return where, params


def get_book(book_id):
    book = db().execute(f"SELECT {BOOK_COLUMNS} FROM books b WHERE b.id = ?", (book_id,)).fetchone()
    if not book:
        abort(404)
    return book


def get_reader(reader_id):
    reader = db().execute("SELECT * FROM readers WHERE id = ?", (reader_id,)).fetchone()
    if not reader:
        abort(404)
    return reader


def categories_list():
    return [r[0] for r in db().execute(
        "SELECT DISTINCT category FROM books WHERE category IS NOT NULL AND category != '' "
        "ORDER BY category"
    )]


def read_book_form(form, min_quantity=1):
    errors = []
    title = form.get("title", "").strip()
    author = form.get("author", "").strip()
    category = form.get("category", "").strip()
    year_raw = form.get("year", "").strip()
    quantity = parse_int(form.get("quantity", "1"), None, 1, 10000)

    if not title:
        errors.append(tr("Кітап атауын енгізіңіз.", "Введите название книги."))
    elif len(title) > 300:
        errors.append(tr("Кітап атауы тым ұзын.", "Название книги слишком длинное."))
    if len(author) > 200 or len(category) > 100:
        errors.append(tr("Автор немесе санат тым ұзын.", "Автор или категория слишком длинные."))
    year = None
    if year_raw:
        year = parse_int(year_raw, None, 1000, date.today().year + 1)
        if year is None:
            errors.append(tr("Шыққан жылы дұрыс емес.", "Неверный год издания."))
    if quantity is None:
        errors.append(tr("Дана саны 1-ден 10000-ға дейін болуы керек.",
                         "Количество должно быть от 1 до 10000."))
    elif quantity < min_quantity:
        errors.append(tr(f"Дана саны {min_quantity}-ден кем болмауы керек: сонша кітап қазір оқырмандарда.",
                         f"Количество не может быть меньше {min_quantity}: столько книг сейчас у читателей."))
    data = {"title": title, "author": author, "category": category,
            "year": year, "quantity": quantity,
            "is_textbook": 1 if form.get("is_textbook") else 0}
    return data, errors


def read_reader_form(form, *, require_password: bool, reader_id=None):
    errors = []
    data = {
        "name": form.get("name", "").strip(),
        "reader_type": form.get("reader_type", "Студент"),
        "group_name": form.get("group_name", "").strip(),
        "phone": form.get("phone", "").strip(),
        "username": form.get("username", "").strip(),
    }
    password = form.get("password", "")
    confirm = form.get("password_confirm")

    if not data["name"] or len(data["name"]) > 150:
        errors.append(tr("Аты-жөнін енгізіңіз (150 таңбаға дейін).",
                         "Введите ФИО (до 150 символов)."))
    if data["reader_type"] not in READER_TYPES:
        data["reader_type"] = "Студент"
    if len(data["group_name"]) > 100:
        errors.append(tr("Топ / бөлім атауы тым ұзын.", "Название группы / отдела слишком длинное."))
    if data["phone"] and not PHONE_RE.match(data["phone"]):
        errors.append(tr("Телефон нөмірі дұрыс емес.", "Неверный номер телефона."))
    if not USERNAME_RE.match(data["username"]):
        errors.append(tr("Логин 3–32 таңба: латын әріптері, сандар, «.», «_», «-».",
                         "Логин 3–32 символа: латинские буквы, цифры, «.», «_», «-»."))
    else:
        exists = db().execute(
            "SELECT id FROM readers WHERE ulower(username) = ? AND id != ?",
            (data["username"].lower(), reader_id or 0),
        ).fetchone()
        if exists:
            errors.append(tr("Бұл логин бос емес, басқасын таңдаңыз.",
                             "Этот логин уже занят, выберите другой."))
    if require_password or password:
        if len(password) < 8 or len(password) > 128:
            errors.append(tr("Құпиясөз кемінде 8 таңбадан тұруы керек.",
                             "Пароль должен содержать не менее 8 символов."))
        elif confirm is not None and confirm != password:
            errors.append(tr("Құпиясөздер сәйкес келмейді.", "Пароли не совпадают."))
    return data, password, errors


def flash_errors(errors):
    for error in errors:
        flash(error, "error")


def top_readers(limit=10):
    return db().execute("""
        SELECT readers.id, readers.name, readers.group_name, COUNT(*) AS times
        FROM loans JOIN readers ON readers.id = loans.reader_id
        JOIN books ON books.id = loans.book_id
        WHERE COALESCE(books.is_textbook, 0) = 0  -- lesson textbooks do not count
        GROUP BY readers.id
        ORDER BY times DESC, readers.name COLLATE NOCASE
        LIMIT ?
    """, (limit,)).fetchall()


# ---------------------------------------------------------------------------
# Жалпы беттер / Общие страницы
# ---------------------------------------------------------------------------


@app.route("/")
@roles(PUBLIC)
def index():
    if g.role == "admin":
        return redirect(url_for("dashboard"))
    if g.role == "reader":
        return redirect(url_for("home"))
    return redirect(url_for("welcome"))


def _public_stats():
    return db().execute("""
        SELECT (SELECT COUNT(*) FROM books) AS titles,
               (SELECT COALESCE(SUM(quantity), 0) FROM books) AS copies,
               (SELECT COUNT(*) FROM books WHERE pdf_file IS NOT NULL) AS ebooks
    """).fetchone()


@app.route("/welcome")
@roles(PUBLIC)
def welcome():
    return render_template("welcome.html", stats=_public_stats(), year=date.today().year)


@app.route("/home")
@roles("admin", "reader")
def home():
    return render_template("home.html", stats=_public_stats(), top_readers=top_readers())


@app.route("/language/<lang>")
@roles(PUBLIC)
def language(lang):
    if lang in ("kk", "ru"):
        session["lang"] = lang
    return back("index")


@app.route("/login", methods=["GET", "POST"])
@roles(PUBLIC)
def login():
    if g.role == "admin":
        return redirect(url_for("dashboard"))
    error = None
    if request.method == "POST":
        username = request.form.get("username", "").strip()
        password = request.form.get("password", "")
        key = limiter.key("admin", username)
        wait = limiter.wait_seconds(key)
        if wait:
            minutes = max(1, wait // 60)
            error = tr(f"Тым көп сәтсіз әрекет. {minutes} минуттан кейін қайталаңыз.",
                       f"Слишком много неудачных попыток. Повторите через {minutes} мин.")
        else:
            admin = db().execute("SELECT * FROM admins WHERE username = ?", (username,)).fetchone()
            if admin and check_password_hash(admin["password_hash"], password):
                limiter.reset(key)
                start_session("admin", admin["id"])
                db().execute("UPDATE admins SET last_login = ? WHERE id = ?",
                             (datetime.now().strftime("%d.%m.%Y %H:%M"), admin["id"]))
                db().commit()
                log.info("Әкімші кірді: %s (%s)", username, request.remote_addr)
                return redirect(safe_next(request.args.get("next")) or url_for("dashboard"))
            limiter.fail(key)
            log.warning("Әкімші ретінде сәтсіз кіру: %s (%s)", username, request.remote_addr)
            error = tr("Логин немесе құпиясөз қате.", "Неверный логин или пароль.")
    return render_template("login.html", error=error)


@app.route("/reader_login", methods=["GET", "POST"])
@roles(PUBLIC)
def reader_login():
    if g.role == "reader":
        return redirect(url_for("reader_cabinet"))
    error = None
    if request.method == "POST":
        username = request.form.get("username", "").strip()
        password = request.form.get("password", "")
        key = limiter.key("reader", username)
        wait = limiter.wait_seconds(key)
        if wait:
            minutes = max(1, wait // 60)
            error = tr(f"Тым көп сәтсіз әрекет. {minutes} минуттан кейін қайталаңыз.",
                       f"Слишком много неудачных попыток. Повторите через {minutes} мин.")
        else:
            reader = db().execute("SELECT * FROM readers WHERE ulower(username) = ?",
                                  (username.lower(),)).fetchone()
            if reader and reader["password_hash"] and check_password_hash(reader["password_hash"], password):
                limiter.reset(key)
                status = reader["account_status"]
                if status == "pending":
                    error = tr("Аккаунтыңызды кітапханашы әлі мақұлдаған жоқ.",
                               "Ваш аккаунт ещё не подтверждён библиотекарем.")
                elif status == "rejected":
                    error = tr("Тіркелу өтініміңіз қабылданбады. Кітапханаға хабарласыңыз.",
                               "Ваша заявка отклонена. Обратитесь в библиотеку.")
                elif status == "blocked":
                    error = tr("Аккаунтыңыз бұғатталған. Кітапханаға хабарласыңыз.",
                               "Ваш аккаунт заблокирован. Обратитесь в библиотеку.")
                else:
                    start_session("reader", reader["id"])
                    log.info("Оқырман кірді: %s", reader["username"])
                    return redirect(safe_next(request.args.get("next")) or url_for("home"))
            else:
                limiter.fail(key)
                error = tr("Логин немесе құпиясөз қате.", "Неверный логин или пароль.")
    return render_template("reader_login.html", error=error)


@app.route("/reader_register", methods=["GET", "POST"])
@roles(PUBLIC)
def reader_register():
    if request.method == "POST":
        data, password, errors = read_reader_form(request.form, require_password=True)
        if errors:
            return render_template("reader_register.html", errors=errors, form=data)
        db().execute("""
            INSERT INTO readers(name, reader_type, group_name, phone, username,
                                password_hash, account_status)
            VALUES (?, ?, ?, ?, ?, ?, 'pending')
        """, (data["name"], data["reader_type"], data["group_name"], data["phone"],
              data["username"], generate_password_hash(password)))
        db().commit()
        log.info("Жаңа тіркелу өтінімі: %s", data["username"])
        return render_template("reader_register.html", success=True, form={})
    return render_template("reader_register.html", form={})


@app.route("/logout")
@roles(PUBLIC)
def logout():
    was_reader = g.role == "reader"
    end_session()
    flash(tr("Сіз жүйеден шықтыңыз.", "Вы вышли из системы."), "info")
    return redirect(url_for("reader_login" if was_reader else "welcome"))


# ---------------------------------------------------------------------------
# Әкімші: басты бет / Админ: главная
# ---------------------------------------------------------------------------


def last_months(count=6):
    today = date.today()
    result = []
    for i in range(count - 1, -1, -1):
        month, year = today.month - i, today.year
        while month <= 0:
            month += 12
            year -= 1
        result.append(f"{year:04d}-{month:02d}")
    return result


def return_alerts():
    today = date.today()
    rows = db().execute("""
        SELECT loans.id, loans.due_date, books.title, readers.name, readers.phone,
               readers.group_name
        FROM loans
        JOIN books ON books.id = loans.book_id
        JOIN readers ON readers.id = loans.reader_id
        WHERE loans.returned_on IS NULL AND loans.due_date <= ?
        ORDER BY loans.due_date
    """, ((today + timedelta(days=3)).isoformat(),)).fetchall()
    alerts = []
    for row in rows:
        due = parse_date(row["due_date"])
        if not due:
            continue
        days = (due - today).days
        if days < 0:
            kind = "overdue"
            message = tr(f"Мерзімі {-days} күнге өтті", f"Просрочено на {-days} дн.")
        elif days == 0:
            kind = "today"
            message = tr("Бүгін қайтарылуы керек", "Нужно вернуть сегодня")
        else:
            kind = "soon"
            message = tr(f"Қайтаруға {days} күн қалды", f"До возврата {days} дн.")
        alerts.append({**dict(row), "kind": kind, "message": message})
    return alerts


def _dashboard_stats():
    con = db()
    today = date.today().isoformat()
    return con.execute("""
        SELECT
          (SELECT COUNT(*) FROM books) AS titles,
          (SELECT COALESCE(SUM(quantity), 0) FROM books) AS copies,
          (SELECT COUNT(*) FROM readers WHERE account_status = 'active') AS readers,
          (SELECT COUNT(*) FROM loans WHERE returned_on IS NULL) AS loaned,
          (SELECT COUNT(*) FROM loans WHERE returned_on IS NULL AND due_date < ?) AS overdue,
          (SELECT COUNT(*) FROM readers WHERE account_status = 'active'
                AND COALESCE(reader_type, 'Студент') = 'Студент') AS students,
          (SELECT COUNT(*) FROM readers WHERE account_status = 'active'
                AND reader_type = 'Оқытушы') AS teachers,
          (SELECT COALESCE(SUM(MAX(b.quantity - (SELECT COUNT(*) FROM loans l
                WHERE l.book_id = b.id AND l.returned_on IS NULL), 0)), 0)
           FROM books b) AS available
    """, (today,)).fetchone()


def _monthly_chart():
    con = db()
    months = last_months(6)
    issued = dict(con.execute("""
        SELECT strftime('%Y-%m', issued_on), COUNT(*) FROM loans
        WHERE issued_on >= ? GROUP BY 1
    """, (months[0] + "-01",)).fetchall())
    returned = dict(con.execute("""
        SELECT strftime('%Y-%m', returned_on), COUNT(*) FROM loans
        WHERE returned_on >= ? GROUP BY 1
    """, (months[0] + "-01",)).fetchall())
    names = MONTHS[current_lang()]
    monthly = [{
        "label": f"{names[int(m[5:]) - 1]} {m[2:4]}",
        "issued": issued.get(m, 0),
        "returned": returned.get(m, 0),
    } for m in months]
    chart_max = max([1] + [x["issued"] for x in monthly] + [x["returned"] for x in monthly])
    return monthly, chart_max


@app.route("/dashboard")
@roles("admin")
def dashboard():
    return render_template("dashboard.html", stats=_dashboard_stats(),
                           alerts_count=len(return_alerts()))


@app.route("/dashboard/alerts")
@roles("admin")
def dashboard_alerts():
    alerts = return_alerts()
    return render_template("dashboard_alerts.html", alerts=alerts, alerts_count=len(alerts))


@app.route("/dashboard/stats")
@roles("admin")
def dashboard_stats():
    monthly, chart_max = _monthly_chart()
    top_books = db().execute("""
        SELECT books.id, books.title, books.author, COUNT(*) AS times
        FROM loans JOIN books ON books.id = loans.book_id
        GROUP BY books.id ORDER BY times DESC, books.title LIMIT 5
    """).fetchall()
    return render_template("dashboard_stats.html", stats=_dashboard_stats(),
                           monthly=monthly, chart_max=chart_max, top_books=top_books,
                           alerts_count=len(return_alerts()))


@app.route("/dashboard/activity")
@roles("admin")
def dashboard_activity():
    recent = db().execute("""
        SELECT loans.*, books.title, readers.name
        FROM loans
        JOIN books ON books.id = loans.book_id
        JOIN readers ON readers.id = loans.reader_id
        ORDER BY loans.id DESC LIMIT 30
    """).fetchall()
    return render_template("dashboard_activity.html", recent=recent,
                           alerts_count=len(return_alerts()))


@app.route("/dashboard/top")
@roles("admin")
def dashboard_top():
    return render_template("dashboard_top.html", top_readers=top_readers(),
                           alerts_count=len(return_alerts()))


# ---------------------------------------------------------------------------
# Кітаптар / Книги
# ---------------------------------------------------------------------------


@app.route("/books", methods=["GET", "POST"])
@roles("admin")
def books():
    con = db()
    if request.method == "POST":
        data, errors = read_book_form(request.form)
        if errors:
            flash_errors(errors)
        else:
            con.execute(
                "INSERT INTO books(title, author, category, year, quantity, is_textbook) VALUES(?,?,?,?,?,?)",
                (data["title"], data["author"], data["category"], data["year"], data["quantity"],
                 data["is_textbook"]),
            )
            con.commit()
            log.info("Кітап қосылды: %s", data["title"])
            flash(tr(f"«{data['title']}» кітабы қорға қосылды.",
                     f"Книга «{data['title']}» добавлена в фонд."), "success")
        return redirect(url_for("books"))

    q = request.args.get("q", "").strip()[:100]
    category = request.args.get("category", "").strip()
    where, params = book_filters(q, category)
    total = con.execute(f"SELECT COUNT(*) FROM books b {where}", params).fetchone()[0]
    pg = paginate(total, parse_int(request.args.get("page"), 1, 1))
    rows = con.execute(
        f"SELECT {BOOK_COLUMNS} FROM books b {where} ORDER BY b.title COLLATE NOCASE LIMIT ? OFFSET ?",
        params + [pg["limit"], pg["offset"]],
    ).fetchall()
    return render_template("books.html", books=rows, q=q, category=category,
                           categories=categories_list(), pg=pg)


@app.route("/books/<int:book_id>/edit", methods=["GET", "POST"])
@roles("admin")
def edit_book(book_id):
    book = get_book(book_id)
    if request.method == "POST":
        data, errors = read_book_form(request.form, min_quantity=max(1, book["on_loan"]))
        if errors:
            flash_errors(errors)
            return render_template("book_edit.html", book={**dict(book), **data},
                                   categories=categories_list())
        db().execute("""
            UPDATE books SET title = ?, author = ?, category = ?, year = ?, quantity = ?, is_textbook = ?
            WHERE id = ?
        """, (data["title"], data["author"], data["category"], data["year"],
              data["quantity"], data["is_textbook"], book_id))
        db().commit()
        log.info("Кітап өзгертілді: #%s %s", book_id, data["title"])
        flash(tr("Кітап туралы мәлімет сақталды.", "Данные книги сохранены."), "success")
        return redirect(url_for("books"))
    return render_template("book_edit.html", book=book, categories=categories_list())


@app.post("/books/<int:book_id>/delete")
@roles("admin")
def delete_book(book_id):
    book = get_book(book_id)
    if book["on_loan"]:
        flash(tr("Кітаптың берілген даналары бар. Алдымен оларды қайтарыңыз.",
                 "Часть экземпляров выдана читателям. Сначала примите их обратно."), "error")
        return redirect(url_for("books"))
    con = db()
    con.execute("DELETE FROM book_reviews WHERE book_id = ?", (book_id,))
    con.execute("DELETE FROM loans WHERE book_id = ?", (book_id,))
    con.execute("DELETE FROM books WHERE id = ?", (book_id,))
    con.commit()
    if book["pdf_file"]:
        (UPLOAD_FOLDER / book["pdf_file"]).unlink(missing_ok=True)
    log.info("Кітап жойылды: #%s %s", book_id, book["title"])
    flash(tr(f"«{book['title']}» кітабы жойылды.", f"Книга «{book['title']}» удалена."), "success")
    return redirect(url_for("books"))


@app.post("/books/<int:book_id>/upload_pdf")
@roles("admin")
def upload_book_pdf(book_id):
    book = get_book(book_id)
    file = request.files.get("pdf_file")
    if not file or not file.filename:
        flash(tr("PDF файл таңдалмады.", "PDF-файл не выбран."), "error")
        return back("books")
    if not file.filename.lower().endswith(".pdf") or file.stream.read(5) != b"%PDF-":
        flash(tr("Таңдалған файл PDF құжаты емес.", "Выбранный файл не является PDF-документом."), "error")
        return back("books")
    file.stream.seek(0)
    filename = f"book_{book_id}_{uuid.uuid4().hex}.pdf"
    file.save(UPLOAD_FOLDER / filename)
    db().execute("UPDATE books SET pdf_file = ? WHERE id = ?", (filename, book_id))
    db().commit()
    if book["pdf_file"]:
        (UPLOAD_FOLDER / book["pdf_file"]).unlink(missing_ok=True)
    log.info("PDF жүктелді: #%s", book_id)
    flash(tr("PDF файл сәтті тіркелді.", "PDF-файл успешно загружен."), "success")
    return back("books")


@app.post("/books/<int:book_id>/delete_pdf")
@roles("admin")
def delete_book_pdf(book_id):
    book = get_book(book_id)
    if book["pdf_file"]:
        db().execute("UPDATE books SET pdf_file = NULL WHERE id = ?", (book_id,))
        db().commit()
        (UPLOAD_FOLDER / book["pdf_file"]).unlink(missing_ok=True)
        flash(tr("PDF файл жойылды.", "PDF-файл удалён."), "success")
    return back("books")


def _send_book_pdf(book_id, as_attachment):
    book = get_book(book_id)
    if not book["pdf_file"] or not (UPLOAD_FOLDER / book["pdf_file"]).exists():
        abort(404)
    safe_title = re.sub(r'[\\/:*?"<>|]+', " ", book["title"]).strip()[:80] or "book"
    return send_from_directory(UPLOAD_FOLDER, book["pdf_file"], mimetype="application/pdf",
                               as_attachment=as_attachment, download_name=f"{safe_title}.pdf")


@app.route("/books/<int:book_id>/pdf")
@roles("admin", "reader")
def view_book_pdf(book_id):
    return _send_book_pdf(book_id, as_attachment=False)


@app.route("/books/<int:book_id>/download_pdf")
@roles("admin", "reader")
def download_book_pdf(book_id):
    return _send_book_pdf(book_id, as_attachment=True)


@app.get("/books/<int:book_id>/qr")
@roles("admin")
def book_qr(book_id):
    """Кітапқа жапсыруға арналған QR-жапсырма (астында атауы жазылған)."""
    book = get_book(book_id)
    qr = qrcode.QRCode(border=2, box_size=10)
    qr.add_data(f"SMARTLIBRARY:BOOK:{book['id']}")
    qr.make(fit=True)
    image = qr.make_image(fill_color="black", back_color="white").get_image().convert("RGB")
    try:
        from PIL import Image, ImageDraw, ImageFont
        font_path = find_font()
        if font_path:
            font = ImageFont.truetype(str(font_path), 22)
            caption = f"#{book['id']}  {book['title']}"
            if len(caption) > 34:
                caption = caption[:33] + "…"
            label = Image.new("RGB", (image.width, image.height + 44), "white")
            label.paste(image, (0, 0))
            draw = ImageDraw.Draw(label)
            text_w = draw.textlength(caption, font=font)
            draw.text(((label.width - text_w) / 2, image.height + 6), caption, fill="black", font=font)
            image = label
    except Exception:
        log.exception("QR жапсырмасына мәтін қосылмады")
    output = BytesIO()
    image.save(output, format="PNG")
    output.seek(0)
    return send_file(output, mimetype="image/png",
                     download_name=f"smart-library-book-{book_id}-qr.png")


@app.post("/books/import")
@roles("admin")
def import_books():
    file = request.files.get("excel_file")
    if not file or not file.filename:
        flash(tr("Excel файлын таңдаңыз.", "Выберите Excel-файл."), "error")
        return redirect(url_for("books"))
    if not file.filename.lower().endswith(".xlsx"):
        flash(tr("Тек .xlsx форматындағы файлды жүктеңіз.", "Загрузите файл в формате .xlsx."), "error")
        return redirect(url_for("books"))

    added = skipped = 0
    try:
        workbook = load_workbook(file.stream, read_only=True, data_only=True)
        sheet = workbook.active
        con = db()
        existing = {(r[0], r[1]) for r in con.execute(
            "SELECT ulower(TRIM(title)), ulower(TRIM(COALESCE(author, ''))) FROM books")}
        for index, row in enumerate(sheet.iter_rows(min_row=1, values_only=True)):
            if index >= MAX_IMPORT_ROWS:
                break
            row = list(row) + [None] * 5
            title = str(row[0]).strip() if row[0] is not None else ""
            if not title or title.lower() in IMPORT_HEADER_WORDS:
                continue  # бос жол немесе тақырып жолы
            author = str(row[1]).strip() if row[1] is not None else ""
            category = str(row[2]).strip() if row[2] is not None else ""
            year = parse_int(row[3], None, 1000, date.today().year + 1)
            quantity = parse_int(row[4], 1, 1, 10000)
            key = (title.lower(), author.lower())
            if key in existing:
                skipped += 1
                continue
            existing.add(key)
            con.execute("INSERT INTO books(title, author, category, year, quantity) VALUES(?,?,?,?,?)",
                        (title[:300], author[:200], category[:100], year, quantity))
            added += 1
        con.commit()
        workbook.close()
    except Exception:
        log.exception("Excel импорт қатесі")
        flash(tr("Excel файлын оқу мүмкін болмады. Файл форматын тексеріңіз.",
                 "Не удалось прочитать Excel-файл. Проверьте формат файла."), "error")
        return redirect(url_for("books"))

    log.info("Excel импорт: қосылды %s, өткізілді %s", added, skipped)
    message = tr(f"Excel файлынан {added} кітап қосылды.", f"Из Excel добавлено книг: {added}.")
    if skipped:
        message += " " + tr(f"{skipped} кітап қорда бұрыннан бар, өткізілді.",
                            f"Пропущено (уже есть в фонде): {skipped}.")
    flash(message, "success")
    return redirect(url_for("books"))


@app.get("/books/import/template")
@roles("admin")
def import_template():
    headers = [tr("Кітап атауы", "Название"), tr("Авторы", "Автор"),
               tr("Санаты", "Категория"), tr("Шыққан жылы", "Год"), tr("Саны", "Количество")]
    sample = [["Абай жолы", "Мұхтар Әуезов", "Әдебиет", 2019, 5]]
    return excel_response(tr("Кітаптар", "Книги"), headers, sample, "Smart_Library_import_template.xlsx")


# ---------------------------------------------------------------------------
# Кітап беті және пікірлер / Страница книги и отзывы
# ---------------------------------------------------------------------------


@app.route("/catalog")
@roles("reader", "admin")
def catalog():
    con = db()
    q = request.args.get("q", "").strip()[:100]
    category = request.args.get("category", "").strip()
    only_pdf = request.args.get("pdf") == "1"
    where, params = book_filters(q, category)
    if only_pdf:
        where = (where + " AND " if where else "WHERE ") + "b.pdf_file IS NOT NULL"
    total = con.execute(f"SELECT COUNT(*) FROM books b {where}", params).fetchone()[0]
    pg = paginate(total, parse_int(request.args.get("page"), 1, 1), per_page=24)
    rows = con.execute(
        f"SELECT {BOOK_COLUMNS} FROM books b {where} ORDER BY b.title COLLATE NOCASE LIMIT ? OFFSET ?",
        params + [pg["limit"], pg["offset"]],
    ).fetchall()
    return render_template("catalog.html", books=rows, q=q, category=category,
                           only_pdf=only_pdf, categories=categories_list(), pg=pg)


@app.route("/catalog/<int:book_id>")
@roles("reader", "admin")
def book_detail(book_id):
    book = get_book(book_id)
    reviews = db().execute("""
        SELECT r.*, readers.name AS reader_name
        FROM book_reviews r JOIN readers ON readers.id = r.reader_id
        WHERE r.book_id = ? ORDER BY r.created_at DESC
    """, (book_id,)).fetchall()
    can_review, my_review = False, None
    if g.role == "reader":
        can_review = db().execute("SELECT 1 FROM loans WHERE book_id = ? AND reader_id = ? LIMIT 1",
                                  (book_id, g.user["id"])).fetchone() is not None
        my_review = next((r for r in reviews if r["reader_id"] == g.user["id"]), None)
    return render_template("book_detail.html", book=book, reviews=reviews,
                           can_review=can_review, my_review=my_review)


@app.post("/books/<int:book_id>/review")
@roles("reader")
def review_book(book_id):
    get_book(book_id)
    reader_id = g.user["id"]
    rating = parse_int(request.form.get("rating"), None, 1, 5)
    comment = request.form.get("comment", "").strip()[:1000]
    if rating is None:
        flash(tr("1-ден 5-ке дейін баға таңдаңыз.", "Выберите оценку от 1 до 5."), "error")
        return back("reader_cabinet")
    con = db()
    if not con.execute("SELECT 1 FROM loans WHERE book_id = ? AND reader_id = ? LIMIT 1",
                       (book_id, reader_id)).fetchone():
        flash(tr("Пікірді тек өзіңіз алған кітапқа қалдыруға болады.",
                 "Отзыв можно оставить только о книге, которую вы брали."), "error")
        return back("reader_cabinet")
    con.execute("""
        INSERT INTO book_reviews(book_id, reader_id, rating, comment) VALUES(?,?,?,?)
        ON CONFLICT(book_id, reader_id)
        DO UPDATE SET rating = excluded.rating, comment = excluded.comment,
                      created_at = CURRENT_TIMESTAMP
    """, (book_id, reader_id, rating, comment))
    con.commit()
    flash(tr("Пікіріңіз сақталды. Рақмет!", "Ваш отзыв сохранён. Спасибо!"), "success")
    return back("reader_cabinet")


@app.route("/admin/reviews")
@roles("admin")
def admin_reviews():
    reviews = db().execute("""
        SELECT r.id, r.rating, r.comment, r.created_at, r.book_id,
               books.title AS book_title, readers.name AS reader_name
        FROM book_reviews r
        JOIN books ON books.id = r.book_id
        JOIN readers ON readers.id = r.reader_id
        ORDER BY r.created_at DESC
    """).fetchall()
    return render_template("admin_reviews.html", reviews=reviews)


@app.post("/admin/reviews/<int:review_id>/delete")
@roles("admin")
def delete_review(review_id):
    db().execute("DELETE FROM book_reviews WHERE id = ?", (review_id,))
    db().commit()
    flash(tr("Пікір жойылды.", "Отзыв удалён."), "success")
    return redirect(url_for("admin_reviews"))


# ---------------------------------------------------------------------------
# Оқырмандар / Читатели
# ---------------------------------------------------------------------------


@app.route("/readers", methods=["GET", "POST"])
@roles("admin")
def readers():
    con = db()
    if request.method == "POST":
        data, password, errors = read_reader_form(request.form, require_password=True)
        if errors:
            flash_errors(errors)
        else:
            con.execute("""
                INSERT INTO readers(name, reader_type, group_name, phone, username,
                                    password_hash, account_status)
                VALUES(?,?,?,?,?,?, 'active')
            """, (data["name"], data["reader_type"], data["group_name"], data["phone"],
                  data["username"], generate_password_hash(password)))
            con.commit()
            log.info("Әкімші оқырман қосты: %s", data["username"])
            flash(tr(f"{data['name']} оқырман ретінде тіркелді.",
                     f"Читатель {data['name']} зарегистрирован."), "success")
        return redirect(url_for("readers"))

    q = request.args.get("q", "").strip()[:100]
    type_filter = request.args.get("reader_type", "")
    status_filter = request.args.get("status", "active")
    clauses, params = [], []
    if q:
        clauses.append("(ulower(name) LIKE ? ESCAPE '\\' OR ulower(group_name) LIKE ? ESCAPE '\\'"
                       " OR ulower(username) LIKE ? ESCAPE '\\' OR phone LIKE ? ESCAPE '\\')")
        params += [like(q)] * 4
    if type_filter in READER_TYPES:
        clauses.append("COALESCE(reader_type, 'Студент') = ?")
        params.append(type_filter)
    if status_filter in READER_STATUSES:
        clauses.append("COALESCE(account_status, 'pending') = ?")
        params.append(status_filter)
    where = ("WHERE " + " AND ".join(clauses)) if clauses else ""
    total = con.execute(f"SELECT COUNT(*) FROM readers {where}", params).fetchone()[0]
    pg = paginate(total, parse_int(request.args.get("page"), 1, 1))
    rows = con.execute(f"""
        SELECT readers.*,
          (SELECT COUNT(*) FROM loans WHERE loans.reader_id = readers.id
             AND loans.returned_on IS NULL) AS active_loans,
          (SELECT COUNT(*) FROM loans WHERE loans.reader_id = readers.id
             AND loans.returned_on IS NULL AND loans.due_date < ?) AS overdue_loans
        FROM readers {where}
        ORDER BY name COLLATE NOCASE LIMIT ? OFFSET ?
    """, [date.today().isoformat()] + params + [pg["limit"], pg["offset"]]).fetchall()
    return render_template("readers.html", readers=rows, q=q, type_filter=type_filter,
                           status_filter=status_filter, pg=pg)


@app.route("/readers/<int:reader_id>", methods=["GET", "POST"])
@roles("admin")
def edit_reader(reader_id):
    reader = get_reader(reader_id)
    con = db()
    if request.method == "POST":
        data, password, errors = read_reader_form(request.form, require_password=False,
                                                  reader_id=reader_id)
        status = request.form.get("account_status", reader["account_status"])
        if status not in READER_STATUSES:
            status = reader["account_status"]
        if errors:
            flash_errors(errors)
        else:
            con.execute("""
                UPDATE readers SET name = ?, reader_type = ?, group_name = ?, phone = ?,
                                   username = ?, account_status = ?
                WHERE id = ?
            """, (data["name"], data["reader_type"], data["group_name"], data["phone"],
                  data["username"], status, reader_id))
            if password:
                con.execute("UPDATE readers SET password_hash = ? WHERE id = ?",
                            (generate_password_hash(password), reader_id))
            con.commit()
            log.info("Оқырман өзгертілді: #%s", reader_id)
            flash(tr("Оқырман туралы мәлімет сақталды.", "Данные читателя сохранены."), "success")
            return redirect(url_for("edit_reader", reader_id=reader_id))
        reader = {**dict(reader), **data, "account_status": status}
    loans = con.execute("""
        SELECT loans.*, books.title FROM loans JOIN books ON books.id = loans.book_id
        WHERE loans.reader_id = ? ORDER BY loans.returned_on IS NOT NULL, loans.id DESC
    """, (reader_id,)).fetchall()
    return render_template("reader_edit.html", reader=reader, loans=loans)


@app.post("/readers/<int:reader_id>/clear-history")
@roles("admin")
def clear_reader_history(reader_id):
    reader = get_reader(reader_id)
    result = db().execute(
        "DELETE FROM loans WHERE reader_id = ? AND returned_on IS NOT NULL", (reader_id,))
    db().commit()
    log.info("Оқырман тарихы тазартылды: #%s (%s жазба)", reader_id, result.rowcount)
    flash(tr(f"{reader['name']}: қайтарылған {result.rowcount} жазба тарихтан жойылды.",
             f"{reader['name']}: удалено записей истории: {result.rowcount}."), "success")
    return back("readers")


@app.post("/readers/<int:reader_id>/delete")
@roles("admin")
def delete_reader(reader_id):
    reader = get_reader(reader_id)
    con = db()
    active = con.execute("SELECT COUNT(*) FROM loans WHERE reader_id = ? AND returned_on IS NULL",
                         (reader_id,)).fetchone()[0]
    if active:
        flash(tr("Оқырманда қайтарылмаған кітаптар бар. Алдымен оларды қайтарыңыз.",
                 "У читателя есть невозвращённые книги. Сначала примите их."), "error")
        return back("readers")
    con.execute("DELETE FROM book_reviews WHERE reader_id = ?", (reader_id,))
    con.execute("DELETE FROM loans WHERE reader_id = ?", (reader_id,))
    con.execute("DELETE FROM readers WHERE id = ?", (reader_id,))
    con.commit()
    log.info("Оқырман жойылды: #%s %s", reader_id, reader["username"])
    flash(tr(f"{reader['name']} оқырмандар тізімінен жойылды.",
             f"{reader['name']} удалён из списка читателей."), "success")
    return redirect(url_for("readers"))


@app.route("/reader_requests")
@roles("admin")
def reader_requests():
    rows = db().execute(
        "SELECT * FROM readers WHERE account_status = 'pending' ORDER BY id DESC").fetchall()
    return render_template("reader_requests.html", readers=rows)


def _set_status(reader_id, new_status):
    db().execute("UPDATE readers SET account_status = ? WHERE id = ? AND account_status = 'pending'",
                 (new_status, reader_id))
    db().commit()


@app.post("/approve_reader/<int:reader_id>")
@roles("admin")
def approve_reader(reader_id):
    _set_status(reader_id, "active")
    flash(tr("Оқырман аккаунты мақұлданды.", "Аккаунт читателя подтверждён."), "success")
    return redirect(url_for("reader_requests"))


@app.post("/reject_reader/<int:reader_id>")
@roles("admin")
def reject_reader(reader_id):
    _set_status(reader_id, "rejected")
    flash(tr("Тіркелу өтінімі қабылданбады.", "Заявка на регистрацию отклонена."), "info")
    return redirect(url_for("reader_requests"))


# ---------------------------------------------------------------------------
# Кітап беру / Выдача и возврат
# ---------------------------------------------------------------------------


@app.route("/loans", methods=["GET", "POST"])
@roles("admin")
def loans():
    con = db()
    today = date.today()
    if request.method == "POST":
        book_id = parse_int(request.form.get("book_id"))
        reader_id = parse_int(request.form.get("reader_id"))
        due = parse_date(request.form.get("due_date"))
        book = con.execute(f"SELECT {BOOK_COLUMNS} FROM books b WHERE b.id = ?", (book_id,)).fetchone()
        reader = con.execute("SELECT * FROM readers WHERE id = ?", (reader_id,)).fetchone()
        error = None
        if not book or not reader:
            error = tr("Кітап немесе оқырман табылмады.", "Книга или читатель не найдены.")
        elif reader["account_status"] != "active":
            error = tr("Бұл оқырманның аккаунты белсенді емес.", "Аккаунт этого читателя не активен.")
        elif not due or due < today or due > today + timedelta(days=MAX_LOAN_DAYS):
            error = tr(f"Қайтару күні бүгіннен бастап {MAX_LOAN_DAYS} күн ішінде болуы керек.",
                       f"Дата возврата должна быть в пределах {MAX_LOAN_DAYS} дней от сегодня.")
        elif book["quantity"] - book["on_loan"] <= 0:
            error = tr("Бұл кітаптың бос данасы жоқ.", "Свободных экземпляров этой книги нет.")
        elif con.execute("SELECT 1 FROM loans WHERE book_id = ? AND reader_id = ? AND returned_on IS NULL",
                         (book_id, reader_id)).fetchone():
            error = tr("Бұл кітап осы оқырманға бұрын берілген және әлі қайтарылмаған.",
                       "Эта книга уже выдана этому читателю и ещё не возвращена.")
        else:
            active = con.execute("SELECT COUNT(*) FROM loans WHERE reader_id = ? AND returned_on IS NULL",
                                 (reader_id,)).fetchone()[0]
            if active >= MAX_ACTIVE_LOANS:
                error = tr(f"Оқырманда {active} кітап бар — шегі {MAX_ACTIVE_LOANS}.",
                           f"У читателя уже {active} книг — лимит {MAX_ACTIVE_LOANS}.")
        if error:
            flash(error, "error")
            return redirect(url_for("loans", book_id=book_id or None))
        con.execute("INSERT INTO loans(book_id, reader_id, issued_on, due_date) VALUES(?,?,?,?)",
                    (book_id, reader_id, today.isoformat(), due.isoformat()))
        con.commit()
        log.info("Кітап берілді: #%s → оқырман #%s", book_id, reader_id)
        flash(tr(f"«{book['title']}» кітабы {reader['name']} оқырманына берілді.",
                 f"Книга «{book['title']}» выдана читателю {reader['name']}."), "success")
        return redirect(url_for("loans"))

    q = request.args.get("q", "").strip()[:100]
    show = request.args.get("show", "")
    clauses, params = ["loans.returned_on IS NULL"], []
    if q:
        clauses.append("(ulower(books.title) LIKE ? ESCAPE '\\' OR ulower(readers.name) LIKE ? ESCAPE '\\'"
                       " OR ulower(readers.group_name) LIKE ? ESCAPE '\\')")
        params += [like(q)] * 3
    if show == "overdue":
        clauses.append("loans.due_date < ?")
        params.append(today.isoformat())
    active_loans = con.execute(f"""
        SELECT loans.*, books.title, readers.name, readers.group_name, readers.phone,
               CASE WHEN loans.due_date < ? THEN 1 ELSE 0 END AS is_overdue
        FROM loans
        JOIN books ON books.id = loans.book_id
        JOIN readers ON readers.id = loans.reader_id
        WHERE {" AND ".join(clauses)}
        ORDER BY loans.due_date
    """, [today.isoformat()] + params).fetchall()
    book_rows = con.execute(
        f"SELECT {BOOK_COLUMNS} FROM books b ORDER BY b.title COLLATE NOCASE").fetchall()
    reader_rows = con.execute("""
        SELECT id, name, group_name, reader_type FROM readers
        WHERE account_status = 'active' ORDER BY name COLLATE NOCASE
    """).fetchall()
    return render_template(
        "loans.html", books=book_rows, readers=reader_rows, loans=active_loans, q=q, show=show,
        selected_book_id=parse_int(request.args.get("book_id")),
        default_due=(today + timedelta(days=DEFAULT_LOAN_DAYS)).isoformat(),
        max_due=(today + timedelta(days=MAX_LOAN_DAYS)).isoformat(),
        extend_days=EXTEND_DAYS,
    )


@app.post("/loans/<int:loan_id>/return")
@roles("admin")
def return_book(loan_id):
    result = db().execute("UPDATE loans SET returned_on = ? WHERE id = ? AND returned_on IS NULL",
                          (date.today().isoformat(), loan_id))
    db().commit()
    if result.rowcount:
        log.info("Кітап қайтарылды: беру #%s", loan_id)
        flash(tr("Кітап қайтарылды.", "Книга возвращена."), "success")
    else:
        flash(tr("Бұл беру табылмады немесе бұрын жабылған.",
                 "Выдача не найдена или уже закрыта."), "error")
    return back("loans")


@app.post("/loans/<int:loan_id>/extend")
@roles("admin")
def extend_loan(loan_id):
    loan = db().execute("SELECT * FROM loans WHERE id = ? AND returned_on IS NULL",
                        (loan_id,)).fetchone()
    if not loan:
        abort(404)
    today = date.today()
    base = max(parse_date(loan["due_date"]) or today, today)
    new_due = min(base + timedelta(days=EXTEND_DAYS), today + timedelta(days=MAX_LOAN_DAYS))
    db().execute("UPDATE loans SET due_date = ? WHERE id = ?", (new_due.isoformat(), loan_id))
    db().commit()
    flash(tr(f"Қайтару мерзімі {new_due:%d.%m.%Y} дейін ұзартылды.",
             f"Срок возврата продлён до {new_due:%d.%m.%Y}."), "success")
    return back("loans")


@app.get("/api/books/<int:book_id>")
@roles("admin")
def api_book(book_id):
    book = db().execute(f"SELECT {BOOK_COLUMNS} FROM books b WHERE b.id = ?", (book_id,)).fetchone()
    if not book:
        return jsonify({"found": False,
                        "message": tr("Мұндай кітап қорда жоқ.", "Такой книги нет в фонде.")}), 404
    today = date.today().isoformat()
    rows = db().execute("""
        SELECT loans.id, loans.due_date, readers.name, readers.group_name, readers.reader_type
        FROM loans JOIN readers ON readers.id = loans.reader_id
        WHERE loans.book_id = ? AND loans.returned_on IS NULL ORDER BY loans.due_date
    """, (book_id,)).fetchall()
    return jsonify({
        "found": True,
        "id": book["id"],
        "title": book["title"],
        "author": book["author"] or "",
        "available": book["quantity"] - book["on_loan"],
        "loans": [{
            "id": r["id"],
            "reader": r["name"],
            "group": r["group_name"] or "",
            "reader_type": reader_type_label(r["reader_type"]),
            "due_date": format_date(r["due_date"]),
            "overdue": r["due_date"] < today,
            "return_url": url_for("return_book", loan_id=r["id"]),
        } for r in rows],
    })


# ---------------------------------------------------------------------------
# Есептер / Отчёты
# ---------------------------------------------------------------------------

_font_cache: dict = {}

FONT_CANDIDATES = [
    (BASE_DIR / "static" / "fonts" / "DejaVuSans.ttf", BASE_DIR / "static" / "fonts" / "DejaVuSans-Bold.ttf"),
    (Path("C:/Windows/Fonts/arial.ttf"), Path("C:/Windows/Fonts/arialbd.ttf")),
    (Path("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"),
     Path("/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf")),
    (Path("/Library/Fonts/Arial Unicode.ttf"), Path("/Library/Fonts/Arial Unicode.ttf")),
]


def find_font(bold=False):
    for regular, bold_path in FONT_CANDIDATES:
        if regular.exists():
            return bold_path if bold and bold_path.exists() else regular
    return None


def pdf_fonts():
    """Кирилл/қазақ әріптерін көрсететін қаріп тіркейді."""
    if "fonts" in _font_cache:
        return _font_cache["fonts"]
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    fonts = ("Helvetica", "Helvetica-Bold")
    regular, bold = find_font(), find_font(bold=True)
    if regular:
        try:
            pdfmetrics.registerFont(TTFont("LibRegular", str(regular)))
            pdfmetrics.registerFont(TTFont("LibBold", str(bold)))
            fonts = ("LibRegular", "LibBold")
        except Exception:
            log.exception("PDF қаріпі тіркелмеді")
    else:
        log.warning("Кирилл қаріпі табылмады: static/fonts/DejaVuSans.ttf салыңыз")
    _font_cache["fonts"] = fonts
    return fonts


def pdf_response(title, headers, rows, col_widths, filename):
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import mm
    from reportlab.platypus import Paragraph, SimpleDocTemplate, Table, TableStyle

    font, bold = pdf_fonts()
    buffer = BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=A4, leftMargin=14 * mm, rightMargin=14 * mm,
                            topMargin=14 * mm, bottomMargin=14 * mm, title=title)
    h1 = ParagraphStyle("h1", fontName=bold, fontSize=15, leading=19, spaceAfter=3)
    sub = ParagraphStyle("sub", fontName=font, fontSize=9, leading=12,
                         textColor=colors.HexColor("#64748b"), spaceAfter=10)
    head = ParagraphStyle("head", fontName=bold, fontSize=8.5, leading=11, textColor=colors.white)
    cell = ParagraphStyle("cell", fontName=font, fontSize=8.5, leading=11)

    def para(value, style):
        return Paragraph(str(escape("" if value is None else str(value))), style)

    data = [[para(h, head) for h in headers]]
    data += [[para(v, cell) for v in row] for row in rows]
    if not rows:
        data.append([para(tr("Мәлімет жоқ", "Нет данных"), cell)] + [""] * (len(headers) - 1))
    table = Table(data, colWidths=[doc.width * w for w in col_widths], repeatRows=1)
    table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#173b65")),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#f1f5f9")]),
        ("GRID", (0, 0), (-1, -1), 0.25, colors.HexColor("#cbd5e1")),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
    ]))
    created = tr("Құрылған уақыты", "Сформировано")
    story = [para(f"Smart Library — {title}", h1),
             para(f"{created}: {datetime.now():%d.%m.%Y %H:%M}", sub), table]
    doc.build(story)
    buffer.seek(0)
    return send_file(buffer, as_attachment=True, download_name=filename, mimetype="application/pdf")


def excel_response(sheet_title, headers, rows, filename):
    wb = Workbook()
    ws = wb.active
    ws.title = sheet_title[:31]
    ws.append(headers)
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="173B65")
    for row in rows:
        # «=» белгісінен басталатын мәтін формула ретінде орындалмасын
        ws.append([f"'{v}" if isinstance(v, str) and v.startswith("=") else v for v in row])
    for i, column in enumerate(ws.columns, start=1):
        width = max(len(str(c.value)) if c.value is not None else 0 for c in column)
        ws.column_dimensions[get_column_letter(i)].width = min(max(10, width + 2), 60)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return send_file(output, as_attachment=True, download_name=filename,
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


@app.route("/reports")
@roles("admin")
def reports():
    con = db()
    by_category = con.execute("""
        SELECT COALESCE(NULLIF(category, ''), '—') AS category, COUNT(*) AS titles,
               SUM(quantity) AS amount
        FROM books GROUP BY 1 ORDER BY amount DESC
    """).fetchall()
    recent_returns = con.execute("""
        SELECT loans.*, books.title, readers.name
        FROM loans JOIN books ON books.id = loans.book_id
        JOIN readers ON readers.id = loans.reader_id
        WHERE returned_on IS NOT NULL ORDER BY returned_on DESC, loans.id DESC LIMIT 20
    """).fetchall()
    return render_template("reports.html", categories=by_category,
                           top_readers=top_readers(), returns=recent_returns)


def _books_rows():
    return db().execute(f"""
        SELECT {BOOK_COLUMNS} FROM books b ORDER BY b.title COLLATE NOCASE
    """).fetchall()


@app.route("/reports/books/excel")
@roles("admin")
def export_books_excel():
    headers = ["ID", tr("Кітап атауы", "Название"), tr("Авторы", "Автор"), tr("Санаты", "Категория"),
               tr("Жылы", "Год"), tr("Саны", "Кол-во"), tr("Қолда бар", "В наличии"),
               tr("Рейтинг", "Рейтинг"), "PDF"]
    rows = [[b["id"], b["title"], b["author"], b["category"], b["year"], b["quantity"],
             b["quantity"] - b["on_loan"], b["avg_rating"], "✓" if b["pdf_file"] else ""]
            for b in _books_rows()]
    return excel_response(tr("Кітаптар қоры", "Книжный фонд"), headers, rows,
                          "Smart_Library_Books.xlsx")


@app.route("/reports/books/pdf")
@roles("admin")
def export_books_pdf():
    headers = ["ID", tr("Кітап атауы", "Название"), tr("Авторы", "Автор"),
               tr("Санаты", "Категория"), tr("Саны", "Кол-во"), tr("Қолда", "В наличии")]
    rows = [[b["id"], b["title"], b["author"], b["category"], b["quantity"],
             b["quantity"] - b["on_loan"]] for b in _books_rows()]
    return pdf_response(tr("Кітаптар қоры", "Книжный фонд"), headers, rows,
                        [0.06, 0.38, 0.22, 0.16, 0.09, 0.09], "Smart_Library_Books.pdf")


@app.route("/reports/readers/excel")
@roles("admin")
def export_readers_excel():
    rows = db().execute("""
        SELECT id, name, reader_type, group_name, phone, username, account_status
        FROM readers ORDER BY name COLLATE NOCASE
    """).fetchall()
    headers = ["ID", tr("Аты-жөні", "ФИО"), tr("Оқырман түрі", "Тип"),
               tr("Тобы / бөлімі", "Группа / отдел"), tr("Телефон", "Телефон"),
               tr("Логин", "Логин"), tr("Мәртебесі", "Статус")]
    data = [[r["id"], r["name"], reader_type_label(r["reader_type"]), r["group_name"], r["phone"],
             r["username"], status_label(r["account_status"])] for r in rows]
    return excel_response(tr("Оқырмандар", "Читатели"), headers, data, "Smart_Library_Readers.xlsx")


@app.route("/reports/loans/excel")
@roles("admin")
def export_loans_excel():
    rows = db().execute("""
        SELECT loans.id, books.title, readers.name, readers.reader_type, readers.group_name,
               loans.issued_on, loans.due_date, loans.returned_on
        FROM loans JOIN books ON books.id = loans.book_id
        JOIN readers ON readers.id = loans.reader_id
        ORDER BY loans.id DESC
    """).fetchall()
    headers = ["№", tr("Кітап атауы", "Книга"), tr("Оқырман", "Читатель"), tr("Түрі", "Тип"),
               tr("Тобы / бөлімі", "Группа / отдел"), tr("Берілген күні", "Выдана"),
               tr("Қайтару мерзімі", "Срок возврата"), tr("Қайтарылған күні", "Возвращена"),
               tr("Мәртебесі", "Статус")]
    data = [[r["id"], r["title"], r["name"], reader_type_label(r["reader_type"]), r["group_name"],
             format_date(r["issued_on"]), format_date(r["due_date"]),
             format_date(r["returned_on"]) if r["returned_on"] else "",
             tr("Қайтарылды", "Возвращена") if r["returned_on"] else tr("Оқырманда", "У читателя")]
            for r in rows]
    return excel_response(tr("Беру тарихы", "История выдач"), headers, data,
                          "Smart_Library_Loans.xlsx")


def _overdue_rows():
    return db().execute("""
        SELECT books.title, readers.name, readers.reader_type, readers.group_name, readers.phone,
               loans.issued_on, loans.due_date
        FROM loans JOIN books ON books.id = loans.book_id
        JOIN readers ON readers.id = loans.reader_id
        WHERE loans.returned_on IS NULL AND loans.due_date < ?
        ORDER BY loans.due_date
    """, (date.today().isoformat(),)).fetchall()


@app.route("/reports/overdue/excel")
@roles("admin")
def export_overdue_excel():
    today = date.today()
    headers = [tr("Кітап атауы", "Книга"), tr("Оқырман", "Читатель"), tr("Түрі", "Тип"),
               tr("Тобы / бөлімі", "Группа / отдел"), tr("Телефон", "Телефон"),
               tr("Берілген күні", "Выдана"), tr("Қайтару мерзімі", "Срок возврата"),
               tr("Кешіктірілген күн", "Дней просрочки")]
    data = [[r["title"], r["name"], reader_type_label(r["reader_type"]), r["group_name"], r["phone"],
             format_date(r["issued_on"]), format_date(r["due_date"]),
             (today - parse_date(r["due_date"])).days if parse_date(r["due_date"]) else ""]
            for r in _overdue_rows()]
    return excel_response(tr("Мерзімі өткен", "Просроченные"), headers, data,
                          "Smart_Library_Overdue.xlsx")


@app.route("/reports/overdue/pdf")
@roles("admin")
def export_overdue_pdf():
    headers = [tr("Кітап", "Книга"), tr("Оқырман", "Читатель"), tr("Тобы", "Группа"),
               tr("Телефон", "Телефон"), tr("Мерзімі", "Срок")]
    rows = [[r["title"], r["name"], r["group_name"], r["phone"], format_date(r["due_date"])]
            for r in _overdue_rows()]
    return pdf_response(tr("Мерзімі өткен кітаптар", "Просроченные книги"), headers, rows,
                        [0.32, 0.24, 0.14, 0.16, 0.14], "Smart_Library_Overdue.pdf")


@app.route("/backup/download")
@roles("admin")
def download_backup():
    target = BACKUP_DIR / f"manual_{datetime.now():%Y-%m-%d_%H-%M-%S}.db"
    backup_database(target)
    log.info("Қолмен резервтік көшірме: %s", target.name)
    return send_file(target, as_attachment=True, download_name=f"smart_library_{date.today()}.db")


# ---------------------------------------------------------------------------
# Профиль және құпиясөз / Профиль и пароль
# ---------------------------------------------------------------------------


@app.route("/profile")
@roles("admin")
def profile():
    backups = sorted(BACKUP_DIR.glob("*.db"), key=lambda p: p.stat().st_mtime, reverse=True)[:5]
    return render_template("profile.html", admin=g.user, backups=[
        {"name": p.name, "size": round(p.stat().st_size / 1024),
         "time": datetime.fromtimestamp(p.stat().st_mtime).strftime("%d.%m.%Y %H:%M")}
        for p in backups])


def _change_password(table, user):
    old = request.form.get("old_password", "")
    new = request.form.get("new_password", "")
    confirm = request.form.get("confirm_password", "")
    if not check_password_hash(user["password_hash"], old):
        return tr("Ағымдағы құпиясөз қате.", "Текущий пароль неверный."), None
    if len(new) < 8:
        return tr("Жаңа құпиясөз кемінде 8 таңба болуы керек.",
                  "Новый пароль должен содержать не менее 8 символов."), None
    if new != confirm:
        return tr("Жаңа құпиясөздер сәйкес келмейді.", "Новые пароли не совпадают."), None
    if new == old:
        return tr("Жаңа құпиясөз ескісінен өзгеше болуы керек.",
                  "Новый пароль должен отличаться от старого."), None
    extra = ", password_changed = 1" if table == "admins" else ""
    db().execute(f"UPDATE {table} SET password_hash = ?{extra} WHERE id = ?",
                 (generate_password_hash(new), user["id"]))
    db().commit()
    log.info("Құпиясөз өзгертілді: %s #%s", table, user["id"])
    return None, tr("Құпиясөз сәтті өзгертілді.", "Пароль успешно изменён.")


@app.route("/change_password", methods=["GET", "POST"])
@roles("admin")
def change_password():
    error = success = None
    if request.method == "POST":
        error, success = _change_password("admins", g.user)
    return render_template("change_password.html", error=error, success=success)


@app.route("/reader/password", methods=["GET", "POST"])
@roles("reader")
def reader_password():
    error = success = None
    if request.method == "POST":
        error, success = _change_password("readers", g.user)
    return render_template("change_password.html", error=error, success=success)


# ---------------------------------------------------------------------------
# Оқырман кабинеті / Кабинет читателя
# ---------------------------------------------------------------------------


@app.route("/reader_cabinet")
@roles("reader")
def reader_cabinet():
    con = db()
    reader_id = g.user["id"]
    today = date.today()
    active = []
    for row in con.execute("""
        SELECT loans.*, books.title, books.author, books.pdf_file
        FROM loans JOIN books ON books.id = loans.book_id
        WHERE loans.reader_id = ? AND loans.returned_on IS NULL ORDER BY loans.due_date
    """, (reader_id,)):
        due = parse_date(row["due_date"])
        active.append({**dict(row), "days_left": (due - today).days if due else None})
    history = con.execute("""
        SELECT loans.*, books.title, books.author
        FROM loans JOIN books ON books.id = loans.book_id
        WHERE loans.reader_id = ? AND loans.returned_on IS NOT NULL
        ORDER BY loans.returned_on DESC LIMIT 50
    """, (reader_id,)).fetchall()
    reviewable = con.execute("""
        SELECT books.id, books.title, books.author, r.rating, r.comment
        FROM books
        LEFT JOIN book_reviews r ON r.book_id = books.id AND r.reader_id = ?
        WHERE books.id IN (SELECT book_id FROM loans WHERE reader_id = ?)
        ORDER BY r.rating IS NOT NULL, books.title COLLATE NOCASE
    """, (reader_id, reader_id)).fetchall()
    overdue_count = sum(1 for a in active if a["days_left"] is not None and a["days_left"] < 0)
    return render_template("reader_cabinet.html", reader=g.user, active=active,
                           history=history, reviewable=reviewable,
                           overdue_count=overdue_count, max_loans=MAX_ACTIVE_LOANS)


# ---------------------------------------------------------------------------
# Қателер / Ошибки
# ---------------------------------------------------------------------------


def error_page(code, title_kk, title_ru, text_kk, text_ru):
    return render_template("error.html", code=code, title=tr(title_kk, title_ru),
                           text=tr(text_kk, text_ru)), code


@app.errorhandler(400)
def bad_request(_e):
    return error_page(400, "Қате сұраныс", "Неверный запрос",
                      "Сұраныс дұрыс емес. Бетті жаңартып, қайталап көріңіз.",
                      "Запрос некорректен. Обновите страницу и попробуйте снова.")


@app.errorhandler(403)
def forbidden(_e):
    return error_page(403, "Рұқсат жоқ", "Доступ запрещён",
                      "Бұл бетті ашуға құқығыңыз жоқ.", "У вас нет прав для просмотра этой страницы.")


@app.errorhandler(404)
def not_found(_e):
    return error_page(404, "Бет табылмады", "Страница не найдена",
                      "Сілтеме қате немесе мәлімет жойылған.",
                      "Ссылка неверна или данные были удалены.")


@app.errorhandler(413)
def too_large(_e):
    flash(tr("Файл тым үлкен (ең көбі 25 МБ).", "Файл слишком большой (максимум 25 МБ)."), "error")
    return back("index")


@app.errorhandler(500)
def server_error(e):
    log.error("Сервер қатесі: %s %s — %s", request.method, request.path, e)
    return error_page(500, "Сервер қатесі", "Ошибка сервера",
                      "Күтпеген қате болды. Ол журналға жазылды (logs/app.log).",
                      "Произошла непредвиденная ошибка. Она записана в журнал (logs/app.log).")


# ---------------------------------------------------------------------------
# Іске қосу / Запуск
# ---------------------------------------------------------------------------

init_db()
maybe_daily_backup()


def local_addresses():
    addresses = set()
    try:
        with socket.socket(socket.AF_INET, socket.SOCK_DGRAM) as s:
            s.connect(("8.8.8.8", 80))
            addresses.add(s.getsockname()[0])
    except OSError:
        pass
    return sorted(addresses)


def main():
    port = int(os.environ.get("SMART_LIBRARY_PORT", 5000))
    if "--dev" in sys.argv:
        app.run(host="127.0.0.1", port=port, debug=True)
        return
    host = os.environ.get("SMART_LIBRARY_HOST", "0.0.0.0")
    print("\n  SMART LIBRARY іске қосылды / запущена")
    print(f"  Осы компьютерде:      http://127.0.0.1:{port}")
    if host == "0.0.0.0":
        for ip in local_addresses():
            print(f"  Колледж желісінде:    http://{ip}:{port}")
    print("  Тоқтату / остановить: Ctrl+C\n")
    try:
        from waitress import serve
    except ImportError:
        log.warning("waitress орнатылмаған — Flask әзірлеу серверімен іске қосылды")
        app.run(host=host, port=port, debug=False, threaded=True)
        return
    serve(app, host=host, port=port, threads=8)


if __name__ == "__main__":
    main()
