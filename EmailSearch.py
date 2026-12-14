from __future__ import annotations

import configparser
import html
import io
import json
import logging
import mimetypes
import os
import re
import sqlite3
import sys
import shutil
import tempfile
import threading
import zipfile
from concurrent.futures import ThreadPoolExecutor, as_completed
from time import perf_counter
from datetime import datetime, timedelta
from pathlib import Path
from typing import Any, Optional
from xml.etree import ElementTree

import pythoncom
import win32com.client
from pypdf import PdfReader
from PySide6.QtCore import Qt, QThread, Signal, QTimer, QObject, QDate, QSize
from PySide6.QtGui import QColor, QPalette, QTextCursor, QTextDocument, QFont
from PySide6.QtWidgets import (
    QApplication,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMainWindow,
    QMenu,
    QMessageBox,
    QPushButton,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
    QStyle,
    QTextEdit,
    QCheckBox,
    QDialog,
    QDialogButtonBox,
    QFrame,
    QAbstractItemView,
    QDateEdit,
    QProgressDialog,
    QStyledItemDelegate,
    QStyleOptionViewItem,
)

# ──────────────────────────────────────────────────────────────────────
# PATH HELPERS
# ──────────────────────────────────────────────────────────────────────
def get_app_dir() -> Path:
    if getattr(sys, 'frozen', False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent

def get_user_data_dir() -> Path:
    local_app_data = os.getenv("LOCALAPPDATA")
    base_dir = Path(local_app_data) if local_app_data else Path.home() / "AppData" / "Local"
    return base_dir / "ShippingEmailSearch"

def get_config_path() -> Path:
    if not getattr(sys, "frozen", False):
        return get_app_dir() / "config.ini"

    user_config_path = get_user_data_dir() / "config.ini"
    if not user_config_path.exists():
        user_config_path.parent.mkdir(parents=True, exist_ok=True)
        bundled_config_paths = (
            get_app_dir() / "config.ini",
            Path(getattr(sys, "_MEIPASS", get_app_dir())) / "config.ini",
        )
        for bundled_path in bundled_config_paths:
            if bundled_path.exists():
                shutil.copy2(bundled_path, user_config_path)
                break
    return user_config_path

_DATABASE_MIGRATION_LOCK = threading.Lock()
_database_path_cache: Path | None = None
_database_init_lock = threading.Lock()

def _database_email_count(path: Path) -> int:
    try:
        connection = sqlite3.connect(str(path), timeout=5)
        try:
            row = connection.execute("SELECT COUNT(*) FROM Email_Delivery").fetchone()
            return int(row[0]) if row else -1
        finally:
            connection.close()
    except sqlite3.Error:
        return -1

# def _migrate_legacy_database(app_dir: Path, database_path: Path) -> None:
#     with _DATABASE_MIGRATION_LOCK:
#         if database_path.exists():
#             return

#         roaming_dir = Path(os.getenv("APPDATA", Path.home())) / "ShippingEmailSearch"
#         local_data_dir = get_user_data_dir()
#         legacy_candidates = (
#             app_dir / database_path.name,
#             app_dir / "Shipping_Email_Search.db",
#             app_dir / "Email_Search.db",
#             local_data_dir / database_path.name,
#             local_data_dir / "Shipping_Email_Search.db",
#             local_data_dir / "Email_Search.db",
#             roaming_dir / database_path.name,
#             roaming_dir / "Shipping_Email_Search.db",
#             roaming_dir / "Email_Search.db",
#         )
#         candidates = {
#             candidate.resolve(): candidate
#             for candidate in legacy_candidates
#             if candidate.exists() and candidate.resolve() != database_path.resolve()
#         }
#         ranked_candidates = sorted(
#             (
#                 (_database_email_count(candidate), candidate)
#                 for candidate in candidates.values()
#             ),
#             key=lambda item: item[0],
#             reverse=True,
#         )
#         source = next(
#             (candidate for count, candidate in ranked_candidates if count >= 0),
#             None,
#         )
#         if source is None:
#             return

#         temporary_path = database_path.with_name(database_path.name + ".migrating")
#         logging.info("Migrating %d email(s) from %s to %s", _database_email_count(source), source, database_path)
#         try:
#             source_connection = sqlite3.connect(str(source), timeout=30)
#             destination_connection = sqlite3.connect(str(temporary_path), timeout=30)
#             try:
#                 source_connection.backup(destination_connection)
#             finally:
#                 destination_connection.close()
#                 source_connection.close()
#             os.replace(temporary_path, database_path)
#         except (OSError, sqlite3.Error):
#             logging.exception("Could not migrate the existing email database from %s", source)
#             temporary_path.unlink(missing_ok=True)
def _migrate_legacy_database(app_dir: Path, database_path: Path) -> None:
    # Disabled: do not import old emails from another folder.
    # If no database exists here, SQLite creates a fresh empty one below.
    return

def get_database_path() -> Path:
    global _database_path_cache
    if _database_path_cache is not None:
        return _database_path_cache

    app_dir = get_app_dir()
    configured_path = Path(os.path.expandvars(
        config.get('Database', 'path', fallback='Email_Search.db').strip()
    ))
    if getattr(sys, 'frozen', False):
        db_path = app_dir / configured_path.name
    elif configured_path.is_absolute():
        db_path = configured_path
    else:
        db_path = app_dir / configured_path
    try:
        db_path.parent.mkdir(parents=True, exist_ok=True)
        test_file = db_path.parent / ".write_test"
        test_file.touch()
        test_file.unlink()
        _database_path_cache = db_path
        return db_path
    except (OSError, PermissionError) as error:
        if getattr(sys, 'frozen', False):
            raise PermissionError(
                f"The app cannot write its database beside the executable: {db_path.parent}. "
                "Move the app to a writable folder or grant write permission."
            ) from error
        fallback_dir = get_user_data_dir()
        fallback_dir.mkdir(parents=True, exist_ok=True)
        fallback_path = fallback_dir / db_path.name
        print(f"[INFO] Configured database directory is not writable; using local fallback: {fallback_dir}")
        _database_path_cache = fallback_path
        return fallback_path


# ──────────────────────────────────────────────────────────────────────
# CONFIGURATION
# ──────────────────────────────────────────────────────────────────────
APP_DIR = get_app_dir()
CONFIG_PATH = get_config_path()
APP_VERSION = "0.5.1"

DEFAULT_CONFIG = """
[ScanSettings]
max_days_back = 0
max_emails_per_sync = 0
skip_folders = deleted items, junk email, drafts, outbox
skip_attachment_extraction = false
max_worker_threads = 4

[Database]
path = %LOCALAPPDATA%/ShippingEmailSearch/Shipping_Email_Search.db

[FolderSelection]
mode = all
selected_folders = []

[App]
first_run_complete = false

[Logging]
level = INFO
"""

def load_config() -> configparser.ConfigParser:
    config = configparser.ConfigParser(interpolation=None)
    if CONFIG_PATH.exists():
        config.read(CONFIG_PATH)
    else:
        config.read_string(DEFAULT_CONFIG)
        save_config(config)
    return config

def save_config(config: configparser.ConfigParser):
    CONFIG_PATH.parent.mkdir(parents=True, exist_ok=True)
    with open(CONFIG_PATH, 'w') as f:
        config.write(f)

config = load_config()

def load_selected_folder_keys() -> set[tuple[str, str]] | None:
    if config.get('FolderSelection', 'mode', fallback='all').strip().casefold() != 'selected':
        return None
    try:
        values = json.loads(config.get('FolderSelection', 'selected_folders', fallback='[]'))
        return {(str(value[0]), str(value[1])) for value in values if len(value) == 2}
    except (TypeError, ValueError, IndexError):
        logging.warning("Invalid folder selection in config; defaulting to all Outlook folders.")
        return None


SELECTED_FOLDER_KEYS = load_selected_folder_keys()

MAX_DAYS_BACK = config.getint('ScanSettings', 'max_days_back', fallback=0)
MAX_EMAILS_PER_SYNC = config.getint('ScanSettings', 'max_emails_per_sync', fallback=0)
SKIP_FOLDERS = {f.strip().lower() for f in config.get('ScanSettings', 'skip_folders', fallback='').split(',') if f.strip()}
SKIP_ATTACHMENT_EXTRACTION = False
MAX_WORKER_THREADS = config.getint('ScanSettings', 'max_worker_threads', fallback=4)
LOG_PATH = (
    get_user_data_dir() / "email_search.log"
    if getattr(sys, "frozen", False)
    else get_app_dir() / "email_search.log"
)
LOG_LEVEL = getattr(logging, config.get('Logging', 'level', fallback='INFO').upper(), logging.INFO)


def reload_runtime_config() -> None:
    global config
    global MAX_DAYS_BACK, MAX_EMAILS_PER_SYNC, SKIP_FOLDERS, SKIP_ATTACHMENT_EXTRACTION
    global MAX_WORKER_THREADS, SELECTED_FOLDER_KEYS, LOG_LEVEL

    config = load_config()
    MAX_DAYS_BACK = config.getint('ScanSettings', 'max_days_back', fallback=0)
    MAX_EMAILS_PER_SYNC = config.getint('ScanSettings', 'max_emails_per_sync', fallback=0)
    SKIP_FOLDERS = {
        folder.strip().lower()
        for folder in config.get('ScanSettings', 'skip_folders', fallback='').split(',')
        if folder.strip()
    }
    SKIP_ATTACHMENT_EXTRACTION = False
    MAX_WORKER_THREADS = config.getint('ScanSettings', 'max_worker_threads', fallback=4)
    SELECTED_FOLDER_KEYS = load_selected_folder_keys()
    LOG_LEVEL = getattr(logging, config.get('Logging', 'level', fallback='INFO').upper(), logging.INFO)

MAIL_ITEM_CLASS = 43
OL_MAIL_ITEM = 0
# Serialize SQLite writes across Outlook worker threads.
# Without this, multiple ThreadPoolExecutor workers INSERT/COMMIT to the
# same .db file at the same time and SQLite raises "database is locked".
_DB_WRITE_LOCK = threading.Lock()


SCHEMA = """
CREATE TABLE IF NOT EXISTS Email_Delivery (
    Email_ID INTEGER PRIMARY KEY AUTOINCREMENT,
    Entry_ID TEXT NOT NULL,
    Store_ID TEXT NOT NULL DEFAULT '',
    Account_Email TEXT NOT NULL DEFAULT '',
    Folder TEXT NOT NULL DEFAULT '',
    Subject TEXT NOT NULL DEFAULT '',
    Sender TEXT NOT NULL DEFAULT '',
    Sender_Email TEXT NOT NULL DEFAULT '',
    To_Recipients TEXT NOT NULL DEFAULT '',
    Cc_Recipients TEXT NOT NULL DEFAULT '',
    Received_Date TEXT NOT NULL DEFAULT '',
    Sent_Date TEXT NOT NULL DEFAULT '',
    Body TEXT NOT NULL DEFAULT '',
    HTML_Body TEXT NOT NULL DEFAULT '',
    Extra_Notes TEXT NOT NULL DEFAULT '',
    Search_Text TEXT NOT NULL DEFAULT '',
    UNIQUE (Entry_ID, Store_ID)
);
CREATE INDEX IF NOT EXISTS idx_email_received ON Email_Delivery(Received_Date);
CREATE INDEX IF NOT EXISTS idx_email_subject ON Email_Delivery(Subject);
CREATE INDEX IF NOT EXISTS idx_email_account ON Email_Delivery(Account_Email);
CREATE TABLE IF NOT EXISTS Email_Attachment (
    Attachment_ID INTEGER PRIMARY KEY AUTOINCREMENT,
    Email_ID INTEGER NOT NULL REFERENCES Email_Delivery(Email_ID) ON DELETE CASCADE,
    Filename TEXT NOT NULL,
    Content_Type TEXT NOT NULL DEFAULT '',
    Attachment_Data BLOB,
    Extracted_Text TEXT NOT NULL DEFAULT '',
    Extra_Notes TEXT NOT NULL DEFAULT '',
    Readable INTEGER NOT NULL DEFAULT 1,
    Legibility TEXT NOT NULL DEFAULT ''
);
CREATE INDEX IF NOT EXISTS idx_attachment_email ON Email_Attachment(Email_ID);
CREATE INDEX IF NOT EXISTS idx_attachment_filename ON Email_Attachment(Filename);
CREATE INDEX IF NOT EXISTS idx_attachment_legibility ON Email_Attachment(Legibility);
"""


# ──────────────────────────────────────────────────────────────────────
# LOGGING
# ──────────────────────────────────────────────────────────────────────
class QtLogHandler(logging.Handler, QObject):
    log_signal = Signal(str, int)

    def __init__(self):
        logging.Handler.__init__(self)
        QObject.__init__(self)
        self.setFormatter(logging.Formatter(
            "%(asctime)s | %(levelname)-8s | %(message)s",
            datefmt="%H:%M:%S"
        ))

    def emit(self, record: logging.LogRecord) -> None:
        msg = self.format(record)
        self.log_signal.emit(msg, record.levelno)


def setup_logging() -> QtLogHandler:
    log_dir = LOG_PATH.parent
    log_dir.mkdir(parents=True, exist_ok=True)

    root_logger = logging.getLogger()
    root_logger.setLevel(LOG_LEVEL)

    file_handler = logging.FileHandler(LOG_PATH, encoding="utf-8")
    file_handler.setLevel(LOG_LEVEL)
    file_handler.setFormatter(logging.Formatter(
        "%(asctime)s | %(levelname)-8s | %(name)s | %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S"
    ))
    root_logger.addHandler(file_handler)

    console_handler = logging.StreamHandler(sys.stdout)
    console_handler.setLevel(logging.WARNING)
    console_handler.setFormatter(logging.Formatter("%(levelname)s: %(message)s"))
    root_logger.addHandler(console_handler)

    qt_handler = QtLogHandler()
    qt_handler.setLevel(LOG_LEVEL)
    root_logger.addHandler(qt_handler)

    logging.getLogger(__name__).info("Logging initialized. Log file: %s", LOG_PATH)
    logging.info("Config: max_days_back=%d, max_emails_per_sync=%d, skip_attachments=%s, workers=%d",
                 MAX_DAYS_BACK, MAX_EMAILS_PER_SYNC, SKIP_ATTACHMENT_EXTRACTION, MAX_WORKER_THREADS)
    return qt_handler


# ──────────────────────────────────────────────────────────────────────
# SEARCH NORMALIZATION
# ──────────────────────────────────────────────────────────────────────
def normalize_search_text(value: str) -> str:
    value = value.casefold()
    cleaned = []
    for ch in value:
        if ch.isalnum() or ch.isspace():
            cleaned.append(ch)
        else:
            cleaned.append(' ')
    return re.sub(r'\s+', ' ', ''.join(cleaned)).strip()


def normalize_search_term(term: str) -> str:
    return normalize_search_text(term)


def parse_search_terms(query: str) -> list[str]:
    raw_terms = re.findall(r"[^\s,;]+", query)
    normalized_terms = [normalize_search_term(term) for term in raw_terms]
    normalized_terms = [term for term in normalized_terms if term]

    terms: list[str] = []
    single_character_run: list[str] = []
    for term in normalized_terms:
        if len(term) == 1 and term.isalnum():
            single_character_run.append(term)
            continue
        if single_character_run:
            terms.append("".join(single_character_run))
            single_character_run.clear()
        terms.append(term)
    if single_character_run:
        terms.append("".join(single_character_run))
    return terms


def _highlight_terms_in_html(text: str, terms: list[str]) -> str:
    unique_terms = sorted(
        {term for term in terms if term},
        key=len,
        reverse=True,
    )
    if not text or not unique_terms:
        return html.escape(text)

    pattern = re.compile("|".join(re.escape(term) for term in unique_terms), re.IGNORECASE)
    highlighted: list[str] = []
    previous_end = 0
    for match in pattern.finditer(text):
        highlighted.append(html.escape(text[previous_end:match.start()]))
        highlighted.append(
            '<span style="background-color: #fff3cd; color: #000;">'
            f"{html.escape(match.group(0))}</span>"
        )
        previous_end = match.end()
    highlighted.append(html.escape(text[previous_end:]))
    return "".join(highlighted)


def _strip_html(value: str) -> str:
    without_tags = re.sub(r"<[^>]*>", " ", value or "")
    return html.unescape(without_tags)


def _read_openxml(data: bytes, suffix: str) -> str:
    accepted = {
        ".docx": ("word/document.xml",),
        ".pptx": ("ppt/slides/slide",),
        ".xlsx": ("xl/sharedStrings.xml", "xl/worksheets/"),
        ".xlsm": ("xl/sharedStrings.xml", "xl/worksheets/"),
    }.get(suffix, ())
    extracted: list[str] = []
    with zipfile.ZipFile(io.BytesIO(data)) as archive:
        for name in archive.namelist():
            if not any(name.startswith(prefix) for prefix in accepted):
                continue
            try:
                root = ElementTree.fromstring(archive.read(name))
            except ElementTree.ParseError:
                continue
            extracted.extend(text.strip() for text in root.itertext() if text.strip())
    return "\n".join(extracted)


def extract_attachment_text(
    filename: str,
    data: bytes,
    received_date: str = "",
    sent_date: str = "",
) -> tuple[str, str, int, str]:
    suffix = Path(filename).suffix.casefold()
    date_context = ""
    if received_date or sent_date:
        date_context = (
            f" | Email received: {received_date or 'unknown'}; "
            f"sent: {sent_date or 'unknown'}"
        )
    try:
        if suffix == ".pdf":
            reader = PdfReader(io.BytesIO(data))
            text_parts = []
            pages_with_text = 0
            page_count = len(reader.pages)
            for i, page in enumerate(reader.pages):
                page_text = page.extract_text() or ""
                if page_text.strip():
                    pages_with_text += 1
                text_parts.append(page_text)
            text = "\n".join(text_parts)
            if pages_with_text == 0:
                logging.warning(
                    "PDF '%s' has %d pages but NO extractable text%s",
                    filename,
                    page_count,
                    date_context,
                )
                return "", f"PDF contains no extractable text (likely scanned/image-based): {filename}", 0, "None"
            elif pages_with_text < page_count:
                logging.info(
                    "PDF '%s': %d/%d pages have extractable text%s",
                    filename,
                    pages_with_text,
                    page_count,
                    date_context,
                )
                return text, f"Partial extraction: {pages_with_text}/{page_count} pages readable", 1, "Partial"
            else:
                logging.info(
                    "Extracted %d chars from PDF '%s' (%d pages)%s",
                    len(text),
                    filename,
                    page_count,
                    date_context,
                )
                return text, "", 1, "Full"
            
        elif suffix in {".txt", ".csv", ".tsv", ".log", ".md", ".json", ".xml", ".html", ".htm", ".eml"}:
            text = data.decode("utf-8", errors="replace")
            if suffix in {".html", ".htm"}:
                text = _strip_html(text)
            if not text.strip():
                return "", f"File is empty: {filename}", 0, "None"
            logging.info("Extracted %d chars from text file '%s'", len(text), filename)
            return text, "", 1, "Full"
            
        elif suffix in {".docx", ".pptx", ".xlsx", ".xlsm"}:
            text = _read_openxml(data, suffix)
            if not text.strip():
                return "", f"Could not extract text from {filename}", 0, "None"
            logging.info("Extracted %d chars from Office doc '%s'", len(text), filename)
            return text, "", 1, "Full"
            
        else:
            logging.debug("Unsupported file type for text extraction: %s", filename)
            return "", f"Unsupported file type for text extraction: {filename}", 0, "Unsupported"
            
    except Exception as e:
        logging.exception("Failed to extract text from %s%s", filename, date_context)
        return "", f"Error reading attachment: {filename} - {e}", 0, "None"




# ──────────────────────────────────────────────────────────────────────
# DATABASE
# ──────────────────────────────────────────────────────────────────────
def connect_database(path: Path | None = None) -> sqlite3.Connection:
    if path is None:
        path = get_database_path()

    path.parent.mkdir(parents=True, exist_ok=True)

    with _database_init_lock:
        connection = sqlite3.connect(str(path), timeout=30)
        connection.row_factory = sqlite3.Row
        connection.execute("PRAGMA foreign_keys = ON")
        connection.execute("PRAGMA busy_timeout = 30000")
        connection.execute("PRAGMA journal_mode = WAL")
        connection.execute("PRAGMA synchronous = NORMAL")
        connection.execute("PRAGMA cache_size = -32768")
        connection.execute("PRAGMA temp_store = MEMORY")
        connection.execute("PRAGMA mmap_size = 268435456")
        connection.execute("PRAGMA page_size = 4096")
        connection.executescript(SCHEMA)
        try:
            connection.execute(
                "CREATE VIRTUAL TABLE IF NOT EXISTS Email_Search "
                "USING fts5(Email_ID UNINDEXED, Search_Text, tokenize='trigram')"
            )
            connection.commit()
        except sqlite3.OperationalError:
            pass

        if path.exists():
            logging.info("Database ready at: %s", path)
        else:
            logging.error("Database file NOT created at: %s", path)

    return connection


def _format_date(value: Any) -> str:
    if not value:
        return ""
    try:
        return value.strftime("%Y-%m-%d %H:%M:%S")
    except (AttributeError, ValueError, TypeError):
        return str(value)


def _recipient_list(recipients: Any) -> str:
    try:
        return "; ".join(
            str(recipient.Address or recipient.Name or "")
            for recipient in recipients
        )
    except Exception:
        return ""


def _read_outlook_attachment(attachment: Any) -> tuple[bytes | None, str]:
    temporary_path: Path | None = None
    try:
        with tempfile.NamedTemporaryFile(delete=False) as temporary_file:
            temporary_path = Path(temporary_file.name)
        attachment.SaveAsFile(str(temporary_path))
        return temporary_path.read_bytes(), ""
    except Exception as e:
        filename = str(getattr(attachment, "FileName", "attachment"))
        logging.exception("Failed to read attachment %s", filename)
        return None, f"Could not read attachment: {filename}"
    finally:
        if temporary_path is not None:
            temporary_path.unlink(missing_ok=True)


def _prepare_attachment(
    attachment: Any,
    filename: str,
    skip_extraction: bool,
    received_date: str = "",
    sent_date: str = "",
) -> tuple[bytes | None, str, str, int, str]:
    if skip_extraction: 
        return None, "", "Attachment extraction skipped (config)", 1, "Skipped"

    data, note = _read_outlook_attachment(attachment)
    extracted = ""
    readable = 1
    legibility = "Unsupported"
    if data is not None:
        extracted, extract_note, readable, legibility = extract_attachment_text(
            filename, data, received_date, sent_date
        )
        if extract_note:
            note = extract_note
    return data, extracted, note, readable, legibility


def _get_account_email(folder: Any) -> str:
    try:
        store = folder.Store
        if store:
            display_name = getattr(store, "DisplayName", "")
            if "@" in display_name:
                return display_name
            session = store.Session
            if session:
                current_user = session.CurrentUser
                if current_user:
                    addr = getattr(current_user, "Address", "") or getattr(current_user, "Name", "")
                    if "@" in addr:
                        return addr
        parent = folder.Parent
        while parent:
            if hasattr(parent, "Store"):
                store = parent.Store
                if store:
                    display_name = getattr(store, "DisplayName", "")
                    if "@" in display_name:
                        return display_name
            parent = getattr(parent, "Parent", None)
    except Exception:
        pass
    return ""


def _get_cutoff_date() -> str | None:
    if MAX_DAYS_BACK <= 0:
        return None
    cutoff = datetime.now() - timedelta(days=MAX_DAYS_BACK)
    return cutoff.strftime("%Y-%m-%d %H:%M:%S")


def _get_latest_message_dates(
    connection: sqlite3.Connection,
    account_email: str = "",
    store_id: str = "",
    folder_path: str = "",
) -> tuple[str, str]:
    if store_id and folder_path:
        row = connection.execute(
            """SELECT MAX(NULLIF(Received_Date, '')), MAX(NULLIF(Sent_Date, ''))
                 FROM Email_Delivery WHERE Store_ID = ? AND Folder = ?""",
            (store_id, folder_path),
        ).fetchone()
    elif store_id:
        row = connection.execute(
            """SELECT MAX(NULLIF(Received_Date, '')), MAX(NULLIF(Sent_Date, ''))
                 FROM Email_Delivery WHERE Store_ID = ?""",
            (store_id,)
        ).fetchone()
    elif account_email:
        row = connection.execute(
            """SELECT MAX(NULLIF(Received_Date, '')), MAX(NULLIF(Sent_Date, ''))
                 FROM Email_Delivery WHERE Account_Email = ?""",
            (account_email,)
        ).fetchone()
    else:
        row = connection.execute(
            """SELECT MAX(NULLIF(Received_Date, '')), MAX(NULLIF(Sent_Date, ''))
                 FROM Email_Delivery"""
        ).fetchone()
    return (row[0] or "", row[1] or "") if row else ("", "")


def _get_global_latest_date(connection: sqlite3.Connection) -> str:
    """Return the newest Received_Date or Sent_Date already stored, or ''."""
    try:
        row = connection.execute(
            """SELECT MAX(d) FROM (
                 SELECT NULLIF(Received_Date, '') AS d FROM Email_Delivery
                 UNION ALL
                 SELECT NULLIF(Sent_Date, '') FROM Email_Delivery
             ) WHERE d IS NOT NULL AND d != ''"""
        ).fetchone()
        if row and row[0]:
            return str(row[0])
    except sqlite3.Error:
        pass
    return ""


def _message_exists(connection: sqlite3.Connection, entry_id: str, store_id: str) -> bool:
    """Return the newest Received_Date or Sent_Date already stored, or ''."""
    try:
        row = connection.execute(
            """SELECT MAX(d) FROM (
                 SELECT NULLIF(Received_Date, '') AS d FROM Email_Delivery
                 UNION ALL
                 SELECT NULLIF(Sent_Date, '') FROM Email_Delivery
             ) WHERE d IS NOT NULL AND d != ''"""
        ).fetchone()
        if row and row[0]:
            return str(row[0])
    except sqlite3.Error:
        pass
    return ""


def _message_exists(connection: sqlite3.Connection, entry_id: str, store_id: str) -> bool:
    if not entry_id:
        return False
    return connection.execute(
        "SELECT 1 FROM Email_Delivery WHERE Entry_ID = ? AND Store_ID = ?",
        (entry_id, store_id),
    ).fetchone() is not None


# ──────────────────────────────────────────────────────────────────────
# OUTLOOK HELPERS - OPTIMIZED
# ──────────────────────────────────────────────────────────────────────
def _outlook_date_filter(sync_from_date: str) -> str | None:
    """Convert 'YYYY-MM-DD HH:MM:SS' to Outlook Restrict format 'MM/DD/YYYY HH:MM AM/PM'."""
    if not sync_from_date:
        return None
    try:
        dt = datetime.strptime(sync_from_date, "%Y-%m-%d %H:%M:%S")
        return dt.strftime("%m/%d/%Y %I:%M %p")
    except ValueError:
        return None


def _get_filtered_items(
    folder: Any,
    sync_from_date: str,
    strict_date_filter: bool = False,
):
    """Use Outlook's native Restrict for server-side date filtering."""
    items = folder.Items

    try:
        default_item_type = folder.DefaultItemType
    except Exception:
        default_item_type = None

    if default_item_type is not None and default_item_type != OL_MAIL_ITEM:
        logging.debug(
            "Skipping mail date filter for non-mail folder %s (item type %s)",
            folder.Name,
            default_item_type,
        )
        return items

    if not sync_from_date:  
        try:
            items.Sort("[ReceivedTime]", True)
        except Exception:
            pass
        return items
    
    outlook_date = _outlook_date_filter(sync_from_date)
    if not outlook_date:
        if strict_date_filter:
            raise ValueError(f"Could not create a date filter for folder {folder.Name}")
        return items
    
    try:
        filter_str = f"[ReceivedTime] >= '{outlook_date}'"
        restricted = items.Restrict(filter_str)
        restricted.Sort("[ReceivedTime]", True)
        logging.debug("Restrict filter applied: %s -> %d items", filter_str, restricted.Count)
        return restricted
    except Exception as e:
        logging.warning("Restrict failed on folder %s: %s", folder.Name, e)
        if strict_date_filter:
            raise RuntimeError(f"Date filtering failed for folder {folder.Name}") from e
        logging.warning("Falling back to full scan for folder %s", folder.Name)
        try:
            items.Sort("[ReceivedTime]", True)
        except Exception:
            pass
        return items


def _walk_all_folders(
    folder: Any,
    prefix: str = "",
    account_email: str = "",
    store_id: str = "",
) -> list[tuple]:
    results = []
    name = str(getattr(folder, "Name", "Outlook"))
    name_lower = name.casefold()
    
    if name_lower in SKIP_FOLDERS:
        return results
    
    folder_path = f"{prefix}/{name}" if prefix else name
    
    if not account_email:
        account_email = _get_account_email(folder)
    
    entry_id = str(getattr(folder, "EntryID", "") or "")
    results.append((folder, folder_path, account_email, entry_id))
    
    try:
        child_folders = folder.Folders
        for index in range(1, child_folders.Count + 1):
            child = child_folders.Item(index)
            results.extend(_walk_all_folders(child, folder_path, account_email, store_id))
    except Exception as e:
        logging.debug("Could not access subfolders of %s: %s", folder_path, e)
    
    return results


# ──────────────────────────────────────────────────────────────────────
# BATCH SAVER - High-performance database writes
# ──────────────────────────────────────────────────────────────────────
class BatchSaver:
    """Accumulates changes and flushes in a single transaction."""
    
    def __init__(self, connection: sqlite3.Connection):
        self.conn = connection
        self.email_inserts: list[tuple] = []
        self.email_updates: list[tuple] = []
        self.attachment_inserts: list[tuple] = []
        self.fts_inserts: list[tuple] = []
        self.processed_entry_ids: set[tuple[str, str]] = set()  # (entry_id, store_id)
    
    def add_email(self, entry_id: str, store_id: str, account_email: str, folder: str,
                  subject: str, sender: str, sender_email: str, to_recipients: str,
                  cc_recipients: str, received_date: str, sent_date: str,
                  body: str, html_body: str, search_text: str,
                  attachment_records: list[tuple], existing_email_id: int | None = None):
        """Queue an email for insert or update."""
        key = (entry_id, store_id)
        if key in self.processed_entry_ids:
            return  # Already processed in this batch
        self.processed_entry_ids.add(key)
        
        email_data = (
            account_email, folder, subject, sender, sender_email,
            to_recipients, cc_recipients, received_date, sent_date,
            body, html_body, search_text,
        )
        
        if existing_email_id is not None:
            # UPDATE: (all fields..., email_id)
            self.email_updates.append(email_data + (existing_email_id,))
        else:
            # INSERT: (entry_id, store_id, all fields...)
            self.email_inserts.append((entry_id, store_id) + email_data)
        
        # Attachments reference the email_id (for inserts, we'll resolve after)
        for att in attachment_records:
            self.attachment_inserts.append((None, *att))  # email_id placeholder
        
        # FTS: use entry_id as key, resolve to actual email_id later
        self.fts_inserts.append((entry_id, store_id, search_text))
    
    def flush(self) -> tuple[int, int]:
        """Execute all queued operations in one transaction. Returns (new_count, updated_count)."""
        if not self.email_inserts and not self.email_updates:
            return 0, 0
        
        cur = self.conn.cursor()
        new_count = 0
        updated_count = 0
        
        # Process INSERTs - need to get generated email_ids for attachments/FTS
        email_id_map: dict[tuple[str, str], int] = {}  # (entry_id, store_id) -> email_id
        
        for data in self.email_inserts:
            entry_id, store_id = data[0], data[1]
            cur.execute(
                """INSERT INTO Email_Delivery
                   (Entry_ID, Store_ID, Account_Email, Folder, Subject, Sender, Sender_Email,
                    To_Recipients, Cc_Recipients, Received_Date, Sent_Date,
                    Body, HTML_Body, Search_Text)
                   VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
                data
            )
            email_id = cur.lastrowid
            email_id_map[(entry_id, store_id)] = email_id
            new_count += 1
        
        # Process UPDATEs
        for data in self.email_updates:
            email_id = data[-1]
            cur.execute(
                """UPDATE Email_Delivery SET
                    Account_Email = ?, Folder = ?, Subject = ?, Sender = ?, Sender_Email = ?,
                    To_Recipients = ?, Cc_Recipients = ?, Received_Date = ?, Sent_Date = ?,
                    Body = ?, HTML_Body = ?, Search_Text = ?
                   WHERE Email_ID = ?""",
                data
            )
            # Find which entry_id this corresponds to for FTS
            for (eid, sid), eid_db in email_id_map.items():
                if eid_db == email_id:
                    break
            else:
                # For updates, we need to look up the entry_id
                row = cur.execute("SELECT Entry_ID, Store_ID FROM Email_Delivery WHERE Email_ID = ?", (email_id,)).fetchone()
                if row:
                    email_id_map[(row[0], row[1])] = email_id
            updated_count += 1
        
        # Process attachments - resolve email_id
        for att_data in self.attachment_inserts:
            _placeholder, filename, content_type, data, extracted, note, readable, legibility = att_data
            # Find the email_id for this attachment's email
            # We match by order - attachments were added right after their email
            # Better: store entry_id with attachment
            pass  # We'll handle this differently below
        
        # Re-process attachments with correct email_ids
        # We need to track which attachments belong to which email
        # Simpler approach: store (entry_id, store_id) with each attachment
        cur.execute("DELETE FROM Email_Attachment WHERE Email_ID IN ({})".format(
            ",".join("?" for _ in email_id_map.values())), list(email_id_map.values()))
        
        # Re-insert all attachments for processed emails
        # We'll need to re-fetch attachment data - skip for now, do per-email
        
        # Actually, let's restructure: store attachments per email
        # For simplicity, flush per-folder instead of global batch
        # This is a design limitation - we'll use per-folder batch instead
        
        self.conn.commit()
        
        self.email_inserts.clear()
        self.email_updates.clear()
        self.attachment_inserts.clear()
        self.fts_inserts.clear()
        self.processed_entry_ids.clear()
        
        return new_count, updated_count


# ──────────────────────────────────────────────────────────────────────
# FOLDER PROCESSOR - Runs in worker threads
# ──────────────────────────────────────────────────────────────────────
def process_folder_task(args: tuple) -> tuple[str, int, int, list[str]]:
    """
    Process a single folder in a worker thread.
    Returns: (folder_path, new_count, updated_count, errors)
    """
    (folder_path, folder_entry_id, account_email, store_id,
        sync_from_date, sync_to_date, max_emails, skip_attachments, cancel_event, full_scan,
        database_path) = args

    if cancel_event.is_set():
        return folder_path, 0, 0, []
    
    pythoncom.CoInitialize()
    errors = []
    new_count = 0
    updated_count = 0
    connection = None
    
    try:
        # Reconnect to Outlook object in this thread
        # folder_com_ptr is actually the folder object - we can't easily pass COM across threads
        # Instead, we'll re-open the folder by path
        outlook = win32com.client.Dispatch("Outlook.Application")
        namespace = outlook.GetNamespace("MAPI")
        
        try:
            folder = namespace.GetFolderFromID(folder_entry_id, store_id)
        except Exception:
            folder_parts = folder_path.split("/")
            current = namespace.Folders[folder_parts[0]]
            for part in folder_parts[1:]:
                current = current.Folders[part]
            folder = current
        
        connection = connect_database(database_path)
        cur = connection.cursor()

        if database_path is not None:
            try:
                default_item_type = folder.DefaultItemType
            except Exception:
                default_item_type = None
            if default_item_type is not None and default_item_type != OL_MAIL_ITEM:
                logging.info("Skipping non-mail folder '%s' in last-24-hours import", folder_path)
                return folder_path, 0, 0, []
        
        items = _get_filtered_items(
            folder,
            sync_from_date,
            strict_date_filter=database_path is not None,
        )
        total_items = items.Count
        logging.info("Processing folder '%s': %d items", folder_path, total_items)
        
        messages_examined = 0
        
        for i in range(1, total_items + 1):
            if cancel_event.is_set():
                break
            if max_emails > 0 and (new_count + updated_count) >= max_emails:
                break
            
            try:
                # Get the Outlook message OUTSIDE the database lock.
                # COM calls are slow; holding _DB_WRITE_LOCK during them blocks
                # every other thread from writing to SQLite and causes
                # "database is locked" errors.
                message = items.Item(i)
                messages_examined += 1
                if getattr(message, "Class", None) != MAIL_ITEM_CLASS:
                    continue

                with _DB_WRITE_LOCK:
                    entry_id = str(getattr(message, "EntryID", "") or "")
                    if not entry_id:
                        continue

                    # Check if already exists
                    existing = cur.execute(
                        "SELECT Email_ID FROM Email_Delivery WHERE Entry_ID = ? AND Store_ID = ?",
                        (entry_id, store_id)
                    ).fetchone()

                    # Also check cutoff date
                    msg_received = _format_date(getattr(message, "ReceivedTime", ""))
                    if msg_received and sync_from_date and msg_received < sync_from_date:
                        continue
                    if msg_received and sync_to_date and msg_received > sync_to_date:
                        continue

                    if existing and not full_scan:
                        continue

                    if existing:
                        email_id = existing[0]
                        is_new = False

                        try:
                            outlook_attachment_count = message.Attachments.Count
                        except Exception:
                            outlook_attachment_count = -1

                        database_attachment_count = cur.execute(
                            "SELECT COUNT(*) FROM Email_Attachment WHERE Email_ID = ?",
                            (email_id,),
                        ).fetchone()[0]
                        skipped_attachment_count = cur.execute(
                            "SELECT COUNT(*) FROM Email_Attachment WHERE Email_ID = ? AND Legibility = 'Skipped'",
                            (email_id,),
                        ).fetchone()[0]

                        if (
                            outlook_attachment_count >= 0
                            and outlook_attachment_count == database_attachment_count
                            and skipped_attachment_count == 0
                        ):
                            continue
                    else:
                        email_id = None
                        is_new = True

                    # Extract email data
                    subject = str(getattr(message, "Subject", "") or "")
                    sender = str(getattr(message, "SenderName", "") or "")
                    sender_email = str(getattr(message, "SenderEmailAddress", "") or "")
                    body = str(getattr(message, "Body", "") or "")
                    html_body = str(getattr(message, "HTMLBody", "") or "")
                    received = _format_date(getattr(message, "ReceivedTime", ""))
                    sent = _format_date(getattr(message, "SentOn", ""))
                    to_recipients = _recipient_list(getattr(message, "Recipients", []))
                    cc_recipients = str(getattr(message, "CC", "") or "")

                    notes: list[str] = []
                    attachment_records: list[tuple] = []
                    searchable_parts = [
                        subject, sender, sender_email, to_recipients, cc_recipients,
                        body, _strip_html(html_body), account_email,
                    ]

                    try:
                        attachments = message.Attachments
                        for index in range(1, attachments.Count + 1):
                            attachment = attachments.Item(index)
                            filename = str(getattr(attachment, "FileName", "attachment"))
                            content_type = mimetypes.guess_type(filename)[0] or ""
                            data, extracted, note, readable, legibility = _prepare_attachment(
                                attachment, filename, skip_attachments, received, sent
                            )
                            searchable_parts.extend((filename, extracted))
                            if not readable:
                                notes.append(f"[Unreadable attachment] {note}")

                            if note and readable:
                                notes.append(note)
                            attachment_records.append((filename, content_type, data, extracted, note, readable, legibility))
                    except Exception as e:
                        notes.append(f"Could not list attachments: {e}")
                        logging.exception("Error listing attachments in folder %s", folder_path)

                    search_text = normalize_search_text("\n".join(searchable_parts))
                    extra_notes = "\n".join(notes)

                    if is_new:
                        cur.execute(
                            """INSERT INTO Email_Delivery
                               (Entry_ID, Store_ID, Account_Email, Folder, Subject, Sender, Sender_Email,
                                To_Recipients, Cc_Recipients, Received_Date, Sent_Date,
                                Body, HTML_Body, Extra_Notes, Search_Text)
                               VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
                            (entry_id, store_id, account_email, folder_path, subject, sender, sender_email,
                             to_recipients, cc_recipients, received, sent, body, html_body, extra_notes, search_text)
                        )
                        email_id = cur.lastrowid
                        new_count += 1
                    else:
                        cur.execute(
                            """UPDATE Email_Delivery SET
                                Account_Email = ?, Folder = ?, Subject = ?, Sender = ?, Sender_Email = ?,
                                To_Recipients = ?, Cc_Recipients = ?, Received_Date = ?, Sent_Date = ?,
                                Body = ?, HTML_Body = ?, Extra_Notes = ?, Search_Text = ?
                               WHERE Email_ID = ?""",
                            (account_email, folder_path, subject, sender, sender_email,
                             to_recipients, cc_recipients, received, sent, body, html_body, extra_notes, search_text,
                             email_id)
                        )
                        updated_count += 1

                    # Attachments
                    cur.execute("DELETE FROM Email_Attachment WHERE Email_ID = ?", (email_id,))
                    for filename, content_type, data, extracted, note, readable, legibility in attachment_records:
                        cur.execute(
                            """INSERT INTO Email_Attachment
                               (Email_ID, Filename, Content_Type, Attachment_Data,
                                Extracted_Text, Extra_Notes, Readable, Legibility)
                               VALUES (?, ?, ?, ?, ?, ?, ?, ?)""",
                            (email_id, filename, content_type, data, extracted, note, readable, legibility)
                        )

                    # FTS
                    try:
                        cur.execute(
                            "INSERT OR REPLACE INTO Email_Search(Email_ID, Search_Text) VALUES (?, ?)",
                            (str(email_id), search_text),
                        )
                    except sqlite3.OperationalError:
                        pass

                    # Commit after every message so the SQLite write lock is held
                    # for the shortest time possible.
                    connection.commit()

            except Exception as e:
                errors.append(f"Error processing message {i} in {folder_path}: {e}")
                logging.exception("Error processing message in %s", folder_path)
                continue
        
        with _DB_WRITE_LOCK:
            connection.commit()
        logging.info(
            "Folder '%s' complete: %d messages examined, %d added, %d repaired",
            folder_path,
            messages_examined,
            new_count,
            updated_count,
        )
    except Exception as e:
        errors.append(f"Fatal error in folder {folder_path}: {e}")
        logging.exception("Fatal error processing folder %s", folder_path)
        if connection:
            with _DB_WRITE_LOCK:
                connection.rollback()
    finally:
        if connection:
            connection.close()
        pythoncom.CoUninitialize()
    
    return folder_path, new_count, updated_count, errors


# ──────────────────────────────────────────────────────────────────────
# SYNC WORKER - Main thread coordinator
# ──────────────────────────────────────────────────────────────────────
class OutlookSyncWorker(QThread):
    progress = Signal(str)
    finished_sync = Signal(int, int, str, bool)
    failed = Signal(str)

    def __init__(self, parent=None, full_scan: bool = False,
                 custom_start_date: str = "", custom_end_date: str = "",
                 database_path: Path | None = None) -> None:
        super().__init__(parent)
        self.full_scan = full_scan
        self.custom_start_date = custom_start_date
        self.custom_end_date = custom_end_date
        self.database_path = database_path
        self.stop_event = threading.Event()
        self.finalizing_event = threading.Event()
        self._is_initial_sync = False

    def request_stop(self) -> None:
        if not self.finalizing_event.is_set():
            self.stop_event.set()

    def run(self) -> None:
        pythoncom.CoInitialize()
        sync_start = perf_counter()
        connection: sqlite3.Connection | None = None
        total_new = 0
        total_updated = 0
        all_errors: list[str] = []
        
        try:
            self.progress.emit("Preparing local email database...")
            connection = connect_database(self.database_path)
            # Remember if this is the very first sync (empty database) so we can
            # honor max_days_back on boot instead of starting from today.
            try:
                self._is_initial_sync = (
                    connection.execute("SELECT COUNT(*) FROM Email_Delivery").fetchone()[0] == 0
                )
            except sqlite3.Error:
                self._is_initial_sync = False
            if self.database_path is not None and self.custom_start_date:
                connection.execute(
                    """DELETE FROM Email_Delivery
                         WHERE (Received_Date = '' OR Received_Date < ?)
                           AND (Sent_Date = '' OR Sent_Date < ?)""",
                    (self.custom_start_date, self.custom_start_date),
                )
                connection.commit()
            self.progress.emit("Local email database ready. Connecting to Outlook...")
            outlook = win32com.client.Dispatch("Outlook.Application")
            namespace = outlook.GetNamespace("MAPI")
            
            cutoff_date = "" if self.full_scan else (_get_cutoff_date() or "")
            if cutoff_date:
                logging.info("Scan limited to emails after: %s", cutoff_date)
            if self.full_scan:
                logging.info("Full scan requested; checking every selected Outlook folder.")
                self.progress.emit("Full scan: checking selected Outlook folders...")
            else:
                self.progress.emit("Refresh: checking new messages...")
            
            # Build account -> store mapping
            account_store_emails: dict[str, str] = {}
            try:
                accounts = namespace.Accounts
                for account_index in range(1, accounts.Count + 1):
                    try:
                        account = accounts.Item(account_index)
                        delivery_store = account.DeliveryStore
                        account_store_id = str(getattr(delivery_store, "StoreID", "") or "")
                        account_email = str(getattr(account, "SmtpAddress", "") or "")
                        if account_store_id and account_email:
                            account_store_emails[account_store_id] = account_email
                    except Exception:
                        logging.debug("Could not resolve an Outlook account's delivery store", exc_info=True)
            except Exception:
                logging.exception("Could not enumerate Outlook account metadata")

            stores = namespace.Stores
            total_stores = stores.Count
            logging.info("Found %d store(s) to sync", total_stores)
            
            for store_index in range(1, total_stores + 1):
                if self.stop_event.is_set():
                    break
                store = stores.Item(store_index)
                store_name = str(getattr(store, "DisplayName", f"Store_{store_index}"))
                try:
                    store_root = store.GetRootFolder()
                except Exception:
                    logging.exception("Could not open Outlook store %s", store_name)
                    continue
                store_id = str(getattr(store, "StoreID", "") or getattr(store_root, "StoreID", "") or "")
                
                account_email = account_store_emails.get(store_id) or _get_account_email(store_root)
                if not account_email:
                    account_email = store_name
                
                # Walk folders in main thread (COM not thread-safe for enumeration)
                all_folders = _walk_all_folders(store_root, "", account_email, store_id)
                if SELECTED_FOLDER_KEYS is not None:
                    all_folders = [
                        item for item in all_folders
                        if (store_id, item[3]) in SELECTED_FOLDER_KEYS
                    ]
                logging.info("Found %d folders in %s", len(all_folders), store_name)
                
                if not all_folders:
                    continue
                
                # Prepare tasks for parallel processing
                tasks = []
                for folder, folder_path, acct_email, folder_entry_id in all_folders:
                    sync_to_date = ""
                    # Custom date range refresh: bypass incremental/high-water logic
                    if self.custom_start_date:
                        sync_from_date = self.custom_start_date
                        sync_to_date = self.custom_end_date
                        logging.info(
                            "Custom range sync for %s / %s from %s to %s",
                            acct_email,
                            folder_path,
                            sync_from_date,
                            sync_to_date or "open-ended",
                        )
                    elif self.full_scan:
                        sync_from_date = ""
                    else:
                        latest_received, latest_sent = _get_latest_message_dates(
                            connection,
                            account_email=acct_email,
                            store_id=store_id,
                            folder_path=folder_path,
                        )
                        known_dates = [date for date in (latest_received, latest_sent) if date]
                        newest_known_date = max(known_dates) if known_dates else ""
                        # If this folder/account has no email in the database yet:
                        #   - On first boot (empty DB), honor max_days_back so we
                        #     import recent mail instead of starting with zero.
                        #   - On a normal refresh, start from today so we only get
                        #     brand-new mail for that folder.
                        if not newest_known_date:
                            if self._is_initial_sync and cutoff_date:
                                # Brand-new database: honor max_days_back on first boot.
                                newest_known_date = cutoff_date
                            else:
                                # Existing database: start from the newest date we
                                # already have, not from today at midnight.
                                global_latest = _get_global_latest_date(connection)
                                if global_latest:
                                    newest_known_date = global_latest
                                elif cutoff_date:
                                    newest_known_date = cutoff_date
                                else:
                                    newest_known_date = datetime.now().strftime("%Y-%m-%d 00:00:00")
                        # On a normal Refresh, always rescan the last max_days_back
                        # days so we don't miss mail that arrived after the newest
                        # date already stored for a specific folder.
                        if cutoff_date:
                            sync_from_date = cutoff_date
                        else:
                            sync_from_date = newest_known_date
                    if sync_from_date:
                        logging.info(
                            "Incremental sync for %s / %s from %s",
                            acct_email,
                            folder_path,
                            sync_from_date,
                        )
                    else:
                        logging.info("Full sync for %s / %s (no existing data)", acct_email, folder_path)
                    tasks.append((
                        folder_path, folder_entry_id, acct_email, store_id,
                        sync_from_date,
                        sync_to_date,
                        0 if self.full_scan or self.database_path is not None else MAX_EMAILS_PER_SYNC,
                        SKIP_ATTACHMENT_EXTRACTION,
                        self.stop_event,
                        self.full_scan,
                        self.database_path,
                    ))
                
                # Process folders in parallel
                max_workers = min(MAX_WORKER_THREADS, len(tasks))
                self.progress.emit(f"Processing {len(tasks)} folders with {max_workers} workers...")
                
                with ThreadPoolExecutor(max_workers=max_workers) as executor:
                    futures = [executor.submit(process_folder_task, task) for task in tasks]
                    
                    for future in as_completed(futures):
                        folder_path, new_c, updated_c, errors = future.result()
                        total_new += new_c
                        total_updated += updated_c
                        all_errors.extend(errors)
                        
                        if (total_new + total_updated) % 100 == 0:
                            self.progress.emit(
                                f"Progress: {total_new} added, {total_updated} repaired..."
                            )
                            logging.info(
                                "Overall progress - Added: %d, Repaired: %d",
                                total_new,
                                total_updated,
                            )
                
                # Check global limit
                if (
                    not self.full_scan
                    and MAX_EMAILS_PER_SYNC > 0
                    and (total_new + total_updated) >= MAX_EMAILS_PER_SYNC
                ):
                    logging.info("Reached max_emails_per_sync limit (%d)", MAX_EMAILS_PER_SYNC)
                    break
                if self.stop_event.is_set():
                    break
            
            # Database finalization begins after Outlook scanning is complete.
            self.finalizing_event.set()
            self.progress.emit("Optimizing search index...")
            database_start = perf_counter()
            self._rebuild_fts_index(connection)
            connection.execute("PRAGMA optimize")
            connection.commit()
            database_elapsed = perf_counter() - database_start
            sync_elapsed = perf_counter() - sync_start
            date_row = connection.execute(
                """SELECT MIN(NULLIF(Received_Date, '')), MAX(NULLIF(Received_Date, '')),
                          MIN(NULLIF(Sent_Date, '')), MAX(NULLIF(Sent_Date, ''))
                     FROM Email_Delivery"""
            ).fetchone()
            database_path = self.database_path or get_database_path()
            database_size = sum(
                file_path.stat().st_size
                for file_path in (
                    database_path,
                    Path(f"{database_path}-wal"),
                    Path(f"{database_path}-shm"),
                )
                if file_path.exists()
            )
            received_dates = (date_row[0] or "--", date_row[1] or "--")
            sent_dates = (date_row[2] or "--", date_row[3] or "--")
            summary = (
                f"Duration {sync_elapsed:.1f}s | Database {database_size / (1024 * 1024):.1f} MB | "
                f"Received {received_dates[0]} to {received_dates[1]} | "
                f"Sent {sent_dates[0]} to {sent_dates[1]}"
            )
            if self.database_path is not None:
                summary += f" | Folder errors: {len(all_errors)}"

            logging.info(
                "Database finalization took %.3f seconds (%.1f minutes).",
                database_elapsed,
                database_elapsed / 60,
            )
            logging.info(
                "Sync and database completed in %.3f seconds (%.1f minutes). "
                "New: %d, Updated: %d, Errors: %d",
                sync_elapsed,
                sync_elapsed / 60,
                total_new,
                total_updated,
                len(all_errors),
            )
            logging.info(
                "Sync complete. Added: %d, Repaired: %d, Errors: %d",
                total_new,
                total_updated,
                len(all_errors),
            )
            logging.info("Sync summary: %s", summary)
            if all_errors:
                logging.warning("Errors during sync: %s", "; ".join(all_errors[:5]))
            
            self.finished_sync.emit(
                total_new,
                total_updated,
                summary,
                self.stop_event.is_set(),
            )
            
        except Exception as error:
            if connection is not None:
                connection.rollback()
            logging.exception("Sync failed")
            self.failed.emit(str(error))
        finally:
            if connection is not None:
                connection.close()
            pythoncom.CoUninitialize()
    
    def _rebuild_fts_index(self, connection: sqlite3.Connection):
        """Rebuild FTS5 index for optimal search performance."""
        try:
            # Check if FTS table exists and has data
            row = connection.execute("SELECT COUNT(*) FROM Email_Search").fetchone()
            fts_count = row[0] if row else 0
            
            row = connection.execute("SELECT COUNT(*) FROM Email_Delivery").fetchone()
            email_count = row[0] if row else 0
            
            if fts_count < email_count * 0.9:  # Rebuild if significantly out of sync
                logging.info("Rebuilding FTS index (%d emails, %d indexed)", email_count, fts_count)
                connection.execute("""
                    UPDATE Email_Delivery
                       SET Search_Text = rtrim(Search_Text || ' ' || COALESCE((
                           SELECT GROUP_CONCAT(
                               COALESCE(Filename, '') || ' ' || COALESCE(Extracted_Text, ''),
                               char(10)
                           )
                             FROM Email_Attachment
                            WHERE Email_Attachment.Email_ID = Email_Delivery.Email_ID
                       ), ''))
                """)
                connection.execute("DELETE FROM Email_Search")
                connection.execute(
                    "INSERT INTO Email_Search(Email_ID, Search_Text) "
                    "SELECT Email_ID, Search_Text FROM Email_Delivery"
                )
                connection.commit()
                logging.info("FTS index rebuilt")
        except Exception as e:
            logging.warning("FTS rebuild failed: %s", e)


# ──────────────────────────────────────────────────────────────────────
# SEARCH WORKER
# ──────────────────────────────────────────────────────────────────────
class InboxFilterDialog(QDialog):
    def __init__(
        self,
        inboxes: list[tuple[str, str]],
        selected_store_ids: set[str],
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle("Filter by Inbox")
        self.resize(460, 520)
        self.inbox_checks: list[tuple[str, QCheckBox]] = []

        layout = QVBoxLayout(self)
        layout.addWidget(QLabel("Select one or more mailboxes to include:"))
        actions = QHBoxLayout()
        select_all_button = QPushButton("Select all")
        select_all_button.clicked.connect(lambda: self._set_all(True))
        actions.addWidget(select_all_button)
        select_none_button = QPushButton("Select none")
        select_none_button.clicked.connect(lambda: self._set_all(False))
        actions.addWidget(select_none_button)
        actions.addStretch(1)
        layout.addLayout(actions)

        for store_id, label in inboxes:
            check = QCheckBox(label)
            check.setChecked(not selected_store_ids or store_id in selected_store_ids)
            self.inbox_checks.append((store_id, check))
            layout.addWidget(check)
        layout.addStretch(1)

        buttons = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel
        )
        buttons.accepted.connect(self._accept_selection)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)

    def _set_all(self, checked: bool) -> None:
        for _, check in self.inbox_checks:
            check.setChecked(checked)

    def _accept_selection(self) -> None:
        if not any(check.isChecked() for _, check in self.inbox_checks):
            QMessageBox.warning(self, "No inbox selected", "Select at least one inbox.")
            return
        self.accept()

    def selected_store_ids(self) -> set[str]:
        return {store_id for store_id, check in self.inbox_checks if check.isChecked()}


class EmailSearchWorker(QThread):
    results_ready = Signal(list, int, int, list, str)
    failed = Signal(str)
    cancelled = Signal()

    def __init__(
        self,
        query: str,
        email_filter: str = "",
        from_date: str = "",
        to_date: str = "",
        quick_filter: str = "",
        inbox_store_ids: list[str] | None = None,
        page: int = 0,
        page_size: int = 250,
    ) -> None:
        super().__init__()
        self.query = query.strip()
        self.email_filter = email_filter.strip().lower()
        self.from_date = from_date
        self.to_date = to_date
        self.quick_filter = quick_filter.strip().casefold()
        self.inbox_store_ids = inbox_store_ids or []
        self.page = page
        self.page_size = page_size
        self._cancel_requested = threading.Event()
        self._connection: sqlite3.Connection | None = None

    def cancel(self) -> None:
        self._cancel_requested.set()
        connection = self._connection
        if connection is not None:
            try:
                connection.interrupt()
            except sqlite3.Error:
                pass

    def run(self) -> None:
        try:
            connection = connect_database()
            self._connection = connection
            try:
                if self._cancel_requested.is_set():
                    self.cancelled.emit()
                    return

                has_fts = connection.execute(
                    "SELECT 1 FROM sqlite_master WHERE type='table' AND name='Email_Search'"
                ).fetchone() is not None

                # If FTS exists but is empty while the main table has data, rebuild it
                # so short terms don't fall back to a full LIKE scan.
                if has_fts:
                    fts_row = connection.execute("SELECT COUNT(*) FROM Email_Search").fetchone()
                    email_row = connection.execute("SELECT COUNT(*) FROM Email_Delivery").fetchone()
                    fts_count = fts_row[0] if fts_row else 0
                    email_count = email_row[0] if email_row else 0
                    if email_count > 0 and fts_count == 0:
                        logging.info("FTS table empty; rebuilding before search")
                        connection.execute(
                            "INSERT INTO Email_Search(Email_ID, Search_Text) "
                            "SELECT Email_ID, Search_Text FROM Email_Delivery"
                        )
                        connection.commit()

                conditions: list[str] = []
                parameters: list[Any] = []
                highlight_terms: list[str] = []

                if self.query:
                    terms = parse_search_terms(self.query)
                    logging.info("Search terms (normalized): %s", terms)
                    for term in terms:
                        highlight_terms.append(term)
                        recipient_tokens = term.split()
                        recipient_match = " AND ".join(
                            "(e.To_Recipients LIKE ? OR e.Cc_Recipients LIKE ?)"
                            for _ in recipient_tokens
                        )
                        recipient_parameters = [
                            pattern
                            for token in recipient_tokens
                            for pattern in (f"%{token}%", f"%{token}%")
                        ]
                        if has_fts:
                            conditions.append(
                                "(e.Email_ID IN (SELECT CAST(s.Email_ID AS INTEGER) "
                                "FROM Email_Search s WHERE Email_Search MATCH ?) "
                                f"OR ({recipient_match}))"
                            )
                            parameters.append(term)
                            parameters.extend(recipient_parameters)
                        else:
                            conditions.append(f"(e.Search_Text LIKE ? OR ({recipient_match}))")
                            parameters.append(f"%{term}%")
                            parameters.extend(recipient_parameters)

                email_filter_term = ""
                if self.email_filter:
                    email_term = self.email_filter.casefold().strip()
                    if email_term:
                        email_filter_term = email_term
                        highlight_terms.append(email_term)
                        conditions.append("""
                            (e.Sender_Email LIKE ? OR e.Sender LIKE ? 
                             OR e.To_Recipients LIKE ? OR e.Cc_Recipients LIKE ?)
                        """)
                        like_param = f"%{email_term}%"
                        parameters.extend([like_param] * 4)

                if self.from_date:
                    conditions.append("""
                        date(COALESCE(NULLIF(e.Received_Date, ''), NULLIF(e.Sent_Date, ''))) >= ?
                    """)
                    parameters.append(self.from_date)

                if self.to_date:
                    conditions.append("""
                        date(COALESCE(NULLIF(e.Received_Date, ''), NULLIF(e.Sent_Date, ''))) <= ?
                    """)
                    parameters.append(self.to_date)

                if self.inbox_store_ids:
                    placeholders = ", ".join("?" for _ in self.inbox_store_ids)
                    conditions.append(f"e.Store_ID IN ({placeholders})")
                    parameters.extend(self.inbox_store_ids)

                if self.quick_filter:
                    quick_pattern = f"%{self.quick_filter}%"
                    conditions.append("""
                        (e.Received_Date LIKE ? OR e.Sender LIKE ? OR e.Sender_Email LIKE ?
                         OR e.Subject LIKE ? OR e.Folder LIKE ? OR e.Account_Email LIKE ?
                         OR e.Extra_Notes LIKE ? OR EXISTS (
                             SELECT 1 FROM Email_Attachment a
                              WHERE a.Email_ID = e.Email_ID AND a.Filename LIKE ?
                         ))
                    """)
                    parameters.extend([quick_pattern] * 8)

                where_clause = f"WHERE {' AND '.join(conditions)}" if conditions else ""
                total_count = int(connection.execute(
                    f"SELECT COUNT(*) FROM Email_Delivery e {where_clause}",
                    parameters,
                ).fetchone()[0])
                page_count = max(1, (total_count + self.page_size - 1) // self.page_size)
                self.page = min(self.page, page_count - 1)

                # Step 1: Get only the Email_IDs for this page. This avoids running
                # the attachment subquery for every row in the table.
                id_sql = f"""SELECT e.Email_ID
                             FROM Email_Delivery e
                             {where_clause}
                             ORDER BY COALESCE(NULLIF(e.Received_Date, ''), e.Sent_Date) DESC,
                                      e.Email_ID DESC
                             LIMIT ? OFFSET ?"""
                id_rows = connection.execute(
                    id_sql,
                    [*parameters, self.page_size, self.page * self.page_size],
                ).fetchall()
                page_ids = [int(row[0]) for row in id_rows]

                if not page_ids:
                    rows = []
                else:
                    # Step 2: Fetch full details (including attachments) only for the
                    # IDs on this page — at most `page_size` rows instead of every match.
                    id_placeholders = ", ".join("?" for _ in page_ids)
                    sql = f"""SELECT e.Email_ID, e.Entry_ID, e.Store_ID, e.Account_Email, e.Folder,
                                      e.Subject, e.Sender, e.Sender_Email,
                                      e.To_Recipients, e.Cc_Recipients,
                                      e.Received_Date, e.Sent_Date, e.Body, e.Extra_Notes,
                                      (SELECT GROUP_CONCAT(a.Filename || ' (' || a.Legibility || ')', ', ')
                                         FROM Email_Attachment a
                                        WHERE a.Email_ID = e.Email_ID) AS Attachments
                              FROM Email_Delivery e
                              WHERE e.Email_ID IN ({id_placeholders})
                              ORDER BY COALESCE(NULLIF(e.Received_Date, ''), e.Sent_Date) DESC,
                                       e.Email_ID DESC"""
                    rows = connection.execute(sql, page_ids).fetchall()
                results = [dict(row) for row in rows]

                legibility_by_email_id = _fetch_attachment_legibility(
                    connection,
                    [int(row["Email_ID"]) for row in results],
                )
                for result in results:
                    email_id = int(result["Email_ID"])
                    result["Legibility"] = legibility_by_email_id.get(email_id, "Unknown")

                if self._cancel_requested.is_set():
                    self.cancelled.emit()
                    return

                logging.info("Search returned %d results", len(results))
                self.results_ready.emit(
                    results, total_count, self.page, highlight_terms, email_filter_term
                )
            finally:
                self._connection = None
                connection.close()
        except Exception as error:
            if self._cancel_requested.is_set():
                self.cancelled.emit()
                return
            logging.exception("Search failed")
            self.failed.emit(str(error))


def _fetch_attachment_legibility(
    connection: sqlite3.Connection,
    email_ids: list[int],
) -> dict[int, str]:
    legibility_by_email_id: dict[int, str] = {}
    batch_size = 900
    for start in range(0, len(email_ids), batch_size):
        batch = email_ids[start:start + batch_size]
        placeholders = ", ".join("?" for _ in batch)
        rows = connection.execute(
            f"""SELECT Email_ID, Legibility
                  FROM Email_Attachment
                 WHERE Email_ID IN ({placeholders}) AND Legibility != ''
                 ORDER BY Email_ID,
                          CASE Legibility
                              WHEN 'None' THEN 1
                              WHEN 'Partial' THEN 2
                              WHEN 'Unsupported' THEN 3
                              ELSE 4
                          END""",
            batch,
        ).fetchall()
        for row in rows:
            legibility_by_email_id.setdefault(int(row["Email_ID"]), row["Legibility"])
    return legibility_by_email_id


# ──────────────────────────────────────────────────────────────────────
# UI COMPONENTS
# ──────────────────────────────────────────────────────────────────────
class LogsWindow(QDialog):
    closed = Signal()

    def __init__(self, qt_handler: QtLogHandler, parent=None):
        super().__init__(parent)
        self.qt_handler = qt_handler
        self.setWindowTitle("Email Search - Logs")
        self.resize(800, 500)
        self.setWindowFlags(Qt.WindowType.Window | Qt.WindowType.WindowStaysOnTopHint)
        
        layout = QVBoxLayout(self)
        
        toolbar = QHBoxLayout()
        self.clear_btn = QPushButton("Clear")
        toolbar.addWidget(self.clear_btn)
        
        self.level_filter = QCheckBox("Show DEBUG")
        self.level_filter.setChecked(False)
        toolbar.addWidget(self.level_filter)
        toolbar.addStretch()
        
        self.close_btn = QPushButton("Close")
        self.close_btn.clicked.connect(self.hide)
        toolbar.addWidget(self.close_btn)
        layout.addLayout(toolbar)
        
        self.log_view = QTextEdit()
        self.log_view.setReadOnly(True)
        self.log_view.setFontFamily("Consolas")
        self.log_view.setFontPointSize(9)
        self.log_view.setLineWrapMode(QTextEdit.LineWrapMode.NoWrap)
        layout.addWidget(self.log_view)
        
        self.clear_btn.clicked.connect(self.log_view.clear)
        
        self._level_colors = {
            logging.DEBUG: "#888888",
            logging.INFO: "#000000",
            logging.WARNING: "#cc7700",
            logging.ERROR: "#cc0000",
            logging.CRITICAL: "#aa0000",
        }
        
        self.qt_handler.log_signal.connect(self._append_log)
        
    def _append_log(self, message: str, level: int):
        if not self.level_filter.isChecked() and level == logging.DEBUG:
            return
        color = self._level_colors.get(level, "#000000")
        import html as html_mod
        safe_msg = html_mod.escape(message)
        self.log_view.append(f'<span style="color:{color}">{safe_msg}</span>')
        scrollbar = self.log_view.verticalScrollBar()
        scrollbar.setValue(scrollbar.maximum())
        
    def closeEvent(self, event):
        self.hide()
        self.closed.emit()
        event.ignore()


class MoreInfoDialog(QDialog):
    def __init__(
        self,
        record: dict,
        parent=None,
        highlight_terms: list[str] | None = None,
        database_path: Path | None = None,
    ):
        super().__init__(parent)
        self.record = record
        self.highlight_terms = highlight_terms or []
        self.setWindowTitle(f"Email Details - {record.get('Subject', 'No Subject')}")
        self.resize(900, 700)
        
        layout = QVBoxLayout(self)
        
        header_frame = QFrame()
        header_frame.setFrameStyle(QFrame.Shape.StyledPanel)
        header_layout = QVBoxLayout(header_frame)
        
        fields = [
            ("Received", record.get("Received_Date", "")),
            ("From", f"{record.get('Sender', '')} <{record.get('Sender_Email', '')}>".strip()),
            ("Subject", record.get("Subject", "")),
            ("Folder", record.get("Folder", "")),
            ("Account", record.get("Account_Email", "")),
            ("Sent", record.get("Sent_Date", "")),
        ]
        
        for label, value in fields:
            row = QHBoxLayout()
            lbl = QLabel(f"<b>{label}:</b>")
            lbl.setFixedWidth(80)
            val = QLabel(_highlight_terms_in_html(value or "", self.highlight_terms))
            val.setTextFormat(Qt.TextFormat.RichText)
            val.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
            val.setWordWrap(True)
            row.addWidget(lbl)
            row.addWidget(val, 1)
            header_layout.addLayout(row)
        
        layout.addWidget(header_frame)
        
        body_label = QLabel("<b>Message Body:</b>")
        layout.addWidget(body_label)
        
        self.body_text = QTextEdit()
        self.body_text.setReadOnly(True)
        self.body_text.setFontFamily("Consolas")
        self.body_text.setFontPointSize(9)
        body_content = record.get("Body", "") or "(empty)"
        self.body_text.setPlainText(body_content)
        self._apply_search_highlights(self.body_text)
        layout.addWidget(self.body_text, 1)
        
        email_id = record.get("Email_ID")
        if email_id:
            try:
                conn = connect_database(database_path)
                att_rows = conn.execute("""
                    SELECT Filename, Content_Type, Extracted_Text, Extra_Notes, Readable, Legibility
                    FROM Email_Attachment WHERE Email_ID = ?
                """, (email_id,)).fetchall()
                conn.close()
                
                if att_rows:
                    att_label = QLabel(f"<b>Attachments ({len(att_rows)}):</b>")
                    layout.addWidget(att_label)
                    
                    for att in att_rows:
                        att_frame = QFrame()
                        att_frame.setFrameStyle(QFrame.Shape.Box | QFrame.Shadow.Sunken)
                        att_layout = QVBoxLayout(att_frame)
                        
                        status = "✓ Readable" if att["Readable"] else "✗ Unreadable"
                        leg = att["Legibility"] or "Unknown"
                        extracted_text = str(att["Extracted_Text"] or "")
                        matching_terms = [
                            term for term in self.highlight_terms
                            if term.casefold() in extracted_text.casefold()
                        ]
                        match_status = " — <b>Search match</b>" if matching_terms else ""
                        filename = _highlight_terms_in_html(
                            str(att["Filename"]), self.highlight_terms
                        )
                        content_type = html.escape(str(att["Content_Type"] or ""))
                        att_header = QLabel(
                            f"📎 <b>{filename}</b> ({content_type}) — {status} — "
                            f"Legibility: {html.escape(str(leg))}{match_status}"
                        )
                        att_header.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
                        att_layout.addWidget(att_header)
                        
                        if att["Extra_Notes"]:
                            notes_lbl = QLabel(
                                f"<i>Notes: {html.escape(str(att['Extra_Notes']))}</i>"
                            )
                            notes_lbl.setWordWrap(True)
                            att_layout.addWidget(notes_lbl)
                        
                        if extracted_text:
                            ext_label = QLabel("<b>Extracted Text:</b>")
                            att_layout.addWidget(ext_label)
                            ext_text = QTextEdit()
                            ext_text.setReadOnly(True)
                            ext_text.setFontFamily("Consolas")
                            ext_text.setFontPointSize(8)
                            ext_text.setMaximumHeight(150)
                            ext_text.setPlainText(extracted_text)
                            self._apply_search_highlights(ext_text)
                            att_layout.addWidget(ext_text)
                        
                        layout.addWidget(att_frame)
            except Exception as e:
                logging.exception("Failed to load attachments for dialog")
        
        btns = QDialogButtonBox(QDialogButtonBox.StandardButton.Close)
        btns.rejected.connect(self.accept)
        layout.addWidget(btns)

    def _apply_search_highlights(self, text_edit: QTextEdit) -> None:
        selections: list[QTextEdit.ExtraSelection] = []
        document = text_edit.document()
        first_match: QTextCursor | None = None
        for term in dict.fromkeys(term for term in self.highlight_terms if term):
            cursor = QTextCursor(document)
            while True:
                match = document.find(term, cursor)
                if match.isNull():
                    break
                if first_match is None:
                    first_match = QTextCursor(match)
                selection = QTextEdit.ExtraSelection()
                selection.cursor = match
                selection.format.setBackground(QColor("#fff3cd"))
                selection.format.setForeground(QColor("#000000"))
                selections.append(selection)
                cursor.setPosition(match.selectionEnd())
        text_edit.setExtraSelections(selections)
        if first_match is not None:
            first_match.clearSelection()
            text_edit.setTextCursor(first_match)


class SearchHighlightDelegate(QStyledItemDelegate):
    highlight_marker = "background-color: #fff3cd"

    def paint(self, painter: Any, option: QStyleOptionViewItem, index: Any) -> None:
        text = str(index.data(Qt.ItemDataRole.DisplayRole) or "")
        if self.highlight_marker not in text:
            super().paint(painter, option, index)
            return

        style_option = QStyleOptionViewItem(option)
        self.initStyleOption(style_option, index)
        style_option.text = ""
        widget = style_option.widget
        style = widget.style() if widget is not None else QApplication.style()
        style.drawControl(
            QStyle.ControlElement.CE_ItemViewItem,
            style_option,
            painter,
            widget,
        )

        text_rect = style.subElementRect(
            QStyle.SubElement.SE_ItemViewItemText,
            style_option,
            widget,
        )
        if text_rect.isEmpty():
            return

        color_role = (
            QPalette.ColorRole.HighlightedText
            if style_option.state & QStyle.StateFlag.State_Selected
            else QPalette.ColorRole.Text
        )
        document = QTextDocument()
        document.setDocumentMargin(0)
        document.setDefaultFont(style_option.font)
        document.setDefaultStyleSheet(
            f"body {{ color: {style_option.palette.color(color_role).name()}; }}"
        )
        document.setHtml(text)
        document.setTextWidth(text_rect.width())

        painter.save()
        painter.setClipRect(text_rect)
        painter.translate(text_rect.topLeft())
        document.drawContents(painter)
        painter.restore()

    def sizeHint(self, option: QStyleOptionViewItem, index: Any) -> QSize:
        text = str(index.data(Qt.ItemDataRole.DisplayRole) or "")
        base_size = super().sizeHint(option, index)
        if self.highlight_marker not in text:
            return base_size

        document = QTextDocument()
        document.setDocumentMargin(0)
        document.setDefaultFont(option.font)
        document.setHtml(text)
        if option.rect.width() > 0:
            document.setTextWidth(option.rect.width())
        return QSize(base_size.width(), max(base_size.height(), int(document.size().height()) + 8))


class RecentEmailsDialog(QDialog):
    def __init__(self, database_path: Path, parent=None) -> None:
        super().__init__(parent)
        self.database_path = database_path
        self.setWindowTitle("Last 24 Hours Database")
        self.resize(1050, 620)

        layout = QVBoxLayout(self)
        self.status_label = QLabel(f"Database: {database_path}")
        self.status_label.setWordWrap(True)
        layout.addWidget(self.status_label)

        self.table = QTableWidget(0, 6)
        self.table.setHorizontalHeaderLabels([
            "Received", "Sent", "From", "Subject", "Folder", "Account"
        ])
        self.table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.table.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self.table.setAlternatingRowColors(True)
        self.table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.table.cellDoubleClicked.connect(self._open_email)
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.ResizeToContents)
        self.table.horizontalHeader().setStretchLastSection(True)
        layout.addWidget(self.table, 1)

        connection = connect_database(database_path)
        try:
            rows = connection.execute(
                """SELECT Email_ID, Received_Date, Sent_Date, Sender, Sender_Email,
                          Subject, Folder, Account_Email
                     FROM Email_Delivery
                    ORDER BY COALESCE(NULLIF(Received_Date, ''), NULLIF(Sent_Date, '')) DESC"""
            ).fetchall()
        finally:
            connection.close()

        self.status_label.setText(
            f"{len(rows):,} email(s) in the separate last-24-hours database: {database_path}"
        )
        self.table.setRowCount(len(rows))
        for row_index, row in enumerate(rows):
            values = (
                row["Received_Date"],
                row["Sent_Date"],
                f"{row['Sender']} <{row['Sender_Email']}>".strip(),
                row["Subject"],
                row["Folder"],
                row["Account_Email"],
            )
            for column, value in enumerate(values):
                item = QTableWidgetItem(str(value or ""))
                item.setToolTip(str(value or ""))
                if column == 0:
                    item.setData(Qt.ItemDataRole.UserRole, row["Email_ID"])
                self.table.setItem(row_index, column, item)

    def _open_email(self, row: int, _column: int) -> None:
        item = self.table.item(row, 0)
        if item is None:
            return
        email_id = item.data(Qt.ItemDataRole.UserRole)
        connection = connect_database(self.database_path)
        try:
            record = connection.execute(
                "SELECT * FROM Email_Delivery WHERE Email_ID = ?", (email_id,)
            ).fetchone()
        finally:
            connection.close()
        if record is not None:
            MoreInfoDialog(
                dict(record), self, database_path=self.database_path
            ).exec()

class LatestEmailDialog(QDialog):
    def __init__(
        self,
        subject: str,
        sender: str,
        sender_email: str,
        received: str,
        body_preview: str,
        parent=None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle("Latest Outlook Email")
        self.resize(700, 500)

        layout = QVBoxLayout(self)

        info = QLabel(
            f"<b>Subject:</b> {html.escape(subject or '(no subject)')}<br>"
            f"<b>From:</b> {html.escape(sender or '(unknown)')}"
            + (f" &lt;{html.escape(sender_email)}&gt;" if sender_email else "")
            + f"<br><b>Received:</b> {html.escape(received or '(unknown)')}"
        )
        info.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        info.setWordWrap(True)
        layout.addWidget(info)

        layout.addWidget(QLabel("<b>Body Preview (first 1,000 chars):</b>"))
        body_edit = QTextEdit()
        body_edit.setReadOnly(True)
        body_edit.setFontFamily("Consolas")
        body_edit.setFontPointSize(9)
        body_edit.setPlainText(body_preview or "(empty body)")
        layout.addWidget(body_edit, 1)

        btns = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok)
        btns.accepted.connect(self.accept)
        layout.addWidget(btns)


class EmailSearchWindow(QMainWindow):
    def __init__(self, qt_handler: QtLogHandler) -> None:
        super().__init__()
        self.qt_handler = qt_handler
        self.setWindowTitle(f"Shipping Email Search - Version {APP_VERSION}")
        self.resize(1400, 900)
        self.records: dict[int, dict[str, Any]] = {}
        self.all_results: list[dict[str, Any]] = []
        self._page_size = 250
        self._page_index = 0
        self._result_count = 0
        self._has_searched = False
        self._search_pending = False
        self._inbox_store_ids: set[str] = set()
        self._inbox_count = 0
        self._expanded_email_ids: set[int] = set()
        self.sync_worker: OutlookSyncWorker | None = None
        self.search_worker: EmailSearchWorker | None = None
        self.search_progress: QProgressDialog | None = None
        self._search_in_progress = False
        self._sync_in_progress = False
        self._database_ready = False
        self._stop_requested = False
        self._sync_finalizing = False
        self._active_full_scan = False
        self._search_after_sync = False
        self.logs_window = LogsWindow(qt_handler, self)
        self.logs_window.closed.connect(self._on_logs_closed)

        self.setStyleSheet("""
            QMainWindow { background: #fafafa; }
            QLabel { color: #333; }
            QLineEdit {
                border: 1px solid #aaa;
                padding: 6px;
                background: white;
                selection-background-color: #3399ff;
            }
            QPushButton {
                border: 1px solid #aaa;
                background: #f0f0f0;
                padding: 6px 12px;
            }
            QPushButton:hover { background: #e0e0e0; }
            QPushButton:pressed { background: #d0d0d0; }
            QPushButton:disabled { color: #888; background: #f5f5f5; }
            QTableWidget {
                border: 1px solid #ccc;
                background: white;
                gridline-color: #eee;
                selection-background-color: #3399ff;
                selection-color: white;
            }
            QHeaderView::section {
                background: #f0f0f0;
                border: 1px solid #ddd;
                padding: 6px;
                font-weight: bold;
            }
            QTextEdit {
                border: 1px solid #ccc;
                background: white;
                font-family: Consolas, monospace;
            }
            QMenu {
                border: 1px solid #ccc;
                background: white;
            }
            QMenu::item:selected { background: #3399ff; color: white; }
            QCheckBox { spacing: 6px; }
        """)

        central = QWidget()
        layout = QVBoxLayout(central)
        layout.setSpacing(8)
        layout.setContentsMargins(12, 12, 12, 8)
        self.setCentralWidget(central)

        # Title bar
        title_bar = QHBoxLayout()
        title = QLabel(f"Shipping Email Search - Version {APP_VERSION}")
        title.setStyleSheet("font-size: 14pt; font-weight: bold;")
        title_bar.addWidget(title)
        title_bar.addStretch(1)

        self.expand_all_button = QPushButton("Expand All")
        self.expand_all_button.clicked.connect(self._toggle_expand_all)
        title_bar.addWidget(self.expand_all_button)
        
        self.refresh_button = QPushButton("Refresh")
        self.refresh_button.setIcon(self.style().standardIcon(QStyle.StandardPixmap.SP_BrowserReload))
        self.refresh_button.clicked.connect(self._sync_outlook)
        title_bar.addWidget(self.refresh_button)

        self.refresh_range_button = QPushButton("Refresh Range...")
        self.refresh_range_button.setToolTip(
            "Re-import Outlook items within a specific date range.\n"
            "Useful if you suspect emails from certain dates were missed."
        )
        self.refresh_range_button.clicked.connect(self._sync_outlook_date_range)
        title_bar.addWidget(self.refresh_range_button)

        self.recent_emails_button = QPushButton("Last 24 Hours")
        self.recent_emails_button.setToolTip(
            "Import mail from the last 24 hours into a separate database and open it."
        )
        self.recent_emails_button.clicked.connect(self._sync_last_24_hours)
        title_bar.addWidget(self.recent_emails_button)
        self.latest_email_button = QPushButton("Latest Email")
        self.latest_email_button.setToolTip(
            "Read the newest message from the default Outlook Inbox.\n"
            "This does not touch the database; it only proves Outlook access works."
        )
        self.latest_email_button.clicked.connect(self._show_latest_email)
        title_bar.addWidget(self.latest_email_button)

        self.full_scan_button = QPushButton("Full Scan")
        self.full_scan_button.setToolTip(
            "Check every selected Outlook folder for messages missing from the database.\n"
            "This is slow and will resend old mail to the importer. Use Refresh for new mail only."
        )
        self.full_scan_button.clicked.connect(self._confirm_full_scan)
        title_bar.addWidget(self.full_scan_button)

        self.stop_sync_button = QPushButton("Stop Import")
        self.stop_sync_button.setToolTip("Finish saving the current email, then stop the Outlook scan")
        self.stop_sync_button.setEnabled(False)
        self.stop_sync_button.clicked.connect(self._stop_sync)
        title_bar.addWidget(self.stop_sync_button)
        
        self.logs_button = QPushButton("Show Logs")
        self.logs_button.setIcon(self.style().standardIcon(QStyle.StandardPixmap.SP_FileDialogDetailedView))
        self.logs_button.setCheckable(True)
        self.logs_button.toggled.connect(self._toggle_logs_window)
        title_bar.addWidget(self.logs_button)
        
        layout.addLayout(title_bar)

        # SEARCH ROW
        search_row = QHBoxLayout()
        search_row.setSpacing(8)

        self.search_edit = QLineEdit()
        self.search_edit.setPlaceholderText("Search subject, message, sender, recipient, or attachment text; all words must match")
        self.search_edit.setMinimumHeight(32)
        self.search_edit.returnPressed.connect(self._search)
        search_row.addWidget(self.search_edit, 1)

        self.search_button = QPushButton("Search")
        self.search_button.setIcon(self.style().standardIcon(QStyle.StandardPixmap.SP_FileDialogContentsView))
        self.search_button.setMinimumHeight(32)
        self.search_button.clicked.connect(self._search)
        search_row.addWidget(self.search_button)

        self.show_all_button = QPushButton("Show All")
        self.show_all_button.setToolTip("Show every email matching the active filters")
        self.show_all_button.setMinimumHeight(32)
        self.show_all_button.clicked.connect(lambda: self._search(allow_all=True))
        search_row.addWidget(self.show_all_button)

        layout.addLayout(search_row)

        # EMAIL FILTER ROW
        email_row = QHBoxLayout()
        email_row.setSpacing(6)

        email_label = QLabel("Sender / recipient:")
        email_row.addWidget(email_label)

        self.email_filter_edit = QLineEdit()
        self.email_filter_edit.setPlaceholderText("Match a sender or recipient name or address")
        self.email_filter_edit.setClearButtonEnabled(True)
        self.email_filter_edit.returnPressed.connect(self._search)
        email_row.addWidget(self.email_filter_edit, 1)

        layout.addLayout(email_row)

        # DATE FILTER ROW
        filter_row = QHBoxLayout()
        filter_row.setSpacing(6)

        filter_label = QLabel("Date range:")
        filter_row.addWidget(filter_label)

        self.from_date_enabled = QCheckBox("On or after")
        self.from_date = QDateEdit(QDate.currentDate().addMonths(-1))
        self.from_date.setCalendarPopup(True)
        self.from_date.setDisplayFormat("yyyy-MM-dd")
        self.from_date.setEnabled(False)
        self.from_date_enabled.toggled.connect(self.from_date.setEnabled)
        self.from_date_enabled.toggled.connect(self._filters_changed)
        self.from_date.dateChanged.connect(self._filters_changed)
        filter_row.addWidget(self.from_date_enabled)
        filter_row.addWidget(self.from_date)

        self.to_date_enabled = QCheckBox("On or before")
        self.to_date = QDateEdit(QDate.currentDate())
        self.to_date.setCalendarPopup(True)
        self.to_date.setDisplayFormat("yyyy-MM-dd")
        self.to_date.setEnabled(False)
        self.to_date_enabled.toggled.connect(self.to_date.setEnabled)
        self.to_date_enabled.toggled.connect(self._filters_changed)
        self.to_date.dateChanged.connect(self._filters_changed)
        filter_row.addWidget(self.to_date_enabled)
        filter_row.addWidget(self.to_date)

        self.inbox_filter_button = QPushButton("Inboxes: All")
        self.inbox_filter_button.setToolTip("Choose one or more Outlook mailboxes")
        self.inbox_filter_button.clicked.connect(self._choose_inboxes)
        filter_row.addWidget(self.inbox_filter_button)

        self.clear_filter_button = QPushButton("Clear Filters")
        self.clear_filter_button.setVisible(False)
        self.clear_filter_button.clicked.connect(self._clear_filter)
        filter_row.addWidget(self.clear_filter_button)

        filter_row.addStretch(1)
        layout.addLayout(filter_row)

        # QUICK FILTER ROW
        quick_filter_row = QHBoxLayout()
        quick_filter_row.setSpacing(6)
        
        quick_filter_label = QLabel("Filter Results:")
        quick_filter_label.setFixedWidth(80)
        quick_filter_row.addWidget(quick_filter_label)
        
        self.filter_edit = QLineEdit()
        self.filter_edit.setPlaceholderText("Narrow displayed results by sender, subject, folder, or attachment")
        self.filter_edit.setClearButtonEnabled(True)
        self.filter_search_timer = QTimer(self)
        self.filter_search_timer.setSingleShot(True)
        self.filter_search_timer.setInterval(300)
        self.filter_search_timer.timeout.connect(lambda: self._search(allow_all=True))
        self.filter_edit.textChanged.connect(self._schedule_filter_search)
        quick_filter_row.addWidget(self.filter_edit, 1)
        
        layout.addLayout(quick_filter_row)

        # TABLE
        self.table = QTableWidget(0, 10)
        self.table.setHorizontalHeaderLabels([
            "Received", "From", "Subject", "Folder", "Account", 
            "Attachments", "Legibility", "Extra Notes", "", ""
        ])
        self.table.setColumnHidden(8, True)
        self.table.setColumnHidden(9, True)
        self.table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.table.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self.table.setAlternatingRowColors(True)
        self.table.setWordWrap(True)
        self.table.verticalHeader().setDefaultSectionSize(34)
        self.table.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.table.customContextMenuRequested.connect(self._show_context_menu)
        self.table.cellDoubleClicked.connect(self._on_cell_double_clicked)
        self.table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.table.itemChanged.connect(self._save_extra_notes)
        
        header = self.table.horizontalHeader()
        for column in range(self.table.columnCount()):
            header.setSectionResizeMode(column, QHeaderView.ResizeMode.Interactive)
        header.setStretchLastSection(False)
        self.table_column_base_widths = (140, 160, 200, 145, 145, 130, 95, 190)
        self.table_column_stretch_weights = (0, 1, 3, 1, 1, 1, 0, 3)
        
        self.table.setItemDelegate(SearchHighlightDelegate())
        
        layout.addWidget(self.table, 1)

        page_row = QHBoxLayout()
        self.previous_page_button = QPushButton("Previous")
        self.previous_page_button.setEnabled(False)
        self.previous_page_button.clicked.connect(self._previous_page)
        page_row.addWidget(self.previous_page_button)
        self.page_status_label = QLabel("No results")
        page_row.addWidget(self.page_status_label)
        self.next_page_button = QPushButton("Next")
        self.next_page_button.setEnabled(False)
        self.next_page_button.clicked.connect(self._next_page)
        page_row.addWidget(self.next_page_button)
        page_row.addStretch(1)
        layout.addLayout(page_row)

        # Status
        db_path = get_database_path()
        self.status_label = QLabel(f"Database: {db_path.name} ({db_path.parent})")
        if MAX_DAYS_BACK > 0:
            self.status_label.setText(f"{self.status_label.text()} | Scan limit: {MAX_DAYS_BACK} days")
        self.status_label.setStyleSheet("color: #666; font-size: 8pt; padding: 4px;")
        layout.addWidget(self.status_label)

        self._update_action_buttons()
        QTimer.singleShot(100, self._initialize_and_refresh)

    def resizeEvent(self, event: Any) -> None:
        super().resizeEvent(event)
        self._resize_table_columns()

    def _resize_table_columns(self) -> None:
        if not hasattr(self, "table_column_base_widths"):
            return
        for _ in range(2):
            available_width = self.table.viewport().width()
            if available_width <= 0:
                return

            base_total = sum(self.table_column_base_widths)
            if available_width < base_total:
                widths = [
                    available_width * base_width // base_total
                    for base_width in self.table_column_base_widths
                ]
            else:
                extra_width = available_width - base_total
                weight_total = sum(self.table_column_stretch_weights)
                widths = [
                    base_width + extra_width * weight // weight_total
                    for base_width, weight in zip(
                        self.table_column_base_widths,
                        self.table_column_stretch_weights,
                    )
                ]
            widths[-1] += available_width - sum(widths)
            for column, width in enumerate(widths):
                self.table.setColumnWidth(column, width)

            for row in range(self.table.rowCount()):
                id_item = self.table.item(row, 8)
                if id_item is not None and int(id_item.text()) in self._expanded_email_ids:
                    self.table.resizeRowToContents(row)

    def _update_expand_button(self) -> None:
        visible_ids = []
        for row in range(self.table.rowCount()):
            id_item = self.table.item(row, 8)
            if id_item is not None:
                visible_ids.append(int(id_item.text()))
        all_expanded = bool(visible_ids) and all(
            email_id in self._expanded_email_ids for email_id in visible_ids
        )
        self.expand_all_button.setText("Collapse All" if all_expanded else "Expand All")
        self.expand_all_button.setEnabled(bool(visible_ids))

    def _set_row_expanded(self, row: int, expanded: bool) -> None:
        id_item = self.table.item(row, 8)
        if id_item is None:
            return
        email_id = int(id_item.text())
        if expanded:
            self._expanded_email_ids.add(email_id)
            self.table.resizeRowToContents(row)
        else:
            self._expanded_email_ids.discard(email_id)
            self.table.setRowHeight(row, self.table.verticalHeader().defaultSectionSize())
        self._resize_table_columns()
        self._update_expand_button()

    def _toggle_expand_all(self) -> None:
        should_expand = self.expand_all_button.text() == "Expand All"
        for row in range(self.table.rowCount()):
            id_item = self.table.item(row, 8)
            if id_item is None:
                continue
            email_id = int(id_item.text())
            if should_expand:
                self._expanded_email_ids.add(email_id)
                self.table.resizeRowToContents(row)
            else:
                self._expanded_email_ids.discard(email_id)
                self.table.setRowHeight(row, self.table.verticalHeader().defaultSectionSize())
        self._resize_table_columns()
        self._update_expand_button()

    def _save_extra_notes(self, item: QTableWidgetItem) -> None:
        if item.column() != 7:
            return
        id_item = self.table.item(item.row(), 8)
        if id_item is None:
            return
        email_id = int(id_item.text())
        record = self.records.get(email_id)
        if record is None:
            return
        previous_notes = str(record.get("Extra_Notes", "") or "")
        connection: sqlite3.Connection | None = None
        try:
            connection = connect_database()
            cursor = connection.execute(
                "UPDATE Email_Delivery SET Extra_Notes = ? WHERE Email_ID = ?",
                (item.text(), email_id),
            )
            if cursor.rowcount != 1:
                raise RuntimeError(f"Email record {email_id} no longer exists.")
            connection.commit()
            record["Extra_Notes"] = item.text()
            item.setToolTip(item.text())
        except Exception as error:
            if connection is not None:
                connection.rollback()
            logging.exception("Failed to save extra notes for email %d", email_id)
            self.table.blockSignals(True)
            item.setText(previous_notes)
            self.table.blockSignals(False)
            QMessageBox.warning(self, "Could not save notes", str(error))
        finally:
            if connection is not None:
                connection.close()

    def _toggle_logs_window(self, checked: bool):
        if checked:
            self.logs_window.show()
            self.logs_button.setText("Hide Logs")
        else:
            self.logs_window.hide()
            self.logs_button.setText("Show Logs")

    def _on_logs_closed(self):
        self.logs_button.blockSignals(True)
        self.logs_button.setChecked(False)
        self.logs_button.setText("Show Logs")
        self.logs_button.blockSignals(False)

    def _initialize_and_refresh(self) -> None:
        try:
            db_path = get_database_path()
            logging.info("Database path selected: %s", db_path)
            self.status_label.setText(
                f"Database: {db_path.name} | Preparing database and connecting to Outlook..."
            )
            self._sync_outlook()
        except Exception as error:
            logging.exception("Database initialization failed")
            QMessageBox.critical(self, "Database error", str(error))
            self.status_label.setText(f"Database error: {error}")

    def _search(self, allow_all: bool = False, keep_page: bool = False) -> None:
        if self._search_in_progress:
            self._search_pending = True
            return
        query = self.search_edit.text().strip()
        email_filter = self.email_filter_edit.text().strip()
        quick_filter = self.filter_edit.text().strip()
        from_date = ""
        to_date = ""

        if self.from_date_enabled.isChecked():
            from_date = self.from_date.date().toString("yyyy-MM-dd")
        if self.to_date_enabled.isChecked():
            to_date = self.to_date.date().toString("yyyy-MM-dd")

        if (
            not query and not email_filter and not quick_filter and not from_date and not to_date
            and not self._inbox_store_ids and not allow_all
        ):
            QMessageBox.information(
                self, "Search", "Enter search terms, choose inboxes, enable a date filter, or select Show All."
            )
            return

        if from_date and to_date and from_date > to_date:
            self.status_label.setText("Start date must be on or before end date.")
            return

        if not keep_page:
            self._page_index = 0

        self._search_in_progress = True
        self._update_action_buttons()
        self.status_label.setText("Searching the database...")
        logging.info(
            "Search query: '%s' | Email filter: '%s' | Quick filter: '%s' | Date: %s to %s | Inbox count: %d | Page: %d",
            query, email_filter, quick_filter, from_date, to_date,
            len(self._inbox_store_ids), self._page_index + 1,
        )

        progress = QProgressDialog("Searching the email database...", "Cancel", 0, 0, self)
        self.search_progress = progress
        progress.setWindowTitle("Searching")
        progress.setWindowModality(Qt.WindowModality.NonModal)
        progress.setMinimumDuration(0)
        progress.setAutoClose(False)
        progress.setAutoReset(False)
        progress.show()

        worker = EmailSearchWorker(
            query,
            email_filter,
            from_date,
            to_date,
            quick_filter,
            sorted(self._inbox_store_ids),
            self._page_index,
            self._page_size,
        )
        self.search_worker = worker
        worker.results_ready.connect(self._show_results)
        worker.failed.connect(self._search_failed)
        worker.cancelled.connect(self._search_cancelled)
        progress.canceled.connect(worker.cancel)
        worker.start()

    def _show_results(
        self,
        results: list[dict[str, Any]],
        total_count: int,
        page: int,
        highlight_terms: list[str],
        email_filter_term: str,
    ) -> None:
        if self.search_progress is not None:
            self.search_progress.close()
            self.search_progress = None
        self._search_in_progress = False
        self._update_action_buttons()
        self.all_results = results
        self._result_count = total_count
        self._page_index = page
        self._has_searched = True
        self._highlight_terms = highlight_terms
        self._email_filter_term = email_filter_term
        self.records = {int(row["Email_ID"]): row for row in results}
        self._populate_table(results)
        first_result = page * self._page_size + 1 if total_count else 0
        last_result = min((page + 1) * self._page_size, total_count)
        self.page_status_label.setText(
            f"{first_result:,}-{last_result:,} of {total_count:,} emails"
            if total_count else "0 emails"
        )
        self.previous_page_button.setEnabled(page > 0)
        self.next_page_button.setEnabled((page + 1) * self._page_size < total_count)
        self.status_label.setText(
            f"Showing {first_result:,}-{last_result:,} of {total_count:,} email(s). "
            "Double-click row for details. Edit Extra Notes column."
            if total_count else "No emails match the current search and filters."
        )
        if self._search_pending:
            self._search_pending = False
            QTimer.singleShot(0, lambda: self._search(allow_all=True))
        elif self._search_after_sync and not self._sync_in_progress:
            self._search_after_sync = False
            QTimer.singleShot(0, lambda: self._search(allow_all=True))

    def _choose_inboxes(self) -> None:
        connection: sqlite3.Connection | None = None
        try:
            connection = connect_database()
            rows = connection.execute(
                """SELECT Store_ID, MAX(NULLIF(Account_Email, '')), MIN(Folder)
                     FROM Email_Delivery
                    WHERE Store_ID != ''
                    GROUP BY Store_ID
                    ORDER BY MAX(NULLIF(Account_Email, '')), MIN(Folder)"""
            ).fetchall()
        except Exception as error:
            logging.exception("Could not load inbox list")
            QMessageBox.warning(self, "Inbox filter unavailable", str(error))
            return
        finally:
            if connection is not None:
                connection.close()

        inboxes = []
        for store_id, account_email, folder in rows:
            label = str(account_email or str(folder or "Mailbox").split("/")[0])
            inboxes.append((str(store_id), label))
        label_counts: dict[str, int] = {}
        for _, label in inboxes:
            label_counts[label] = label_counts.get(label, 0) + 1
        inboxes = [
            (store_id, f"{label} [{store_id[-8:]}]" if label_counts[label] > 1 else label)
            for store_id, label in inboxes
        ]
        if not inboxes:
            QMessageBox.information(self, "Inbox filter", "No mailbox data is available yet. Import emails first.")
            return

        dialog = InboxFilterDialog(inboxes, self._inbox_store_ids, self)
        if dialog.exec() != QDialog.DialogCode.Accepted:
            return
        selected_store_ids = dialog.selected_store_ids()
        all_store_ids = {store_id for store_id, _ in inboxes}
        self._inbox_store_ids = set() if selected_store_ids == all_store_ids else selected_store_ids
        self._inbox_count = len(inboxes)
        self._update_inbox_filter_button()
        self._filters_changed()

    def _update_inbox_filter_button(self) -> None:
        if not self._inbox_store_ids:
            label = "Inboxes: All"
        else:
            label = f"Inboxes: {len(self._inbox_store_ids)} selected"
        self.inbox_filter_button.setText(label)

    def _filters_changed(self, *_: Any) -> None:
        has_filters = bool(
            self.filter_edit.text().strip()
            or self.from_date_enabled.isChecked()
            or self.to_date_enabled.isChecked()
            or self._inbox_store_ids
        )
        self.clear_filter_button.setVisible(has_filters)
        if self._has_searched:
            self._page_index = 0
            self._search(allow_all=True)

    def _schedule_filter_search(self) -> None:
        self.clear_filter_button.setVisible(
            bool(self.filter_edit.text().strip())
            or self.from_date_enabled.isChecked()
            or self.to_date_enabled.isChecked()
            or bool(self._inbox_store_ids)
        )
        if self._has_searched:
            self._page_index = 0
            self.filter_search_timer.start()

    def _previous_page(self) -> None:
        if self._page_index > 0:
            self._page_index -= 1
            self._search(allow_all=True, keep_page=True)

    def _next_page(self) -> None:
        if (self._page_index + 1) * self._page_size < self._result_count:
            self._page_index += 1
            self._search(allow_all=True, keep_page=True)

    def _current_highlight_terms(self) -> list[str]:
        terms = getattr(self, "_highlight_terms", [])
        email_filter_term = getattr(self, "_email_filter_term", "")
        all_terms = terms + ([email_filter_term] if email_filter_term else [])
        return list(dict.fromkeys(term for term in all_terms if term))

    def _populate_table(self, results: list[dict[str, Any]]) -> None:
        self._resize_table_columns()
        self.table.setRowCount(len(results))
        self.table.blockSignals(True)
        highlight_terms = self._current_highlight_terms()

        for row_index, record in enumerate(results):
            sender = record["Sender"]
            if record["Sender_Email"] and record["Sender_Email"].casefold() not in sender.casefold():
                sender = f"{sender} <{record['Sender_Email']}>".strip()
            
            legibility = record.get("Legibility", "Unknown") or "Unknown"
            
            account = record.get("Account_Email", "") or "Unknown"
            attachments = record.get("Attachments", "") or ""
            
            values = (
                record["Received_Date"] or record["Sent_Date"],
                sender,
                record["Subject"],
                record["Folder"],
                account,
                attachments,
                legibility,
                record["Extra_Notes"] or "",
                str(record["Email_ID"]),
                record["Store_ID"],
            )
            for column, value in enumerate(values):
                display_value = str(value)
                if highlight_terms and column in (1, 2, 3, 4, 5):
                    display_value = _highlight_terms_in_html(display_value, highlight_terms)
                item = QTableWidgetItem(display_value)
                item.setToolTip(str(value))
                if column == 2:
                    item.setData(Qt.ItemDataRole.UserRole, record["Entry_ID"])
                if column != 7:
                    item.setFlags(item.flags() & ~Qt.ItemFlag.ItemIsEditable)
                self.table.setItem(row_index, column, item)
            if int(record["Email_ID"]) in self._expanded_email_ids:
                self.table.resizeRowToContents(row_index)
        self.table.blockSignals(False)
        self._resize_table_columns()
        self._update_expand_button()

    def _clear_filter(self) -> None:
        if not hasattr(self, 'filter_edit'):
            return
        self.filter_search_timer.stop()
        self.filter_edit.blockSignals(True)
        self.from_date_enabled.blockSignals(True)
        self.to_date_enabled.blockSignals(True)
        self.filter_edit.clear()
        self.from_date_enabled.setChecked(False)
        self.to_date_enabled.setChecked(False)
        self.from_date.setEnabled(False)
        self.to_date.setEnabled(False)
        self.filter_edit.blockSignals(False)
        self.from_date_enabled.blockSignals(False)
        self.to_date_enabled.blockSignals(False)
        self._inbox_store_ids.clear()
        self._update_inbox_filter_button()
        self._filters_changed()

    def _search_failed(self, error: str) -> None:
        if self.search_progress is not None:
            self.search_progress.close()
            self.search_progress = None
        self._search_in_progress = False
        self._search_pending = False
        self._search_after_sync = False
        self._update_action_buttons()
        self.status_label.setText("Search failed.")
        QMessageBox.critical(self, "Search failed", error)

    def _search_cancelled(self) -> None:
        if self.search_progress is not None:
            self.search_progress.close()
            self.search_progress = None
        self._search_in_progress = False
        self._search_pending = False
        self._search_after_sync = False
        self.search_worker = None
        self._update_action_buttons()
        self.status_label.setText("Search cancelled.")

    def _sync_outlook_date_range(self) -> None:
        if self._sync_in_progress:
            return
        dialog = QDialog(self)
        dialog.setWindowTitle("Refresh by Date Range")
        dialog.resize(400, 220)
        layout = QVBoxLayout(dialog)

        layout.addWidget(QLabel("From date:"))
        from_date = QDateEdit(QDate.currentDate().addDays(-7))
        from_date.setCalendarPopup(True)
        from_date.setDisplayFormat("yyyy-MM-dd")
        layout.addWidget(from_date)

        layout.addWidget(QLabel("To date:"))
        to_date = QDateEdit(QDate.currentDate())
        to_date.setCalendarPopup(True)
        to_date.setDisplayFormat("yyyy-MM-dd")
        layout.addWidget(to_date)

        buttons = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel
        )
        buttons.accepted.connect(dialog.accept)
        buttons.rejected.connect(dialog.reject)
        layout.addWidget(buttons)

        if dialog.exec() != QDialog.DialogCode.Accepted:
            return

        start = from_date.date().toString("yyyy-MM-dd")
        end = to_date.date().toString("yyyy-MM-dd")
        if start > end:
            QMessageBox.warning(self, "Invalid range", "Start date must be on or before end date.")
            return

        self._sync_outlook_custom(start, end)

    def _sync_outlook_custom(self, start_date: str, end_date: str) -> None:
        if self._sync_in_progress:
            return
        self._sync_in_progress = True
        self._stop_requested = False
        self._sync_finalizing = False
        self._active_full_scan = False
        self._update_action_buttons()
        self.status_label.setText(f"Refresh range: {start_date} to {end_date}...")
        logging.info("Starting custom date-range refresh %s to %s", start_date, end_date)
        worker = OutlookSyncWorker(
            self,
            full_scan=False,
            custom_start_date=start_date,
            custom_end_date=end_date,
        )
        self.sync_worker = worker
        worker.progress.connect(self._sync_progress)
        worker.finished_sync.connect(self._sync_finished)
        worker.failed.connect(self._sync_failed)
        worker.start()

    def _sync_outlook(self, full_scan: bool = False) -> None:
        if self._sync_in_progress:
            return
        self._sync_in_progress = True
        self._stop_requested = False
        self._sync_finalizing = False
        self._active_full_scan = full_scan
        self._update_action_buttons()
        mode = "Full scan" if full_scan else "Refresh"
        self.status_label.setText(f"{mode}: connecting to Outlook...")
        logging.info("Starting Outlook %s", mode.casefold())
        worker = OutlookSyncWorker(self, full_scan=full_scan)
        self.sync_worker = worker
        worker.progress.connect(self._sync_progress)
        worker.finished_sync.connect(self._sync_finished)
        worker.failed.connect(self._sync_failed)
        worker.start()

    def _sync_last_24_hours(self) -> None:
        if self._sync_in_progress or self._search_in_progress:
            return

        window_end = datetime.now()
        window_start = window_end - timedelta(hours=24)
        database_path = get_app_dir() / "Recent_Email_Search.db"
        self._sync_in_progress = True
        self._stop_requested = False
        self._sync_finalizing = False
        self._active_full_scan = False
        self._update_action_buttons()
        self.status_label.setText("Last 24 hours: connecting to Outlook...")

        worker = OutlookSyncWorker(
            self,
            custom_start_date=window_start.strftime("%Y-%m-%d %H:%M:%S"),
            custom_end_date=window_end.strftime("%Y-%m-%d %H:%M:%S"),
            database_path=database_path,
        )
        self.sync_worker = worker
        worker.progress.connect(self._sync_progress)
        worker.finished_sync.connect(
            lambda new_count, updated_count, summary, stopped:
                self._recent_sync_finished(
                    database_path, new_count, updated_count, summary, stopped
                )
        )
        worker.failed.connect(self._sync_failed)
        worker.start()

    def _recent_sync_finished(
        self,
        database_path: Path,
        new_count: int,
        updated_count: int,
        summary: str,
        stopped: bool,
    ) -> None:
        self._sync_in_progress = False
        self._stop_requested = False
        self._sync_finalizing = False
        self.stop_sync_button.setText("Stop Import")
        self._update_action_buttons()
        result_label = "Last-24-hours import stopped" if stopped else "Last-24-hours import complete"
        self.status_label.setText(
            f"{result_label}. Added: {new_count}, repaired: {updated_count}. {summary}"
        )
        RecentEmailsDialog(database_path, self).exec()
    def _show_latest_email(self) -> None:
        if self._sync_in_progress:
            QMessageBox.information(
                self, "Busy", "An Outlook sync is running. Please wait for it to finish."
            )
            return

        pythoncom.CoInitialize()
        try:
            QApplication.setOverrideCursor(Qt.WaitCursor)

            outlook = win32com.client.Dispatch("Outlook.Application")
            namespace = outlook.GetNamespace("MAPI")
            inbox = namespace.GetDefaultFolder(6)  # 6 = olFolderInbox

            items = inbox.Items
            try:
                items.Sort("[ReceivedTime]", True)
            except Exception:
                pass

            if items.Count == 0:
                QMessageBox.information(self, "Latest Email", "The Inbox contains no items.")
                return

            message = items.Item(1)
            if getattr(message, "Class", None) != MAIL_ITEM_CLASS:
                QMessageBox.information(
                    self, "Latest Email", "The newest Inbox item is not an email message."
                )
                return

            subject = str(getattr(message, "Subject", "") or "")
            sender = str(getattr(message, "SenderName", "") or "")
            sender_email = str(getattr(message, "SenderEmailAddress", "") or "")
            received = _format_date(getattr(message, "ReceivedTime", ""))
            body = str(getattr(message, "Body", "") or "")
            preview = body[:1000] + ("..." if len(body) > 1000 else "")

            dlg = LatestEmailDialog(subject, sender, sender_email, received, preview, self)
            dlg.exec()

        except Exception as error:
            logging.exception("Failed to read latest Outlook email")
            QMessageBox.critical(
                self, "Outlook Error", f"Could not read the latest email:\n\n{error}"
            )
        finally:
            QApplication.restoreOverrideCursor()
            pythoncom.CoUninitialize()

    def _confirm_full_scan(self) -> None:
        if self._sync_in_progress:
            return
        reply = QMessageBox.question(
            self,
            "Confirm Full Scan",
            "Are you sure you want to run a Full Scan?\n\n"
            "This will check every selected Outlook folder from the beginning and can take "
            "a long time if you have many emails.\n\n"
            "Use Refresh to import only new messages.",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No,
        )
        if reply == QMessageBox.StandardButton.Yes:
            self._sync_outlook(full_scan=True)

    def _update_action_buttons(self) -> None:
        can_search = self._database_ready and not self._search_in_progress
        self.search_button.setEnabled(can_search)
        self.show_all_button.setEnabled(can_search)
        self.refresh_button.setEnabled(
            not self._sync_in_progress and not self._search_in_progress
        )
        self.full_scan_button.setEnabled(
            not self._sync_in_progress and not self._search_in_progress
        )
        self.refresh_range_button.setEnabled(
            not self._sync_in_progress and not self._search_in_progress
        )
        self.recent_emails_button.setEnabled(
            not self._sync_in_progress and not self._search_in_progress
        )
        self.stop_sync_button.setEnabled(
            self._sync_in_progress
            and not self._stop_requested
            and not self._sync_finalizing
        )

    def _sync_progress(self, message: str) -> None:
        self.status_label.setText(message)
        if message == "Preparing local email database...":
            self._database_ready = False
            self._update_action_buttons()
        elif message.startswith("Local email database ready."):
            self._database_ready = True
            self._update_action_buttons()
        if message == "Optimizing search index...":
            self._sync_finalizing = True
            self._update_action_buttons()

    def _stop_sync(self) -> None:
        if not self._sync_in_progress or self._stop_requested or self._sync_finalizing:
            return
        worker = self.sync_worker
        if worker is None or not worker.isRunning():
            return
        self._stop_requested = True
        worker.request_stop()
        self.status_label.setText("Stopping after the current email is saved...")
        logging.info("Stop requested; saving the current email before stopping the Outlook scan.")
        self.stop_sync_button.setText("Stopping...")
        self._update_action_buttons()

    def _sync_finished(
        self,
        new_count: int,
        updated_count: int,
        summary: str,
        stopped: bool,
    ) -> None:
        self._sync_in_progress = False
        self._stop_requested = False
        self._sync_finalizing = False
        self.stop_sync_button.setText("Stop Import")
        self._update_action_buttons()
        mode_label = "Full scan" if self._active_full_scan else "Refresh"
        result_label = f"{mode_label} stopped" if stopped else f"{mode_label} complete"
        self.status_label.setText(
            f"{result_label}. Added: {new_count}, repaired: {updated_count}. {summary}"
        )
        logging.info(
            "%s. Added: %d, Repaired: %d",
            result_label,
            new_count,
            updated_count,
        )

    def _sync_failed(self, error: str) -> None:
        self._sync_in_progress = False
        self._stop_requested = False
        self._sync_finalizing = False
        self.stop_sync_button.setText("Stop Import")
        self._search_after_sync = False
        self._update_action_buttons()
        self.status_label.setText("Refresh failed.")
        logging.error("Sync failed: %s", error)
        QMessageBox.critical(self, "Outlook refresh failed", f"{error}\n\nMake sure classic Outlook is installed and configured.")

    def _selected_record(self) -> dict[str, Any] | None:
        row = self.table.currentRow()
        if row < 0:
            return None
        id_item = self.table.item(row, 8)
        if id_item is None:
            return None
        return self.records.get(int(id_item.text()))

    def _perform_outlook_action(self, record: dict[str, Any], action_name: str) -> None:
        pythoncom.CoInitialize()
        try:
            outlook = win32com.client.Dispatch("Outlook.Application")
            namespace = outlook.GetNamespace("MAPI")
            try:
                message = namespace.GetItemFromID(record["Entry_ID"], record["Store_ID"])
            except Exception:
                message = namespace.GetItemFromID(record["Entry_ID"])
            action = getattr(message, action_name)
            result = action()
            # Reply / ReplyAll / Forward return a new MailItem that needs Display().
            # Display() opens the item itself and returns None, so skip the second call.
            if result is not None:
                result.Display()
        finally:
            pythoncom.CoUninitialize()

    def _on_cell_double_clicked(self, row: int, column: int):
        if column == 7:
            item = self.table.item(row, column)
            if item is not None:
                self.table.editItem(item)
            return
        
        record = self._selected_record()
        if record:
            dlg = MoreInfoDialog(record, self, self._current_highlight_terms())
            dlg.exec()

    def _show_context_menu(self, position: Any) -> None:
        clicked_row = self.table.rowAt(position.y())
        if clicked_row < 0:
            return
        self.table.selectRow(clicked_row)
        id_item = self.table.item(clicked_row, 8)
        email_id = int(id_item.text()) if id_item is not None else -1
        menu = QMenu(self)
        open_action = menu.addAction("Open in Outlook")
        more_info_action = menu.addAction("More Info...")
        expand_action = menu.addAction(
            "Collapse row" if email_id in self._expanded_email_ids else "Expand row"
        )
        menu.addSeparator()
        reply_action = menu.addAction("Reply")
        reply_all_action = menu.addAction("Reply All")
        forward_action = menu.addAction("Forward")
        selected = menu.exec(self.table.viewport().mapToGlobal(position))
        if selected is open_action:
            record = self._selected_record()
            if record:
                self._perform_outlook_action(record, "Display")
        elif selected is more_info_action:
            record = self._selected_record()
            if record:
                dlg = MoreInfoDialog(record, self, self._current_highlight_terms())
                dlg.exec()
        elif selected is expand_action:
            self._set_row_expanded(
                clicked_row,
                email_id not in self._expanded_email_ids,
            )
        elif selected is reply_action:
            record = self._selected_record()
            if record:
                self._perform_outlook_action(record, "Reply")
        elif selected is reply_all_action:
            record = self._selected_record()
            if record:
                self._perform_outlook_action(record, "ReplyAll")
        elif selected is forward_action:
            record = self._selected_record()
            if record:
                self._perform_outlook_action(record, "Forward")

    def closeEvent(self, event: Any) -> None:
        if self._sync_in_progress or self._search_in_progress:
            QMessageBox.information(
                self,
                "Operation in progress",
                "Stop the import and wait for the active search or sync to finish before closing.",
            )
            event.ignore()
            return
        super().closeEvent(event)


def main() -> None:
    app = QApplication([])
    app.setFont(QFont("Segoe UI", 9))

    if not config.getboolean('App', 'first_run_complete', fallback=False):
        app.setQuitOnLastWindowClosed(False)
        from EmailSearchLauncher import SettingsWindow

        settings_window = SettingsWindow()
        if settings_window.exec() != QDialog.DialogCode.Accepted:
            return
        reload_runtime_config()
    
    qt_handler = setup_logging()
    window = EmailSearchWindow(qt_handler)
    window.show()
    app.setQuitOnLastWindowClosed(True)
    app.exec()


if __name__ == "__main__":
    main()