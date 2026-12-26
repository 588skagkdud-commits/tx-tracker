from __future__ import annotations

import os
import sqlite3
from pathlib import Path


def resolve_default_data_dir() -> Path:
    """
    Choose a clean, upgrade-safe local data directory on both Windows and macOS:
    1. TX_TRACKER_DATA_DIR environment variable (if set)
    2. ~/Documents/거래추적기_데이터 (persists even when user replaces .exe in Downloads)
    3. Fallback to ~/.tx-tracker if Documents is unavailable
    """
    env_dir = os.environ.get("TX_TRACKER_DATA_DIR", "").strip()
    if env_dir:
        return Path(env_dir).expanduser()
    docs = Path.home() / "Documents"
    if docs.exists() and docs.is_dir():
        return docs / "거래추적기_데이터"
    return Path.home() / ".tx-tracker"


DEFAULT_DATA_DIR = resolve_default_data_dir()
DEFAULT_DB_PATH = DEFAULT_DATA_DIR / "transactions.db"
DEFAULT_RAW_DIR = DEFAULT_DATA_DIR / "raw"

SCHEMA_SQL = """
PRAGMA foreign_keys = ON;
PRAGMA journal_mode = WAL;
PRAGMA synchronous = NORMAL;

CREATE TABLE IF NOT EXISTS source_files (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    sha256 TEXT NOT NULL UNIQUE,
    parser_id TEXT NOT NULL,
    parser_version TEXT NOT NULL,
    source_tier TEXT NOT NULL CHECK (source_tier IN ('bank_original', 'aggregator')),
    institution TEXT NOT NULL,
    original_filename TEXT NOT NULL,
    stored_path TEXT NOT NULL,
    period_start TEXT,
    period_end TEXT,
    declared_count INTEGER,
    row_count INTEGER NOT NULL DEFAULT 0,
    inserted_count INTEGER NOT NULL DEFAULT 0,
    skipped_dup_count INTEGER NOT NULL DEFAULT 0,
    skipped_notice_rows INTEGER NOT NULL DEFAULT 0,
    balance_ok INTEGER,
    balance_mismatch_count INTEGER NOT NULL DEFAULT 0,
    unverified_format INTEGER NOT NULL DEFAULT 0,
    warnings_json TEXT NOT NULL DEFAULT '[]',
    imported_at TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS accounts (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    institution TEXT NOT NULL,
    account_key TEXT NOT NULL UNIQUE,
    account_display TEXT NOT NULL,
    account_no_masked TEXT NOT NULL DEFAULT '',
    account_no_full TEXT,
    product_name TEXT NOT NULL DEFAULT '',
    source_tier TEXT NOT NULL CHECK (source_tier IN ('bank_original', 'aggregator')),
    memo TEXT NOT NULL DEFAULT '',
    created_at TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS transactions (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    account_id INTEGER NOT NULL REFERENCES accounts(id),
    source_file_id INTEGER NOT NULL REFERENCES source_files(id),
    source_tier TEXT NOT NULL CHECK (source_tier IN ('bank_original', 'aggregator')),
    source_sheet TEXT NOT NULL,
    source_row_no INTEGER NOT NULL,
    file_row_order INTEGER NOT NULL DEFAULT 0,
    tx_date TEXT NOT NULL,
    tx_time TEXT NOT NULL,
    time_reliable INTEGER NOT NULL DEFAULT 1,
    direction TEXT NOT NULL CHECK (direction IN ('in', 'out', 'zero')),
    signed_amount_minor INTEGER NOT NULL,
    abs_amount_minor INTEGER NOT NULL,
    currency TEXT NOT NULL DEFAULT 'KRW',
    currency_scale INTEGER NOT NULL DEFAULT 0,
    balance_after_minor INTEGER,
    raw_type TEXT NOT NULL DEFAULT '',
    raw_description TEXT NOT NULL DEFAULT '',
    search_text TEXT NOT NULL DEFAULT '',
    branch_or_channel TEXT NOT NULL DEFAULT '',
    source_memo TEXT NOT NULL DEFAULT '',
    user_memo TEXT NOT NULL DEFAULT '',
    dedup_key TEXT NOT NULL UNIQUE,
    raw_json TEXT NOT NULL DEFAULT '{}',
    created_at TEXT NOT NULL,
    updated_at TEXT NOT NULL
);

CREATE INDEX IF NOT EXISTS idx_tx_tier_date_time
    ON transactions (source_tier, tx_date DESC, tx_time DESC, id DESC);

CREATE INDEX IF NOT EXISTS idx_tx_account_chrono
    ON transactions (account_id, tx_date ASC, tx_time ASC, file_row_order ASC, id ASC);

CREATE INDEX IF NOT EXISTS idx_tx_currency_amount
    ON transactions (currency, abs_amount_minor);

CREATE INDEX IF NOT EXISTS idx_tx_date_amount
    ON transactions (tx_date, abs_amount_minor);

CREATE INDEX IF NOT EXISTS idx_tx_source_file
    ON transactions (source_file_id);

CREATE VIRTUAL TABLE IF NOT EXISTS transactions_fts USING fts5(
    search_text,
    raw_description,
    raw_type,
    user_memo,
    source_memo,
    content='transactions',
    content_rowid='id',
    tokenize='trigram'
);

CREATE TRIGGER IF NOT EXISTS trg_tx_ai AFTER INSERT ON transactions BEGIN
    INSERT INTO transactions_fts(rowid, search_text, raw_description, raw_type, user_memo, source_memo)
    VALUES (new.id, new.search_text, new.raw_description, new.raw_type, new.user_memo, new.source_memo);
END;

CREATE TRIGGER IF NOT EXISTS trg_tx_ad AFTER DELETE ON transactions BEGIN
    INSERT INTO transactions_fts(transactions_fts, rowid, search_text, raw_description, raw_type, user_memo, source_memo)
    VALUES ('delete', old.id, old.search_text, old.raw_description, old.raw_type, old.user_memo, old.source_memo);
END;

CREATE TRIGGER IF NOT EXISTS trg_tx_au AFTER UPDATE OF search_text, raw_description, raw_type, user_memo, source_memo ON transactions BEGIN
    INSERT INTO transactions_fts(transactions_fts, rowid, search_text, raw_description, raw_type, user_memo, source_memo)
    VALUES ('delete', old.id, old.search_text, old.raw_description, old.raw_type, old.user_memo, old.source_memo);
    INSERT INTO transactions_fts(rowid, search_text, raw_description, raw_type, user_memo, source_memo)
    VALUES (new.id, new.search_text, new.raw_description, new.raw_type, new.user_memo, new.source_memo);
END;
"""


def ensure_data_dirs(db_path: Path = DEFAULT_DB_PATH, raw_dir: Path | None = None) -> tuple[Path, Path]:
    db_path = Path(db_path)
    raw_dir = Path(raw_dir) if raw_dir is not None else (db_path.parent / "raw")
    db_path.parent.mkdir(parents=True, exist_ok=True)
    raw_dir.mkdir(parents=True, exist_ok=True)
    if os.name != "nt":
        try:
            os.chmod(db_path.parent, 0o700)
            os.chmod(raw_dir, 0o700)
        except OSError:
            pass
    return db_path, raw_dir


def connect_db(db_path: Path = DEFAULT_DB_PATH) -> sqlite3.Connection:
    db_path, _ = ensure_data_dirs(db_path)
    conn = sqlite3.connect(str(db_path))
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON;")
    conn.execute("PRAGMA journal_mode = WAL;")
    return conn


def init_db(db_path: Path = DEFAULT_DB_PATH) -> sqlite3.Connection:
    conn = connect_db(db_path)
    conn.executescript(SCHEMA_SQL)
    conn.commit()
    if os.name != "nt":
        try:
            os.chmod(db_path, 0o600)
        except OSError:
            pass
    return conn
