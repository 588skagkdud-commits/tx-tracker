from __future__ import annotations

import hashlib
import json
import os
import re
import sqlite3
from collections import defaultdict
from dataclasses import dataclass, field
from datetime import datetime, timezone
from pathlib import Path

from .db import DEFAULT_DB_PATH, ensure_data_dirs, init_db
from .models import ParsedFile, ParsedTransaction, normalize_search_text
from .parsers import (
    InvalidPasswordError,
    PasswordRequiredError,
    UnsupportedFormatError,
    parse_financial_file,
)


@dataclass
class IngestResult:
    filename: str
    status: str  # 'imported' | 'already_imported' | 'error'
    institution: str = ""
    parser_id: str = ""
    source_tier: str = ""
    period_start: str | None = None
    period_end: str | None = None
    row_count: int = 0
    inserted_count: int = 0
    skipped_dup_count: int = 0
    skipped_notice_rows: int = 0
    balance_ok: bool | None = None
    balance_mismatch_count: int = 0
    unverified_format: bool = False
    warnings: list[str] = field(default_factory=list)
    error: str | None = None
    source_file_id: int | None = None


def _utc_now_iso() -> str:
    return datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


def _safe_filename(name: str) -> str:
    base = Path(name).name
    cleaned = re.sub(r"[^\w.\-~가-힣]+", "_", base).strip("_")
    return cleaned or "upload.bin"


def _compute_dedup_key(tx: ParsedTransaction, same_sig_seq: int) -> str:
    """
    Build deterministic deduplication key:
    - For bank originals with balance_after_minor: includes balance_after_minor so
      two real transactions at the exact same second with identical amount (different balances)
      are BOTH preserved, while overlapping date-range files cleanly skip duplicates.
    - For sources without balance_after_minor (e.g. BankSalad): includes chronological
      occurrence sequence for identical signatures within the file.
    """
    if tx.balance_after_minor is not None:
        payload = (
            f"bank|{tx.account_key}|{tx.tx_date}|{tx.tx_time}|{tx.currency}|"
            f"{tx.signed_amount_minor}|{tx.balance_after_minor}|{tx.raw_type}|{tx.raw_description}"
        )
    else:
        payload = (
            f"agg|{tx.account_key}|{tx.tx_date}|{tx.tx_time}|{tx.currency}|"
            f"{tx.signed_amount_minor}|{tx.raw_type}|{tx.raw_description}|seq={same_sig_seq}"
        )
    return hashlib.sha256(payload.encode("utf-8")).hexdigest()


def _upsert_account(conn: sqlite3.Connection, tx: ParsedTransaction, now_iso: str) -> int:
    row = conn.execute("SELECT id FROM accounts WHERE account_key = ?", (tx.account_key,)).fetchone()
    if row:
        return int(row["id"])
    cur = conn.execute(
        """
        INSERT INTO accounts (
            institution, account_key, account_display, account_no_masked,
            account_no_full, product_name, source_tier, memo, created_at
        ) VALUES (?, ?, ?, ?, ?, ?, ?, '', ?)
        """,
        (
            tx.institution,
            tx.account_key,
            tx.account_display,
            tx.account_no_masked,
            tx.account_no_full,
            tx.product_name,
            "bank_original" if tx.institution != "뱅크샐러드" else "aggregator",
            now_iso,
        ),
    )
    return int(cur.lastrowid)


def _store_raw_bytes(raw_dir: Path, sha256_hex: str, original_filename: str, raw_bytes: bytes) -> Path:
    ym = datetime.now().strftime("%Y%m")
    target_dir = raw_dir / ym
    target_dir.mkdir(parents=True, exist_ok=True)
    try:
        os.chmod(target_dir, 0o700)
    except OSError:
        pass
    dest = target_dir / f"{sha256_hex[:12]}_{_safe_filename(original_filename)}"
    if not dest.exists():
        dest.write_bytes(raw_bytes)
        try:
            os.chmod(dest, 0o600)
        except OSError:
            pass
    return dest


def ingest_bytes(
    raw_bytes: bytes,
    original_filename: str,
    password: str | None = None,
    db_path: Path = DEFAULT_DB_PATH,
    raw_dir: Path | None = None,
) -> IngestResult:
    """
    Import one financial file atomically:
    1. Check SHA-256 to skip identical re-uploads without touching existing rows or memos.
    2. Parse in memory (decrypting strictly in BytesIO if encrypted).
    3. Copy original bytes verbatim into data/raw.
    4. Insert accounts and transactions inside a single DB transaction (rollback on failure).
    """
    db_path, raw_dir = ensure_data_dirs(db_path, raw_dir)
    sha256_hex = hashlib.sha256(raw_bytes).hexdigest()

    conn = init_db(db_path)
    try:
        existing = conn.execute(
            "SELECT * FROM source_files WHERE sha256 = ?", (sha256_hex,)
        ).fetchone()
        if existing:
            return IngestResult(
                filename=original_filename,
                status="already_imported",
                institution=existing["institution"],
                parser_id=existing["parser_id"],
                source_tier=existing["source_tier"],
                period_start=existing["period_start"],
                period_end=existing["period_end"],
                row_count=existing["row_count"],
                inserted_count=0,
                skipped_dup_count=existing["row_count"],
                skipped_notice_rows=existing["skipped_notice_rows"],
                balance_ok=(None if existing["balance_ok"] is None else bool(existing["balance_ok"])),
                balance_mismatch_count=existing["balance_mismatch_count"],
                unverified_format=bool(existing["unverified_format"]),
                warnings=["이미 등록된 동일한 파일입니다. 기존 거래와 메모를 그대로 유지했습니다."],
                source_file_id=int(existing["id"]),
            )

        try:
            parsed: ParsedFile = parse_financial_file(raw_bytes, filename=original_filename, password=password)
        except (PasswordRequiredError, InvalidPasswordError, UnsupportedFormatError, ValueError) as exc:
            return IngestResult(
                filename=original_filename,
                status="error",
                error=str(exc),
            )

        stored_path = _store_raw_bytes(raw_dir, sha256_hex, original_filename, raw_bytes)
        now_iso = _utc_now_iso()

        with conn:
            cur = conn.execute(
                """
                INSERT INTO source_files (
                    sha256, parser_id, parser_version, source_tier, institution,
                    original_filename, stored_path, period_start, period_end,
                    declared_count, row_count, inserted_count, skipped_dup_count,
                    skipped_notice_rows, balance_ok, balance_mismatch_count,
                    unverified_format, warnings_json, imported_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 0, 0, ?, ?, ?, ?, ?, ?)
                """,
                (
                    sha256_hex,
                    parsed.parser_id,
                    parsed.parser_version,
                    parsed.source_tier,
                    parsed.institution,
                    original_filename,
                    str(stored_path),
                    parsed.period_start,
                    parsed.period_end,
                    parsed.declared_count,
                    len(parsed.transactions),
                    parsed.skipped_notice_rows,
                    None if parsed.balance_ok is None else (1 if parsed.balance_ok else 0),
                    parsed.balance_mismatch_count,
                    1 if parsed.unverified_format else 0,
                    json.dumps(parsed.warnings, ensure_ascii=False),
                    now_iso,
                ),
            )
            source_file_id = int(cur.lastrowid)

            # Sequence counter for balance-less sources (e.g. BankSalad)
            sig_counter: dict[tuple, int] = defaultdict(int)
            inserted = 0
            skipped_dup = 0

            for tx in parsed.transactions:
                account_id = _upsert_account(conn, tx, now_iso)
                sig_base = (
                    tx.account_key,
                    tx.tx_date,
                    tx.tx_time,
                    tx.currency,
                    tx.signed_amount_minor,
                    tx.raw_type,
                    tx.raw_description,
                )
                sig_counter[sig_base] += 1
                dedup_key = _compute_dedup_key(tx, sig_counter[sig_base])
                search_text = normalize_search_text(
                    f"{tx.raw_description} {tx.raw_type} {tx.branch_or_channel} {tx.source_memo} {tx.account_display} {tx.institution}"
                )

                tx_cur = conn.execute(
                    """
                    INSERT OR IGNORE INTO transactions (
                        account_id, source_file_id, source_tier, source_sheet,
                        source_row_no, file_row_order, tx_date, tx_time, time_reliable,
                        direction, signed_amount_minor, abs_amount_minor, currency,
                        currency_scale, balance_after_minor, raw_type, raw_description,
                        search_text, branch_or_channel, source_memo, user_memo,
                        dedup_key, raw_json, created_at, updated_at
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, '', ?, ?, ?, ?)
                    """,
                    (
                        account_id,
                        source_file_id,
                        parsed.source_tier,
                        tx.source_sheet,
                        tx.source_row_no,
                        tx.file_row_order,
                        tx.tx_date,
                        tx.tx_time,
                        1 if tx.time_reliable else 0,
                        tx.direction,
                        tx.signed_amount_minor,
                        tx.abs_amount_minor,
                        tx.currency,
                        tx.currency_scale,
                        tx.balance_after_minor,
                        tx.raw_type,
                        tx.raw_description,
                        search_text,
                        tx.branch_or_channel,
                        tx.source_memo,
                        dedup_key,
                        json.dumps(tx.raw_row, ensure_ascii=False),
                        now_iso,
                        now_iso,
                    ),
                )
                if tx_cur.rowcount == 1:
                    inserted += 1
                else:
                    skipped_dup += 1

            conn.execute(
                "UPDATE source_files SET inserted_count = ?, skipped_dup_count = ? WHERE id = ?",
                (inserted, skipped_dup, source_file_id),
            )

        return IngestResult(
            filename=original_filename,
            status="imported",
            institution=parsed.institution,
            parser_id=parsed.parser_id,
            source_tier=parsed.source_tier,
            period_start=parsed.period_start,
            period_end=parsed.period_end,
            row_count=len(parsed.transactions),
            inserted_count=inserted,
            skipped_dup_count=skipped_dup,
            skipped_notice_rows=parsed.skipped_notice_rows,
            balance_ok=parsed.balance_ok,
            balance_mismatch_count=parsed.balance_mismatch_count,
            unverified_format=parsed.unverified_format,
            warnings=parsed.warnings,
            source_file_id=source_file_id,
        )
    finally:
        conn.close()


def ingest_file_path(
    filepath: str | Path,
    password: str | None = None,
    db_path: Path = DEFAULT_DB_PATH,
    raw_dir: Path | None = None,
) -> IngestResult:
    p = Path(filepath)
    if not p.exists() or not p.is_file():
        return IngestResult(filename=str(p.name), status="error", error="파일을 찾을 수 없습니다.")
    raw_bytes = p.read_bytes()
    return ingest_bytes(raw_bytes, original_filename=p.name, password=password, db_path=db_path, raw_dir=raw_dir)
