from __future__ import annotations

import hashlib
import mimetypes
import os
import sqlite3
import uuid
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

from .tags import normalize_tag_name

ALLOWED_EXTENSIONS = {".jpg", ".jpeg", ".png", ".webp", ".gif", ".heic", ".pdf"}
MAX_FILE_BYTES = 25 * 1024 * 1024  # 25 MB per file
_CHUNK_SIZE = 500


def _utc_now_iso() -> str:
    return datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


def attachments_table_exists(conn: sqlite3.Connection) -> bool:
    row = conn.execute(
        "SELECT 1 FROM sqlite_master WHERE type='table' AND name='attachments'"
    ).fetchone()
    return row is not None


def _ensure_attachments_dir(attachments_dir: Path) -> Path:
    d = Path(attachments_dir)
    d.mkdir(parents=True, exist_ok=True)
    if os.name != "nt":
        try:
            os.chmod(d, 0o700)
        except OSError:
            pass
    return d


def _format_attachment_row(r: sqlite3.Row) -> dict[str, Any]:
    mime = r["mime_type"] or "application/octet-stream"
    ext = Path(r["original_filename"] or "").suffix.lower()
    is_image = mime.startswith("image/") or ext in {".jpg", ".jpeg", ".png", ".webp", ".gif", ".heic"}
    is_pdf = mime == "application/pdf" or ext == ".pdf"
    aid = int(r["id"])
    return {
        "id": aid,
        "tx_id": int(r["tx_id"]) if r["tx_id"] is not None else None,
        "case_tag": r["case_tag"] or "",
        "original_filename": r["original_filename"],
        "mime_type": mime,
        "is_image": is_image,
        "is_pdf": is_pdf,
        "size_bytes": int(r["size_bytes"] or 0),
        "note": r["note"] or "",
        "created_at": r["created_at"],
        "view_url": f"/api/attachments/{aid}/view",
        "download_url": f"/api/attachments/{aid}/download",
    }


def save_attachment(
    conn: sqlite3.Connection,
    attachments_dir: Path,
    *,
    file_bytes: bytes,
    original_filename: str,
    mime_type: str = "",
    tx_id: int | None = None,
    case_tag: str = "",
    note: str = "",
) -> dict[str, Any]:
    if not file_bytes:
        raise ValueError("빈 파일은 업로드할 수 없습니다.")
    if len(file_bytes) > MAX_FILE_BYTES:
        raise ValueError("파일 크기는 최대 25MB까지 허용됩니다.")

    clean_name = Path(original_filename or "file").name.strip() or "file"
    ext = Path(clean_name).suffix.lower()
    if ext not in ALLOWED_EXTENSIONS:
        allowed_str = ", ".join(sorted(ALLOWED_EXTENSIONS))
        raise ValueError(f"지원하지 않는 파일 형식입니다. ({allowed_str})")

    norm_case = normalize_tag_name(case_tag) if case_tag else ""
    eff_tx_id = int(tx_id) if tx_id not in (None, "") else None
    if eff_tx_id is None and not norm_case:
        raise ValueError("거래 또는 사건 태그 중 하나는 지정해야 합니다.")

    if eff_tx_id is not None:
        exists = conn.execute("SELECT 1 FROM transactions WHERE id = ?", (eff_tx_id,)).fetchone()
        if exists is None:
            raise ValueError(f"거래 ID {eff_tx_id}를 찾을 수 없습니다.")

    eff_mime = (mime_type or "").strip()
    if not eff_mime or eff_mime == "application/octet-stream":
        guessed, _ = mimetypes.guess_type(clean_name)
        eff_mime = guessed or ("application/pdf" if ext == ".pdf" else "image/jpeg")

    sha = hashlib.sha256(file_bytes).hexdigest()
    stored_filename = f"{uuid.uuid4().hex}{ext}"
    d = _ensure_attachments_dir(attachments_dir)
    dest_path = d / stored_filename
    dest_path.write_bytes(file_bytes)
    if os.name != "nt":
        try:
            os.chmod(dest_path, 0o600)
        except OSError:
            pass

    now_iso = _utc_now_iso()
    try:
        with conn:
            cur = conn.execute(
                """
                INSERT INTO attachments (
                    tx_id, case_tag, original_filename, stored_filename,
                    mime_type, size_bytes, sha256, note, created_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    eff_tx_id,
                    norm_case,
                    clean_name,
                    stored_filename,
                    eff_mime,
                    len(file_bytes),
                    sha,
                    (note or "").strip(),
                    now_iso,
                ),
            )
            new_id = int(cur.lastrowid)
    except Exception:
        try:
            dest_path.unlink(missing_ok=True)
        except OSError:
            pass
        raise

    row = conn.execute("SELECT * FROM attachments WHERE id = ?", (new_id,)).fetchone()
    return _format_attachment_row(row)


def list_attachments(
    conn: sqlite3.Connection,
    *,
    tx_id: int | None = None,
    case_tag: str | None = None,
) -> list[dict[str, Any]]:
    if not attachments_table_exists(conn):
        return []
    where: list[str] = []
    params: list[Any] = []
    if tx_id is not None:
        where.append("tx_id = ?")
        params.append(int(tx_id))
    if case_tag is not None and case_tag != "":
        where.append("case_tag = ?")
        params.append(normalize_tag_name(case_tag))
    where_sql = f"WHERE {' AND '.join(where)}" if where else ""
    rows = conn.execute(
        f"SELECT * FROM attachments {where_sql} ORDER BY id DESC",
        params,
    ).fetchall()
    return [_format_attachment_row(r) for r in rows]


def get_attachment(
    conn: sqlite3.Connection,
    attachments_dir: Path,
    attachment_id: int,
) -> tuple[dict[str, Any], Path] | None:
    if not attachments_table_exists(conn):
        return None
    row = conn.execute("SELECT * FROM attachments WHERE id = ?", (int(attachment_id),)).fetchone()
    if row is None:
        return None
    base = Path(attachments_dir).resolve()
    file_path = (base / Path(row["stored_filename"]).name).resolve()
    if not str(file_path).startswith(str(base)):
        return None
    if not file_path.is_file():
        return None
    return _format_attachment_row(row), file_path


def delete_attachment(
    conn: sqlite3.Connection,
    attachments_dir: Path,
    attachment_id: int,
) -> bool:
    if not attachments_table_exists(conn):
        return False
    row = conn.execute("SELECT stored_filename FROM attachments WHERE id = ?", (int(attachment_id),)).fetchone()
    if row is None:
        return False
    with conn:
        cur = conn.execute("DELETE FROM attachments WHERE id = ?", (int(attachment_id),))
    if cur.rowcount != 1:
        return False
    base = Path(attachments_dir).resolve()
    file_path = (base / Path(row["stored_filename"]).name).resolve()
    if str(file_path).startswith(str(base)):
        try:
            file_path.unlink(missing_ok=True)
        except OSError:
            pass
    return True


def get_attachment_counts_for_tx_ids(conn: sqlite3.Connection, tx_ids: list[int]) -> dict[int, int]:
    if not tx_ids or not attachments_table_exists(conn):
        return {}
    unique_ids = list({int(x) for x in tx_ids})
    out: dict[int, int] = {}
    for start in range(0, len(unique_ids), _CHUNK_SIZE):
        chunk = unique_ids[start : start + _CHUNK_SIZE]
        placeholders = ",".join("?" for _ in chunk)
        rows = conn.execute(
            f"""
            SELECT tx_id, COUNT(*) AS cnt
            FROM attachments
            WHERE tx_id IN ({placeholders})
            GROUP BY tx_id
            """,
            chunk,
        ).fetchall()
        for r in rows:
            out[int(r["tx_id"])] = int(r["cnt"])
    return out


def get_attachment_counts_by_case(conn: sqlite3.Connection) -> dict[str, int]:
    if not attachments_table_exists(conn):
        return {}
    rows = conn.execute(
        """
        SELECT case_tag, COUNT(*) AS cnt
        FROM attachments
        WHERE case_tag != ''
        GROUP BY case_tag
        """
    ).fetchall()
    return {r["case_tag"]: int(r["cnt"]) for r in rows}
