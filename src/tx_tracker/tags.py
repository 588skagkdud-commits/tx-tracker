from __future__ import annotations

import re
import sqlite3
from datetime import datetime, timezone
from typing import Any

MAX_TAG_LENGTH = 30
_CHUNK_SIZE = 500


def _utc_now_iso() -> str:
    return datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


def _tags_tables_exist(conn: sqlite3.Connection) -> bool:
    rows = conn.execute(
        "SELECT name FROM sqlite_master WHERE type='table' AND name IN ('tags', 'transaction_tags')"
    ).fetchall()
    return len(rows) == 2


def normalize_tag_name(raw: str | None) -> str:
    """
    Normalize a tag name for consistent storage and exact-match search:
    - strip outer whitespace and leading '#'
    - collapse internal whitespace into '_'
    - strip outer '_' / '#'
    - truncate to MAX_TAG_LENGTH
    """
    if not raw:
        return ""
    s = str(raw).strip()
    s = re.sub(r"\s+", "_", s)
    s = s.strip("#_")
    if len(s) > MAX_TAG_LENGTH:
        s = s[:MAX_TAG_LENGTH].rstrip("_")
    return s


def parse_tag_input(raw: str | list[str] | tuple[str, ...] | None) -> list[str]:
    """Parse one or more tags from a string (space/comma/semicolon separated) or list, preserving order."""
    if raw is None:
        return []
    parts: list[str]
    if isinstance(raw, str):
        parts = re.split(r"[\s,;]+", raw.strip())
    else:
        parts = []
        for item in raw:
            if item is None:
                continue
            parts.extend(re.split(r"[\s,;]+", str(item).strip()))

    seen: set[str] = set()
    out: list[str] = []
    for p in parts:
        norm = normalize_tag_name(p)
        if norm and norm not in seen:
            seen.add(norm)
            out.append(norm)
    return out


def list_tags_with_counts(conn: sqlite3.Connection) -> list[dict[str, Any]]:
    """Return active tags (tx_count > 0), ordered by usage frequency descending then name ascending."""
    if not _tags_tables_exist(conn):
        return []
    rows = conn.execute(
        """
        SELECT tg.id, tg.name, COUNT(tt.tx_id) AS tx_count
        FROM tags tg
        JOIN transaction_tags tt ON tt.tag_id = tg.id
        GROUP BY tg.id, tg.name
        HAVING COUNT(tt.tx_id) > 0
        ORDER BY tx_count DESC, tg.name ASC
        """
    ).fetchall()
    return [
        {"id": int(r["id"]), "name": r["name"], "tx_count": int(r["tx_count"])}
        for r in rows
    ]


def get_tags_for_tx_ids(conn: sqlite3.Connection, tx_ids: list[int]) -> dict[int, list[str]]:
    """Batch-fetch sorted tag names per transaction ID."""
    if not tx_ids or not _tags_tables_exist(conn):
        return {}
    unique_ids = list({int(x) for x in tx_ids})
    result: dict[int, list[str]] = {}
    for start in range(0, len(unique_ids), _CHUNK_SIZE):
        chunk = unique_ids[start : start + _CHUNK_SIZE]
        placeholders = ",".join("?" for _ in chunk)
        rows = conn.execute(
            f"""
            SELECT tt.tx_id, tg.name
            FROM transaction_tags tt
            JOIN tags tg ON tg.id = tt.tag_id
            WHERE tt.tx_id IN ({placeholders})
            ORDER BY tt.tx_id ASC, tg.name ASC
            """,
            chunk,
        ).fetchall()
        for r in rows:
            tid = int(r["tx_id"])
            result.setdefault(tid, []).append(r["name"])
    return result


def bulk_add_tags(
    conn: sqlite3.Connection,
    tx_ids: list[int],
    tags: str | list[str] | tuple[str, ...],
) -> dict[str, Any]:
    """Attach one or more tags to multiple transactions in a single transaction."""
    clean_tags = parse_tag_input(tags)
    if not clean_tags:
        raise ValueError("추가할 태그를 입력해 주세요.")
    clean_tx_ids = list(dict.fromkeys(int(x) for x in tx_ids if x is not None))
    if not clean_tx_ids:
        raise ValueError("태그를 추가할 거래를 선택해 주세요.")

    now_iso = _utc_now_iso()
    valid_ids: list[int] = []
    with conn:
        for start in range(0, len(clean_tx_ids), _CHUNK_SIZE):
            chunk = clean_tx_ids[start : start + _CHUNK_SIZE]
            placeholders = ",".join("?" for _ in chunk)
            rows = conn.execute(
                f"SELECT id FROM transactions WHERE id IN ({placeholders})",
                chunk,
            ).fetchall()
            valid_ids.extend(int(r["id"]) for r in rows)

        if not valid_ids:
            raise ValueError("대상 거래를 찾을 수 없습니다.")

        tag_ids: list[int] = []
        for tname in clean_tags:
            conn.execute(
                "INSERT OR IGNORE INTO tags (name, created_at) VALUES (?, ?)",
                (tname, now_iso),
            )
            row = conn.execute("SELECT id FROM tags WHERE name = ?", (tname,)).fetchone()
            tag_ids.append(int(row["id"]))

        before_changes = conn.total_changes
        pairs = [(tid, tg_id, now_iso) for tid in valid_ids for tg_id in tag_ids]
        conn.executemany(
            "INSERT OR IGNORE INTO transaction_tags (tx_id, tag_id, created_at) VALUES (?, ?, ?)",
            pairs,
        )
        added_links = conn.total_changes - before_changes

    return {
        "ok": True,
        "tx_count": len(valid_ids),
        "tags": clean_tags,
        "added_links": added_links,
    }


def bulk_remove_tags(
    conn: sqlite3.Connection,
    tx_ids: list[int],
    tags: str | list[str] | tuple[str, ...],
) -> dict[str, Any]:
    """Detach one or more tags from multiple transactions in a single transaction."""
    clean_tags = parse_tag_input(tags)
    if not clean_tags:
        raise ValueError("삭제할 태그를 입력해 주세요.")
    clean_tx_ids = list(dict.fromkeys(int(x) for x in tx_ids if x is not None))
    if not clean_tx_ids:
        raise ValueError("태그를 삭제할 거래를 선택해 주세요.")

    removed_links = 0
    with conn:
        placeholders_tg = ",".join("?" for _ in clean_tags)
        tag_rows = conn.execute(
            f"SELECT id FROM tags WHERE name IN ({placeholders_tg})",
            clean_tags,
        ).fetchall()
        tag_ids = [int(r["id"]) for r in tag_rows]
        if tag_ids:
            placeholders_tid = ",".join("?" for _ in tag_ids)
            for start in range(0, len(clean_tx_ids), _CHUNK_SIZE):
                chunk = clean_tx_ids[start : start + _CHUNK_SIZE]
                placeholders_tx = ",".join("?" for _ in chunk)
                cur = conn.execute(
                    f"DELETE FROM transaction_tags WHERE tx_id IN ({placeholders_tx}) AND tag_id IN ({placeholders_tid})",
                    chunk + tag_ids,
                )
                removed_links += cur.rowcount

    return {
        "ok": True,
        "tx_count": len(clean_tx_ids),
        "tags": clean_tags,
        "removed_links": removed_links,
    }
