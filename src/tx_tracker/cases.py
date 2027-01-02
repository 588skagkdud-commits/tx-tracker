from __future__ import annotations

import json
import sqlite3
from collections import defaultdict
from datetime import datetime, timezone
from typing import Any

from .attachments import (
    attachments_table_exists,
    get_attachment_counts_by_case,
    get_attachment_counts_for_tx_ids,
    list_attachments,
)
from .models import decimal_to_minor, format_minor, get_currency_scale
from .people import _load_people_context, _resolve_tx_person, normalize_name
from .search import _try_parse_amount_token
from .tags import _tags_tables_exist, get_tags_for_tx_ids, normalize_tag_name
from .transfers import get_confirmed_transfer_tx_ids


def _utc_now_iso() -> str:
    return datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


def _case_notes_table_exists(conn: sqlite3.Connection) -> bool:
    row = conn.execute(
        "SELECT 1 FROM sqlite_master WHERE type='table' AND name='case_notes'"
    ).fetchone()
    return row is not None


def _parse_extra_amount_minor(raw_amount: Any, currency: str = "KRW") -> int:
    if isinstance(raw_amount, int):
        return raw_amount
    s = str(raw_amount or "").strip()
    if not s:
        raise ValueError("참고 금액을 입력해 주세요.")
    sign = -1 if s.startswith("-") else 1
    body = s[1:].strip() if s[0] in ("+", "-") else s
    if currency.upper() == "KRW":
        kr_val = _try_parse_amount_token(body)
        if kr_val is not None:
            return sign * kr_val
    minor, _ = decimal_to_minor(body.replace("원", ""), currency.upper())
    return sign * abs(minor)


def _load_case_note(conn: sqlite3.Connection, tag_name: str, currency: str = "KRW") -> dict[str, Any]:
    norm = normalize_tag_name(tag_name)
    scale = get_currency_scale(currency)
    if not norm or not _case_notes_table_exists(conn):
        return {"tag_name": norm, "summary_note": "", "extra_items": [], "extra_total_minor": 0, "extra_in_minor": 0, "extra_out_minor": 0}
    row = conn.execute(
        "SELECT summary_note, extra_items_json, updated_at FROM case_notes WHERE tag_name = ?",
        (norm,),
    ).fetchone()
    if row is None:
        return {"tag_name": norm, "summary_note": "", "extra_items": [], "extra_total_minor": 0, "extra_in_minor": 0, "extra_out_minor": 0}
    try:
        raw_items = json.loads(row["extra_items_json"] or "[]")
        if not isinstance(raw_items, list):
            raw_items = []
    except Exception:
        raw_items = []

    items: list[dict[str, Any]] = []
    extra_in = 0
    extra_out = 0
    for it in raw_items:
        if not isinstance(it, dict):
            continue
        label = str(it.get("label") or "").strip()
        if not label:
            continue
        direction = str(it.get("direction") or "out").strip().lower()
        if direction not in ("in", "out"):
            direction = "out"
        amt_minor = abs(int(it.get("amount_minor") or 0))
        if direction == "in":
            extra_in += amt_minor
        else:
            extra_out += amt_minor
        items.append({
            "label": label,
            "direction": direction,
            "amount_minor": amt_minor,
            "amount_formatted": format_minor(amt_minor, currency, scale),
            "note": str(it.get("note") or "").strip(),
        })

    return {
        "tag_name": norm,
        "summary_note": row["summary_note"] or "",
        "extra_items": items,
        "extra_in_minor": extra_in,
        "extra_out_minor": extra_out,
        "extra_net_minor": extra_in - extra_out,
        "extra_total_minor": extra_in + extra_out,
        "updated_at": row["updated_at"],
    }


def save_case_note(
    conn: sqlite3.Connection,
    tag_name: str,
    *,
    summary_note: str = "",
    extra_items: list[dict[str, Any]] | None = None,
    currency: str = "KRW",
) -> dict[str, Any]:
    norm = normalize_tag_name(tag_name)
    if not norm:
        raise ValueError("사건 태그 이름이 필요합니다.")
    clean_items: list[dict[str, Any]] = []
    for raw in extra_items or []:
        if not isinstance(raw, dict):
            continue
        label = str(raw.get("label") or "").strip()
        if not label:
            continue
        direction = str(raw.get("direction") or "out").strip().lower()
        if direction not in ("in", "out"):
            direction = "out"
        amt_val = raw.get("amount_minor") if raw.get("amount_minor") not in (None, "") else raw.get("amount")
        amt_minor = abs(_parse_extra_amount_minor(amt_val, currency))
        clean_items.append({
            "label": label,
            "direction": direction,
            "amount_minor": amt_minor,
            "note": str(raw.get("note") or "").strip(),
        })

    now_iso = _utc_now_iso()
    with conn:
        conn.execute(
            """
            INSERT INTO case_notes (tag_name, summary_note, extra_items_json, updated_at)
            VALUES (?, ?, ?, ?)
            ON CONFLICT(tag_name) DO UPDATE SET
                summary_note = excluded.summary_note,
                extra_items_json = excluded.extra_items_json,
                updated_at = excluded.updated_at
            """,
            (norm, (summary_note or "").strip(), json.dumps(clean_items, ensure_ascii=False), now_iso),
        )
    return _load_case_note(conn, norm, currency=currency)


def list_cases_summary(
    conn: sqlite3.Connection,
    *,
    currency: str = "KRW",
    date_from: str = "",
    date_to: str = "",
    account_id: int | str | None = None,
    direction: str = "",
    q: str = "",
    exclude_internal_transfers: bool = True,
) -> dict[str, Any]:
    if not _tags_tables_exist(conn):
        return {"currency": (currency or "KRW").upper(), "total_cases": 0, "items": []}

    curr = (currency or "KRW").strip().upper()
    scale = get_currency_scale(curr)
    q_norm = normalize_name(q).lstrip("#").lower()
    confirmed_ids = get_confirmed_transfer_tx_ids(conn) if exclude_internal_transfers else set()
    case_att_counts = get_attachment_counts_by_case(conn)

    where = ["t.source_tier = 'bank_original'", "t.currency = ?", "t.direction IN ('in', 'out')", "t.abs_amount_minor > 0"]
    params: list[Any] = [curr]
    if date_from.strip():
        where.append("t.tx_date >= ?")
        params.append(date_from.strip())
    if date_to.strip():
        where.append("t.tx_date <= ?")
        params.append(date_to.strip())
    if account_id not in (None, ""):
        where.append("t.account_id = ?")
        params.append(int(account_id))
    if direction in ("in", "out"):
        where.append("t.direction = ?")
        params.append(direction)

    rows = conn.execute(
        f"""
        SELECT tg.name AS tag_name, t.id AS tx_id, t.tx_date, t.direction, t.abs_amount_minor
        FROM transaction_tags tt
        JOIN tags tg ON tg.id = tt.tag_id
        JOIN transactions t ON t.id = tt.tx_id
        WHERE {' AND '.join(where)}
        """,
        params,
    ).fetchall()

    # Preload tx attachment counts for active tx_ids
    all_tx_ids = list({int(r["tx_id"]) for r in rows})
    tx_att_counts = get_attachment_counts_for_tx_ids(conn, all_tx_ids)

    buckets: dict[str, dict[str, Any]] = {}
    for r in rows:
        tid = int(r["tx_id"])
        if tid in confirmed_ids:
            continue
        tname = r["tag_name"]
        if tname not in buckets:
            buckets[tname] = {
                "tag_name": tname,
                "tx_count": 0,
                "in_count": 0,
                "out_count": 0,
                "in_minor": 0,
                "out_minor": 0,
                "date_min": r["tx_date"],
                "date_max": r["tx_date"],
                "tx_att_count": 0,
            }
        b = buckets[tname]
        amt = int(r["abs_amount_minor"])
        b["tx_count"] += 1
        if r["direction"] == "in":
            b["in_count"] += 1
            b["in_minor"] += amt
        else:
            b["out_count"] += 1
            b["out_minor"] += amt
        if r["tx_date"] < b["date_min"]:
            b["date_min"] = r["tx_date"]
        if r["tx_date"] > b["date_max"]:
            b["date_max"] = r["tx_date"]
        b["tx_att_count"] += tx_att_counts.get(tid, 0)

    items: list[dict[str, Any]] = []
    for tname, b in buckets.items():
        if q_norm and q_norm not in tname.lower():
            continue
        vol = b["in_minor"] + b["out_minor"]
        net = b["in_minor"] - b["out_minor"]
        note_info = _load_case_note(conn, tname, currency=curr)
        total_att = b["tx_att_count"] + case_att_counts.get(tname, 0)
        items.append({
            "tag_name": tname,
            "currency": curr,
            "scale": scale,
            "tx_count": b["tx_count"],
            "in_count": b["in_count"],
            "out_count": b["out_count"],
            "in_minor": b["in_minor"],
            "out_minor": b["out_minor"],
            "volume_minor": vol,
            "net_minor": net,
            "in_formatted": format_minor(b["in_minor"], curr, scale),
            "out_formatted": format_minor(b["out_minor"], curr, scale),
            "volume_formatted": format_minor(vol, curr, scale),
            "net_formatted": format_minor(net, curr, scale, show_sign=True),
            "date_min": b["date_min"],
            "date_max": b["date_max"],
            "has_note": bool(note_info["summary_note"] or note_info["extra_items"]),
            "extra_count": len(note_info["extra_items"]),
            "attachment_count": total_att,
        })

    items.sort(key=lambda x: (-x["volume_minor"], -x["tx_count"], x["tag_name"]))
    return {"currency": curr, "total_cases": len(items), "items": items}


def get_case_detail(
    conn: sqlite3.Connection,
    tag_name: str,
    *,
    currency: str = "KRW",
    date_from: str = "",
    date_to: str = "",
    account_id: int | str | None = None,
    direction: str = "",
    sub_tag: str = "",
    sort: str = "date_asc",
    exclude_internal_transfers: bool = True,
) -> dict[str, Any] | None:
    norm = normalize_tag_name(tag_name)
    if not norm or not _tags_tables_exist(conn):
        return None

    curr = (currency or "KRW").strip().upper()
    scale = get_currency_scale(curr)
    norm_sub = normalize_tag_name(sub_tag) if sub_tag else ""
    confirmed_ids = get_confirmed_transfer_tx_ids(conn) if exclude_internal_transfers else set()

    where = [
        "t.source_tier = 'bank_original'",
        "t.currency = ?",
        "t.direction IN ('in', 'out')",
        "t.abs_amount_minor > 0",
        "EXISTS (SELECT 1 FROM transaction_tags tt JOIN tags tg ON tg.id = tt.tag_id WHERE tt.tx_id = t.id AND tg.name = ?)",
    ]
    params: list[Any] = [curr, norm]
    if date_from.strip():
        where.append("t.tx_date >= ?")
        params.append(date_from.strip())
    if date_to.strip():
        where.append("t.tx_date <= ?")
        params.append(date_to.strip())
    if account_id not in (None, ""):
        where.append("t.account_id = ?")
        params.append(int(account_id))
    if direction in ("in", "out"):
        where.append("t.direction = ?")
        params.append(direction)

    order_map = {
        "date_asc": "t.tx_date ASC, t.tx_time ASC, t.id ASC",
        "date_desc": "t.tx_date DESC, t.tx_time DESC, t.id DESC",
        "amount_desc": "t.abs_amount_minor DESC, t.tx_date DESC, t.id DESC",
        "amount_asc": "t.abs_amount_minor ASC, t.tx_date ASC, t.id ASC",
    }
    order_sql = order_map.get(sort, order_map["date_asc"])

    rows = conn.execute(
        f"""
        SELECT
            t.id, t.account_id, t.source_tier, t.tx_date, t.tx_time, t.time_reliable,
            t.direction, t.signed_amount_minor, t.abs_amount_minor,
            t.currency, t.currency_scale, t.balance_after_minor,
            t.raw_type, t.raw_description, t.source_memo, t.user_memo,
            t.raw_json, t.source_sheet, t.source_row_no,
            a.institution, a.account_display, a.alias AS account_alias,
            sf.original_filename
        FROM transactions t
        JOIN accounts a ON a.id = t.account_id
        JOIN source_files sf ON sf.id = t.source_file_id
        WHERE {' AND '.join(where)}
        ORDER BY {order_sql}
        """,
        params,
    ).fetchall()

    filtered_rows = [r for r in rows if int(r["id"]) not in confirmed_ids]
    tx_ids = [int(r["id"]) for r in filtered_rows]
    tags_by_tx = get_tags_for_tx_ids(conn, tx_ids)
    att_counts = get_attachment_counts_for_tx_ids(conn, tx_ids)
    pctx = _load_people_context(conn)

    # Full case summary (before sub_tag filter) + sub_tag breakdown + people breakdown
    in_minor = 0
    out_minor = 0
    in_count = 0
    out_count = 0
    sub_buckets: dict[str, dict[str, Any]] = {}
    people_buckets: dict[str, dict[str, Any]] = {}
    tx_items: list[dict[str, Any]] = []

    for r in filtered_rows:
        tid = int(r["id"])
        amt = int(r["abs_amount_minor"])
        r_tags = tags_by_tx.get(tid, [])
        if r["direction"] == "in":
            in_minor += amt
            in_count += 1
        else:
            out_minor += amt
            out_count += 1

        for tg in r_tags:
            if tg == norm:
                continue
            sb = sub_buckets.setdefault(tg, {"tag_name": tg, "tx_count": 0, "in_minor": 0, "out_minor": 0})
            sb["tx_count"] += 1
            if r["direction"] == "in":
                sb["in_minor"] += amt
            else:
                sb["out_minor"] += amt

        _pkey, pdisp = _resolve_tx_person(r, pctx)
        cp_name = pdisp or (r["raw_description"] or r["raw_type"] or "(미표기)")
        pb = people_buckets.setdefault(cp_name, {"name": cp_name, "tx_count": 0, "in_minor": 0, "out_minor": 0})
        pb["tx_count"] += 1
        if r["direction"] == "in":
            pb["in_minor"] += amt
        else:
            pb["out_minor"] += amt

        if norm_sub and norm_sub not in r_tags:
            continue

        signed = int(r["signed_amount_minor"])
        bal = r["balance_after_minor"]
        tx_items.append({
            "id": tid,
            "tx_date": r["tx_date"],
            "tx_time": r["tx_time"],
            "time_reliable": bool(r["time_reliable"]),
            "institution": r["institution"],
            "account_label": r["account_alias"] or r["account_display"],
            "direction": r["direction"],
            "signed_amount_minor": signed,
            "amount_formatted": format_minor(signed, curr, scale, show_sign=True),
            "currency": curr,
            "balance_formatted": format_minor(bal, curr, scale) if bal is not None else "",
            "raw_type": r["raw_type"],
            "raw_description": r["raw_description"],
            "user_memo": r["user_memo"],
            "tags": r_tags,
            "attachment_count": att_counts.get(tid, 0),
        })

    sub_tags_out = []
    for sb in sub_buckets.values():
        vol = sb["in_minor"] + sb["out_minor"]
        net = sb["in_minor"] - sb["out_minor"]
        sub_tags_out.append({
            "tag_name": sb["tag_name"],
            "tx_count": sb["tx_count"],
            "in_minor": sb["in_minor"],
            "out_minor": sb["out_minor"],
            "volume_minor": vol,
            "net_minor": net,
            "in_formatted": format_minor(sb["in_minor"], curr, scale),
            "out_formatted": format_minor(sb["out_minor"], curr, scale),
            "net_formatted": format_minor(net, curr, scale, show_sign=True),
        })
    sub_tags_out.sort(key=lambda x: (-x["volume_minor"], x["tag_name"]))

    people_out = []
    for pb in people_buckets.values():
        vol = pb["in_minor"] + pb["out_minor"]
        net = pb["in_minor"] - pb["out_minor"]
        people_out.append({
            "name": pb["name"],
            "tx_count": pb["tx_count"],
            "in_minor": pb["in_minor"],
            "out_minor": pb["out_minor"],
            "volume_minor": vol,
            "net_minor": net,
            "in_formatted": format_minor(pb["in_minor"], curr, scale),
            "out_formatted": format_minor(pb["out_minor"], curr, scale),
            "net_formatted": format_minor(net, curr, scale, show_sign=True),
        })
    people_out.sort(key=lambda x: (-x["volume_minor"], x["name"]))

    case_note = _load_case_note(conn, norm, currency=curr)
    comb_in = in_minor + case_note["extra_in_minor"]
    comb_out = out_minor + case_note["extra_out_minor"]
    comb_net = comb_in - comb_out

    case_attachments = list_attachments(conn, case_tag=norm)
    tx_attachments: list[dict[str, Any]] = []
    if tx_ids and attachments_table_exists(conn):
        tx_att_map: set[int] = set()
        for start in range(0, len(tx_ids), 500):
            chunk = tx_ids[start : start + 500]
            placeholders = ",".join("?" for _ in chunk)
            arows = conn.execute(
                f"""
                SELECT a.id, a.tx_id, a.case_tag, a.original_filename, a.mime_type,
                       a.size_bytes, a.note, a.created_at, t.tx_date, t.raw_description
                FROM attachments a
                JOIN transactions t ON t.id = a.tx_id
                WHERE a.tx_id IN ({placeholders})
                ORDER BY a.id DESC
                """,
                chunk,
            ).fetchall()
            for r in arows:
                aid = int(r["id"])
                if aid in tx_att_map:
                    continue
                tx_att_map.add(aid)
                mime = r["mime_type"] or ""
                is_img = mime.startswith("image/")
                tx_attachments.append({
                    "id": aid,
                    "tx_id": int(r["tx_id"]),
                    "tx_date": r["tx_date"],
                    "tx_desc": r["raw_description"],
                    "original_filename": r["original_filename"],
                    "mime_type": mime,
                    "is_image": is_img,
                    "is_pdf": mime == "application/pdf",
                    "size_bytes": int(r["size_bytes"] or 0),
                    "view_url": f"/api/attachments/{aid}/view",
                    "download_url": f"/api/attachments/{aid}/download",
                })

    return {
        "tag_name": norm,
        "currency": curr,
        "scale": scale,
        "summary": {
            "tx_count": in_count + out_count,
            "in_count": in_count,
            "out_count": out_count,
            "in_minor": in_minor,
            "out_minor": out_minor,
            "volume_minor": in_minor + out_minor,
            "net_minor": in_minor - out_minor,
            "in_formatted": format_minor(in_minor, curr, scale),
            "out_formatted": format_minor(out_minor, curr, scale),
            "volume_formatted": format_minor(in_minor + out_minor, curr, scale),
            "net_formatted": format_minor(in_minor - out_minor, curr, scale, show_sign=True),
        },
        "case_note": case_note,
        "combined_summary": {
            "in_minor": comb_in,
            "out_minor": comb_out,
            "net_minor": comb_net,
            "volume_minor": comb_in + comb_out,
            "in_formatted": format_minor(comb_in, curr, scale),
            "out_formatted": format_minor(comb_out, curr, scale),
            "net_formatted": format_minor(comb_net, curr, scale, show_sign=True),
            "volume_formatted": format_minor(comb_in + comb_out, curr, scale),
        },
        "sub_tags": sub_tags_out,
        "people_breakdown": people_out,
        "transactions": tx_items,
        "case_attachments": case_attachments,
        "tx_attachments": tx_attachments,
        "active_sub_tag": norm_sub,
    }
