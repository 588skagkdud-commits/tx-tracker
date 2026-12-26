from __future__ import annotations

import re
import sqlite3
from dataclasses import dataclass
from datetime import datetime, timezone
from decimal import Decimal

from .models import decimal_to_minor, format_minor, get_currency_scale


@dataclass
class ParsedQuery:
    raw: str
    terms: list[str]
    amount_minor: int | None
    amount_currency_hint: str | None


_KR_UNIT_RE = re.compile(
    r"^(?:(?P<eok>\d+(?:\.\d+)?)억)?(?:\s*(?P<cheon>\d+(?:\.\d+)?)천)?(?:\s*(?P<man>\d+(?:\.\d+)?)만)?(?:원)?$"
)
_COMMA_OR_WON_RE = re.compile(r"^(?P<num>\d{1,3}(?:,\d{3})+|\d+)(?P<won>원)?$")


def _try_parse_amount_token(token: str) -> int | None:
    """
    Parse Korean shorthand or formatted amount tokens into KRW won integer:
      '1000만원' -> 10_000_000
      '500만'    -> 5_000_000
      '1억'      -> 100_000_000
      '1억5천만원' -> 150_000_000
      '10,000,000' -> 10_000_000
      '250117원' -> 250_117
      '10000000' -> 10_000_000 (bare >= 5 digits, avoiding 4-digit years like 2026)
    """
    t = token.strip()
    if not t:
        return None

    # Handle Korean units (억/만/천만원)
    if any(u in t for u in ("억", "만")):
        cleaned = t.replace(",", "")
        # Case like "1억5000만원" or "1억5천만원" or "1000만원" or "500만" or "1억"
        m = re.fullmatch(
            r"(?:(?P<eok>\d+(?:\.\d+)?)억)?(?:(?P<man>\d+(?:\.\d+)?)만)?(?:(?P<cheon>\d+(?:\.\d+)?)천만)?원?",
            cleaned,
        )
        if m and any(m.group(k) for k in ("eok", "man", "cheon")):
            total = Decimal("0")
            if m.group("eok"):
                total += Decimal(m.group("eok")) * Decimal("100000000")
            if m.group("cheon"):
                total += Decimal(m.group("cheon")) * Decimal("10000000")
            if m.group("man"):
                total += Decimal(m.group("man")) * Decimal("10000")
            return int(total)
        # Also handle "1억5천만원" where 천 precedes 만
        m2 = re.fullmatch(r"(?:(?P<eok>\d+(?:\.\d+)?)억)?(?P<cheon>\d+(?:\.\d+)?)천만원?", cleaned)
        if m2:
            total = Decimal("0")
            if m2.group("eok"):
                total += Decimal(m2.group("eok")) * Decimal("100000000")
            total += Decimal(m2.group("cheon")) * Decimal("10000000")
            return int(total)
        return None

    # Comma-formatted numbers or explicit "원" suffix or >= 5 digit plain integers
    m3 = _COMMA_OR_WON_RE.fullmatch(t)
    if m3:
        num_str = m3.group("num").replace(",", "")
        has_comma = "," in m3.group("num")
        has_won = bool(m3.group("won"))
        val = int(num_str)
        if has_comma or has_won or len(num_str) >= 5:
            return val
    return None


def parse_query_string(q: str | None) -> ParsedQuery:
    raw = (q or "").strip()
    if not raw:
        return ParsedQuery(raw="", terms=[], amount_minor=None, amount_currency_hint=None)

    # Merge patterns like "1억 5000만원" -> "1억5000만원" before splitting
    merged = re.sub(r"(\d+억)\s+(\d+(?:천|만|천만)원?)", r"\1\2", raw)
    tokens = merged.split()

    terms: list[str] = []
    amount_minor: int | None = None
    currency_hint: str | None = None

    i = 0
    while i < len(tokens):
        tok = tokens[i]
        upper = tok.upper()
        if upper in ("USD", "CAD", "KRW") and i + 1 < len(tokens):
            amt_candidate = tokens[i + 1].replace(",", "")
            if re.fullmatch(r"\d+(?:\.\d{1,2})?", amt_candidate):
                amount_minor, _ = decimal_to_minor(amt_candidate, upper)
                currency_hint = upper
                i += 2
                continue
        if amount_minor is None:
            parsed_amt = _try_parse_amount_token(tok)
            if parsed_amt is not None:
                amount_minor = parsed_amt
                i += 1
                continue
        terms.append(tok)
        i += 1

    return ParsedQuery(raw=raw, terms=terms, amount_minor=amount_minor, amount_currency_hint=currency_hint)


def _parse_user_amount(val: str | None, currency: str | None = None) -> int | None:
    if val is None:
        return None
    s = str(val).strip()
    if not s:
        return None
    kr_amt = _try_parse_amount_token(s)
    if kr_amt is not None and (not currency or currency.upper() == "KRW"):
        return kr_amt
    curr = (currency or "KRW").upper()
    minor, _ = decimal_to_minor(s.replace("원", ""), curr)
    return abs(minor)


def _detect_matched_fields(row: sqlite3.Row, terms: list[str], amount_filtered: bool) -> list[str]:
    fields: list[str] = []
    if terms:
        checks = [
            ("내용", row["raw_description"]),
            ("적요", row["raw_type"]),
            ("메모", row["user_memo"]),
            ("원본메모", row["source_memo"]),
            ("거래점", row["branch_or_channel"]),
            ("계좌", f"{row['institution']} {row['account_display']}"),
        ]
        for label, val in checks:
            low = (val or "").lower()
            if any(t.lower() in low for t in terms):
                fields.append(label)
    if amount_filtered:
        fields.append("금액")
    return fields


def _summarize_rows(rows: list[sqlite3.Row]) -> dict[str, list[dict]]:
    """
    Build strictly separated per-source-tier, per-currency summaries.
    Never mixes KRW/USD/CAD and never mixes bank_original with aggregator.
    """
    buckets: dict[str, dict[str, dict]] = {"bank_original": {}, "aggregator": {}}
    for r in rows:
        tier = r["source_tier"]
        curr = r["currency"]
        scale = r["currency_scale"]
        if curr not in buckets[tier]:
            buckets[tier][curr] = {
                "currency": curr,
                "scale": scale,
                "count": 0,
                "in_count": 0,
                "in_minor": 0,
                "out_count": 0,
                "out_minor": 0,
                "zero_count": 0,
                "net_minor": 0,
            }
        b = buckets[tier][curr]
        signed = int(r["signed_amount_minor"])
        b["count"] += 1
        b["net_minor"] += signed
        if signed > 0:
            b["in_count"] += 1
            b["in_minor"] += signed
        elif signed < 0:
            b["out_count"] += 1
            b["out_minor"] += abs(signed)
        else:
            b["zero_count"] += 1

    out: dict[str, list[dict]] = {}
    for tier, curr_map in buckets.items():
        items = []
        for curr in sorted(curr_map.keys()):
            b = curr_map[curr]
            scale = b["scale"]
            b["in_formatted"] = format_minor(b["in_minor"], curr, scale)
            b["out_formatted"] = format_minor(b["out_minor"], curr, scale)
            b["net_formatted"] = format_minor(b["net_minor"], curr, scale, show_sign=True)
            items.append(b)
        out[tier] = items
    return out


def search_transactions(
    conn: sqlite3.Connection,
    *,
    q: str = "",
    date_from: str = "",
    date_to: str = "",
    amount_exact: str = "",
    amount_min: str = "",
    amount_max: str = "",
    direction: str = "",
    institution: str = "",
    account_id: int | str | None = None,
    currency: str = "",
    include_banksalad: bool = False,
    tx_ids: list[int] | None = None,
    limit: int | None = 500,
) -> dict:
    parsed_q = parse_query_string(q)

    where: list[str] = []
    params: list = []

    if tx_ids:
        placeholders = ",".join("?" for _ in tx_ids)
        where.append(f"t.id IN ({placeholders})")
        params.extend(tx_ids)
    else:
        if not include_banksalad:
            where.append("t.source_tier = 'bank_original'")

        eff_currency = (currency or parsed_q.amount_currency_hint or "").strip().upper()
        if eff_currency:
            where.append("t.currency = ?")
            params.append(eff_currency)

        if date_from.strip():
            where.append("t.tx_date >= ?")
            params.append(date_from.strip())
        if date_to.strip():
            where.append("t.tx_date <= ?")
            params.append(date_to.strip())

        if direction in ("in", "out", "zero"):
            where.append("t.direction = ?")
            params.append(direction)

        if institution.strip():
            where.append("a.institution = ?")
            params.append(institution.strip())

        if account_id not in (None, ""):
            where.append("t.account_id = ?")
            params.append(int(account_id))

        # Exact amount (from explicit input or shorthand query like "홍길동 1000만원")
        exact_minor = _parse_user_amount(amount_exact, eff_currency or "KRW")
        if exact_minor is None and parsed_q.amount_minor is not None:
            exact_minor = parsed_q.amount_minor

        min_minor = _parse_user_amount(amount_min, eff_currency or "KRW")
        max_minor = _parse_user_amount(amount_max, eff_currency or "KRW")

        amount_filtered = False
        if exact_minor is not None:
            where.append("t.abs_amount_minor = ?")
            params.append(exact_minor)
            amount_filtered = True
        else:
            if min_minor is not None:
                where.append("t.abs_amount_minor >= ?")
                params.append(min_minor)
                amount_filtered = True
            if max_minor is not None:
                where.append("t.abs_amount_minor <= ?")
                params.append(max_minor)
                amount_filtered = True

        # SQLite FTS5 trigram index for 3+ char Korean/English substrings; LIKE fallback for 1-2 char terms
        for term in parsed_q.terms:
            if len(term) >= 3:
                fts_phrase = '"' + term.replace('"', '""') + '"'
                where.append(
                    "t.id IN (SELECT rowid FROM transactions_fts WHERE transactions_fts MATCH ?)"
                )
                params.append(fts_phrase)
            else:
                like_pat = f"%{term.lower()}%"
                where.append(
                    "(LOWER(t.search_text) LIKE ? OR LOWER(t.raw_description) LIKE ? "
                    "OR LOWER(t.raw_type) LIKE ? OR LOWER(t.user_memo) LIKE ? "
                    "OR LOWER(t.source_memo) LIKE ? OR LOWER(a.account_display) LIKE ? "
                    "OR LOWER(a.institution) LIKE ?)"
                )
                params.extend([like_pat] * 7)

    where_sql = f"WHERE {' AND '.join(where)}" if where else ""
    base_sql = f"""
        SELECT
            t.*,
            a.institution,
            a.account_display,
            a.account_no_masked,
            a.product_name,
            sf.original_filename,
            sf.parser_id,
            sf.unverified_format,
            sf.balance_ok
        FROM transactions t
        JOIN accounts a ON a.id = t.account_id
        JOIN source_files sf ON sf.id = t.source_file_id
        {where_sql}
        ORDER BY t.tx_date DESC, t.tx_time DESC, t.file_row_order DESC, t.id DESC
    """

    all_rows = conn.execute(base_sql, params).fetchall()
    total_count = len(all_rows)
    summary = _summarize_rows(all_rows)

    display_rows = all_rows[:limit] if (limit is not None and total_count > limit) else all_rows
    amount_filtered_flag = bool(
        (not tx_ids)
        and (
            _parse_user_amount(amount_exact, currency or "KRW") is not None
            or parsed_q.amount_minor is not None
            or _parse_user_amount(amount_min, currency or "KRW") is not None
            or _parse_user_amount(amount_max, currency or "KRW") is not None
        )
    )

    items = []
    for r in display_rows:
        curr = r["currency"]
        scale = r["currency_scale"]
        signed = int(r["signed_amount_minor"])
        bal = r["balance_after_minor"]
        items.append({
            "id": int(r["id"]),
            "account_id": int(r["account_id"]),
            "source_file_id": int(r["source_file_id"]),
            "source_tier": r["source_tier"],
            "source_tier_label": "은행 원본" if r["source_tier"] == "bank_original" else "뱅크샐러드",
            "tx_date": r["tx_date"],
            "tx_time": r["tx_time"],
            "time_reliable": bool(r["time_reliable"]),
            "institution": r["institution"],
            "account_display": r["account_display"],
            "account_no_masked": r["account_no_masked"],
            "direction": r["direction"],
            "signed_amount_minor": signed,
            "abs_amount_minor": int(r["abs_amount_minor"]),
            "amount_formatted": format_minor(signed, curr, scale, show_sign=True),
            "currency": curr,
            "currency_scale": scale,
            "balance_after_minor": bal,
            "balance_formatted": format_minor(bal, curr, scale) if bal is not None else "",
            "raw_type": r["raw_type"],
            "raw_description": r["raw_description"],
            "branch_or_channel": r["branch_or_channel"],
            "source_memo": r["source_memo"],
            "user_memo": r["user_memo"],
            "original_filename": r["original_filename"],
            "source_sheet": r["source_sheet"],
            "source_row_no": int(r["source_row_no"]),
            "unverified_format": bool(r["unverified_format"]),
            "matched_fields": _detect_matched_fields(r, parsed_q.terms, amount_filtered_flag),
        })

    return {
        "items": items,
        "total_count": total_count,
        "truncated": limit is not None and total_count > limit,
        "limit": limit,
        "summary": summary,
        "parsed_query": {
            "raw": parsed_q.raw,
            "terms": parsed_q.terms,
            "amount_minor": parsed_q.amount_minor,
            "amount_currency_hint": parsed_q.amount_currency_hint,
        },
    }


def _row_to_brief(r: sqlite3.Row) -> dict:
    curr = r["currency"]
    scale = r["currency_scale"]
    signed = int(r["signed_amount_minor"])
    bal = r["balance_after_minor"]
    return {
        "id": int(r["id"]),
        "tx_date": r["tx_date"],
        "tx_time": r["tx_time"],
        "direction": r["direction"],
        "signed_amount_minor": signed,
        "amount_formatted": format_minor(signed, curr, scale, show_sign=True),
        "currency": curr,
        "balance_formatted": format_minor(bal, curr, scale) if bal is not None else "",
        "raw_type": r["raw_type"],
        "raw_description": r["raw_description"],
        "user_memo": r["user_memo"],
        "source_row_no": int(r["source_row_no"]),
    }


def get_transaction_detail(conn: sqlite3.Connection, tx_id: int, neighbors: int = 5) -> dict | None:
    row = conn.execute(
        """
        SELECT
            t.*,
            a.institution,
            a.account_display,
            a.account_no_masked,
            a.product_name,
            sf.original_filename,
            sf.stored_path,
            sf.parser_id,
            sf.period_start,
            sf.period_end,
            sf.unverified_format,
            sf.balance_ok
        FROM transactions t
        JOIN accounts a ON a.id = t.account_id
        JOIN source_files sf ON sf.id = t.source_file_id
        WHERE t.id = ?
        """,
        (tx_id,),
    ).fetchone()
    if row is None:
        return None

    # Same-account chronological neighbors: up to 5 before and 5 after
    # Chronological key: (tx_date, tx_time, file_row_order, id)
    prev_rows = conn.execute(
        """
        SELECT * FROM transactions
        WHERE account_id = ?
          AND (
            tx_date < ?
            OR (tx_date = ? AND tx_time < ?)
            OR (tx_date = ? AND tx_time = ? AND file_row_order < ?)
            OR (tx_date = ? AND tx_time = ? AND file_row_order = ? AND id < ?)
          )
        ORDER BY tx_date DESC, tx_time DESC, file_row_order DESC, id DESC
        LIMIT ?
        """,
        (
            row["account_id"],
            row["tx_date"],
            row["tx_date"], row["tx_time"],
            row["tx_date"], row["tx_time"], row["file_row_order"],
            row["tx_date"], row["tx_time"], row["file_row_order"], row["id"],
            neighbors,
        ),
    ).fetchall()

    next_rows = conn.execute(
        """
        SELECT * FROM transactions
        WHERE account_id = ?
          AND (
            tx_date > ?
            OR (tx_date = ? AND tx_time > ?)
            OR (tx_date = ? AND tx_time = ? AND file_row_order > ?)
            OR (tx_date = ? AND tx_time = ? AND file_row_order = ? AND id > ?)
          )
        ORDER BY tx_date ASC, tx_time ASC, file_row_order ASC, id ASC
        LIMIT ?
        """,
        (
            row["account_id"],
            row["tx_date"],
            row["tx_date"], row["tx_time"],
            row["tx_date"], row["tx_time"], row["file_row_order"],
            row["tx_date"], row["tx_time"], row["file_row_order"], row["id"],
            neighbors,
        ),
    ).fetchall()

    curr = row["currency"]
    scale = row["currency_scale"]
    signed = int(row["signed_amount_minor"])
    bal = row["balance_after_minor"]

    return {
        "tx": {
            "id": int(row["id"]),
            "account_id": int(row["account_id"]),
            "source_tier": row["source_tier"],
            "source_tier_label": "은행 원본" if row["source_tier"] == "bank_original" else "뱅크샐러드",
            "tx_date": row["tx_date"],
            "tx_time": row["tx_time"],
            "time_reliable": bool(row["time_reliable"]),
            "institution": row["institution"],
            "account_display": row["account_display"],
            "account_no_masked": row["account_no_masked"],
            "direction": row["direction"],
            "signed_amount_minor": signed,
            "amount_formatted": format_minor(signed, curr, scale, show_sign=True),
            "currency": curr,
            "balance_formatted": format_minor(bal, curr, scale) if bal is not None else "원본 미제공",
            "raw_type": row["raw_type"],
            "raw_description": row["raw_description"],
            "branch_or_channel": row["branch_or_channel"],
            "source_memo": row["source_memo"],
            "user_memo": row["user_memo"],
            "original_filename": row["original_filename"],
            "source_sheet": row["source_sheet"],
            "source_row_no": int(row["source_row_no"]),
            "period_start": row["period_start"],
            "period_end": row["period_end"],
            "unverified_format": bool(row["unverified_format"]),
        },
        # Return prev_rows in chronological order (oldest -> newest)
        "prev_rows": [_row_to_brief(r) for r in reversed(prev_rows)],
        "next_rows": [_row_to_brief(r) for r in next_rows],
    }


def update_user_memo(conn: sqlite3.Connection, tx_id: int, memo: str) -> bool:
    now_iso = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    with conn:
        cur = conn.execute(
            "UPDATE transactions SET user_memo = ?, updated_at = ? WHERE id = ?",
            ((memo or "").strip(), now_iso, tx_id),
        )
    return cur.rowcount == 1


def list_filter_options(conn: sqlite3.Connection) -> dict:
    institutions = [
        r["institution"]
        for r in conn.execute("SELECT DISTINCT institution FROM accounts ORDER BY institution").fetchall()
    ]
    accounts = [
        dict(r)
        for r in conn.execute(
            """
            SELECT
                a.id, a.institution, a.account_display, a.source_tier,
                COUNT(t.id) AS tx_count,
                MIN(t.tx_date) AS date_min,
                MAX(t.tx_date) AS date_max
            FROM accounts a
            LEFT JOIN transactions t ON t.account_id = a.id
            GROUP BY a.id
            ORDER BY CASE WHEN a.source_tier = 'bank_original' THEN 0 ELSE 1 END, a.institution, a.account_display
            """
        ).fetchall()
    ]
    currencies = [
        r["currency"]
        for r in conn.execute("SELECT DISTINCT currency FROM transactions ORDER BY currency").fetchall()
    ]
    source_files = [
        dict(r)
        for r in conn.execute(
            """
            SELECT
                id, original_filename, institution, parser_id, source_tier,
                period_start, period_end, row_count, inserted_count, skipped_dup_count,
                skipped_notice_rows, balance_ok, balance_mismatch_count, unverified_format, imported_at
            FROM source_files
            ORDER BY id DESC
            """
        ).fetchall()
    ]
    totals = conn.execute(
        """
        SELECT
            SUM(CASE WHEN source_tier = 'bank_original' THEN 1 ELSE 0 END) AS bank_count,
            SUM(CASE WHEN source_tier = 'aggregator' THEN 1 ELSE 0 END) AS agg_count,
            COUNT(*) AS all_count
        FROM transactions
        """
    ).fetchone()
    return {
        "institutions": institutions,
        "accounts": accounts,
        "currencies": currencies or ["KRW"],
        "source_files": source_files,
        "bank_count": int(totals["bank_count"] or 0),
        "agg_count": int(totals["agg_count"] or 0),
        "all_count": int(totals["all_count"] or 0),
    }
