from __future__ import annotations

import re
import sqlite3
from dataclasses import dataclass, field
from datetime import datetime, timezone
from decimal import Decimal

from .attachments import (
    attachments_table_exists,
    get_attachment_counts_for_tx_ids,
    list_attachments,
)
from .models import decimal_to_minor, format_minor, get_currency_scale
from .tags import _tags_tables_exist, get_tags_for_tx_ids, list_tags_with_counts, normalize_tag_name


@dataclass
class QueryClause:
    terms: list[str] = field(default_factory=list)
    tags: list[str] = field(default_factory=list)
    exclude_terms: list[str] = field(default_factory=list)
    exclude_tags: list[str] = field(default_factory=list)
    amount_minor: int | None = None
    amount_currency_hint: str | None = None


@dataclass
class ParsedQuery:
    raw: str
    terms: list[str]
    amount_minor: int | None
    amount_currency_hint: str | None
    tags: list[str] = field(default_factory=list)
    exclude_terms: list[str] = field(default_factory=list)
    exclude_tags: list[str] = field(default_factory=list)
    clauses: list[QueryClause] = field(default_factory=list)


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


def _parse_single_clause(segment: str) -> QueryClause:
    merged = re.sub(r"(\d+억)\s+(\d+(?:천|만|천만)원?)", r"\1\2", segment.strip())
    tokens = merged.split()

    terms: list[str] = []
    tags: list[str] = []
    exclude_terms: list[str] = []
    exclude_tags: list[str] = []
    seen_tags: set[str] = set()
    seen_ex_tags: set[str] = set()
    amount_minor: int | None = None
    currency_hint: str | None = None

    i = 0
    while i < len(tokens):
        tok = tokens[i]
        if tok.startswith("-#"):
            nt = normalize_tag_name(tok[1:])
            if nt and nt not in seen_ex_tags:
                seen_ex_tags.add(nt)
                exclude_tags.append(nt)
            i += 1
            continue
        if tok.startswith("-") and len(tok) >= 2 and not re.fullmatch(r"-\d[\d,.]*", tok):
            ex = tok[1:].strip()
            if ex:
                exclude_terms.append(ex)
            i += 1
            continue
        if tok.startswith("#"):
            norm_tag = normalize_tag_name(tok)
            if norm_tag and norm_tag not in seen_tags:
                seen_tags.add(norm_tag)
                tags.append(norm_tag)
            i += 1
            continue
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

    return QueryClause(
        terms=terms,
        tags=tags,
        exclude_terms=exclude_terms,
        exclude_tags=exclude_tags,
        amount_minor=amount_minor,
        amount_currency_hint=currency_hint,
    )


def parse_query_string(q: str | None) -> ParsedQuery:
    raw = (q or "").strip()
    if not raw:
        return ParsedQuery(raw="", terms=[], amount_minor=None, amount_currency_hint=None, tags=[], clauses=[])

    # Split OR clauses on '|' or on commas NOT surrounded by digits (preserves 10,000,000)
    raw_segments = re.split(r"\s*(?:\||(?<!\d),(?!\d))\s*", raw)
    clauses: list[QueryClause] = []
    for seg in raw_segments:
        if not seg.strip():
            continue
        cl = _parse_single_clause(seg)
        if cl.terms or cl.tags or cl.exclude_terms or cl.exclude_tags or cl.amount_minor is not None:
            clauses.append(cl)

    if not clauses:
        return ParsedQuery(raw=raw, terms=[], amount_minor=None, amount_currency_hint=None, tags=[], clauses=[])

    # Top-level summary fields preserve full backward compatibility with single-clause callers
    first = clauses[0]
    all_terms = list(dict.fromkeys(t for cl in clauses for t in cl.terms))
    all_tags = list(dict.fromkeys(t for cl in clauses for t in cl.tags))
    all_ex_terms = list(dict.fromkeys(t for cl in clauses for t in cl.exclude_terms))
    all_ex_tags = list(dict.fromkeys(t for cl in clauses for t in cl.exclude_tags))

    return ParsedQuery(
        raw=raw,
        terms=first.terms if len(clauses) == 1 else all_terms,
        amount_minor=first.amount_minor if len(clauses) == 1 else None,
        amount_currency_hint=first.amount_currency_hint if len(clauses) == 1 else None,
        tags=first.tags if len(clauses) == 1 else all_tags,
        exclude_terms=first.exclude_terms if len(clauses) == 1 else all_ex_terms,
        exclude_tags=first.exclude_tags if len(clauses) == 1 else all_ex_tags,
        clauses=clauses,
    )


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
    institutions: list[str] | None = None,
    account_id: int | str | None = None,
    account_ids: list[int] | None = None,
    currency: str = "",
    include_banksalad: bool = False,
    exclude_internal_transfers: bool = False,
    tags: list[str] | None = None,
    tag_filter: str = "",
    memo_filter: str = "",
    attachment_filter: str = "",
    sort: str = "date_desc",
    tx_ids: list[int] | None = None,
    limit: int | None = 500,
) -> dict:
    parsed_q = parse_query_string(q)

    extra_tags: list[str] = []
    seen_extra: set[str] = set()
    for raw_t in list(tags or []):
        nt = normalize_tag_name(raw_t)
        if nt and nt not in seen_extra:
            seen_extra.add(nt)
            extra_tags.append(nt)

    eff_tags: list[str] = list(dict.fromkeys(list(parsed_q.tags) + extra_tags))

    where: list[str] = []
    params: list = []

    if tx_ids:
        placeholders = ",".join("?" for _ in tx_ids)
        where.append(f"t.id IN ({placeholders})")
        params.extend(tx_ids)
    else:
        if not include_banksalad:
            where.append("t.source_tier = 'bank_original'")

        if exclude_internal_transfers:
            subqueries = []
            has_it = conn.execute(
                "SELECT 1 FROM sqlite_master WHERE type='table' AND name='internal_transfers'"
            ).fetchone()
            if has_it:
                subqueries.append("SELECT out_tx_id FROM internal_transfers WHERE status = 'confirmed'")
                subqueries.append("SELECT in_tx_id FROM internal_transfers WHERE status = 'confirmed'")
            has_sit = conn.execute(
                "SELECT 1 FROM sqlite_master WHERE type='table' AND name='single_internal_transfers'"
            ).fetchone()
            if has_sit:
                subqueries.append("SELECT tx_id FROM single_internal_transfers WHERE status = 'confirmed'")
            if subqueries:
                where.append(f"t.id NOT IN ({' UNION '.join(subqueries)})")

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

        eff_insts = list(dict.fromkeys([s.strip() for s in ([institution] if institution.strip() else []) + list(institutions or []) if s and s.strip()]))
        if eff_insts:
            placeholders = ",".join("?" for _ in eff_insts)
            where.append(f"a.institution IN ({placeholders})")
            params.extend(eff_insts)

        eff_acc_ids = list(dict.fromkeys(([int(account_id)] if account_id not in (None, "") else []) + [int(x) for x in (account_ids or []) if x not in (None, "")]))
        if eff_acc_ids:
            placeholders = ",".join("?" for _ in eff_acc_ids)
            where.append(f"t.account_id IN ({placeholders})")
            params.extend(eff_acc_ids)

        if tag_filter == "untagged":
            if _tags_tables_exist(conn):
                where.append("NOT EXISTS (SELECT 1 FROM transaction_tags tt WHERE tt.tx_id = t.id)")
        elif tag_filter == "tagged":
            if _tags_tables_exist(conn):
                where.append("EXISTS (SELECT 1 FROM transaction_tags tt WHERE tt.tx_id = t.id)")
            else:
                where.append("1 = 0")

        if memo_filter == "with_memo":
            where.append("TRIM(t.user_memo) != ''")

        if attachment_filter == "with_attachment":
            if attachments_table_exists(conn):
                where.append("EXISTS (SELECT 1 FROM attachments atch WHERE atch.tx_id = t.id)")
            else:
                where.append("1 = 0")
        elif attachment_filter == "without_attachment":
            if attachments_table_exists(conn):
                where.append("NOT EXISTS (SELECT 1 FROM attachments atch WHERE atch.tx_id = t.id)")

        # Explicit amount range / exact filter
        exact_minor = _parse_user_amount(amount_exact, eff_currency or "KRW")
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

        # Helper to build SQL predicates for one AND clause
        def _build_clause_sql(cl: QueryClause) -> tuple[str, list]:
            c_parts: list[str] = []
            c_params: list = []
            if cl.amount_minor is not None and exact_minor is None:
                c_parts.append("t.abs_amount_minor = ?")
                c_params.append(cl.amount_minor)
                if cl.amount_currency_hint and not eff_currency:
                    c_parts.append("t.currency = ?")
                    c_params.append(cl.amount_currency_hint)
            for term in cl.terms:
                if len(term) >= 3:
                    fts_phrase = '"' + term.replace('"', '""') + '"'
                    c_parts.append("t.id IN (SELECT rowid FROM transactions_fts WHERE transactions_fts MATCH ?)")
                    c_params.append(fts_phrase)
                else:
                    like_pat = f"%{term.lower()}%"
                    c_parts.append(
                        "(LOWER(t.search_text) LIKE ? OR LOWER(t.raw_description) LIKE ? "
                        "OR LOWER(t.raw_type) LIKE ? OR LOWER(t.user_memo) LIKE ? "
                        "OR LOWER(t.source_memo) LIKE ? OR LOWER(a.account_display) LIKE ? "
                        "OR LOWER(a.institution) LIKE ?)"
                    )
                    c_params.extend([like_pat] * 7)
            for ex_term in cl.exclude_terms:
                like_pat = f"%{ex_term.lower()}%"
                c_parts.append(
                    "NOT (LOWER(t.search_text) LIKE ? OR LOWER(t.raw_description) LIKE ? "
                    "OR LOWER(t.raw_type) LIKE ? OR LOWER(t.user_memo) LIKE ? "
                    "OR LOWER(t.source_memo) LIKE ? OR LOWER(a.account_display) LIKE ? "
                    "OR LOWER(a.institution) LIKE ?)"
                )
                c_params.extend([like_pat] * 7)
            if cl.tags:
                if not _tags_tables_exist(conn):
                    c_parts.append("1 = 0")
                else:
                    for tag_name in cl.tags:
                        c_parts.append(
                            "EXISTS ("
                            "SELECT 1 FROM transaction_tags tt "
                            "JOIN tags tg ON tg.id = tt.tag_id "
                            "WHERE tt.tx_id = t.id AND tg.name = ?"
                            ")"
                        )
                        c_params.append(tag_name)
            if cl.exclude_tags and _tags_tables_exist(conn):
                for ex_tag in cl.exclude_tags:
                    c_parts.append(
                        "NOT EXISTS ("
                        "SELECT 1 FROM transaction_tags tt "
                        "JOIN tags tg ON tg.id = tt.tag_id "
                        "WHERE tt.tx_id = t.id AND tg.name = ?"
                        ")"
                    )
                    c_params.append(ex_tag)
            return (" AND ".join(c_parts), c_params)

        if parsed_q.clauses:
            or_sqls: list[str] = []
            or_params: list = []
            for cl in parsed_q.clauses:
                c_sql, c_par = _build_clause_sql(cl)
                if c_sql:
                    or_sqls.append(f"({c_sql})")
                    or_params.extend(c_par)
            if or_sqls:
                where.append(f"({' OR '.join(or_sqls)})")
                params.extend(or_params)

        # Extra tags argument (if provided separately from q)
        if extra_tags:
            if not _tags_tables_exist(conn):
                where.append("1 = 0")
            else:
                for tag_name in extra_tags:
                    where.append(
                        "EXISTS ("
                        "SELECT 1 FROM transaction_tags tt "
                        "JOIN tags tg ON tg.id = tt.tag_id "
                        "WHERE tt.tx_id = t.id AND tg.name = ?"
                        ")"
                    )
                    params.append(tag_name)

    order_map = {
        "date_desc": "t.tx_date DESC, t.tx_time DESC, t.file_row_order DESC, t.id DESC",
        "date_asc": "t.tx_date ASC, t.tx_time ASC, t.file_row_order ASC, t.id ASC",
        "amount_desc": "t.abs_amount_minor DESC, t.tx_date DESC, t.id DESC",
        "amount_asc": "t.abs_amount_minor ASC, t.tx_date ASC, t.id ASC",
    }
    order_sql = order_map.get(sort, order_map["date_desc"])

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
        ORDER BY {order_sql}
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

    display_tx_ids = [int(r["id"]) for r in display_rows]
    tags_by_tx = get_tags_for_tx_ids(conn, display_tx_ids)
    att_counts = get_attachment_counts_for_tx_ids(conn, display_tx_ids)

    items = []
    for r in display_rows:
        curr = r["currency"]
        scale = r["currency_scale"]
        signed = int(r["signed_amount_minor"])
        bal = r["balance_after_minor"]
        matched_fields = _detect_matched_fields(r, parsed_q.terms, amount_filtered_flag)
        if eff_tags:
            matched_fields.append("태그")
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
            "tags": tags_by_tx.get(int(r["id"]), []),
            "attachment_count": att_counts.get(int(r["id"]), 0),
            "original_filename": r["original_filename"],
            "source_sheet": r["source_sheet"],
            "source_row_no": int(r["source_row_no"]),
            "unverified_format": bool(r["unverified_format"]),
            "matched_fields": matched_fields,
        })

    return {
        "items": items,
        "total_count": total_count,
        "truncated": limit is not None and total_count > limit,
        "limit": limit,
        "summary": summary,
        "parsed_tags": eff_tags,
        "parsed_query": {
            "raw": parsed_q.raw,
            "terms": parsed_q.terms,
            "tags": eff_tags,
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

    from .people import get_tx_assigned_person
    from .transfers import get_tx_internal_transfer_info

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
            "tags": get_tags_for_tx_ids(conn, [int(row["id"])]).get(int(row["id"]), []),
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
        "internal_transfer": get_tx_internal_transfer_info(conn, int(row["id"])),
        "assigned_person": get_tx_assigned_person(conn, int(row["id"])),
        "all_tags": list_tags_with_counts(conn),
        "attachments": list_attachments(conn, tx_id=int(row["id"])),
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
    acc_cols = {r[1] for r in conn.execute("PRAGMA table_info(accounts)").fetchall()}
    alias_expr = "a.alias" if "alias" in acc_cols else "'' AS alias"
    own_expr = "a.is_own_account" if "is_own_account" in acc_cols else "CASE WHEN a.source_tier = 'bank_original' THEN 1 ELSE 0 END AS is_own_account"
    accounts = [
        dict(r)
        for r in conn.execute(
            f"""
            SELECT
                a.id, a.institution, a.account_display, a.source_tier,
                {alias_expr}, {own_expr},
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
    years = [
        r[0]
        for r in conn.execute(
            "SELECT DISTINCT SUBSTR(tx_date, 1, 4) AS y FROM transactions WHERE LENGTH(tx_date) >= 4 ORDER BY y DESC"
        ).fetchall()
    ]
    return {
        "institutions": institutions,
        "accounts": accounts,
        "currencies": currencies or ["KRW"],
        "years": years,
        "source_files": source_files,
        "bank_count": int(totals["bank_count"] or 0),
        "agg_count": int(totals["agg_count"] or 0),
        "all_count": int(totals["all_count"] or 0),
    }
