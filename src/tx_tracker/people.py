from __future__ import annotations

import json
import re
import sqlite3
from datetime import datetime, timezone
from typing import Any

from .db import get_setting
from .attachments import get_attachment_counts_for_tx_ids
from .models import format_minor, get_currency_scale
from .tags import _tags_tables_exist, get_tags_for_tx_ids, parse_tag_input
from .transfers import get_confirmed_transfer_tx_ids

# Noise keywords (banks, cards, insurance, utilities, fees, platforms, retail/daily spend)
# Corporate / real-estate / trust / legal counterparties are intentionally allowed.
_NON_PERSON_KEYWORDS = (
    "은행", "증권", "카드", "보험", "생명", "화재",
    "캐피탈", "저축", "페이", "네이버", "카카오", "토스", "쿠팡", "배달", "마트",
    "편의점", "병원", "약국", "세무", "국세", "지방세", "건강보험", "국민연금",
    "한국전력", "도시가스", "관리비", "이자", "수수료", "배당", "환전", "체크",
    "신용", "결제", "자동이체", "공과금", "통신", "SKT", "KT", "LGU", "애플",
    "구글", "유튜브", "스타벅스", "다이소", "올리브영", "하이패스", "주유소", "주차",
    "항공", "호텔", "코레일", "ATM", "CD", "펌뱅킹", "오픈뱅킹", "대출", "예금",
    "적금", "청약", "펀드", "ETF", "CMA", "IRP", "ISA", "연금", "세금", "원천징수",
    "소득세", "부가세", "재산세", "취득세", "보험료", "포인트", "캐시백", "환급",
    "정정", "취소", "의원", "치과", "한의원", "스토어", "마켓", "카페", "커피",
    "식당", "택시", "버스", "지하철", "새마을", "우체국", "수협", "신협",
    "국고", "국립", "시청", "구청", "군청", "동사무소", "경찰", "법원",
    "케이뱅크", "국민", "신한", "농협", "하나", "우리", "기업", "제일", "씨티",
    "수수", "결산", "세입", "세출", "급여", "상여", "알바",
    "삼성", "엘지", "현대", "기아", "롯", "신세계", "이마트", "홈플러스", "GS", "CU",
    "세븐", "버거", "맥도날", "배민", "요기요", "당근", "번개", "중고", "무신사", "컬리",
    "SSG", "11번가", "지마켓", "옥션", "티몬", "위메프", "인터파크", "넷플릭스", "디즈니",
    "멜론", "지니", "스포티", "클라우드", "아마존", "깃허브", "오픈에이",
)

_FAMILY_TERMS = {
    "엄마", "아빠", "어머니", "아버지", "남편", "아내", "와이프", "신랑",
    "형", "오빠", "누나", "언니", "동생", "여동생", "남동생",
    "할머니", "할아버지", "외할머니", "외할아버지",
    "장모", "장인", "장모님", "장인어른", "시어머니", "시아버지", "시엄마", "시아빠",
    "고모", "이모", "삼촌", "외삼촌", "사촌", "처형", "처제", "도련님", "아가씨",
    "조카", "아들", "딸", "부모님", "형부", "제부", "올케", "새언니", "형수", "매형",
}

_STOPWORDS = {
    "입금", "출금", "이체", "송금", "급여", "월세", "전세", "잔금", "계약금", "중도금",
    "생활비", "용돈", "회비", "식대", "교통비", "통신비", "이자", "환불", "취소", "정정",
    "현금", "기타", "수입", "지출", "보증금", "관리비", "대여", "상환", "투자", "매수",
    "매도", "배당", "이체입금", "이체출금", "타행이체", "모바일", "인터넷", "스마트",
    "자동납부", "일반입금", "일반이체", "대체", "출금정정", "입금정정", "예금이자",
    "계좌이체", "즉시이체", "예약이체", "무통장", "창구", "전자금융", "오픈", "뱅킹",
    "부담금", "납부", "비용", "경비", "선물", "축의금", "조의금", "부조", "곗돈", "적금",
    "만기", "해지", "원금", "수익", "결제", "승인", "매입", "부분취소", "가상계좌",
    "현금인출", "현금입금", "대금이체", "카드대금", "대출이자", "원리금", "세액", "지방",
}

EXTENDED_CORP_MIN_VOLUME_KRW = 5_000_000
_STRICT_PERSON_RE = re.compile(r"^[가-힣]{2,4}(?:\s*\([가-힣A-Za-z0-9]{1,8}\))?$")
_COUNTERPARTY_RE = re.compile(r"^[가-힣A-Za-z0-9㈜\s()&·.\-]{2,24}$")
_HAS_KOREAN_2_RE = re.compile(r"[가-힣]{2,}")
_HAS_ALPHA_3_RE = re.compile(r"[A-Za-z]{3,}")
_PURE_NUM_SYM_RE = re.compile(r"^[\d\s\-_./,()*+]+$")


def _is_strict_person_name(name: str) -> bool:
    norm = normalize_name(name)
    if not norm:
        return False
    base = re.sub(r"\s*\([^)]*\)$", "", norm).strip()
    if norm in _FAMILY_TERMS or base in _FAMILY_TERMS:
        return True
    return bool(_STRICT_PERSON_RE.fullmatch(norm))


def _utc_now_iso() -> str:
    return datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


def normalize_name(name: str | None) -> str:
    """Collapse internal/outer whitespace without altering original DB values."""
    if not name:
        return ""
    return " ".join(str(name).strip().split())


def get_owner_names(conn: sqlite3.Connection) -> set[str]:
    if not _table_exists(conn, "app_settings"):
        return set()
    raw = get_setting(conn, "owner_names", "")
    names = set()
    for part in re.split(r"[,;\n]+", raw):
        n = normalize_name(part)
        if n:
            names.add(n)
    return names


def _table_exists(conn: sqlite3.Connection, name: str) -> bool:
    row = conn.execute(
        "SELECT 1 FROM sqlite_master WHERE type='table' AND name=?", (name,)
    ).fetchone()
    return row is not None


def _is_non_person(norm: str) -> bool:
    if not norm or len(norm) < 2 or len(norm) > 24:
        return True
    if _PURE_NUM_SYM_RE.fullmatch(norm):
        return True
    upper = norm.upper()
    for kw in _NON_PERSON_KEYWORDS:
        if kw.upper() in upper:
            return True
    return False


def extract_candidate_name(
    row: sqlite3.Row,
    raw_dict: dict[str, Any] | None,
    owner_names: set[str] | None = None,
) -> str | None:
    """
    Extract a conservative person candidate name from a bank_original transaction.
    Uses explicit counterparty fields first (KBank, Hana, KB) and falls back
    to raw_description for other banks. Returns None for clear non-person entries.
    """
    inst = row["institution"]
    rd = raw_dict or {}

    candidate = ""
    from_explicit = False

    if inst == "케이뱅크":
        cp = normalize_name(rd.get("상대 예금주명"))
        if cp:
            candidate = cp
            from_explicit = True
        else:
            candidate = normalize_name(row["raw_description"])
    elif inst == "하나은행":
        cp = normalize_name(rd.get("의뢰인/수취인"))
        if cp:
            candidate = cp
            from_explicit = True
        else:
            candidate = normalize_name(row["raw_description"])
    elif inst == "KB국민은행":
        cp = normalize_name(rd.get("보낸분/받는분"))
        if cp:
            candidate = cp
            from_explicit = True
        else:
            candidate = normalize_name(row["raw_description"])
    else:
        candidate = normalize_name(row["raw_description"])

    if not candidate:
        return None

    # Exclude owner names configured by the user
    if owner_names and candidate in owner_names:
        return None

    # Also allow stripping parenthetical tag when matching owner name (e.g. "본인이름(신한)")
    base_name = re.sub(r"\s*\([^)]*\)$", "", candidate).strip()
    if owner_names and base_name in owner_names:
        return None

    # Family terms are always accepted (even from raw_description)
    if candidate in _FAMILY_TERMS or base_name in _FAMILY_TERMS:
        return candidate

    if candidate in _STOPWORDS or base_name in _STOPWORDS:
        return None

    if _is_non_person(candidate):
        return None

    if from_explicit:
        if _COUNTERPARTY_RE.fullmatch(candidate) and (
            _HAS_KOREAN_2_RE.search(candidate) or _HAS_ALPHA_3_RE.search(candidate)
        ):
            return candidate
        return None

    if _COUNTERPARTY_RE.fullmatch(candidate) and _HAS_KOREAN_2_RE.search(candidate):
        return candidate
    return None


def _load_people_context(conn: sqlite3.Connection) -> dict[str, Any]:
    people_by_id: dict[int, dict[str, Any]] = {}
    aliases_by_norm: dict[str, int] = {}
    aliases_by_person: dict[int, list[dict[str, Any]]] = {}
    overrides: dict[int, dict[str, Any]] = {}

    if _table_exists(conn, "people"):
        for r in conn.execute("SELECT id, display_name, is_favorite, is_hidden, note FROM people").fetchall():
            pid = int(r["id"])
            people_by_id[pid] = {
                "id": pid,
                "display_name": r["display_name"],
                "is_favorite": bool(r["is_favorite"]),
                "is_hidden": bool(r["is_hidden"]),
                "note": r["note"],
            }
            aliases_by_person[pid] = []

    if _table_exists(conn, "person_aliases"):
        for r in conn.execute("SELECT id, person_id, alias_norm, alias_raw FROM person_aliases ORDER BY id ASC").fetchall():
            pid = int(r["person_id"])
            if pid not in people_by_id:
                continue
            aliases_by_norm[r["alias_norm"]] = pid
            aliases_by_person[pid].append({
                "id": int(r["id"]),
                "alias_norm": r["alias_norm"],
                "alias_raw": r["alias_raw"],
            })

    if _table_exists(conn, "tx_person_overrides"):
        for r in conn.execute("SELECT tx_id, action, person_id, excluded_key FROM tx_person_overrides").fetchall():
            overrides[int(r["tx_id"])] = {
                "action": r["action"],
                "person_id": int(r["person_id"]) if r["person_id"] is not None else None,
                "excluded_key": r["excluded_key"] or "",
            }

    return {
        "people_by_id": people_by_id,
        "aliases_by_norm": aliases_by_norm,
        "aliases_by_person": aliases_by_person,
        "overrides": overrides,
        "owner_names": get_owner_names(conn),
        "confirmed_transfer_ids": get_confirmed_transfer_tx_ids(conn),
    }


def _resolve_tx_person(
    r: sqlite3.Row,
    ctx: dict[str, Any],
) -> tuple[str | None, str]:
    """
    Resolve a single bank_original transaction to (person_key, display_name).
    Returns (None, '') if excluded, confirmed internal transfer, or non-person.
    """
    tid = int(r["id"])
    if tid in ctx["confirmed_transfer_ids"]:
        return None, ""

    ov = ctx["overrides"].get(tid)
    if ov and ov["action"] == "assign" and ov["person_id"] in ctx["people_by_id"]:
        p = ctx["people_by_id"][ov["person_id"]]
        return f"person:{p['id']}", p["display_name"]

    raw_dict = {}
    try:
        parsed = json.loads(r["raw_json"] or "{}")
        if isinstance(parsed, dict):
            raw_dict = parsed
    except Exception:
        pass

    cand = extract_candidate_name(r, raw_dict, ctx["owner_names"])
    if cand is None:
        return None, ""

    pid = ctx["aliases_by_norm"].get(cand)
    if pid is not None and pid in ctx["people_by_id"]:
        key = f"person:{pid}"
        display = ctx["people_by_id"][pid]["display_name"]
    else:
        key = f"auto:{cand}"
        display = cand

    if ov and ov["action"] == "exclude" and ov["excluded_key"] == key:
        return None, ""

    return key, display


def get_tx_assigned_person(conn: sqlite3.Connection, tx_id: int) -> dict[str, Any] | None:
    """Return resolved/overridden person info for a single transaction (used in detail modal)."""
    row = conn.execute(
        """
        SELECT t.id, t.source_tier, t.raw_description, t.raw_json, a.institution
        FROM transactions t
        JOIN accounts a ON a.id = t.account_id
        WHERE t.id = ?
        """,
        (int(tx_id),),
    ).fetchone()
    if row is None or row["source_tier"] != "bank_original":
        return None
    ctx = _load_people_context(conn)
    ov = ctx["overrides"].get(int(tx_id))
    key, display = _resolve_tx_person(row, ctx)
    if not key and not ov:
        return None
    return {
        "key": key,
        "display_name": display,
        "override_action": ov["action"] if ov else None,
        "excluded_key": ov["excluded_key"] if ov else "",
    }


def _fetch_tx_rows(
    conn: sqlite3.Connection,
    *,
    date_from: str = "",
    date_to: str = "",
    account_id: int | str | None = None,
    currency: str = "",
    tag: str = "",
    direction: str = "",
) -> list[sqlite3.Row]:
    where = ["t.source_tier = 'bank_original'", "t.direction IN ('in', 'out')", "t.abs_amount_minor > 0"]
    params: list[Any] = []
    if date_from.strip():
        where.append("t.tx_date >= ?")
        params.append(date_from.strip())
    if date_to.strip():
        where.append("t.tx_date <= ?")
        params.append(date_to.strip())
    if account_id not in (None, ""):
        where.append("t.account_id = ?")
        params.append(int(account_id))
    if currency.strip():
        where.append("t.currency = ?")
        params.append(currency.strip().upper())
    if direction in ("in", "out"):
        where.append("t.direction = ?")
        params.append(direction)
    eff_tags = parse_tag_input(tag)
    if eff_tags:
        if not _tags_tables_exist(conn):
            where.append("1 = 0")
        else:
            for tag_name in eff_tags:
                where.append(
                    "EXISTS ("
                    "SELECT 1 FROM transaction_tags tt "
                    "JOIN tags tg ON tg.id = tt.tag_id "
                    "WHERE tt.tx_id = t.id AND tg.name = ?"
                    ")"
                )
                params.append(tag_name)

    sql = f"""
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
        ORDER BY t.tx_date DESC, t.tx_time DESC, t.id DESC
    """
    return conn.execute(sql, params).fetchall()


def list_people_summary(
    conn: sqlite3.Connection,
    *,
    currency: str = "KRW",
    min_volume_minor: int | None = 5_000_000,
    q: str = "",
    date_from: str = "",
    date_to: str = "",
    account_id: int | str | None = None,
    show_hidden: bool = False,
    tag: str = "",
    direction: str = "",
) -> dict[str, Any]:
    curr = (currency or "KRW").strip().upper()
    scale = get_currency_scale(curr)
    # When viewing non-KRW currency (e.g. USD), disable KRW min-volume threshold automatically
    eff_min = int(min_volume_minor or 0) if curr == "KRW" else 0
    q_norm = normalize_name(q).lower()

    ctx = _load_people_context(conn)
    rows = _fetch_tx_rows(conn, date_from=date_from, date_to=date_to, account_id=account_id, currency=curr, tag=tag, direction=direction)

    buckets: dict[str, dict[str, Any]] = {}
    for r in rows:
        key, display = _resolve_tx_person(r, ctx)
        if not key:
            continue
        if key not in buckets:
            is_reg = key.startswith("person:")
            pid = int(key.split(":", 1)[1]) if is_reg else None
            p_meta = ctx["people_by_id"].get(pid, {}) if pid is not None else {}
            aliases = [a["alias_raw"] for a in ctx["aliases_by_person"].get(pid, [])] if pid is not None else []
            buckets[key] = {
                "key": key,
                "person_id": pid,
                "display_name": display,
                "is_registered": is_reg,
                "is_favorite": bool(p_meta.get("is_favorite", False)),
                "is_hidden": bool(p_meta.get("is_hidden", False)),
                "aliases": aliases,
                "currency": curr,
                "scale": scale,
                "tx_count": 0,
                "in_count": 0,
                "in_minor": 0,
                "out_count": 0,
                "out_minor": 0,
                "date_min": r["tx_date"],
                "date_max": r["tx_date"],
            }
        b = buckets[key]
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

    # Include registered people even if they have 0 transactions in the current filter when searching or favorite
    for pid, p_meta in ctx["people_by_id"].items():
        key = f"person:{pid}"
        if key not in buckets:
            aliases = [a["alias_raw"] for a in ctx["aliases_by_person"].get(pid, [])]
            buckets[key] = {
                "key": key,
                "person_id": pid,
                "display_name": p_meta["display_name"],
                "is_registered": True,
                "is_favorite": p_meta["is_favorite"],
                "is_hidden": p_meta["is_hidden"],
                "aliases": aliases,
                "currency": curr,
                "scale": scale,
                "tx_count": 0,
                "in_count": 0,
                "in_minor": 0,
                "out_count": 0,
                "out_minor": 0,
                "date_min": "",
                "date_max": "",
            }

    eligible_buckets: list[dict[str, Any]] = []
    items: list[dict[str, Any]] = []
    hidden_count = 0
    for b in buckets.values():
        b["volume_minor"] = b["in_minor"] + b["out_minor"]
        b["net_minor"] = b["in_minor"] - b["out_minor"]
        # Drop small (< 5M KRW) auto-extracted corporate/long-name merchants even during name search or 'all amounts'
        if (
            not b["is_registered"]
            and not _is_strict_person_name(b["display_name"])
            and curr == "KRW"
            and b["volume_minor"] < EXTENDED_CORP_MIN_VOLUME_KRW
        ):
            continue
        eligible_buckets.append(b)
        if b["is_hidden"]:
            hidden_count += 1
            if not show_hidden and not q_norm:
                continue

        if q_norm:
            hay = " ".join([b["display_name"]] + b["aliases"]).lower()
            if q_norm not in hay:
                continue
        else:
            if b["tx_count"] == 0 and not b["is_favorite"]:
                continue
        if eff_min > 0 and b["volume_minor"] < eff_min:
            continue

        b["volume_formatted"] = format_minor(b["volume_minor"], curr, scale)
        b["in_formatted"] = format_minor(b["in_minor"], curr, scale)
        b["out_formatted"] = format_minor(b["out_minor"], curr, scale)
        b["net_formatted"] = format_minor(b["net_minor"], curr, scale, show_sign=True)
        items.append(b)

    items.sort(key=lambda x: (0 if x["is_favorite"] else 1, -x["volume_minor"], x["display_name"]))

    # Also return compact alias-merge list (registered + auto names) for pickers
    all_names = sorted(
        [
            {"key": b["key"], "display_name": b["display_name"], "tx_count": b["tx_count"], "volume_minor": b["volume_minor"]}
            for b in eligible_buckets
            if not b["is_hidden"]
        ],
        key=lambda x: (-x["volume_minor"], x["display_name"]),
    )

    return {
        "currency": curr,
        "min_volume_minor": eff_min,
        "total_people": len(items),
        "hidden_count": hidden_count,
        "items": items,
        "all_people_choices": all_names,
    }


def get_person_detail(
    conn: sqlite3.Connection,
    person_key: str,
    *,
    currency: str = "KRW",
    date_from: str = "",
    date_to: str = "",
    account_id: int | str | None = None,
    direction: str = "",
    tag: str = "",
) -> dict[str, Any] | None:
    curr = (currency or "KRW").strip().upper()
    scale = get_currency_scale(curr)
    ctx = _load_people_context(conn)

    if person_key.startswith("person:"):
        pid = int(person_key.split(":", 1)[1])
        p_meta = ctx["people_by_id"].get(pid)
        if p_meta is None:
            return None
        display_name = p_meta["display_name"]
        is_registered = True
        is_favorite = p_meta["is_favorite"]
        is_hidden = p_meta["is_hidden"]
        aliases = ctx["aliases_by_person"].get(pid, [])
    elif person_key.startswith("auto:"):
        pid = None
        display_name = person_key.split(":", 1)[1]
        is_registered = False
        is_favorite = False
        is_hidden = False
        aliases = []
    else:
        return None

    rows = _fetch_tx_rows(conn, date_from=date_from, date_to=date_to, account_id=account_id, currency=curr, tag=tag)
    matched_txs: list[dict[str, Any]] = []
    in_minor = 0
    out_minor = 0
    in_count = 0
    out_count = 0

    for r in rows:
        key, _disp = _resolve_tx_person(r, ctx)
        if key != person_key:
            continue
        amt = int(r["abs_amount_minor"])
        if r["direction"] == "in":
            in_minor += amt
            in_count += 1
        else:
            out_minor += amt
            out_count += 1

        if direction in ("in", "out") and r["direction"] != direction:
            continue

        signed = int(r["signed_amount_minor"])
        bal = r["balance_after_minor"]
        matched_txs.append({
            "id": int(r["id"]),
            "tx_date": r["tx_date"],
            "tx_time": r["tx_time"],
            "time_reliable": bool(r["time_reliable"]),
            "institution": r["institution"],
            "account_display": r["account_display"],
            "account_alias": r["account_alias"] or "",
            "account_label": r["account_alias"] or r["account_display"],
            "direction": r["direction"],
            "signed_amount_minor": signed,
            "amount_formatted": format_minor(signed, curr, scale, show_sign=True),
            "currency": curr,
            "balance_formatted": format_minor(bal, curr, scale) if bal is not None else "",
            "raw_type": r["raw_type"],
            "raw_description": r["raw_description"],
            "source_memo": r["source_memo"],
            "user_memo": r["user_memo"],
            "original_filename": r["original_filename"],
            "source_sheet": r["source_sheet"],
            "source_row_no": int(r["source_row_no"]),
        })

    tx_id_list = [tx["id"] for tx in matched_txs]
    tags_by_tx = get_tags_for_tx_ids(conn, tx_id_list)
    att_counts = get_attachment_counts_for_tx_ids(conn, tx_id_list)
    for tx in matched_txs:
        tx["tags"] = tags_by_tx.get(tx["id"], [])
        tx["attachment_count"] = att_counts.get(tx["id"], 0)

    volume_minor = in_minor + out_minor
    net_minor = in_minor - out_minor

    return {
        "key": person_key,
        "person_id": pid,
        "display_name": display_name,
        "is_registered": is_registered,
        "is_favorite": is_favorite,
        "is_hidden": is_hidden,
        "aliases": aliases,
        "currency": curr,
        "scale": scale,
        "summary": {
            "tx_count": in_count + out_count,
            "in_count": in_count,
            "out_count": out_count,
            "in_minor": in_minor,
            "out_minor": out_minor,
            "volume_minor": volume_minor,
            "net_minor": net_minor,
            "in_formatted": format_minor(in_minor, curr, scale),
            "out_formatted": format_minor(out_minor, curr, scale),
            "volume_formatted": format_minor(volume_minor, curr, scale),
            "net_formatted": format_minor(net_minor, curr, scale, show_sign=True),
        },
        "transactions": matched_txs,
    }


def create_or_get_person(conn: sqlite3.Connection, display_name: str) -> int:
    name = normalize_name(display_name)
    if not name:
        raise ValueError("인물 이름을 입력해 주세요.")
    row = conn.execute("SELECT id FROM people WHERE display_name = ?", (name,)).fetchone()
    if row is not None:
        return int(row["id"])
    now_iso = _utc_now_iso()
    with conn:
        cur = conn.execute(
            """
            INSERT INTO people (display_name, is_favorite, is_hidden, note, created_at, updated_at)
            VALUES (?, 0, 0, '', ?, ?)
            """,
            (name, now_iso, now_iso),
        )
        pid = int(cur.lastrowid)
        # Register display_name itself as an alias if unclaimed
        existing_alias = conn.execute("SELECT id FROM person_aliases WHERE alias_norm = ?", (name,)).fetchone()
        if existing_alias is None:
            conn.execute(
                "INSERT INTO person_aliases (person_id, alias_norm, alias_raw, created_at) VALUES (?, ?, ?, ?)",
                (pid, name, name, now_iso),
            )
    return pid


def _ensure_person_for_key(conn: sqlite3.Connection, person_key: str) -> int:
    if person_key.startswith("person:"):
        pid = int(person_key.split(":", 1)[1])
        row = conn.execute("SELECT id FROM people WHERE id = ?", (pid,)).fetchone()
        if row is None:
            raise ValueError("등록된 인물을 찾을 수 없습니다.")
        return pid
    if person_key.startswith("auto:"):
        name = person_key.split(":", 1)[1]
        return create_or_get_person(conn, name)
    raise ValueError("올바르지 않은 인물 식별자입니다.")


def merge_alias(conn: sqlite3.Connection, target_key: str, alias_to_merge: str) -> dict[str, Any]:
    """
    Merge an alias string (or another registered person's name/key) into target_key.
    If target_key is an auto:* group, promotes it to a registered person row first.
    """
    raw_alias = normalize_name(alias_to_merge)
    if not raw_alias:
        raise ValueError("합칠 별칭을 입력해 주세요.")

    target_pid = _ensure_person_for_key(conn, target_key)
    now_iso = _utc_now_iso()

    # Check if alias_to_merge is a registered person key ("person:X")
    src_pid: int | None = None
    alias_text = raw_alias
    if raw_alias.startswith("person:"):
        src_pid = int(raw_alias.split(":", 1)[1])
        src_row = conn.execute("SELECT display_name FROM people WHERE id = ?", (src_pid,)).fetchone()
        if src_row is None:
            raise ValueError("합칠 인물을 찾을 수 없습니다.")
        alias_text = src_row["display_name"]
    elif raw_alias.startswith("auto:"):
        alias_text = normalize_name(raw_alias.split(":", 1)[1])

    with conn:
        if src_pid is not None and src_pid != target_pid:
            # Move all aliases & overrides from src_pid to target_pid, then remove src_pid
            conn.execute("UPDATE person_aliases SET person_id = ? WHERE person_id = ?", (target_pid, src_pid))
            conn.execute("UPDATE tx_person_overrides SET person_id = ? WHERE person_id = ?", (target_pid, src_pid))
            conn.execute("DELETE FROM people WHERE id = ?", (src_pid,))

        existing = conn.execute("SELECT id, person_id FROM person_aliases WHERE alias_norm = ?", (alias_text,)).fetchone()
        if existing is not None:
            conn.execute(
                "UPDATE person_aliases SET person_id = ?, alias_raw = ? WHERE id = ?",
                (target_pid, alias_text, int(existing["id"])),
            )
        else:
            conn.execute(
                "INSERT INTO person_aliases (person_id, alias_norm, alias_raw, created_at) VALUES (?, ?, ?, ?)",
                (target_pid, alias_text, alias_text, now_iso),
            )
        conn.execute("UPDATE people SET updated_at = ? WHERE id = ?", (now_iso, target_pid))

    return {"ok": True, "person_key": f"person:{target_pid}", "person_id": target_pid, "alias": alias_text}


def remove_alias(conn: sqlite3.Connection, alias_id: int) -> bool:
    with conn:
        cur = conn.execute("DELETE FROM person_aliases WHERE id = ?", (int(alias_id),))
    return cur.rowcount == 1


def split_transaction_from_person(
    conn: sqlite3.Connection,
    tx_id: int,
    current_key: str,
    *,
    target_person_name: str = "",
) -> dict[str, Any]:
    """
    Either exclude tx_id from current_key (when target_person_name is blank),
    or assign tx_id to target_person_name (creating the person if needed).
    """
    now_iso = _utc_now_iso()
    target_name = normalize_name(target_person_name)

    if target_name:
        target_pid = create_or_get_person(conn, target_name)
        with conn:
            conn.execute(
                """
                INSERT INTO tx_person_overrides (tx_id, action, person_id, excluded_key, updated_at)
                VALUES (?, 'assign', ?, '', ?)
                ON CONFLICT(tx_id) DO UPDATE SET
                    action = 'assign', person_id = excluded.person_id, excluded_key = '', updated_at = excluded.updated_at
                """,
                (int(tx_id), target_pid, now_iso),
            )
        return {"ok": True, "action": "assign", "person_key": f"person:{target_pid}"}
    else:
        with conn:
            conn.execute(
                """
                INSERT INTO tx_person_overrides (tx_id, action, person_id, excluded_key, updated_at)
                VALUES (?, 'exclude', NULL, ?, ?)
                ON CONFLICT(tx_id) DO UPDATE SET
                    action = 'exclude', person_id = NULL, excluded_key = excluded.excluded_key, updated_at = excluded.updated_at
                """,
                (int(tx_id), current_key, now_iso),
            )
        return {"ok": True, "action": "exclude", "excluded_key": current_key}


def assign_transaction_person(conn: sqlite3.Connection, tx_id: int, person_name: str) -> dict[str, Any]:
    """Direct assignment from transaction detail modal. Blank person_name clears any override."""
    name = normalize_name(person_name)
    now_iso = _utc_now_iso()
    if not name:
        with conn:
            conn.execute("DELETE FROM tx_person_overrides WHERE tx_id = ?", (int(tx_id),))
        return {"ok": True, "action": "cleared", "person_key": None, "display_name": ""}

    pid = create_or_get_person(conn, name)
    with conn:
        conn.execute(
            """
            INSERT INTO tx_person_overrides (tx_id, action, person_id, excluded_key, updated_at)
            VALUES (?, 'assign', ?, '', ?)
            ON CONFLICT(tx_id) DO UPDATE SET
                action = 'assign', person_id = excluded.person_id, excluded_key = '', updated_at = excluded.updated_at
            """,
            (int(tx_id), pid, now_iso),
        )
    return {"ok": True, "action": "assign", "person_key": f"person:{pid}", "display_name": name}


def toggle_person_favorite(conn: sqlite3.Connection, person_key: str) -> dict[str, Any]:
    pid = _ensure_person_for_key(conn, person_key)
    row = conn.execute("SELECT is_favorite FROM people WHERE id = ?", (pid,)).fetchone()
    new_val = 0 if row["is_favorite"] else 1
    with conn:
        conn.execute(
            "UPDATE people SET is_favorite = ?, updated_at = ? WHERE id = ?",
            (new_val, _utc_now_iso(), pid),
        )
    return {"ok": True, "person_key": f"person:{pid}", "is_favorite": bool(new_val)}


def toggle_person_hidden(conn: sqlite3.Connection, person_key: str) -> dict[str, Any]:
    pid = _ensure_person_for_key(conn, person_key)
    row = conn.execute("SELECT is_hidden FROM people WHERE id = ?", (pid,)).fetchone()
    new_val = 0 if row["is_hidden"] else 1
    with conn:
        conn.execute(
            "UPDATE people SET is_hidden = ?, updated_at = ? WHERE id = ?",
            (new_val, _utc_now_iso(), pid),
        )
    return {"ok": True, "person_key": f"person:{pid}", "is_hidden": bool(new_val)}
