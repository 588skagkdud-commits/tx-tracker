from __future__ import annotations

from dataclasses import dataclass, field
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from typing import Any


CURRENCY_SCALES: dict[str, int] = {
    "KRW": 0,
    "USD": 2,
    "CAD": 2,
}


def get_currency_scale(currency: str) -> int:
    code = (currency or "KRW").strip().upper()
    return CURRENCY_SCALES.get(code, 2)


def decimal_to_minor(value: Decimal | int | float | str, currency: str = "KRW") -> tuple[int, int]:
    """Convert a monetary value into exact signed minor-unit integer and scale."""
    scale = get_currency_scale(currency)
    if isinstance(value, int):
        dec = Decimal(value)
    elif isinstance(value, Decimal):
        dec = value
    elif isinstance(value, float):
        # Convert via str to avoid binary float artifacts like 70000.0 -> exact Decimal
        dec = Decimal(str(value))
    else:
        cleaned = str(value).replace(",", "").replace(" ", "").strip()
        if not cleaned or cleaned == "-":
            dec = Decimal("0")
        else:
            try:
                dec = Decimal(cleaned)
            except InvalidOperation as exc:
                raise ValueError(f"금액 파싱 실패: {value!r}") from exc

    factor = Decimal(10) ** scale
    scaled = (dec * factor).quantize(Decimal("1"), rounding=ROUND_HALF_UP)
    return int(scaled), scale


def format_minor(amount_minor: int | None, currency: str = "KRW", scale: int | None = None, show_sign: bool = False) -> str:
    if amount_minor is None:
        return ""
    if scale is None:
        scale = get_currency_scale(currency)
    sign = "+" if (show_sign and amount_minor > 0) else ("-" if amount_minor < 0 else "")
    abs_val = abs(amount_minor)
    if scale == 0:
        return f"{sign}{abs_val:,}"
    divisor = 10 ** scale
    whole = abs_val // divisor
    frac = abs_val % divisor
    return f"{sign}{whole:,}.{frac:0{scale}d}"


def mask_account_number(raw: str | None) -> str:
    """Mask middle digits of a full account number while keeping last 4 digits visible."""
    if not raw:
        return ""
    s = str(raw).strip()
    if "*" in s:
        return s
    digits = [ch for ch in s if ch.isdigit()]
    if len(digits) <= 4:
        return s
    # Keep first 3 digits (bank prefix) and last 4 digits, mask the rest
    kept_front = 3 if len(digits) >= 9 else 0
    kept_back = 4
    total_digits = len(digits)
    out = []
    d_idx = 0
    for ch in s:
        if ch.isdigit():
            if d_idx < kept_front or d_idx >= total_digits - kept_back:
                out.append(ch)
            else:
                out.append("*")
            d_idx += 1
        else:
            out.append(ch)
    return "".join(out)


def normalize_search_text(text: str | None) -> str:
    if not text:
        return ""
    return " ".join(str(text).strip().split())


@dataclass
class ParsedTransaction:
    source_sheet: str
    source_row_no: int
    file_row_order: int  # chronological order within file (0, 1, 2, ...)
    tx_date: str  # YYYY-MM-DD
    tx_time: str  # HH:MM:SS
    time_reliable: bool
    direction: str  # 'in' | 'out' | 'zero'
    signed_amount_minor: int
    abs_amount_minor: int
    currency: str
    currency_scale: int
    balance_after_minor: int | None
    raw_type: str
    raw_description: str
    branch_or_channel: str
    source_memo: str
    institution: str
    account_key: str
    account_display: str
    account_no_masked: str
    account_no_full: str | None
    product_name: str
    raw_row: dict[str, Any] = field(default_factory=dict)


@dataclass
class ParsedFile:
    parser_id: str
    parser_version: str
    source_tier: str  # 'bank_original' | 'aggregator'
    institution: str
    period_start: str | None
    period_end: str | None
    declared_count: int | None
    transactions: list[ParsedTransaction]
    skipped_notice_rows: int = 0
    warnings: list[str] = field(default_factory=list)
    unverified_format: bool = False
    balance_checked: bool = False
    balance_ok: bool | None = None
    balance_mismatch_count: int = 0
