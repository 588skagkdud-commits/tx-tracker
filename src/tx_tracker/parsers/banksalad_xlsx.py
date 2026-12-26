from __future__ import annotations

import io
import re
import warnings as py_warnings
from datetime import date, datetime, time, timedelta
import openpyxl

from ..models import (
    ParsedFile,
    ParsedTransaction,
    decimal_to_minor,
    normalize_search_text,
)

PARSER_ID = "banksalad_xlsx"
PARSER_VERSION = "1.0.0"

TARGET_SHEET = "가계부 내역"
EXPECTED_HEADERS = ["날짜", "시간", "타입", "대분류", "소분류", "내용", "금액", "화폐", "결제수단", "메모"]


def _parse_date(val) -> str | None:
    if isinstance(val, datetime):
        return val.strftime("%Y-%m-%d")
    if isinstance(val, date):
        return val.strftime("%Y-%m-%d")
    if isinstance(val, (int, float)):
        d = datetime(1899, 12, 30) + timedelta(days=int(val))
        return d.strftime("%Y-%m-%d")
    s = str(val or "").strip()
    m = re.match(r"(\d{4})[-./](\d{2})[-./](\d{2})", s)
    if m:
        return f"{m.group(1)}-{m.group(2)}-{m.group(3)}"
    return None


def _parse_time(val) -> str:
    if isinstance(val, datetime):
        return val.strftime("%H:%M:%S")
    if isinstance(val, time):
        return val.strftime("%H:%M:%S")
    if isinstance(val, (int, float)):
        secs = round(float(val) * 86400)
        h = (secs // 3600) % 24
        m = (secs % 3600) // 60
        s = secs % 60
        return f"{h:02d}:{m:02d}:{s:02d}"
    s = str(val or "").strip()
    m = re.match(r"(\d{1,2}):(\d{2})(?::(\d{2}))?", s)
    if m:
        return f"{int(m.group(1)):02d}:{m.group(2)}:{m.group(3) or '00'}"
    return "00:00:00"


def can_parse_xlsx(wb: openpyxl.Workbook) -> bool:
    if TARGET_SHEET not in wb.sheetnames:
        return False
    ws = wb[TARGET_SHEET]
    vals = [str(ws.cell(1, c).value or "").strip() for c in range(1, 11)]
    return vals == EXPECTED_HEADERS


def parse_banksalad_xlsx(decrypted_bytes: bytes, filename: str = "") -> ParsedFile:
    with py_warnings.catch_warnings():
        py_warnings.simplefilter("ignore")
        wb = openpyxl.load_workbook(io.BytesIO(decrypted_bytes), data_only=True)

    if TARGET_SHEET not in wb.sheetnames:
        raise ValueError(f"뱅크샐러드 '{TARGET_SHEET}' 시트를 찾을 수 없습니다.")
    ws = wb[TARGET_SHEET]
    headers = [str(ws.cell(1, c).value or "").strip() for c in range(1, 11)]
    if headers != EXPECTED_HEADERS:
        raise ValueError("뱅크샐러드 '가계부 내역' 10개 컬럼 형식이 예상과 다릅니다.")

    raw_rows: list[dict] = []
    skipped_notice = 0
    for r in range(2, ws.max_row + 1):
        vals = [ws.cell(r, c).value for c in range(1, 11)]
        if all(v is None or str(v).strip() == "" for v in vals):
            continue
        d_str = _parse_date(vals[0])
        if d_str is None:
            skipped_notice += 1
            continue
        t_str = _parse_time(vals[1])
        tx_type = str(vals[2] or "").strip()
        cat1 = str(vals[3] or "").strip()
        cat2 = str(vals[4] or "").strip()
        content = str(vals[5]).strip() if vals[5] is not None else ""
        currency = str(vals[7] or "KRW").strip().upper()
        signed_minor, scale = decimal_to_minor(vals[6] if vals[6] is not None else 0, currency)
        payment_method_raw = str(vals[8] or "").strip()
        payment_method_clean = normalize_search_text(payment_method_raw) or "미지정 수단"
        memo = str(vals[9]).strip() if vals[9] is not None else ""

        direction = "in" if signed_minor > 0 else ("out" if signed_minor < 0 else "zero")
        # Midnight 00:00:00 entries on card/expense rows often reflect batch settlement without exact time
        time_reliable = not (t_str == "00:00:00" and ("체크" in payment_method_clean or "카드" in payment_method_clean))

        raw_type_parts = [tx_type]
        if cat1 and cat1 != "미분류":
            raw_type_parts.append(cat1)
        if cat2 and cat2 != "미분류":
            raw_type_parts.append(cat2)
        raw_type = " / ".join(p for p in raw_type_parts if p)

        raw_rows.append({
            "sheet": TARGET_SHEET,
            "row_no": r,
            "tx_date": d_str,
            "tx_time": t_str,
            "time_reliable": time_reliable,
            "direction": direction,
            "signed_minor": signed_minor,
            "abs_minor": abs(signed_minor),
            "currency": currency,
            "scale": scale,
            "raw_type": raw_type,
            "content": content,
            "payment_raw": payment_method_raw,
            "payment_clean": payment_method_clean,
            "memo": memo,
            "raw_dict": {
                "날짜": d_str,
                "시간": t_str,
                "타입": tx_type,
                "대분류": cat1,
                "소분류": cat2,
                "내용": content,
                "금액": signed_minor,
                "화폐": currency,
                "결제수단": payment_method_raw,
                "메모": memo,
            },
        })

    is_desc = len(raw_rows) >= 2 and (raw_rows[0]["tx_date"], raw_rows[0]["tx_time"]) >= (
        raw_rows[-1]["tx_date"],
        raw_rows[-1]["tx_time"],
    )
    chrono_rows = list(reversed(raw_rows)) if is_desc else list(raw_rows)

    transactions: list[ParsedTransaction] = []
    for order_idx, item in enumerate(chrono_rows):
        transactions.append(
            ParsedTransaction(
                source_sheet=item["sheet"],
                source_row_no=item["row_no"],
                file_row_order=order_idx,
                tx_date=item["tx_date"],
                tx_time=item["tx_time"],
                time_reliable=item["time_reliable"],
                direction=item["direction"],
                signed_amount_minor=item["signed_minor"],
                abs_amount_minor=item["abs_minor"],
                currency=item["currency"],
                currency_scale=item["scale"],
                balance_after_minor=None,
                raw_type=item["raw_type"],
                raw_description=item["content"],
                branch_or_channel="",
                source_memo=item["memo"],
                institution="뱅크샐러드",
                account_key=f"BANKSALAD:{item['payment_clean']}",
                account_display=item["payment_clean"],
                account_no_masked="",
                account_no_full=None,
                product_name=item["payment_raw"],
                raw_row=item["raw_dict"],
            )
        )

    period_start = min((t.tx_date for t in transactions), default=None)
    period_end = max((t.tx_date for t in transactions), default=None)

    return ParsedFile(
        parser_id=PARSER_ID,
        parser_version=PARSER_VERSION,
        source_tier="aggregator",
        institution="뱅크샐러드",
        period_start=period_start,
        period_end=period_end,
        declared_count=None,
        transactions=transactions,
        skipped_notice_rows=skipped_notice,
        warnings=[],
        unverified_format=False,
        balance_checked=False,
        balance_ok=None,
        balance_mismatch_count=0,
    )
