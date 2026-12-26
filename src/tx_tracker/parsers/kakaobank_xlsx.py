from __future__ import annotations

import io
import re
import warnings as py_warnings
import openpyxl

from ..models import (
    ParsedFile,
    ParsedTransaction,
    decimal_to_minor,
    mask_account_number,
)

PARSER_ID = "kakaobank_xlsx"
PARSER_VERSION = "1.0.0"

EXPECTED_HEADERS = ["거래일시", "구분", "거래금액", "거래 후 잔액", "거래구분", "내용", "메모"]


def _parse_period(raw: str) -> tuple[str | None, str | None]:
    dates = re.findall(r"(\d{4})[.-](\d{2})[.-](\d{2})", raw or "")
    if len(dates) >= 2:
        return f"{dates[0][0]}-{dates[0][1]}-{dates[0][2]}", f"{dates[1][0]}-{dates[1][1]}-{dates[1][2]}"
    return None, None


def _parse_datetime(raw: str) -> tuple[str, str] | None:
    s = str(raw or "").strip()
    m = re.match(r"(\d{4})[.-](\d{2})[.-](\d{2})\s+(\d{1,2}):(\d{2})(?::(\d{2}))?", s)
    if not m:
        return None
    return f"{m.group(1)}-{m.group(2)}-{m.group(3)}", f"{int(m.group(4)):02d}:{m.group(5)}:{m.group(6) or '00'}"


def _find_header(ws) -> tuple[int, int] | None:
    for r in range(1, min(ws.max_row + 1, 25)):
        vals = [str(ws.cell(r, c).value or "").strip() for c in range(1, ws.max_column + 1)]
        for start_c in range(len(vals) - len(EXPECTED_HEADERS) + 1):
            if vals[start_c : start_c + len(EXPECTED_HEADERS)] == EXPECTED_HEADERS:
                return r, start_c + 1  # 1-based row, col
    return None


def can_parse_xlsx(wb: openpyxl.Workbook) -> bool:
    if "카카오뱅크 거래내역" in wb.sheetnames:
        return True
    ws = wb.active
    return _find_header(ws) is not None


def parse_kakaobank_xlsx(decrypted_bytes: bytes, filename: str = "") -> ParsedFile:
    with py_warnings.catch_warnings():
        py_warnings.simplefilter("ignore")
        wb = openpyxl.load_workbook(io.BytesIO(decrypted_bytes), data_only=True)

    ws = wb["카카오뱅크 거래내역"] if "카카오뱅크 거래내역" in wb.sheetnames else wb.active
    found = _find_header(ws)
    if found is None:
        raise ValueError("카카오뱅크 거래내역(.xlsx) 헤더를 찾을 수 없습니다.")
    header_row, col0 = found

    account_raw = ""
    period_raw = ""
    for r in range(1, header_row):
        for c in range(1, ws.max_column):
            label = str(ws.cell(r, c).value or "").strip()
            val = str(ws.cell(r, c + 1).value or "").strip()
            if label == "계좌번호" and val:
                account_raw = val
            elif label == "조회기간" and val:
                period_raw = val

    period_start, period_end = _parse_period(period_raw)
    account_masked = mask_account_number(account_raw) if account_raw else "카카오뱅크 계좌"
    account_key = f"KAKAOBANK:{account_masked}"
    account_display = f"카카오 {account_masked}"

    raw_rows: list[dict] = []
    skipped_notice = 0
    for r in range(header_row + 1, ws.max_row + 1):
        vals = [ws.cell(r, col0 + i).value for i in range(len(EXPECTED_HEADERS))]
        if all(v is None or str(v).strip() == "" for v in vals):
            continue
        dt_parsed = _parse_datetime(str(vals[0] or ""))
        if dt_parsed is None:
            skipped_notice += 1
            continue
        d_str, t_str = dt_parsed
        gubun = str(vals[1] or "").strip()
        amt_raw = str(vals[2] if vals[2] is not None else "0").strip()
        bal_raw = str(vals[3] if vals[3] is not None else "0").strip()
        tx_type = str(vals[4] or "").strip()
        content = str(vals[5] or "").strip()
        memo = str(vals[6] or "").strip()

        signed_minor, scale = decimal_to_minor(amt_raw, "KRW")
        # Preserve original sign; only apply gubun='출금' if raw string lacked minus sign
        if gubun == "출금" and signed_minor > 0:
            signed_minor = -signed_minor
        bal_minor, _ = decimal_to_minor(bal_raw, "KRW")
        direction = "in" if signed_minor > 0 else ("out" if signed_minor < 0 else "zero")

        raw_rows.append({
            "sheet": ws.title,
            "row_no": r,
            "tx_date": d_str,
            "tx_time": t_str,
            "direction": direction,
            "signed_minor": signed_minor,
            "abs_minor": abs(signed_minor),
            "scale": scale,
            "bal_minor": bal_minor,
            "raw_type": tx_type or gubun,
            "content": content,
            "memo": memo,
            "raw_dict": {
                "거래일시": str(vals[0] or "").strip(),
                "구분": gubun,
                "거래금액": amt_raw,
                "거래 후 잔액": bal_raw,
                "거래구분": tx_type,
                "내용": content,
                "메모": memo,
            },
        })

    is_desc = len(raw_rows) >= 2 and (raw_rows[0]["tx_date"], raw_rows[0]["tx_time"]) > (
        raw_rows[-1]["tx_date"],
        raw_rows[-1]["tx_time"],
    )
    chrono_rows = list(reversed(raw_rows)) if is_desc else list(raw_rows)

    mismatch_count = 0
    for idx in range(1, len(chrono_rows)):
        prev_bal = chrono_rows[idx - 1]["bal_minor"]
        cur = chrono_rows[idx]
        if prev_bal + cur["signed_minor"] != cur["bal_minor"]:
            mismatch_count += 1

    transactions: list[ParsedTransaction] = []
    for order_idx, item in enumerate(chrono_rows):
        transactions.append(
            ParsedTransaction(
                source_sheet=item["sheet"],
                source_row_no=item["row_no"],
                file_row_order=order_idx,
                tx_date=item["tx_date"],
                tx_time=item["tx_time"],
                time_reliable=True,
                direction=item["direction"],
                signed_amount_minor=item["signed_minor"],
                abs_amount_minor=item["abs_minor"],
                currency="KRW",
                currency_scale=item["scale"],
                balance_after_minor=item["bal_minor"],
                raw_type=item["raw_type"],
                raw_description=item["content"],
                branch_or_channel="",
                source_memo=item["memo"],
                institution="카카오뱅크",
                account_key=account_key,
                account_display=account_display,
                account_no_masked=account_masked,
                account_no_full=None if "*" in account_raw else (account_raw or None),
                product_name="",
                raw_row=item["raw_dict"],
            )
        )

    warnings: list[str] = []
    if mismatch_count > 0:
        warnings.append(f"거래 후 잔액 연속성 불일치 {mismatch_count}건이 감지되었습니다.")

    if not period_start and transactions:
        period_start = min(t.tx_date for t in transactions)
        period_end = max(t.tx_date for t in transactions)

    return ParsedFile(
        parser_id=PARSER_ID,
        parser_version=PARSER_VERSION,
        source_tier="bank_original",
        institution="카카오뱅크",
        period_start=period_start,
        period_end=period_end,
        declared_count=None,
        transactions=transactions,
        skipped_notice_rows=skipped_notice,
        warnings=warnings,
        unverified_format=False,
        balance_checked=len(transactions) >= 2,
        balance_ok=(mismatch_count == 0) if len(transactions) >= 2 else True,
        balance_mismatch_count=mismatch_count,
    )
