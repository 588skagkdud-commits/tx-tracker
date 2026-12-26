from __future__ import annotations

import io
import re
import warnings as py_warnings
from datetime import datetime
import openpyxl

from ..models import (
    ParsedFile,
    ParsedTransaction,
    decimal_to_minor,
    mask_account_number,
)

PARSER_ID = "nhbank_xlsx"
PARSER_VERSION = "1.0.0"

EXPECTED_HEADERS = [
    "거래일시",
    "구분",
    "금액",
    "거래후잔액",
    "거래내용",
    "거래기록사항",
    "거래점",
    "이체메모",
]


def _parse_period(raw: str) -> tuple[str | None, str | None]:
    dates = re.findall(r"(\d{4})[.-](\d{2})[.-](\d{2})", raw or "")
    if len(dates) >= 2:
        return f"{dates[0][0]}-{dates[0][1]}-{dates[0][2]}", f"{dates[1][0]}-{dates[1][1]}-{dates[1][2]}"
    return None, None


def _parse_datetime(val) -> tuple[str, str] | None:
    if isinstance(val, datetime):
        return val.strftime("%Y-%m-%d"), val.strftime("%H:%M:%S")
    s = str(val or "").strip()
    m = re.match(r"(\d{4})[.-](\d{2})[.-](\d{2})[\sT]+(\d{1,2}):(\d{2})(?::(\d{2}))?", s)
    if not m:
        return None
    return f"{m.group(1)}-{m.group(2)}-{m.group(3)}", f"{int(m.group(4)):02d}:{m.group(5)}:{m.group(6) or '00'}"


def _find_header_row(ws) -> int | None:
    for r in range(1, min(ws.max_row + 1, 18)):
        vals = [str(ws.cell(r, c).value or "").strip() for c in range(1, min(ws.max_column + 1, 9))]
        if vals == EXPECTED_HEADERS:
            return r
    return None


def can_parse_xlsx(wb: openpyxl.Workbook) -> bool:
    for sname in wb.sheetnames:
        ws = wb[sname]
        if _find_header_row(ws) is not None:
            return True
    return False


def parse_nhbank_xlsx(decrypted_bytes: bytes, filename: str = "") -> ParsedFile:
    with py_warnings.catch_warnings():
        py_warnings.simplefilter("ignore")
        wb = openpyxl.load_workbook(io.BytesIO(decrypted_bytes), data_only=True)

    ws = None
    header_row = None
    for sname in wb.sheetnames:
        candidate = wb[sname]
        hr = _find_header_row(candidate)
        if hr is not None:
            ws = candidate
            header_row = hr
            break

    if ws is None or header_row is None:
        raise ValueError("농협은행 거래내역(.xlsx) 헤더를 찾을 수 없습니다.")

    account_raw = ""
    product_name = ""
    period_raw = ""
    declared_count: int | None = None

    for r in range(1, header_row):
        for c in range(1, ws.max_column + 1):
            cell_txt = str(ws.cell(r, c).value or "").strip()
            if not cell_txt:
                continue
            if "조회 기간" in cell_txt or "조회기간" in cell_txt:
                period_raw = cell_txt
                m_cnt = re.search(r"총\s*([\d,]+)\s*건", cell_txt)
                if m_cnt:
                    declared_count = int(m_cnt.group(1).replace(",", ""))
            elif cell_txt == "계좌번호" and c + 1 <= ws.max_column:
                account_raw = str(ws.cell(r, c + 1).value or "").strip()
            elif cell_txt == "예금종류" and c + 1 <= ws.max_column:
                product_name = str(ws.cell(r, c + 1).value or "").strip()

    period_start, period_end = _parse_period(period_raw)
    account_masked = mask_account_number(account_raw) if account_raw else "농협 계좌"
    account_key = f"NHBANK:{account_raw}" if account_raw else "NHBANK:UNKNOWN"
    account_display = f"농협 {account_masked}"

    raw_rows: list[dict] = []
    skipped_notice = 0
    for r in range(header_row + 1, ws.max_row + 1):
        vals = [ws.cell(r, c).value for c in range(1, 9)]
        if all(v is None or str(v).strip() == "" for v in vals):
            continue
        dt_parsed = _parse_datetime(vals[0])
        if dt_parsed is None:
            skipped_notice += 1
            continue
        d_str, t_str = dt_parsed
        gubun = str(vals[1] or "").strip()
        amt_minor, scale = decimal_to_minor(vals[2] if vals[2] not in (None, "") else 0, "KRW")
        bal_minor, _ = decimal_to_minor(vals[3] if vals[3] not in (None, "") else 0, "KRW")
        tx_content = str(vals[4] or "").strip()
        record_note = str(vals[5] or "").strip()
        branch = str(vals[6] or "").strip()
        memo = str(vals[7] or "").strip()

        # '출금' and '입금정정' decrease balance; '입금' and '출금정정' increase balance
        abs_minor = abs(amt_minor)
        if gubun in ("출금", "입금정정"):
            signed_minor = -abs_minor
        elif gubun in ("입금", "출금정정"):
            signed_minor = abs_minor
        else:
            signed_minor = amt_minor

        direction = "in" if signed_minor > 0 else ("out" if signed_minor < 0 else "zero")
        raw_type = f"{tx_content} ({gubun})" if ("정정" in gubun and tx_content) else (tx_content or gubun)
        raw_desc = record_note or tx_content

        raw_rows.append({
            "sheet": ws.title,
            "row_no": r,
            "tx_date": d_str,
            "tx_time": t_str,
            "direction": direction,
            "signed_minor": signed_minor,
            "abs_minor": abs_minor,
            "scale": scale,
            "bal_minor": bal_minor,
            "raw_type": raw_type,
            "content": raw_desc,
            "branch": branch,
            "memo": memo,
            "raw_dict": {
                "거래일시": f"{d_str} {t_str}",
                "구분": gubun,
                "금액": amt_minor,
                "거래후잔액": bal_minor,
                "거래내용": tx_content,
                "거래기록사항": record_note,
                "거래점": branch,
                "이체메모": memo,
            },
        })

    is_desc = len(raw_rows) >= 2 and (raw_rows[0]["tx_date"], raw_rows[0]["tx_time"]) >= (
        raw_rows[-1]["tx_date"],
        raw_rows[-1]["tx_time"],
    )
    chrono_rows = list(reversed(raw_rows)) if is_desc else list(raw_rows)

    mismatch_count = 0
    for idx in range(1, len(chrono_rows)):
        if chrono_rows[idx - 1]["bal_minor"] + chrono_rows[idx]["signed_minor"] != chrono_rows[idx]["bal_minor"]:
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
                branch_or_channel=item["branch"],
                source_memo=item["memo"],
                institution="농협은행",
                account_key=account_key,
                account_display=account_display,
                account_no_masked=account_masked,
                account_no_full=None if "*" in account_raw else (account_raw or None),
                product_name=product_name,
                raw_row=item["raw_dict"],
            )
        )

    if not period_start and transactions:
        period_start = min(t.tx_date for t in transactions)
        period_end = max(t.tx_date for t in transactions)

    warnings: list[str] = []
    if declared_count is not None and declared_count != len(transactions):
        warnings.append(f"파일 상단 총건수({declared_count})와 실제 읽은 건수({len(transactions)})가 다릅니다.")
    if mismatch_count > 0:
        warnings.append(f"거래 후 잔액 연속성 불일치 {mismatch_count}건이 감지되었습니다.")

    return ParsedFile(
        parser_id=PARSER_ID,
        parser_version=PARSER_VERSION,
        source_tier="bank_original",
        institution="농협은행",
        period_start=period_start,
        period_end=period_end,
        declared_count=declared_count,
        transactions=transactions,
        skipped_notice_rows=skipped_notice,
        warnings=warnings,
        unverified_format=False,
        balance_checked=len(transactions) >= 2,
        balance_ok=(mismatch_count == 0) if len(transactions) >= 2 else True,
        balance_mismatch_count=mismatch_count,
    )
