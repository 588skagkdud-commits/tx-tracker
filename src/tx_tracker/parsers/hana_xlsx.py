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

PARSER_ID = "hana_xlsx"
PARSER_VERSION = "1.0.0"

EXPECTED_HEADERS = [
    "거래일시",
    "적요",
    "의뢰인/수취인",
    "입금액",
    "출금액",
    "거래후잔액",
    "구분",
    "거래점",
    "거래특이사항",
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
    for r in range(1, min(ws.max_row + 1, 15)):
        vals = [str(ws.cell(r, c).value or "").strip() for c in range(1, min(ws.max_column + 1, 10))]
        if vals == EXPECTED_HEADERS:
            return r
    return None


def can_parse_xlsx(wb: openpyxl.Workbook) -> bool:
    for sname in wb.sheetnames:
        if _find_header_row(wb[sname]) is not None:
            return True
    return False


def _combine_desc(summary: str, party: str) -> str:
    s = summary.strip()
    p = party.strip()
    if s and p:
        if p in s:
            return s
        if s in p:
            return p
        return f"{s} ({p})"
    return s or p


def parse_hana_xlsx(decrypted_bytes: bytes, filename: str = "") -> ParsedFile:
    with py_warnings.catch_warnings():
        py_warnings.simplefilter("ignore")
        wb = openpyxl.load_workbook(io.BytesIO(decrypted_bytes), data_only=True)

    all_transactions: list[ParsedTransaction] = []
    all_periods_start: list[str] = []
    all_periods_end: list[str] = []
    total_skipped_notice = 0
    total_mismatch = 0
    any_balance_checked = False

    for sname in wb.sheetnames:
        ws = wb[sname]
        header_row = _find_header_row(ws)
        if header_row is None:
            continue

        account_raw = ""
        period_raw = ""
        for r in range(1, header_row):
            cell_txt = str(ws.cell(r, 1).value or "").strip()
            if "계좌번호" in cell_txt and ":" in cell_txt:
                account_raw = cell_txt.split(":", 1)[1].strip()
            elif "조회기간" in cell_txt and ":" in cell_txt:
                period_raw = cell_txt.split(":", 1)[1].strip()

        if not account_raw:
            # Fallback to sheet name like "(1)411-XXXXXX-80407"
            account_raw = re.sub(r"^\(\d+\)", "", sname).strip()

        ps, pe = _parse_period(period_raw)
        if ps:
            all_periods_start.append(ps)
        if pe:
            all_periods_end.append(pe)

        account_masked = mask_account_number(account_raw) if account_raw else sname
        # Keep stable account_key per Hana account (masked e.g. 411-******-80407)
        account_key = f"HANA:{account_masked}"
        account_display = f"하나 {account_masked}"

        sheet_rows: list[dict] = []
        for r in range(header_row + 1, ws.max_row + 1):
            vals = [ws.cell(r, c).value for c in range(1, 10)]
            if all(v is None or str(v).strip() == "" for v in vals):
                continue
            dt_parsed = _parse_datetime(vals[0])
            if dt_parsed is None:
                # Footer '합 계' row or notice row
                total_skipped_notice += 1
                continue
            d_str, t_str = dt_parsed
            summary = str(vals[1] or "").strip()
            party = str(vals[2] or "").strip()
            dep_minor, scale = decimal_to_minor(vals[3] if vals[3] not in (None, "") else 0, "KRW")
            wit_minor, _ = decimal_to_minor(vals[4] if vals[4] not in (None, "") else 0, "KRW")
            bal_minor, _ = decimal_to_minor(vals[5] if vals[5] not in (None, "") else 0, "KRW")
            gubun = str(vals[6] or "").strip()
            branch = str(vals[7] or "").strip()
            note = str(vals[8] or "").strip()

            signed_minor = dep_minor - wit_minor
            direction = "in" if signed_minor > 0 else ("out" if signed_minor < 0 else "zero")

            sheet_rows.append({
                "sheet": sname,
                "row_no": r,
                "tx_date": d_str,
                "tx_time": t_str,
                "direction": direction,
                "signed_minor": signed_minor,
                "abs_minor": abs(signed_minor),
                "scale": scale,
                "bal_minor": bal_minor,
                "raw_type": gubun,
                "content": _combine_desc(summary, party),
                "branch": branch,
                "memo": note,
                "raw_dict": {
                    "거래일시": str(vals[0] or "").strip(),
                    "적요": summary,
                    "의뢰인/수취인": party,
                    "입금액": dep_minor,
                    "출금액": wit_minor,
                    "거래후잔액": bal_minor,
                    "구분": gubun,
                    "거래점": branch,
                    "거래특이사항": note,
                },
            })

        is_desc = len(sheet_rows) >= 2 and (sheet_rows[0]["tx_date"], sheet_rows[0]["tx_time"]) >= (
            sheet_rows[-1]["tx_date"],
            sheet_rows[-1]["tx_time"],
        )
        chrono_rows = list(reversed(sheet_rows)) if is_desc else list(sheet_rows)

        if len(chrono_rows) >= 2:
            any_balance_checked = True
            for idx in range(1, len(chrono_rows)):
                if chrono_rows[idx - 1]["bal_minor"] + chrono_rows[idx]["signed_minor"] != chrono_rows[idx]["bal_minor"]:
                    total_mismatch += 1

        for order_idx, item in enumerate(chrono_rows):
            all_transactions.append(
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
                    institution="하나은행",
                    account_key=account_key,
                    account_display=account_display,
                    account_no_masked=account_masked,
                    account_no_full=None if ("*" in account_raw or "X" in account_raw.upper()) else (account_raw or None),
                    product_name="",
                    raw_row=item["raw_dict"],
                )
            )

    if not all_transactions and not all_periods_start:
        raise ValueError("하나은행 거래내역(.xlsx) 헤더를 찾을 수 없습니다.")

    period_start = min(all_periods_start) if all_periods_start else min((t.tx_date for t in all_transactions), default=None)
    period_end = max(all_periods_end) if all_periods_end else max((t.tx_date for t in all_transactions), default=None)

    warnings: list[str] = []
    if total_mismatch > 0:
        warnings.append(f"거래 후 잔액 연속성 불일치 {total_mismatch}건이 감지되었습니다.")

    return ParsedFile(
        parser_id=PARSER_ID,
        parser_version=PARSER_VERSION,
        source_tier="bank_original",
        institution="하나은행",
        period_start=period_start,
        period_end=period_end,
        declared_count=None,
        transactions=all_transactions,
        skipped_notice_rows=total_skipped_notice,
        warnings=warnings,
        unverified_format=False,
        balance_checked=any_balance_checked,
        balance_ok=(total_mismatch == 0) if any_balance_checked else True,
        balance_mismatch_count=total_mismatch,
    )
