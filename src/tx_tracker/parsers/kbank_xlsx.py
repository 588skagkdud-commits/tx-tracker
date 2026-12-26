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

PARSER_ID = "kbank_xlsx"
PARSER_VERSION = "1.0.0"

EXPECTED_HEADERS = [
    "거래일시",
    "거래구분",
    "입금금액",
    "출금금액",
    "잔액",
    "상대 예금주명",
    "상대 은행",
    "상대 계좌번호",
    "적요내용",
    "메모",
]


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
        vals = [str(ws.cell(r, c).value or "").strip() for c in range(1, min(ws.max_column + 1, 11))]
        if vals == EXPECTED_HEADERS:
            return r
    return None


def can_parse_xlsx(wb: openpyxl.Workbook) -> bool:
    if "케이뱅크_거래내역" in wb.sheetnames:
        return True
    return _find_header_row(wb.active) is not None


def _combine_desc(summary_desc: str, counterparty_name: str) -> str:
    d = summary_desc.strip()
    cp = counterparty_name.strip()
    if d and cp:
        if cp in d:
            return d
        if d in cp:
            return cp
        return f"{d} ({cp})"
    return d or cp


def parse_kbank_xlsx(decrypted_bytes: bytes, filename: str = "") -> ParsedFile:
    with py_warnings.catch_warnings():
        py_warnings.simplefilter("ignore")
        wb = openpyxl.load_workbook(io.BytesIO(decrypted_bytes), data_only=True)

    ws = wb["케이뱅크_거래내역"] if "케이뱅크_거래내역" in wb.sheetnames else wb.active
    header_row = _find_header_row(ws)
    if header_row is None:
        raise ValueError("케이뱅크 거래내역(.xlsx) 헤더를 찾을 수 없습니다.")

    account_raw = ""
    for r in range(1, header_row):
        for c in range(1, ws.max_column):
            label = str(ws.cell(r, c).value or "").strip()
            val = str(ws.cell(r, c + 1).value or "").strip()
            if label == "계좌번호" and val:
                account_raw = val

    account_masked = mask_account_number(account_raw) if account_raw else "케이뱅크 계좌"
    account_key = f"KBANK:{account_raw}" if account_raw else "KBANK:UNKNOWN"
    account_display = f"케이뱅크 {account_masked}"

    raw_rows: list[dict] = []
    skipped_notice = 0
    for r in range(header_row + 1, ws.max_row + 1):
        vals = [ws.cell(r, c).value for c in range(1, 11)]
        if all(v is None or str(v).strip() == "" for v in vals):
            continue
        dt_parsed = _parse_datetime(vals[0])
        if dt_parsed is None:
            skipped_notice += 1
            continue
        d_str, t_str = dt_parsed
        tx_type = str(vals[1] or "").strip()
        dep_minor, scale = decimal_to_minor(vals[2] if vals[2] not in (None, "") else 0, "KRW")
        wit_minor, _ = decimal_to_minor(vals[3] if vals[3] not in (None, "") else 0, "KRW")
        bal_minor, _ = decimal_to_minor(vals[4] if vals[4] not in (None, "") else 0, "KRW")
        cp_name = str(vals[5] or "").strip()
        cp_bank = str(vals[6] or "").strip()
        cp_acct = str(vals[7] or "").strip()
        desc_raw = str(vals[8] or "").strip()
        memo = str(vals[9] or "").strip()

        signed_minor = dep_minor - wit_minor
        direction = "in" if signed_minor > 0 else ("out" if signed_minor < 0 else "zero")

        combined_desc = _combine_desc(desc_raw, cp_name)
        ch_parts = [p for p in (cp_bank, mask_account_number(cp_acct) if cp_acct else "") if p]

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
            "raw_type": tx_type,
            "content": combined_desc,
            "branch": " / ".join(ch_parts),
            "memo": memo,
            "raw_dict": {
                "거래일시": str(vals[0] or "").strip(),
                "거래구분": tx_type,
                "입금금액": dep_minor,
                "출금금액": wit_minor,
                "잔액": bal_minor,
                "상대 예금주명": cp_name,
                "상대 은행": cp_bank,
                "상대 계좌번호": cp_acct,
                "적요내용": desc_raw,
                "메모": memo,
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
                institution="케이뱅크",
                account_key=account_key,
                account_display=account_display,
                account_no_masked=account_masked,
                account_no_full=None if "*" in account_raw else (account_raw or None),
                product_name="",
                raw_row=item["raw_dict"],
            )
        )

    period_start = min((t.tx_date for t in transactions), default=None)
    period_end = max((t.tx_date for t in transactions), default=None)

    warnings: list[str] = []
    if mismatch_count > 0:
        warnings.append(f"거래 후 잔액 연속성 불일치 {mismatch_count}건이 감지되었습니다.")

    return ParsedFile(
        parser_id=PARSER_ID,
        parser_version=PARSER_VERSION,
        source_tier="bank_original",
        institution="케이뱅크",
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
