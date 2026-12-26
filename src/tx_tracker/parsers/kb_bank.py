from __future__ import annotations

import io
import re
import unicodedata
import warnings as py_warnings
from datetime import date, datetime
import openpyxl
import xlrd

from ..models import (
    ParsedFile,
    ParsedTransaction,
    decimal_to_minor,
    mask_account_number,
)

PARSER_ID = "kb_bank"
PARSER_VERSION = "1.0.0"

EXPECTED_HEADERS_8 = [
    "거래일시",
    "적요",
    "보낸분/받는분",
    "송금메모",
    "출금액",
    "입금액",
    "잔액",
    "거래점",
]
EXPECTED_HEADERS_9 = EXPECTED_HEADERS_8 + ["구분"]


def _norm_text(val) -> str:
    if val is None:
        return ""
    s = unicodedata.normalize("NFKC", str(val))
    return re.sub(r"\s+", " ", s).strip()


def _norm_header(val) -> str:
    return re.sub(r"\s+", "", _norm_text(val))


def _is_kb_header_row(vals: list) -> bool:
    norm = [_norm_header(v) for v in vals]
    if len(norm) >= 8:
        first8 = norm[:8]
        # Accept minor KB wording variant ('보내는분/받는분' vs '보낸분/받는분')
        if (
            first8[0] == "거래일시"
            and first8[1] == "적요"
            and first8[2] in ("보낸분/받는분", "보내는분/받는분", "의뢰인/수취인")
            and first8[3] == "송금메모"
            and first8[4] == "출금액"
            and first8[5] == "입금액"
            and first8[6] == "잔액"
            and first8[7] == "거래점"
        ):
            return True
    return False


def _parse_period(raw: str) -> tuple[str | None, str | None]:
    dates = re.findall(r"(\d{4})[.-](\d{2})[.-](\d{2})", raw or "")
    if len(dates) >= 2:
        return f"{dates[0][0]}-{dates[0][1]}-{dates[0][2]}", f"{dates[1][0]}-{dates[1][1]}-{dates[1][2]}"
    return None, None


def _parse_datetime(val) -> tuple[str, str, bool] | None:
    if isinstance(val, datetime):
        return val.strftime("%Y-%m-%d"), val.strftime("%H:%M:%S"), True
    if isinstance(val, date):
        return val.strftime("%Y-%m-%d"), "00:00:00", False
    s = _norm_text(val)
    m = re.match(r"(\d{4})[-./](\d{1,2})[-./](\d{1,2})(?:[\sT]+(\d{1,2}):(\d{2})(?::(\d{2}))?)?", s)
    if not m:
        return None
    d_str = f"{int(m.group(1)):04d}-{int(m.group(2)):02d}-{int(m.group(3)):02d}"
    if m.group(4) is not None:
        t_str = f"{int(m.group(4)):02d}:{m.group(5)}:{m.group(6) or '00'}"
        return d_str, t_str, True
    return d_str, "00:00:00", False


def _find_header_row_xls(sh: xlrd.sheet.Sheet) -> int | None:
    for r in range(min(sh.nrows, 20)):
        vals = [sh.cell_value(r, c) for c in range(min(sh.ncols, 12))]
        if _is_kb_header_row(vals):
            return r
    return None


def _find_header_row_xlsx(ws) -> int | None:
    for r in range(1, min(ws.max_row + 1, 21)):
        vals = [ws.cell(r, c).value for c in range(1, min(ws.max_column + 1, 13))]
        if _is_kb_header_row(vals):
            return r
    return None


def can_parse_xls(wb: xlrd.Book) -> bool:
    if wb.nsheets < 1:
        return False
    sh = wb.sheet_by_index(0)
    return _find_header_row_xls(sh) is not None


def can_parse_xlsx(wb: openpyxl.Workbook) -> bool:
    for sname in wb.sheetnames:
        if _find_header_row_xlsx(wb[sname]) is not None:
            return True
    return False


def _parse_grid(
    *,
    sheet_name: str,
    meta_rows: list[list],
    data_rows: list[tuple[int, list]],
    parser_id: str,
) -> ParsedFile:
    account_raw = ""
    product_name = ""
    period_raw = ""

    for vals in meta_rows:
        for i in range(len(vals) - 1):
            lbl = _norm_header(vals[i])
            val = _norm_text(vals[i + 1])
            if not lbl or not val:
                continue
            if lbl == "계좌번호" and not account_raw:
                account_raw = val
            elif lbl in ("예금종류", "상품명", "계좌명") and not product_name:
                product_name = val
            elif lbl == "조회기간" and not period_raw:
                period_raw = val

    period_start, period_end = _parse_period(period_raw)
    account_masked = mask_account_number(account_raw) if account_raw else ""
    account_key = f"KB:{account_raw}" if account_raw else "KB:UNKNOWN"
    account_display = f"국민 {account_masked}" if account_masked else "KB국민은행"

    raw_rows: list[dict] = []
    skipped_notice = 0

    for row_no, vals in data_rows:
        padded = list(vals) + [""] * max(0, 9 - len(vals))
        if all(_norm_text(v) == "" for v in padded[:9]):
            continue
        dt_parsed = _parse_datetime(padded[0])
        if dt_parsed is None:
            skipped_notice += 1
            continue
        d_str, t_str, time_reliable = dt_parsed

        summary = _norm_text(padded[1])
        counterparty = _norm_text(padded[2])
        transfer_memo = _norm_text(padded[3])
        w_minor, scale = decimal_to_minor(padded[4] if padded[4] not in (None, "") else 0, "KRW")
        d_minor, _ = decimal_to_minor(padded[5] if padded[5] not in (None, "") else 0, "KRW")
        bal_minor, _ = decimal_to_minor(padded[6] if padded[6] not in (None, "") else 0, "KRW")
        branch = _norm_text(padded[7])
        gubun = _norm_text(padded[8])

        signed_minor = d_minor - w_minor
        direction = "in" if signed_minor > 0 else ("out" if signed_minor < 0 else "zero")

        raw_type = f"{summary} ({gubun})" if (gubun and summary) else (summary or gubun)
        raw_desc = counterparty or transfer_memo or summary

        raw_rows.append({
            "sheet": sheet_name,
            "row_no": row_no,
            "tx_date": d_str,
            "tx_time": t_str,
            "time_reliable": time_reliable,
            "direction": direction,
            "signed_minor": signed_minor,
            "abs_minor": abs(signed_minor),
            "scale": scale,
            "bal_minor": bal_minor,
            "raw_type": raw_type,
            "raw_desc": raw_desc,
            "branch": branch,
            "memo": transfer_memo,
            "raw_dict": {
                "거래일시": f"{d_str} {t_str}",
                "적요": summary,
                "보낸분/받는분": counterparty,
                "송금메모": transfer_memo,
                "출금액": w_minor,
                "입금액": d_minor,
                "잔액": bal_minor,
                "거래점": branch,
                "구분": gubun,
            },
        })

    # Determine chronological order (KB exports newest first by default)
    is_desc = len(raw_rows) >= 2 and (raw_rows[0]["tx_date"], raw_rows[0]["tx_time"]) > (
        raw_rows[-1]["tx_date"],
        raw_rows[-1]["tx_time"],
    )
    chrono_rows = list(reversed(raw_rows)) if is_desc else list(raw_rows)

    mismatch_count = 0
    for idx in range(1, len(chrono_rows)):
        prev_b = chrono_rows[idx - 1]["bal_minor"]
        cur_b = chrono_rows[idx]["bal_minor"]
        if prev_b + chrono_rows[idx]["signed_minor"] != cur_b:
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
                time_reliable=item["time_reliable"],
                direction=item["direction"],
                signed_amount_minor=item["signed_minor"],
                abs_amount_minor=item["abs_minor"],
                currency="KRW",
                currency_scale=item["scale"],
                balance_after_minor=item["bal_minor"],
                raw_type=item["raw_type"],
                raw_description=item["raw_desc"],
                branch_or_channel=item["branch"],
                source_memo=item["memo"],
                institution="KB국민은행",
                account_key=account_key,
                account_display=account_display,
                account_no_masked=account_masked,
                account_no_full=account_raw or None,
                product_name=product_name,
                raw_row=item["raw_dict"],
            )
        )

    if transactions:
        if not period_start:
            period_start = transactions[0].tx_date
        if not period_end:
            period_end = transactions[-1].tx_date

    warnings: list[str] = []
    if mismatch_count > 0:
        warnings.append(f"잔액 연속성 불일치 {mismatch_count}건이 감지되었습니다.")

    return ParsedFile(
        parser_id=parser_id,
        parser_version=PARSER_VERSION,
        source_tier="bank_original",
        institution="KB국민은행",
        period_start=period_start,
        period_end=period_end,
        declared_count=None,
        skipped_notice_rows=skipped_notice,
        balance_ok=(mismatch_count == 0) if transactions else None,
        balance_mismatch_count=mismatch_count,
        unverified_format=False,
        warnings=warnings,
        transactions=transactions,
    )


def parse_kb_xls(decrypted_bytes: bytes, filename: str = "") -> ParsedFile:
    wb = xlrd.open_workbook(file_contents=decrypted_bytes)
    sh = wb.sheet_by_index(0)
    header_row = _find_header_row_xls(sh)
    if header_row is None:
        raise ValueError("KB국민은행 거래내역(.xls) 헤더를 찾을 수 없습니다.")

    meta_rows = [
        [sh.cell_value(r, c) for c in range(sh.ncols)]
        for r in range(header_row)
    ]
    data_rows = [
        (r + 1, [sh.cell_value(r, c) for c in range(sh.ncols)])
        for r in range(header_row + 1, sh.nrows)
    ]
    return _parse_grid(
        sheet_name=sh.name,
        meta_rows=meta_rows,
        data_rows=data_rows,
        parser_id="kb_xls",
    )


def parse_kb_xlsx(decrypted_bytes: bytes, filename: str = "") -> ParsedFile:
    with py_warnings.catch_warnings():
        py_warnings.simplefilter("ignore")
        wb = openpyxl.load_workbook(io.BytesIO(decrypted_bytes), data_only=True)

    ws = None
    header_row = None
    for sname in wb.sheetnames:
        cand = wb[sname]
        hr = _find_header_row_xlsx(cand)
        if hr is not None:
            ws = cand
            header_row = hr
            break

    if ws is None or header_row is None:
        raise ValueError("KB국민은행 거래내역(.xlsx) 헤더를 찾을 수 없습니다.")

    meta_rows = [
        [ws.cell(r, c).value for c in range(1, ws.max_column + 1)]
        for r in range(1, header_row)
    ]
    data_rows = [
        (r, [ws.cell(r, c).value for c in range(1, ws.max_column + 1)])
        for r in range(header_row + 1, ws.max_row + 1)
    ]
    return _parse_grid(
        sheet_name=ws.title,
        meta_rows=meta_rows,
        data_rows=data_rows,
        parser_id="kb_xlsx",
    )
