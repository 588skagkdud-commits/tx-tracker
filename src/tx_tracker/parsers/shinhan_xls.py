from __future__ import annotations

import re
import xlrd

from ..models import (
    ParsedFile,
    ParsedTransaction,
    decimal_to_minor,
    mask_account_number,
)

PARSER_ID = "shinhan_xls"
PARSER_VERSION = "1.0.0"

EXPECTED_HEADERS = ["거래일자", "거래시간", "적요", "출금(원)", "입금(원)", "내용", "잔액(원)", "거래점"]


def _parse_period(raw: str) -> tuple[str | None, str | None]:
    dates = re.findall(r"(\d{4})[.-](\d{2})[.-](\d{2})", raw or "")
    if len(dates) >= 2:
        return f"{dates[0][0]}-{dates[0][1]}-{dates[0][2]}", f"{dates[1][0]}-{dates[1][1]}-{dates[1][2]}"
    return None, None


def _parse_date(val) -> str | None:
    s = str(val or "").strip()
    m = re.fullmatch(r"(\d{4})[-./](\d{2})[-./](\d{2})", s)
    if m:
        return f"{m.group(1)}-{m.group(2)}-{m.group(3)}"
    return None


def _parse_time(val) -> str:
    s = str(val or "").strip()
    m = re.fullmatch(r"(\d{1,2}):(\d{2})(?::(\d{2}))?", s)
    if m:
        return f"{int(m.group(1)):02d}:{m.group(2)}:{m.group(3) or '00'}"
    return "00:00:00"


def _find_header_row(sh: xlrd.sheet.Sheet) -> int | None:
    for r in range(min(sh.nrows, 20)):
        vals = [str(sh.cell_value(r, c)).strip() for c in range(sh.ncols)]
        if len(vals) >= 8 and vals[:8] == EXPECTED_HEADERS:
            return r
    return None


def can_parse_xls(wb: xlrd.Book) -> bool:
    if wb.nsheets < 1:
        return False
    sh = wb.sheet_by_index(0)
    return _find_header_row(sh) is not None


def parse_shinhan_xls(decrypted_bytes: bytes, filename: str = "") -> ParsedFile:
    wb = xlrd.open_workbook(file_contents=decrypted_bytes)
    sh = wb.sheet_by_index(0)
    header_row = _find_header_row(sh)
    if header_row is None:
        raise ValueError("신한은행 거래내역(.xls) 헤더를 찾을 수 없습니다.")

    account_raw = ""
    period_raw = ""
    declared_count: int | None = None

    for r in range(header_row):
        label = str(sh.cell_value(r, 0)).strip() if sh.ncols > 0 else ""
        val = str(sh.cell_value(r, 1)).strip() if sh.ncols > 1 else ""
        if "계좌번호" in label:
            account_raw = val
        elif "조회기간" in label:
            period_raw = val
        elif "총건수" in label:
            digits = re.sub(r"[^\d]", "", val)
            if digits:
                declared_count = int(digits)

    period_start, period_end = _parse_period(period_raw)
    account_masked = mask_account_number(account_raw) if account_raw else "신한은행 계좌"
    account_key = f"SHINHAN:{account_raw}" if account_raw else "SHINHAN:UNKNOWN"
    account_display = f"신한 {account_masked}" if account_masked else "신한은행"

    raw_rows: list[dict] = []
    skipped_notice = 0
    for r in range(header_row + 1, sh.nrows):
        vals = [sh.cell_value(r, c) for c in range(min(sh.ncols, 8))]
        if all(str(v).strip() == "" for v in vals):
            continue
        d_str = _parse_date(vals[0])
        if not d_str:
            skipped_notice += 1
            continue
        t_str = _parse_time(vals[1])
        summary = str(vals[2]).strip()
        w_minor, scale = decimal_to_minor(vals[3] if vals[3] != "" else 0, "KRW")
        d_minor, _ = decimal_to_minor(vals[4] if vals[4] != "" else 0, "KRW")
        # Crucial: Shinhan correction ('정정') rows put negative values in deposit/withdrawal
        signed_minor = d_minor - w_minor
        bal_minor, _ = decimal_to_minor(vals[6] if vals[6] != "" else 0, "KRW")
        content = str(vals[5]).strip()
        branch = str(vals[7]).strip()

        direction = "in" if signed_minor > 0 else ("out" if signed_minor < 0 else "zero")
        raw_rows.append({
            "sheet": sh.name,
            "row_no": r + 1,
            "tx_date": d_str,
            "tx_time": t_str,
            "direction": direction,
            "signed_minor": signed_minor,
            "abs_minor": abs(signed_minor),
            "scale": scale,
            "bal_minor": bal_minor,
            "summary": summary,
            "content": content,
            "branch": branch,
            "raw_dict": {
                "거래일자": str(vals[0]).strip(),
                "거래시간": str(vals[1]).strip(),
                "적요": summary,
                "출금(원)": w_minor,
                "입금(원)": d_minor,
                "내용": content,
                "잔액(원)": bal_minor,
                "거래점": branch,
            },
        })

    # Determine chronological order (Shinhan exports newest-first descending)
    is_desc = len(raw_rows) >= 2 and (raw_rows[0]["tx_date"], raw_rows[0]["tx_time"]) >= (
        raw_rows[-1]["tx_date"],
        raw_rows[-1]["tx_time"],
    )
    chrono_rows = list(reversed(raw_rows)) if is_desc else list(raw_rows)

    # Verify balance continuity across chronological rows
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
                raw_type=item["summary"],
                raw_description=item["content"],
                branch_or_channel=item["branch"],
                source_memo="",
                institution="신한은행",
                account_key=account_key,
                account_display=account_display,
                account_no_masked=account_masked,
                account_no_full=account_raw or None,
                product_name="",
                raw_row=item["raw_dict"],
            )
        )

    warnings: list[str] = []
    if declared_count is not None and declared_count != len(transactions):
        warnings.append(f"파일 상단 총건수({declared_count})와 실제 읽은 건수({len(transactions)})가 다릅니다.")
    if mismatch_count > 0:
        warnings.append(f"거래 후 잔액 연속성 불일치 {mismatch_count}건이 감지되었습니다.")

    if not period_start and transactions:
        period_start = min(t.tx_date for t in transactions)
        period_end = max(t.tx_date for t in transactions)

    return ParsedFile(
        parser_id=PARSER_ID,
        parser_version=PARSER_VERSION,
        source_tier="bank_original",
        institution="신한은행",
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
