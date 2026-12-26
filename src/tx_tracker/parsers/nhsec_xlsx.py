from __future__ import annotations

import io
import re
import warnings as py_warnings
from datetime import date, datetime
import openpyxl

from ..models import (
    ParsedFile,
    ParsedTransaction,
    decimal_to_minor,
    mask_account_number,
)

PARSER_ID = "nhsec_xlsx"
PARSER_VERSION = "1.0.0"

HEADER_ROW1_SIG = ("거래일자", "거래구분", "종목명")
HEADER_ROW2_SIG = ("거래번호", "상세구분", "종목코드")


def _parse_date(val) -> str | None:
    if isinstance(val, datetime):
        return val.strftime("%Y-%m-%d")
    if isinstance(val, date):
        return val.strftime("%Y-%m-%d")
    s = str(val or "").strip()
    m = re.match(r"(\d{4})[-./](\d{2})[-./](\d{2})", s)
    if m:
        return f"{m.group(1)}-{m.group(2)}-{m.group(3)}"
    return None


def _is_header_pair(r1: tuple, r2: tuple) -> bool:
    if len(r1) < 4 or len(r2) < 4:
        return False
    return (
        str(r1[1] or "").strip() == HEADER_ROW1_SIG[0]
        and str(r1[2] or "").strip() == HEADER_ROW1_SIG[1]
        and str(r1[3] or "").strip() == HEADER_ROW1_SIG[2]
        and str(r2[1] or "").strip() == HEADER_ROW2_SIG[0]
        and str(r2[2] or "").strip() == HEADER_ROW2_SIG[1]
        and str(r2[3] or "").strip() == HEADER_ROW2_SIG[2]
    )


def can_parse_xlsx(wb: openpyxl.Workbook) -> bool:
    if "거래내역" not in wb.sheetnames:
        return False
    ws = wb["거래내역"]
    rows = []
    for idx, row in enumerate(ws.iter_rows(values_only=True)):
        rows.append(row)
        if idx >= 10:
            break
    for i in range(len(rows) - 1):
        if _is_header_pair(rows[i], rows[i + 1]):
            return True
    return False


def parse_nhsec_xlsx(decrypted_bytes: bytes, filename: str = "") -> ParsedFile:
    with py_warnings.catch_warnings():
        py_warnings.simplefilter("ignore")
        wb = openpyxl.load_workbook(io.BytesIO(decrypted_bytes), data_only=True, read_only=True)

    try:
        if "거래내역" not in wb.sheetnames:
            raise ValueError("나무증권(NH투자증권) '거래내역' 시트를 찾을 수 없습니다.")
        ws = wb["거래내역"]
        rows = list(ws.iter_rows(values_only=True))
    finally:
        wb.close()

    parsed_pairs: list[dict] = []
    skipped_notice = 0
    i = 0
    while i < len(rows):
        r1 = rows[i]
        r2 = rows[i + 1] if i + 1 < len(rows) else ()
        if _is_header_pair(r1, r2):
            skipped_notice += 2
            i += 2
            continue
        c1 = r1[1] if len(r1) > 1 else None
        d_str = _parse_date(c1)
        if d_str is None:
            if any(v is not None and str(v).strip() != "" for v in r1):
                skipped_notice += 1
            i += 1
            continue

        # Normalize row lengths to 12 cols (index 1..11)
        p1 = list(r1) + [None] * max(0, 12 - len(r1))
        p2 = list(r2) + [None] * max(0, 12 - len(r2))

        tx_no = str(p2[1]).strip() if p2[1] is not None else ""
        g1 = str(p1[2] or "").strip()
        g2 = str(p2[2] or "").strip()
        item_name = str(p1[3] or "").strip()
        item_code = str(p2[3] or "").strip()
        qty = p1[4]
        unit_price = p2[4]
        trade_amt = p1[5]
        settle_amt = p2[5]
        sec_bal = p1[6]
        cash_bal = p2[6]
        fx_bal = p1[7]
        currency = str(p2[7] or "").strip().upper() or "KRW"
        fx_fee = p1[8]
        fx_rate = p2[8]
        fee_sum = p1[9]
        tax_sum = p2[9]
        cp_acct = str(p1[10] or "").strip()
        recv_label = str(p2[10] or "").strip()
        cp_name = str(p1[11] or "").strip()
        real_date = _parse_date(p2[11]) if p2[11] is not None else ""

        # Primary monetary amount: 정산금액 (fallback to 거래금액)
        amt_source = settle_amt if settle_amt not in (None, "") else (trade_amt if trade_amt not in (None, "") else 0)
        abs_minor, scale = decimal_to_minor(amt_source, currency)
        abs_minor = abs(abs_minor)

        if g1 in ("입금", "매도") or (g1 == "환전" and "매수" in g2):
            signed_minor = abs_minor
        elif g1 in ("출금", "매수") or (g1 == "환전" and "매도" in g2):
            signed_minor = -abs_minor
        else:
            signed_minor = abs_minor

        direction = "in" if signed_minor > 0 else ("out" if signed_minor < 0 else "zero")

        # Cash balance in the transaction's currency
        if currency == "KRW":
            bal_minor = decimal_to_minor(cash_bal if cash_bal not in (None, "") else 0, "KRW")[0]
            krw_fx_leg = None
        else:
            bal_minor = decimal_to_minor(fx_bal if fx_bal not in (None, "") else 0, currency)[0]
            # For FX exchange rows, also track KRW amount & cash balance for KRW continuity verification
            krw_amt_minor = decimal_to_minor(trade_amt if trade_amt not in (None, "") else 0, "KRW")[0] if g1 == "환전" else 0
            krw_cash_bal = decimal_to_minor(cash_bal if cash_bal not in (None, "") else 0, "KRW")[0] if g1 == "환전" else None
            krw_fx_leg = (g2, krw_amt_minor, krw_cash_bal) if g1 == "환전" else None

        raw_type = f"{g1} / {g2}" if (g1 and g2) else (g1 or g2)

        desc_parts = []
        if item_name:
            desc_parts.append(item_name)
        if cp_name and cp_name not in desc_parts:
            desc_parts.append(cp_name)
        if recv_label and recv_label not in desc_parts:
            desc_parts.append(recv_label)
        raw_desc = " / ".join(desc_parts) if desc_parts else raw_type

        memo_parts = []
        if tx_no:
            memo_parts.append(f"번호#{tx_no}")
        if item_code:
            memo_parts.append(item_code)
        if qty not in (None, "", 0):
            memo_parts.append(f"수량 {qty}")
        if g1 == "환전" and trade_amt not in (None, ""):
            krw_val = decimal_to_minor(trade_amt, "KRW")[0]
            memo_parts.append(f"원화 {krw_val:,}원")
        if fx_rate not in (None, ""):
            memo_parts.append(f"환율 {fx_rate}")
        source_memo = " · ".join(memo_parts)

        branch = mask_account_number(cp_acct) if cp_acct else ""

        parsed_pairs.append({
            "row_no": i + 1,
            "tx_date": d_str,
            "tx_no": tx_no,
            "direction": direction,
            "signed_minor": signed_minor,
            "abs_minor": abs_minor,
            "currency": currency,
            "scale": scale,
            "bal_minor": bal_minor,
            "raw_type": raw_type,
            "raw_desc": raw_desc,
            "branch": branch,
            "source_memo": source_memo,
            "krw_fx_leg": krw_fx_leg,
            "raw_dict": {
                "거래일자": d_str,
                "거래번호": tx_no,
                "거래구분": g1,
                "상세구분": g2,
                "종목명": item_name,
                "종목코드": item_code,
                "수량": qty,
                "거래단가": unit_price,
                "거래금액": trade_amt,
                "정산금액": settle_amt,
                "유가증권잔고": sec_bal,
                "예수금잔고": cash_bal,
                "외화잔고": fx_bal,
                "통화": currency,
                "적용환율": fx_rate,
                "수수료합": fee_sum,
                "세금합": tax_sum,
                "상대계좌번호": cp_acct,
                "상대계좌명": cp_name,
                "받는통장표시내용": recv_label,
                "실거래일": real_date,
            },
        })
        i += 2

    if not parsed_pairs:
        raise ValueError("나무증권 거래내역 행을 찾을 수 없습니다.")

    # Verify KRW & USD cash balance continuity (incorporating FX KRW legs)
    krw_mismatch = 0
    usd_mismatch = 0
    prev_krw: int | None = None
    prev_usd: int | None = None
    for item in parsed_pairs:
        if item["currency"] == "KRW":
            if prev_krw is not None and prev_krw + item["signed_minor"] != item["bal_minor"]:
                krw_mismatch += 1
            prev_krw = item["bal_minor"]
        else:
            if prev_usd is not None and prev_usd + item["signed_minor"] != item["bal_minor"]:
                usd_mismatch += 1
            prev_usd = item["bal_minor"]
            if item["krw_fx_leg"] is not None:
                g2, krw_amt, krw_bal = item["krw_fx_leg"]
                krw_delta = krw_amt if "매도" in g2 else -krw_amt
                if prev_krw is not None and krw_bal is not None and prev_krw + krw_delta != krw_bal:
                    krw_mismatch += 1
                if krw_bal is not None:
                    prev_krw = krw_bal

    total_mismatch = krw_mismatch + usd_mismatch

    transactions: list[ParsedTransaction] = []
    for order_idx, item in enumerate(parsed_pairs):
        transactions.append(
            ParsedTransaction(
                source_sheet="거래내역",
                source_row_no=item["row_no"],
                file_row_order=order_idx,
                tx_date=item["tx_date"],
                tx_time="00:00:00",
                time_reliable=False,
                direction=item["direction"],
                signed_amount_minor=item["signed_minor"],
                abs_amount_minor=item["abs_minor"],
                currency=item["currency"],
                currency_scale=item["scale"],
                balance_after_minor=item["bal_minor"],
                raw_type=item["raw_type"],
                raw_description=item["raw_desc"],
                branch_or_channel=item["branch"],
                source_memo=item["source_memo"],
                institution="NH투자증권(나무)",
                account_key="NHSEC:DEFAULT",
                account_display="나무증권 종합계좌",
                account_no_masked="",
                account_no_full=None,
                product_name="종합계좌",
                raw_row=item["raw_dict"],
            )
        )

    period_start = min(t.tx_date for t in transactions)
    period_end = max(t.tx_date for t in transactions)

    warnings: list[str] = []
    if total_mismatch > 0:
        warnings.append(f"예수금/외화 잔고 연속성 불일치 {total_mismatch}건이 감지되었습니다.")

    return ParsedFile(
        parser_id=PARSER_ID,
        parser_version=PARSER_VERSION,
        source_tier="bank_original",
        institution="NH투자증권(나무)",
        period_start=period_start,
        period_end=period_end,
        declared_count=None,
        transactions=transactions,
        skipped_notice_rows=skipped_notice,
        warnings=warnings,
        unverified_format=False,
        balance_checked=len(transactions) >= 2,
        balance_ok=(total_mismatch == 0),
        balance_mismatch_count=total_mismatch,
    )
