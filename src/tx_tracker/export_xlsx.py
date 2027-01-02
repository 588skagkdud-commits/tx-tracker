from __future__ import annotations

import io
from datetime import datetime
from decimal import Decimal
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill

FORMULA_TRIGGER_PREFIXES = ("=", "+", "-", "@", "\t", "\r")


def sanitize_excel_text(value: str | None) -> str:
    """Prevent Excel formula injection by neutralizing leading formula trigger characters."""
    if value is None:
        return ""
    s = str(value)
    if s and s[0] in FORMULA_TRIGGER_PREFIXES:
        return "'" + s
    return s


def _minor_to_excel_number(minor: int | None, scale: int):
    if minor is None:
        return None
    if scale == 0:
        return int(minor)
    return Decimal(minor) / (Decimal(10) ** scale)


def _write_text_cell(ws, row: int, col: int, value: str | None):
    cell = ws.cell(row=row, column=col)
    cell.value = sanitize_excel_text(value)
    cell.data_type = "s"
    return cell


def build_export_xlsx(
    search_result: dict,
    *,
    filter_desc: str = "",
    selection_only: bool = False,
) -> bytes:
    """Export search results (all or selected rows) into a single clean review sheet."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "검색결과"

    title_font = Font(bold=True, size=12)
    meta_font = Font(size=10, color="444444")
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="1F2937", end_color="1F2937", fill_type="solid")

    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    scope_label = "선택 거래 출력" if selection_only else "검색 결과 전체 출력"
    c1 = _write_text_cell(
        ws,
        1,
        1,
        f"거래추적기 2.0 — 검토용 ({scope_label}, 출력시각: {now_str}) | 법적 효력 없음 · 원본 파일 및 공식 증명서 별도 확인 필요",
    )
    c1.font = title_font

    c2 = _write_text_cell(ws, 2, 1, f"검색 조건: {filter_desc or '전체'}")
    c2.font = meta_font

    summary_parts = []
    for tier, label in (("bank_original", "은행 원본"), ("aggregator", "뱅크샐러드")):
        for b in search_result["summary"].get(tier, []):
            summary_parts.append(
                f"[{label} {b['currency']}] {b['count']}건 / 입금 +{b['in_formatted']} / 출금 -{b['out_formatted']} / 순액 {b['net_formatted']}"
            )
    c3 = _write_text_cell(ws, 3, 1, "합계 요약: " + ("  |  ".join(summary_parts) if summary_parts else "0건"))
    c3.font = meta_font

    headers = [
        "거래ID",
        "출처구분",
        "거래일자",
        "거래시간",
        "은행/기관",
        "본인계좌(마스킹)",
        "구분",
        "통화",
        "입금액",
        "출금액",
        "순변동액",
        "거래후잔액",
        "적요/유형",
        "원문내용",
        "거래점/채널(참고)",
        "태그",
        "사용자메모",
        "원본파일명",
        "원본시트",
        "원본행번호",
    ]
    header_row = 5
    for idx, h in enumerate(headers, start=1):
        cell = _write_text_cell(ws, header_row, idx, h)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")

    dir_map = {"in": "입금", "out": "출금", "zero": "0원"}
    for row_offset, item in enumerate(search_result["items"], start=1):
        r = header_row + row_offset
        scale = int(item["currency_scale"])
        signed = int(item["signed_amount_minor"])
        in_minor = signed if signed > 0 else 0
        out_minor = abs(signed) if signed < 0 else 0
        bal_minor = item["balance_after_minor"]
        num_fmt = "#,##0" if scale == 0 else "#,##0.00"

        ws.cell(r, 1, int(item["id"]))
        _write_text_cell(ws, r, 2, item["source_tier_label"])
        _write_text_cell(ws, r, 3, item["tx_date"])
        _write_text_cell(ws, r, 4, item["tx_time"])
        _write_text_cell(ws, r, 5, item["institution"])
        _write_text_cell(ws, r, 6, item["account_display"])
        _write_text_cell(ws, r, 7, dir_map.get(item["direction"], item["direction"]))
        _write_text_cell(ws, r, 8, item["currency"])

        c_in = ws.cell(r, 9, _minor_to_excel_number(in_minor, scale))
        c_out = ws.cell(r, 10, _minor_to_excel_number(out_minor, scale))
        c_net = ws.cell(r, 11, _minor_to_excel_number(signed, scale))
        c_in.number_format = num_fmt
        c_out.number_format = num_fmt
        c_net.number_format = num_fmt

        if bal_minor is not None:
            c_bal = ws.cell(r, 12, _minor_to_excel_number(int(bal_minor), scale))
            c_bal.number_format = num_fmt
        else:
            _write_text_cell(ws, r, 12, "원본 미제공")

        _write_text_cell(ws, r, 13, item["raw_type"])
        _write_text_cell(ws, r, 14, item["raw_description"])
        _write_text_cell(ws, r, 15, item["branch_or_channel"])
        tags_text = " ".join(f"#{t}" for t in (item.get("tags") or []))
        _write_text_cell(ws, r, 16, tags_text)
        _write_text_cell(ws, r, 17, item["user_memo"])
        _write_text_cell(ws, r, 18, item["original_filename"])
        _write_text_cell(ws, r, 19, item["source_sheet"])
        ws.cell(r, 20, int(item["source_row_no"]))

    widths = {
        1: 9, 2: 12, 3: 12, 4: 10, 5: 12, 6: 24, 7: 7, 8: 7,
        9: 14, 10: 14, 11: 14, 12: 15, 13: 16, 14: 30, 15: 14,
        16: 22, 17: 26, 18: 34, 19: 22, 20: 10,
    }
    for col_idx, width in widths.items():
        ws.column_dimensions[openpyxl.utils.get_column_letter(col_idx)].width = width

    ws.freeze_panes = "A6"

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()
