from __future__ import annotations

import io
from datetime import datetime
from pathlib import Path
from unittest.mock import patch

import openpyxl

from tx_tracker.db import init_db
from tx_tracker.export_xlsx import build_export_xlsx
from tx_tracker.ingest import ingest_bytes
from tx_tracker.search import (
    get_transaction_detail,
    parse_query_string,
    search_transactions,
    update_user_memo,
)
from tx_tracker.web import create_app


def _make_kb_xlsx() -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "KB_거래내역조회"
    ws.append(["조회기간", "2026.12.01 ~ 2026.12.26"])
    ws.append(["계좌번호", "062002-04-999999", "", "", "총잔액", 150000.0])
    ws.append(["예금종류", "모니모\u3000ＫＢ\u3000매일이자\u3000통장"])
    ws.append([])
    ws.append(["거래일시", "적요", "보낸분/받는분", "송금메모", "출금액", "입금액", "잔액", "거래점", "구분"])
    ws.append(["2026.12.26 13:33:45", "타행이체", "홍길동", "계약금", 50000.0, 0.0, 150000.0, "스타뱅킹", ""])
    ws.append(["2026.12.01 10:00:00", "입금", "급여입금", "", 0.0, 200000.0, 200000.0, "강남지점", ""])
    ws.append(["", "", "", "합계", 50000.0, 200000.0, "", "", ""])
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def _make_kakao_xlsx() -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "카카오뱅크 거래내역"
    ws.cell(4, 3, "계좌번호")
    ws.cell(4, 4, "3333-01-1234567")
    ws.cell(6, 3, "조회기간")
    ws.cell(6, 4, "2026.01.01 ~ 2026.12.20")
    headers = ["거래일시", "구분", "거래금액", "거래 후 잔액", "거래구분", "내용", "메모"]
    for idx, h in enumerate(headers, start=2):
        ws.cell(11, idx, h)
    rows = [
        ["2026.03.10 09:00:00", "입금", "10,000,000", "10,000,000", "일반입금", "이몽룡", ""],
        ["2026.03.11 10:00:00", "출금", "-2,000,000", "8,000,000", "일반이체", "홍길동", "분할1"],
        ["2026.03.11 10:00:00", "출금", "-2,000,000", "6,000,000", "일반이체", "홍길동", "분할2"],
    ]
    for r_idx, row in enumerate(rows, start=12):
        for c_idx, val in enumerate(row, start=2):
            ws.cell(r_idx, c_idx, val)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def test_query_parsing():
    pq = parse_query_string("홍길동 1억 5000만원")
    assert pq.terms == ["홍길동"]
    assert pq.amount_minor == 150_000_000


def test_kb_and_kakao_ingest_search_context_and_export(tmp_path: Path):
    db_path = tmp_path / "transactions.db"
    raw_dir = tmp_path / "raw"

    kb_bytes = _make_kb_xlsx()
    r_kb = ingest_bytes(kb_bytes, "kb.xlsx", db_path=db_path, raw_dir=raw_dir)
    assert r_kb.status == "imported"
    assert r_kb.institution == "KB국민은행"
    assert r_kb.inserted_count == 2
    assert r_kb.skipped_notice_rows == 1
    assert r_kb.balance_ok is True

    # Duplicate re-import safely skipped
    r_kb2 = ingest_bytes(kb_bytes, "kb.xlsx", db_path=db_path, raw_dir=raw_dir)
    assert r_kb2.status == "already_imported"

    r_kk = ingest_bytes(_make_kakao_xlsx(), "kakao.xlsx", db_path=db_path, raw_dir=raw_dir)
    assert r_kk.status == "imported"
    assert r_kk.inserted_count == 3
    assert r_kk.balance_ok is True

    conn = init_db(db_path)
    try:
        # Cross-bank search by Korean substring
        res = search_transactions(conn, q="홍길동")
        assert res["total_count"] == 3
        assert res["summary"]["bank_original"][0]["out_minor"] == 4_050_000

        # Detail & surrounding neighbors
        tx_id = res["items"][0]["id"]
        assert update_user_memo(conn, tx_id, "=SUM(1,2) 확인메모") is True
        detail = get_transaction_detail(conn, tx_id, neighbors=5)
        assert detail is not None
        assert detail["tx"]["user_memo"] == "=SUM(1,2) 확인메모"

        # Export sanitizes formula injection and uses 거래추적기 branding
        full_res = search_transactions(conn, q="홍길동", limit=None)
        xlsx_bytes = build_export_xlsx(full_res, filter_desc="홍길동")
        wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes), data_only=True)
        ws = wb.active
        assert "거래추적기" in str(ws.cell(1, 1).value)
        assert ws.cell(5, 16).value == "태그"
        assert ws.cell(5, 17).value == "사용자메모"
        assert str(ws.cell(6, 17).value).startswith("'=SUM(1,2)")
    finally:
        conn.close()


def test_web_app_ui_upload_and_shutdown(tmp_path: Path):
    db_path = tmp_path / "transactions.db"
    raw_dir = tmp_path / "raw"
    shutdown_called = []

    app = create_app(
        db_path=db_path,
        raw_dir=raw_dir,
        on_shutdown=lambda: shutdown_called.append(True),
    )
    client = app.test_client()

    # Empty state opens '파일 관리' tab with 2-column onboarding UI
    r0 = client.get("/")
    assert r0.status_code == 200
    html0 = r0.get_data(as_text=True)
    assert "거래추적기" in html0
    assert "은행별 다운로드 안내" in html0
    assert "KB국민은행" in html0
    assert "내 컴퓨터에서만 처리" in html0
    assert "종료" in html0

    # Inspect files API detects plain xlsx as non-encrypted
    kb_bytes = _make_kb_xlsx()
    r_insp = client.post(
        "/api/inspect-files",
        data={"files": (io.BytesIO(kb_bytes), "kb.xlsx")},
        content_type="multipart/form-data",
    )
    assert r_insp.status_code == 200
    insp_data = r_insp.get_json()
    assert insp_data["files"][0]["filename"] == "kb.xlsx"
    assert insp_data["files"][0]["encrypted"] is False

    # Upload via web API
    with patch("tx_tracker.web.save_password", return_value=True):
        r_up = client.post(
            "/api/import",
            data={"files": (io.BytesIO(kb_bytes), "kb.xlsx"), "password": ""},
            content_type="multipart/form-data",
        )
        assert r_up.status_code == 200
        assert r_up.get_json()["any_imported"] is True

    # After upload, default view switches to '거래 검색' tab
    r1 = client.get("/")
    assert r1.status_code == 200
    html1 = r1.get_data(as_text=True)
    assert "검색 결과 2건" in html1

    # Files tab shows per-bank latest transaction date status
    r_files = client.get("/?tab=files")
    assert r_files.status_code == 200
    html_files = r_files.get_data(as_text=True)
    assert "2026.12.26까지 등록" in html_files
    assert "미등록" in html_files

    # Export route
    r_exp = client.get("/export.xlsx?q=%ED%99%8D%EA%B8%B8%EB%8F%99")
    assert r_exp.status_code == 200
    assert r_exp.data[:4] == b"PK\x03\x04"

    # Shutdown route invokes callback
    r_sd = client.post("/api/shutdown")
    assert r_sd.status_code == 200
    assert shutdown_called == [True]
