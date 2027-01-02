from __future__ import annotations

import io
import sqlite3
from pathlib import Path

import openpyxl

from tx_tracker.db import SCHEMA_SQL, init_db
from tx_tracker.export_xlsx import build_export_xlsx
from tx_tracker.ingest import ingest_bytes
from tx_tracker.search import search_transactions
from tx_tracker.tags import bulk_add_tags, bulk_remove_tags
from tx_tracker.transfers import (
    cancel_single_transfer,
    cancel_transfer,
    confirm_single_transfers,
    confirm_transfers,
    find_transfer_candidates,
)
from tx_tracker.web import create_app


def _make_kb_xlsx_for_v2() -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "KB_거래내역조회"
    ws.append(["조회기간", "2026.01.01 ~ 2026.12.26"])
    ws.append(["계좌번호", "111222-04-888888", "", "", "총잔액", 15000000.0])
    ws.append(["예금종류", "KB국민우대통장"])
    ws.append([])
    ws.append(["거래일시", "적요", "보낸분/받는분", "송금메모", "출금액", "입금액", "잔액", "거래점", "구분"])
    ws.append(["2026.05.10 10:00:00", "타행이체", "홍길동", "이사계약금", 5000000.0, 0.0, 15000000.0, "스타뱅킹", ""])
    ws.append(["2026.05.05 14:00:00", "타행이체", "김민수", "본인이동", 1000000.0, 0.0, 20000000.0, "스타뱅킹", ""])
    ws.append(["2026.05.01 09:00:00", "입금", "급여", "", 0.0, 21000000.0, 21000000.0, "강남지점", ""])
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def _make_kakao_xlsx_for_v2() -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "카카오뱅크 거래내역"
    ws.cell(4, 3, "계좌번호")
    ws.cell(4, 4, "3333-02-7654321")
    ws.cell(6, 3, "조회기간")
    ws.cell(6, 4, "2026.01.01 ~ 2026.12.26")
    headers = ["거래일시", "구분", "거래금액", "거래 후 잔액", "거래구분", "내용", "메모"]
    for idx, h in enumerate(headers, start=2):
        ws.cell(11, idx, h)
    rows = [
        ["2026.05.05 14:01:20", "입금", "1,000,000", "1,000,000", "일반입금", "김민수", ""],
        ["2026.05.06 11:00:00", "출금", "-300,000", "700,000", "세이프박스", "세이프박스", ""],
        ["2026.05.12 15:00:00", "출금", "-50,000", "650,000", "일반이체", "이영희", "대출이자"],
    ]
    for r_idx, row in enumerate(rows, start=12):
        for c_idx, val in enumerate(row, start=2):
            ws.cell(r_idx, c_idx, val)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def test_v1_to_v2_migration_preserves_existing_data(tmp_path: Path):
    db_path = tmp_path / "legacy.db"
    conn = sqlite3.connect(str(db_path))
    conn.executescript(SCHEMA_SQL)
    conn.execute(
        """
        INSERT INTO source_files (sha256, parser_id, parser_version, source_tier, institution, original_filename, stored_path, imported_at)
        VALUES ('abc', 'kb_bank', '1.0', 'bank_original', 'KB국민은행', 'old.xlsx', '/tmp/old.xlsx', '2026-01-01T00:00:00Z')
        """
    )
    conn.execute(
        """
        INSERT INTO accounts (institution, account_key, account_display, source_tier, created_at)
        VALUES ('KB국민은행', 'kb_1', 'KB 111-***', 'bank_original', '2026-01-01T00:00:00Z')
        """
    )
    conn.execute(
        """
        INSERT INTO transactions (
            account_id, source_file_id, source_tier, source_sheet, source_row_no, file_row_order,
            tx_date, tx_time, direction, signed_amount_minor, abs_amount_minor, currency, currency_scale,
            raw_description, search_text, user_memo, dedup_key, created_at, updated_at
        ) VALUES (
            1, 1, 'bank_original', 'Sheet1', 6, 1,
            '2026-01-02', '10:00:00', 'out', -100000, 100000, 'KRW', 0,
            '홍길동', '홍길동', '기존메모유지', 'k1', '2026-01-02T00:00:00Z', '2026-01-02T00:00:00Z'
        )
        """
    )
    conn.commit()
    conn.close()

    # Re-open via v2.0.0 init_db -> idempotent migration
    mconn = init_db(db_path)
    try:
        cols = {r[1] for r in mconn.execute("PRAGMA table_info(accounts)").fetchall()}
        assert "alias" in cols
        assert "is_own_account" in cols
        row = mconn.execute("SELECT user_memo FROM transactions WHERE dedup_key='k1'").fetchone()
        assert row["user_memo"] == "기존메모유지"
        tables = {r[0] for r in mconn.execute("SELECT name FROM sqlite_master WHERE type='table'").fetchall()}
        for t in ("internal_transfers", "single_internal_transfers", "people", "tags", "transaction_tags", "attachments", "case_notes"):
            assert t in tables
    finally:
        mconn.close()


def test_transfers_tags_multisearch_cases_people_and_attachments(tmp_path: Path):
    db_path = tmp_path / "transactions.db"
    raw_dir = tmp_path / "raw"
    att_dir = tmp_path / "attachments"

    assert ingest_bytes(_make_kb_xlsx_for_v2(), "kb.xlsx", db_path=db_path, raw_dir=raw_dir).status == "imported"
    assert ingest_bytes(_make_kakao_xlsx_for_v2(), "kakao.xlsx", db_path=db_path, raw_dir=raw_dir).status == "imported"

    conn = init_db(db_path)
    try:
        # 1. Internal transfer pair matching (-60s..+600s) + single-sided 세이프박스
        cand = find_transfer_candidates(conn)
        assert cand["counts"]["recommended"] == 1
        pair = cand["recommended"][0]
        assert confirm_transfers(conn, [(pair["out_tx"]["id"], pair["in_tx"]["id"])])["saved"] == 1

        assert len(cand["single_candidates"]) == 1
        safe_tx_id = cand["single_candidates"][0]["tx"]["id"]
        assert confirm_single_transfers(conn, [safe_tx_id])["saved"] == 1

        # Excluding internal transfers hides both pair and single-sided
        all_no_int = search_transactions(conn, exclude_internal_transfers=True)
        assert all_no_int["total_count"] == 3  # 급여, 홍길동, 이영희

        # 2. Tags & bulk tag & multi-search (OR, -exclude, #tag, sort)
        hong = search_transactions(conn, q="홍길동")["items"][0]
        lee = search_transactions(conn, q="이영희")["items"][0]
        bulk_add_tags(conn, [hong["id"]], "#이사 #계약금")
        bulk_add_tags(conn, [lee["id"]], "#이사 #이자")

        r_tag = search_transactions(conn, q="#이사")
        assert r_tag["total_count"] == 2
        r_excl = search_transactions(conn, q="#이사 -#이자")
        assert r_excl["total_count"] == 1
        assert r_excl["items"][0]["id"] == hong["id"]
        r_or = search_transactions(conn, q="홍길동, 이영희", sort="amount_desc")
        assert r_or["total_count"] == 2
        assert r_or["items"][0]["abs_amount_minor"] >= r_or["items"][1]["abs_amount_minor"]

        # Export includes tag column
        xlsx = build_export_xlsx(r_tag, filter_desc="#이사")
        wb = openpyxl.load_workbook(io.BytesIO(xlsx), data_only=True)
        ws = wb.active
        assert ws.cell(5, 16).value == "태그"
        tags_exported = {str(ws.cell(6, 16).value), str(ws.cell(7, 16).value)}
        assert any("#이사" in v for v in tags_exported)

        # Cancel transfer APIs work
        tr_row = conn.execute("SELECT id FROM internal_transfers LIMIT 1").fetchone()
        assert cancel_transfer(conn, int(tr_row["id"])) is True
        assert cancel_single_transfer(conn, safe_tx_id) is True
        bulk_remove_tags(conn, [lee["id"]], "#이자")
    finally:
        conn.close()

    # 3. Web APIs: cases, notes, people, attachments (upload/view/download/delete/reject .exe)
    app = create_app(db_path=db_path, raw_dir=raw_dir, attachments_dir=att_dir)
    client = app.test_client()

    # Cases list & detail + off-ledger extra item
    r_cases = client.get("/api/cases")
    assert r_cases.status_code == 200
    assert any(c["tag_name"] == "이사" for c in r_cases.get_json()["items"])

    r_note = client.post(
        "/api/cases/note",
        json={
            "tag_name": "이사",
            "summary_note": "중도금 별도 확인",
            "extra_items": [{"label": "대출 실행", "direction": "out", "amount": "1억"}],
        },
    )
    assert r_note.status_code == 200
    r_cd = client.get("/api/cases/detail?tag=%EC%9D%B4%EC%82%AC")
    assert r_cd.status_code == 200
    cd = r_cd.get_json()
    assert cd["combined_summary"]["out_minor"] == cd["summary"]["out_minor"] + 100_000_000

    # People API
    r_pp = client.get("/api/people?min_volume=0")
    assert r_pp.status_code == 200
    assert any(p["display_name"] == "홍길동" for p in r_pp.get_json()["items"])

    # Attachments upload/view/download/delete + reject .exe
    r_bad = client.post(
        "/api/attachments",
        data={"case_tag": "이사", "files": (io.BytesIO(b"MZ"), "bad.exe")},
        content_type="multipart/form-data",
    )
    assert r_bad.status_code == 400

    png_stub = b"\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR"
    r_att = client.post(
        "/api/attachments",
        data={"case_tag": "이사", "files": (io.BytesIO(png_stub), "receipt.png")},
        content_type="multipart/form-data",
    )
    assert r_att.status_code == 200
    aid = r_att.get_json()["saved"][0]["id"]

    assert client.get(f"/api/attachments/{aid}/view").status_code == 200
    assert client.get(f"/api/attachments/{aid}/download").status_code == 200
    assert client.post(f"/api/attachments/{aid}/delete").status_code == 200
    assert client.get(f"/api/attachments/{aid}/view").status_code == 404

    # All 4 tabs render 200 cleanly
    for tab in ("search", "transfers", "analysis", "people", "files"):
        rt = client.get(f"/?tab={tab}")
        assert rt.status_code == 200
        assert "거래추적기" in rt.get_data(as_text=True)


def test_no_personal_strings_in_public_source():
    src_root = Path(__file__).resolve().parents[1] / "src" / "tx_tracker"
    forbidden = [
        "가재",
        "행촌동",
        "흑석동",
        "개포동",
        "방배동",
        "찡쪽이",
        "남하영",
        "공기민",
        "hayoung-tools",
        "counlim",
        "access_gate",
    ]
    hits = []
    for py_file in src_root.rglob("*.py"):
        text = py_file.read_text(encoding="utf-8")
        for word in forbidden:
            if word in text:
                hits.append(f"{py_file.name}: {word}")
    assert not hits, f"Personal/private strings found in public source: {hits}"
