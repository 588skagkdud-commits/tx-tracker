from __future__ import annotations

import json
import logging
from datetime import datetime
from pathlib import Path
from typing import Callable
from urllib.parse import quote

from flask import Flask, Response, jsonify, render_template_string, request, send_file

from .attachments import (
    delete_attachment,
    get_attachment,
    list_attachments,
    save_attachment,
)
from .cases import get_case_detail, list_cases_summary, save_case_note
from .db import (
    DEFAULT_DB_PATH,
    get_setting,
    init_db,
    set_setting,
    update_account_meta,
)
from .export_xlsx import build_export_xlsx
from .ingest import ingest_bytes
from .keychain import get_keychain_label, get_saved_password, is_keychain_available, save_password
from .parsers import SUPPORTED_INSTITUTIONS
from .parsers.crypto import is_encrypted_office_bytes
from .people import (
    assign_transaction_person,
    create_or_get_person,
    get_person_detail,
    list_people_summary,
    merge_alias,
    remove_alias,
    split_transaction_from_person,
    toggle_person_favorite,
    toggle_person_hidden,
)
from .search import (
    get_transaction_detail,
    list_filter_options,
    search_transactions,
    update_user_memo,
)
from .tags import (
    bulk_add_tags,
    bulk_remove_tags,
    list_tags_with_counts,
)
from .transfers import (
    cancel_single_transfer,
    cancel_transfer,
    confirm_single_transfers,
    confirm_transfers,
    find_transfer_candidates,
    get_confirmed_transfer_tx_ids,
    reject_single_transfers,
    reject_transfers,
)

GITHUB_ISSUES_URL = "https://github.com/588skagkdud-commits/tx-tracker/issues"

BANK_GUIDES = [
    {
        "id": "kb",
        "name": "KB국민은행",
        "badge": "KB",
        "bg": "#FFCC00",
        "fg": "#4E342E",
        "subtitle": "PC 인터넷뱅킹에서 엑셀로 바로 저장할 수 있습니다.",
        "official_url": "https://www.kbstar.com/",
        "left_icon": "laptop",
        "left_title": "인터넷뱅킹에서 조회",
        "left_steps": [
            "KB국민은행 인터넷뱅킹 로그인",
            "상단 [조회] → [거래내역조회] 선택",
            "조회할 계좌와 기간을 선택한 뒤 [조회] 클릭",
        ],
        "right_icon": "download",
        "right_title": "엑셀 파일 저장",
        "right_steps": [
            "거래내역 화면 아래 [엑셀저장] 버튼 클릭",
            "다운로드 폴더에 저장된 파일 확인",
            "이 화면 아래 [엑셀 파일 선택]으로 불러오기",
        ],
        "format_note": ".xls / .xlsx · 보통 암호 없음",
    },
    {
        "id": "shinhan",
        "name": "신한은행",
        "badge": "신한",
        "bg": "#0046FF",
        "fg": "#FFFFFF",
        "subtitle": "PC 인터넷뱅킹에서 기간별 엑셀을 내려받습니다.",
        "official_url": "https://bank.shinhan.com/",
        "left_icon": "laptop",
        "left_title": "인터넷뱅킹에서 조회",
        "left_steps": [
            "신한은행 인터넷뱅킹 로그인",
            "상단 [조회] → [거래내역조회] 메뉴 이동",
            "계좌 및 조회 기간 설정 후 [조회] 클릭",
        ],
        "right_icon": "download",
        "right_title": "엑셀 파일 저장",
        "right_steps": [
            "거래내역 상단 또는 하단의 [엑셀저장] 클릭",
            "1년 단위로 여러 파일 받아도 중복은 자동 제외",
            "다운로드 폴더에서 파일을 선택해 등록",
        ],
        "format_note": ".xls · 보통 암호 없음",
    },
    {
        "id": "kakao",
        "name": "카카오뱅크",
        "badge": "B",
        "bg": "#FEE500",
        "fg": "#191919",
        "subtitle": "휴대폰 앱에서 신청한 뒤, 컴퓨터 이메일에서 파일을 저장합니다.",
        "official_url": "https://www.kakaobank.com/",
        "left_icon": "phone",
        "left_title": "휴대폰에서 신청",
        "left_steps": [
            "카카오뱅크 앱에서 해당 계좌 선택",
            "오른쪽 위 톱니바퀴(계좌관리) 선택",
            "[거래내역] → [거래내역 다운로드] 선택",
            "조회 기간과 이메일 주소 입력 후 신청",
        ],
        "right_icon": "laptop",
        "right_title": "컴퓨터에서 저장",
        "right_steps": [
            "이메일에서 카카오뱅크 메일 열기",
            "첨부된 엑셀(.xlsx) 파일 다운로드",
            "다운로드 폴더에서 파일 확인 후 등록",
        ],
        "format_note": ".xlsx · 암호 있음 (보통 생년월일 6자리)",
    },
    {
        "id": "toss",
        "name": "토스뱅크",
        "badge": "toss",
        "bg": "#0064FF",
        "fg": "#FFFFFF",
        "subtitle": "토스 앱에서 거래내역 엑셀을 발급받아 컴퓨터로 저장합니다.",
        "official_url": "https://www.tossbank.com/",
        "left_icon": "phone",
        "left_title": "토스 앱에서 신청",
        "left_steps": [
            "토스 앱 → 토스뱅크 통장 선택",
            "우측 상단 톱니바퀴(관리) → [증명서/내역 발급]",
            "[거래내역서] → 파일 형식을 [엑셀]로 선택",
            "기간 및 이메일 입력 후 발급 신청",
        ],
        "right_icon": "laptop",
        "right_title": "컴퓨터에서 저장",
        "right_steps": [
            "받은 이메일에서 첨부 엑셀 파일 저장",
            "다운로드 폴더의 파일 확인",
            "아래 [엑셀 파일 선택]으로 불러오기",
        ],
        "format_note": ".xlsx · 암호 있음 (보통 생년월일 6자리)",
    },
    {
        "id": "kbank",
        "name": "케이뱅크",
        "badge": "K",
        "bg": "#0F1E4A",
        "fg": "#FFFFFF",
        "subtitle": "케이뱅크 앱에서 이메일로 받은 엑셀을 저장합니다.",
        "official_url": "https://www.kbanknow.com/",
        "left_icon": "phone",
        "left_title": "케이뱅크 앱에서 신청",
        "left_steps": [
            "케이뱅크 앱에서 입출금 계좌 선택",
            "계좌 관리 → [거래내역 내보내기/발급]",
            "엑셀 형식 선택 후 기간·이메일 입력",
        ],
        "right_icon": "laptop",
        "right_title": "컴퓨터에서 저장",
        "right_steps": [
            "이메일에 첨부된 케이뱅크 엑셀 파일 저장",
            "다운로드 폴더에서 파일 확인",
            "아래 [엑셀 파일 선택]으로 불러오기",
        ],
        "format_note": ".xlsx · 암호 있음 (보통 생년월일 6자리)",
    },
    {
        "id": "hana",
        "name": "하나은행",
        "badge": "하나",
        "bg": "#009591",
        "fg": "#FFFFFF",
        "subtitle": "하나은행에서 내려받은 엑셀(다중 계좌 시트 포함)을 지원합니다.",
        "official_url": "https://www.kebhana.com/",
        "left_icon": "laptop",
        "left_title": "하나은행에서 발급",
        "left_steps": [
            "하나은행 인터넷뱅킹 또는 하나원큐 로그인",
            "[조회] → [거래내역조회]에서 기간 설정",
            "[엑셀 다운로드] 또는 이메일 발송 선택",
        ],
        "right_icon": "download",
        "right_title": "컴퓨터에 저장 후 등록",
        "right_steps": [
            "저장된 .xlsx 파일 확인 (여러 계좌 시트 자동 인식)",
            "비밀번호가 걸려 있으면 다음 단계에서 입력",
            "아래 [엑셀 파일 선택]으로 불러오기",
        ],
        "format_note": ".xlsx · 암호 있음 (보통 생년월일 6자리)",
    },
    {
        "id": "banksalad",
        "name": "뱅크샐러드",
        "badge": "뱅샐",
        "bg": "#10B981",
        "fg": "#FFFFFF",
        "subtitle": "카드·간편결제 내역까지 보조 자료로 함께 검색할 수 있습니다.",
        "official_url": "https://www.banksalad.com/",
        "left_icon": "phone",
        "left_title": "앱에서 내보내기",
        "left_steps": [
            "뱅크샐러드 앱 → [가계부] 탭 이동",
            "우측 상단 설정 → [엑셀 내보내기] 선택",
            "기간 선택 후 이메일로 엑셀 파일 받기",
        ],
        "right_icon": "laptop",
        "right_title": "컴퓨터에서 저장",
        "right_steps": [
            "이메일의 첨부 파일(.xlsx) 저장",
            "은행 원본과 섞이지 않게 별도 출처로 구분 저장됨",
            "검색 시 [상세 필터 → 뱅크샐러드 포함]으로 조회",
        ],
        "format_note": ".xlsx · 보조 데이터 (은행 원본과 분리 집계)",
    },
]

BANK_BADGE_MAP = {
    b["name"]: {"badge": b["badge"], "bg": b["bg"], "fg": b["fg"]}
    for b in BANK_GUIDES
}

HTML_TEMPLATE = """<!doctype html>
<html lang="ko">
<head>
<meta charset="utf-8" />
<meta name="viewport" content="width=device-width, initial-scale=1" />
<title>거래추적기 2.0 — 내 컴퓨터 계좌 통합 검색 · 내부이체 · 거래 분석</title>
<style>
  :root {
    --nav-bg: #0f2744;
    --nav-text: #cbd5e1;
    --nav-active: #38bdf8;
    --bg: #f3f6fa;
    --card: #ffffff;
    --border: #e2e8f0;
    --text: #0f172a;
    --muted: #64748b;
    --primary: #1d63dc;
    --primary-hover: #1551b8;
    --primary-soft: #eff6ff;
    --in-color: #0f766e;
    --out-color: #dc2626;
    --warn-bg: #fef3c7;
    --warn-text: #92400e;
    --ok-bg: #dcfce7;
    --ok-text: #166534;
    --err-bg: #fee2e2;
    --err-text: #991b1b;
  }
  * { box-sizing: border-box; }
  body {
    margin: 0;
    font-family: -apple-system, BlinkMacSystemFont, "Apple SD Gothic Neo", "Malgun Gothic", "Noto Sans KR", sans-serif;
    background: var(--bg);
    color: var(--text);
    font-size: 14px;
    line-height: 1.45;
  }
  .topbar {
    background: var(--nav-bg);
    color: #fff;
    height: 58px;
    padding: 0 24px;
    display: flex;
    align-items: center;
    justify-content: space-between;
    position: sticky;
    top: 0;
    z-index: 40;
    box-shadow: 0 1px 4px rgba(15, 39, 68, 0.2);
  }
  .topbar-left { display: flex; align-items: center; gap: 30px; height: 100%; }
  .brand {
    display: flex;
    align-items: center;
    gap: 9px;
    color: #fff;
    font-size: 17px;
    font-weight: 800;
    text-decoration: none;
    letter-spacing: -0.02em;
    white-space: nowrap;
  }
  .nav-tabs { display: flex; gap: 4px; height: 100%; }
  .nav-tab {
    display: inline-flex;
    align-items: center;
    gap: 6px;
    padding: 0 15px;
    color: var(--nav-text);
    font-size: 14.5px;
    font-weight: 600;
    border: none;
    background: transparent;
    cursor: pointer;
    border-bottom: 3px solid transparent;
    white-space: nowrap;
  }
  .nav-tab:hover { color: #fff; background: rgba(255,255,255,0.06); }
  .nav-tab.active { color: #fff; border-bottom-color: var(--nav-active); }
  .nav-badge {
    display: inline-flex;
    align-items: center;
    justify-content: center;
    min-width: 20px;
    height: 20px;
    padding: 0 6px;
    border-radius: 999px;
    background: rgba(56, 189, 248, 0.22);
    color: #bae6fd;
    font-size: 11.5px;
    font-weight: 700;
  }
  .topbar-right { display: flex; align-items: center; gap: 10px; font-size: 12.5px; color: #cbd5e1; white-space: nowrap; }
  .container { max-width: none; width: 100%; margin: 0 auto; padding: 16px 24px 48px; }
  .page-head {
    display: flex;
    justify-content: space-between;
    align-items: flex-end;
    gap: 14px;
    margin-bottom: 16px;
    flex-wrap: wrap;
  }
  .page-head h1 { margin: 0; font-size: 24px; font-weight: 800; letter-spacing: -0.02em; }
  .page-sub { margin: 4px 0 0; font-size: 13.5px; color: var(--muted); }
  .head-filters { display: flex; gap: 8px; flex-wrap: wrap; align-items: center; }

  button, .btn {
    font-family: inherit;
    font-size: 13.5px;
    font-weight: 600;
    padding: 8px 14px;
    border-radius: 8px;
    border: 1px solid #cbd5e1;
    background: #fff;
    color: var(--text);
    cursor: pointer;
    display: inline-flex;
    align-items: center;
    justify-content: center;
    gap: 6px;
  }
  button:hover { background: #f8fafc; }
  button:disabled { opacity: 0.45; cursor: not-allowed; }
  .btn-primary { background: var(--primary); border-color: var(--primary); color: #fff; }
  .btn-primary:hover { background: var(--primary-hover); }
  .btn-danger-outline { border-color: #fca5a5; color: #b91c1c; background: #fff; }
  .btn-danger-outline:hover { background: #fef2f2; }
  .btn-sm { padding: 5px 10px; font-size: 12.5px; border-radius: 7px; }
  input[type="text"], input[type="password"], input[type="date"], select, textarea {
    font-family: inherit;
    font-size: 13.5px;
    padding: 8px 11px;
    border: 1px solid #cbd5e1;
    border-radius: 8px;
    background: #fff;
    color: var(--text);
  }
  input:focus, select:focus, textarea:focus { outline: none; border-color: var(--primary); }

  .card {
    background: var(--card);
    border: 1px solid var(--border);
    border-radius: 12px;
    padding: 16px 18px;
    box-shadow: 0 2px 6px rgba(15, 23, 42, 0.03);
    margin-bottom: 14px;
  }
  .hidden { display: none !important; }
  .muted { color: var(--muted); font-size: 12.5px; }
  .num-col { text-align: right; font-variant-numeric: tabular-nums; white-space: nowrap; }
  .amt-in { color: var(--in-color); font-weight: 700; }
  .amt-out { color: var(--out-color); font-weight: 700; }

  .bank-badge {
    display: inline-flex;
    align-items: center;
    justify-content: center;
    min-width: 28px;
    height: 28px;
    padding: 0 5px;
    border-radius: 7px;
    font-size: 11px;
    font-weight: 800;
    letter-spacing: -0.02em;
    flex-shrink: 0;
  }
  .bank-badge.sm { min-width: 24px; height: 24px; font-size: 10px; border-radius: 6px; }
  .bank-cell { display: inline-flex; align-items: center; gap: 8px; }
  .acct-sub { font-size: 11.5px; color: var(--muted); font-weight: 400; }

  .pill {
    display: inline-flex;
    align-items: center;
    gap: 4px;
    padding: 2px 8px;
    border-radius: 999px;
    font-size: 11.5px;
    font-weight: 700;
    white-space: nowrap;
  }
  .pill-blue { background: #dbeafe; color: #1d4ed8; }
  .pill-ok { background: var(--ok-bg); color: var(--ok-text); }
  .pill-warn { background: var(--warn-bg); color: var(--warn-text); }
  .pill-gray { background: #f1f5f9; color: #475569; }
  .pill-err { background: var(--err-bg); color: var(--err-text); }

  table { width: 100%; border-collapse: collapse; font-size: 13.5px; }
  th, td { padding: 8px 10px; border-bottom: 1px solid #f1f5f9; text-align: left; vertical-align: middle; }
  th {
    background: #f1f5f9;
    color: #334155;
    font-size: 12.5px;
    font-weight: 700;
    white-space: nowrap;
  }
  tbody tr.clickable { cursor: pointer; }
  tbody tr.clickable:hover { background: #f8fbff; }
  tbody tr.selected { background: #eff6ff; }
  .table-wrap { overflow-x: auto; }

  /* Search tab */
  .search-top { display: flex; gap: 8px; flex-wrap: wrap; }
  .search-top input[type="text"] { flex: 1; min-width: 240px; padding: 10px 13px; font-size: 14.5px; }
  .filters { display: flex; flex-wrap: wrap; gap: 8px; align-items: center; margin-top: 10px; }
  .filters label { display: inline-flex; align-items: center; gap: 4px; font-size: 12.5px; color: var(--muted); }
  .toggle-pill {
    display: inline-flex;
    align-items: center;
    gap: 6px;
    padding: 6px 11px;
    border-radius: 8px;
    background: #f1f5f9;
    border: 1px solid #e2e8f0;
    font-size: 12.5px;
    font-weight: 600;
    color: var(--text) !important;
    cursor: pointer;
    user-select: none;
  }
  .toggle-pill.active { background: #eff6ff; border-color: #93c5fd; color: #1d4ed8 !important; }
  .summary-bar {
    display: flex;
    flex-wrap: wrap;
    gap: 10px;
    align-items: stretch;
    justify-content: space-between;
    margin-bottom: 12px;
  }
  .summary-cards { display: flex; flex-wrap: wrap; gap: 10px; flex: 1; }
  .sum-card {
    background: #fff;
    border: 1px solid var(--border);
    border-radius: 10px;
    padding: 10px 14px;
    font-size: 12.5px;
    min-width: 240px;
  }
  .sum-card.agg { border-style: dashed; background: #fafafa; }
  .sum-card.sel { border-color: #93c5fd; background: #eff6ff; }
  .sum-title { font-weight: 700; margin-bottom: 4px; display: flex; align-items: center; gap: 6px; }
  .sum-line { font-variant-numeric: tabular-nums; display: flex; gap: 10px; flex-wrap: wrap; }

  /* Transfers sub-tabs & comparison cards */
  .subtabs {
    display: flex;
    gap: 20px;
    border-bottom: 1px solid var(--border);
    margin: -4px 0 14px;
  }
  .subtab {
    border: none;
    background: transparent;
    padding: 10px 4px 12px;
    border-radius: 0;
    border-bottom: 2.5px solid transparent;
    color: var(--muted);
    font-size: 14.5px;
    font-weight: 700;
    display: inline-flex;
    align-items: center;
    gap: 6px;
  }
  .subtab.active { color: var(--primary); border-bottom-color: var(--primary); }
  .subtab-count {
    background: #f1f5f9;
    color: #475569;
    padding: 1px 7px;
    border-radius: 999px;
    font-size: 12px;
    font-weight: 700;
  }
  .subtab.active .subtab-count { background: #dbeafe; color: #1d4ed8; }
  .action-bar {
    position: sticky;
    bottom: 0;
    background: #fff;
    border-top: 1px solid var(--border);
    padding: 14px 18px;
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 12px;
    flex-wrap: wrap;
    margin: 10px -18px -16px;
    border-radius: 0 0 12px 12px;
  }
  .cmp-source {
    display: grid;
    grid-template-columns: 1.2fr 1fr 1fr 0.9fr;
    gap: 12px;
    background: #f8fafc;
    border: 1px solid var(--border);
    border-radius: 10px;
    padding: 14px 16px;
    margin-bottom: 16px;
    align-items: center;
  }
  .cmp-label { font-size: 11.5px; color: var(--muted); margin-bottom: 3px; font-weight: 600; }
  .cmp-cand {
    display: grid;
    grid-template-columns: 36px 1.2fr 0.9fr 1fr 1fr auto auto;
    gap: 12px;
    align-items: center;
    border: 1.5px solid var(--border);
    border-radius: 10px;
    padding: 13px 14px;
    margin-bottom: 10px;
    background: #fff;
  }
  .cmp-cand.top { border-color: #93c5fd; background: #f8fbff; }
  .cmp-letter {
    width: 30px;
    height: 30px;
    border-radius: 8px;
    background: #eff6ff;
    color: #1d4ed8;
    font-weight: 800;
    display: inline-flex;
    align-items: center;
    justify-content: center;
  }
  @media (max-width: 960px) {
    .cmp-source, .cmp-cand { grid-template-columns: 1fr; }
  }

  /* People split layout */
  .people-grid {
    display: grid;
    grid-template-columns: 280px 1fr;
    gap: 14px;
    align-items: start;
  }
  @media (max-width: 960px) {
    .people-grid { grid-template-columns: 1fr; }
  }
  .people-list {
    display: flex;
    flex-direction: column;
    gap: 4px;
    max-height: calc(100vh - 260px);
    overflow-y: auto;
    margin-top: 10px;
  }
  .person-item {
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 10px;
    padding: 10px 11px;
    border-radius: 10px;
    cursor: pointer;
    border: 1px solid transparent;
  }
  .person-item:hover { background: #f8fafc; }
  .person-item.active { background: #eff6ff; border-color: #bfdbfe; }
  .person-avatar {
    width: 34px;
    height: 34px;
    border-radius: 999px;
    background: #dbeafe;
    color: #1d4ed8;
    font-weight: 800;
    font-size: 13px;
    display: inline-flex;
    align-items: center;
    justify-content: center;
    flex-shrink: 0;
  }
  .person-item-main { display: flex; align-items: center; gap: 10px; min-width: 0; flex: 1; }
  .person-item-text { min-width: 0; }
  .person-item-name { font-weight: 700; font-size: 14px; display: flex; align-items: center; gap: 4px; }
  .person-item-alias { font-size: 11.5px; color: var(--muted); white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
  .person-item-vol { font-size: 13px; font-weight: 800; font-variant-numeric: tabular-nums; white-space: nowrap; text-align: right; }

  .metric-cards {
    display: grid;
    grid-template-columns: repeat(3, 1fr);
    gap: 10px;
    margin: 10px 0 12px;
  }
  @media (max-width: 720px) {
    .metric-cards { grid-template-columns: 1fr; }
  }
  .metric-card {
    border: 1.5px solid var(--border);
    border-radius: 10px;
    padding: 10px 14px;
    background: #f8fafc;
    cursor: pointer;
    text-align: left;
    display: flex;
    flex-direction: column;
    gap: 3px;
  }
  .metric-card:hover { border-color: #93c5fd; background: #f8fbff; }
  .metric-card.active { border-color: var(--primary); background: #eff6ff; }
  .metric-label { font-size: 12px; font-weight: 700; color: #475569; }
  .metric-val { font-size: 19px; font-weight: 800; font-variant-numeric: tabular-nums; }
  .alias-chip {
    display: inline-flex;
    align-items: center;
    gap: 5px;
    padding: 3px 9px;
    border-radius: 7px;
    background: #f1f5f9;
    color: #334155;
    font-size: 12.5px;
    font-weight: 600;
  }
  .tag-chip-bar {
    display: flex;
    flex-wrap: wrap;
    align-items: center;
    gap: 6px;
    margin-top: 8px;
  }
  .tag-chip {
    display: inline-flex;
    align-items: center;
    gap: 4px;
    padding: 2px 8px;
    border-radius: 999px;
    border: 1px solid #bfdbfe;
    background: #eff6ff;
    color: #1d4ed8;
    font-size: 12px;
    font-weight: 600;
    line-height: 1.4;
    white-space: nowrap;
  }
  button.tag-chip {
    cursor: pointer;
    padding: 3px 10px;
  }
  button.tag-chip:hover {
    background: #dbeafe;
    border-color: #93c5fd;
  }
  .tag-chip.active {
    background: var(--primary);
    border-color: var(--primary);
    color: #fff;
  }
  .tag-chip .tag-x {
    border: none;
    background: transparent;
    color: inherit;
    cursor: pointer;
    font-size: 13px;
    line-height: 1;
    padding: 0 0 0 2px;
    opacity: 0.75;
  }
  .tag-chip .tag-x:hover { opacity: 1; }
  .tag-chip.extra-tag { display: none; }
  .tag-chip-bar.expanded .tag-chip.extra-tag { display: inline-flex; }
  .select-banner {
    padding: 9px 14px;
    background: #eff6ff;
    border-bottom: 1px solid #bfdbfe;
    color: #1e40af;
    font-size: 13px;
    text-align: center;
  }
  .select-banner button {
    margin-left: 8px;
    padding: 3px 10px;
    font-size: 12.5px;
    border-color: #93c5fd;
    color: #1d4ed8;
    background: #fff;
  }
  .pp-sel-bar {
    display: flex;
    justify-content: space-between;
    align-items: center;
    gap: 8px;
    flex-wrap: wrap;
    padding: 8px 12px;
    margin-top: 8px;
    border-radius: 9px;
    background: #f8fafc;
    border: 1px solid var(--border);
    font-size: 13px;
  }
  .seg-group {
    display: inline-flex;
    border: 1px solid var(--border);
    border-radius: 8px;
    overflow: hidden;
    background: #fff;
  }
  .seg-btn {
    border: none;
    border-right: 1px solid var(--border);
    border-radius: 0;
    padding: 5px 11px;
    font-size: 12.5px;
    font-weight: 600;
    background: #fff;
    color: #475569;
    cursor: pointer;
  }
  .seg-btn:last-child { border-right: none; }
  .seg-btn:hover { background: #f8fafc; }
  .seg-btn.active {
    background: var(--primary);
    color: #fff;
  }
  .year-bar {
    display: flex;
    flex-wrap: wrap;
    align-items: center;
    gap: 5px;
    margin-top: 8px;
  }
  .year-btn {
    padding: 2px 9px;
    font-size: 12px;
    font-weight: 600;
    border-radius: 999px;
    border: 1px solid var(--border);
    background: #fff;
    color: #475569;
    cursor: pointer;
  }
  .year-btn:hover { background: #f1f5f9; }
  .year-btn.active {
    background: #0f172a;
    border-color: #0f172a;
    color: #fff;
  }
  .inst-picker {
    position: relative;
    display: inline-block;
  }
  .inst-picker summary {
    list-style: none;
    cursor: pointer;
    padding: 5px 10px;
    border: 1px solid var(--border);
    border-radius: 8px;
    background: #fff;
    font-size: 13px;
    color: var(--text);
    white-space: nowrap;
  }
  .inst-picker summary::-webkit-details-marker { display: none; }
  .inst-picker-menu {
    position: absolute;
    z-index: 35;
    top: calc(100% + 4px);
    left: 0;
    min-width: 190px;
    max-height: 260px;
    overflow-y: auto;
    background: #fff;
    border: 1px solid var(--border);
    border-radius: 10px;
    padding: 8px;
    box-shadow: 0 10px 28px rgba(15, 23, 42, 0.14);
    display: flex;
    flex-direction: column;
    gap: 5px;
  }
  .inst-picker-menu label {
    display: flex;
    align-items: center;
    gap: 6px;
    font-size: 13px;
    cursor: pointer;
    padding: 2px 4px;
    border-radius: 6px;
  }
  .inst-picker-menu label:hover { background: #f8fafc; }
  .att-grid {
    display: grid;
    grid-template-columns: repeat(auto-fill, minmax(120px, 1fr));
    gap: 10px;
    margin-top: 8px;
  }
  .att-card {
    border: 1px solid var(--border);
    border-radius: 9px;
    overflow: hidden;
    background: #f8fafc;
    display: flex;
    flex-direction: column;
  }
  .att-thumb {
    height: 86px;
    display: flex;
    align-items: center;
    justify-content: center;
    background: #e2e8f0;
    cursor: pointer;
    overflow: hidden;
    font-size: 26px;
  }
  .att-thumb img {
    width: 100%;
    height: 100%;
    object-fit: cover;
  }
  .att-meta {
    padding: 6px 7px;
    font-size: 11.5px;
    display: flex;
    flex-direction: column;
    gap: 3px;
  }
  .att-name {
    white-space: nowrap;
    overflow: hidden;
    text-overflow: ellipsis;
    font-weight: 600;
    color: #1e293b;
  }
  .att-actions {
    display: flex;
    justify-content: space-between;
    align-items: center;
    font-size: 11px;
  }
  .case-extra-box {
    margin: 12px 0;
    padding: 12px 14px;
    border-radius: 11px;
    border: 1px solid #bfdbfe;
    background: #f8fbff;
  }
  .case-combined-banner {
    display: flex;
    flex-wrap: wrap;
    gap: 14px;
    align-items: center;
    padding: 10px 14px;
    border-radius: 10px;
    background: #eff6ff;
    border: 1px solid #93c5fd;
    margin-bottom: 12px;
    font-size: 13.5px;
  }
  .sub-grid-2 {
    display: grid;
    grid-template-columns: 1fr 1fr;
    gap: 12px;
    margin: 12px 0;
  }
  @media (max-width: 900px) {
    .sub-grid-2 { grid-template-columns: 1fr; }
  }
  .mini-card {
    border: 1px solid var(--border);
    border-radius: 10px;
    padding: 10px 12px;
    background: #fff;
  }
  .mini-card h4 {
    margin: 0 0 8px;
    font-size: 13.5px;
    font-weight: 800;
  }
  details.mini-card > summary {
    cursor: pointer;
    list-style: none;
    display: flex;
    justify-content: space-between;
    align-items: center;
    gap: 8px;
    font-size: 13.5px;
    font-weight: 800;
    user-select: none;
  }
  details.mini-card > summary::-webkit-details-marker { display: none; }
  details.mini-card > summary .fold-caret {
    font-size: 11.5px;
    color: var(--muted);
    font-weight: 700;
    white-space: nowrap;
  }
  details.mini-card[open] > summary { margin-bottom: 8px; }
  details.mini-card[open] > summary .fold-caret::before { content: '접기 ⌃'; }
  details.mini-card:not([open]) > summary .fold-caret::before { content: '펼치기 ⌄'; }
  .mini-row {
    display: flex;
    justify-content: space-between;
    align-items: center;
    padding: 5px 4px;
    border-bottom: 1px solid #f1f5f9;
    font-size: 12.5px;
    gap: 8px;
  }
  .mini-row:last-child { border-bottom: none; }
  .mini-row.clickable { cursor: pointer; border-radius: 6px; }
  .mini-row.clickable:hover { background: #f8fafc; }
  .mini-row.active { background: #eff6ff; font-weight: 700; }

  /* Modals */
  .modal-backdrop {
    display: none;
    position: fixed;
    inset: 0;
    background: rgba(15, 23, 42, 0.45);
    z-index: 60;
    align-items: center;
    justify-content: center;
    padding: 20px;
  }
  .modal-backdrop.open { display: flex; }
  .modal-box {
    background: #fff;
    border-radius: 14px;
    max-width: 680px;
    width: 100%;
    max-height: 88vh;
    overflow-y: auto;
    padding: 20px 22px;
    box-shadow: 0 20px 44px rgba(15, 23, 42, 0.25);
  }
  .modal-head {
    display: flex;
    align-items: center;
    justify-content: space-between;
    padding-bottom: 11px;
    border-bottom: 1px solid var(--border);
    margin-bottom: 14px;
  }
  .modal-head h3 { margin: 0; font-size: 17px; font-weight: 800; }
  .kv { display: grid; grid-template-columns: 110px 1fr; gap: 6px 10px; font-size: 13.5px; }
  .kv .k { color: var(--muted); }
  .ctx-row {
    display: flex;
    justify-content: space-between;
    gap: 10px;
    padding: 7px 10px;
    border-radius: 7px;
    border: 1px solid #f1f5f9;
    font-size: 13px;
    cursor: pointer;
    margin-bottom: 4px;
  }
  .ctx-row:hover { background: #f8fafc; }
  .ctx-row.cur { background: #eff6ff; border-color: #93c5fd; font-weight: 700; }
  .res-item { padding: 9px 11px; border-radius: 8px; font-size: 13px; border: 1px solid var(--border); margin-top: 6px; }
  .res-ok { border-color: #86efac; background: #f0fdf4; color: #166534; }
  .res-dup { border-color: #cbd5e1; background: #f8fafc; }
  .res-err { border-color: #fca5a5; background: #fef2f2; color: #991b1b; }
  .star-btn { border: none; background: transparent; padding: 2px 6px; font-size: 18px; color: #cbd5e1; cursor: pointer; }
  .star-btn.on { color: #f59e0b; }
  .toast {
    position: fixed;
    bottom: 24px;
    left: 50%;
    transform: translateX(-50%);
    background: #0f2744;
    color: #fff;
    padding: 10px 18px;
    border-radius: 999px;
    font-size: 13.5px;
    font-weight: 600;
    z-index: 80;
    box-shadow: 0 6px 20px rgba(0,0,0,0.25);
  }

  /* Public v2.0 Onboarding & Topbar Actions */
  .nav-action {
    display: inline-flex;
    align-items: center;
    gap: 6px;
    background: transparent;
    border: none;
    color: #e2e8f0;
    font-size: 13.5px;
    font-weight: 500;
    cursor: pointer;
    padding: 6px 10px;
    border-radius: 7px;
  }
  .nav-action:hover { background: rgba(255,255,255,0.1); color: #fff; }
  .nav-divider { width: 1px; height: 16px; background: rgba(255,255,255,0.22); }
  .trust-pill {
    display: inline-flex;
    align-items: center;
    gap: 7px;
    background: #fff;
    border: 1px solid #cbd5e1;
    border-radius: 999px;
    padding: 7px 14px;
    font-size: 13px;
    font-weight: 600;
    color: #1e3a5f;
    box-shadow: 0 1px 2px rgba(0,0,0,0.03);
  }
  .stepper {
    display: flex;
    align-items: center;
    justify-content: center;
    gap: 14px;
    margin: 4px 0 22px;
    flex-wrap: wrap;
  }
  .step-item { display: inline-flex; align-items: center; gap: 9px; font-size: 14.5px; font-weight: 600; color: #64748b; }
  .step-item.active { color: var(--primary); font-weight: 700; }
  .step-item.done { color: #1e293b; }
  .step-circle {
    width: 28px; height: 28px; border-radius: 999px; border: 1.5px solid #94a3b8;
    display: inline-flex; align-items: center; justify-content: center; font-size: 13px; font-weight: 700;
    background: #fff; color: #475569;
  }
  .step-item.active .step-circle, .step-item.done .step-circle { background: var(--primary); border-color: var(--primary); color: #fff; }
  .step-line { width: 88px; height: 2px; background: #cbd5e1; border-radius: 2px; }
  .step-line.done { background: #93c5fd; }
  .two-col { display: grid; grid-template-columns: 1fr 1fr; gap: 20px; align-items: stretch; }
  @media (max-width: 860px) { .two-col { grid-template-columns: 1fr; } }
  .card-title { display: flex; align-items: center; gap: 10px; font-size: 17px; font-weight: 800; margin: 0 0 4px; }
  .card-desc { color: var(--muted); font-size: 13.5px; margin: 0 0 14px; }
  .bank-list { display: flex; flex-direction: column; }
  .bank-row {
    display: flex; align-items: center; justify-content: space-between;
    padding: 12px 10px; border-bottom: 1px solid #f1f5f9; cursor: pointer; border-radius: 8px; transition: background 0.12s;
  }
  .bank-row:last-child { border-bottom: none; }
  .bank-row:hover { background: #f8fafc; }
  .bank-row-left { display: flex; align-items: center; gap: 12px; font-size: 15px; font-weight: 700; }
  .bank-name-col { display: flex; flex-direction: column; gap: 2px; }
  .bank-status { font-size: 12px; font-weight: 600; line-height: 1.25; }
  .bank-status.ok { color: #0f766e; }
  .bank-status.none { color: #94a3b8; font-weight: 500; }
  .bank-action { color: var(--primary); font-size: 13.5px; font-weight: 600; }
  .below-hint { margin-top: 12px; display: flex; align-items: center; gap: 8px; color: #475569; font-size: 13px; }
  .below-hint a { color: var(--primary); text-decoration: none; font-weight: 600; }
  .below-hint a:hover { text-decoration: underline; }
  .dropzone {
    border: 2px dashed #93c5fd; background: #f8fbff; border-radius: 12px; padding: 38px 20px; text-align: center;
    display: flex; flex-direction: column; align-items: center; justify-content: center; gap: 12px; min-height: 240px;
    transition: background 0.15s, border-color 0.15s;
  }
  .dropzone.dragover { background: #dbeafe; border-color: var(--primary); }
  .dropzone-title { font-size: 15.5px; font-weight: 700; color: var(--text); margin: 0; }
  .dropzone-sub { font-size: 13px; color: var(--muted); margin: 0; }
  .btn-lg { padding: 11px 22px; font-size: 14.5px; border-radius: 10px; }
  .pw-hint-box {
    margin-top: 14px; display: flex; align-items: flex-start; gap: 10px;
    padding: 12px 14px; background: #f8fafc; border: 1px solid var(--border); border-radius: 10px; font-size: 13px;
  }
  .pw-hint-box strong { display: block; font-size: 13.5px; color: var(--text); }
  .pw-hint-box span { color: var(--muted); }
  .back-link { display: inline-flex; align-items: center; gap: 6px; color: var(--primary); font-size: 14px; font-weight: 700; cursor: pointer; background: none; border: none; padding: 4px 0; margin-bottom: 14px; }
  .back-link:hover { text-decoration: underline; background: none; }
  .guide-steps { list-style: none; padding: 0; margin: 14px 0 0; display: flex; flex-direction: column; gap: 14px; }
  .guide-steps li { display: flex; align-items: flex-start; gap: 12px; font-size: 14.5px; font-weight: 600; color: #1e293b; }
  .guide-num {
    width: 25px; height: 25px; border-radius: 999px; background: var(--primary); color: #fff;
    font-size: 12.5px; font-weight: 700; display: inline-flex; align-items: center; justify-content: center; flex-shrink: 0; margin-top: 1px;
  }
  .format-pill { margin-top: 16px; padding: 10px 14px; border-radius: 9px; background: #eff6ff; color: #1e3a8a; font-size: 13px; font-weight: 600; }
  .guide-cta {
    margin-top: 18px; background: #e6effc; border: 1px solid #bfdbfe; border-radius: 12px;
    padding: 16px 22px; display: flex; align-items: center; justify-content: space-between; gap: 14px; flex-wrap: wrap;
  }
  .staged-head { display: flex; align-items: center; justify-content: space-between; padding-bottom: 12px; border-bottom: 1px solid var(--border); margin-bottom: 12px; }
  .staged-list { display: flex; flex-direction: column; gap: 10px; }
  .staged-item {
    display: flex; align-items: center; justify-content: space-between; gap: 12px;
    padding: 11px 14px; border: 1px solid var(--border); border-radius: 10px; background: #fbfdff; flex-wrap: wrap;
  }
  .staged-info { display: flex; align-items: center; gap: 10px; flex-wrap: wrap; }
  .staged-name { font-size: 14.5px; font-weight: 700; }
  .pill-lock { display: inline-flex; align-items: center; gap: 4px; padding: 3px 10px; border-radius: 999px; font-size: 12px; font-weight: 700; background: var(--warn-bg); color: var(--warn-text); }
  .pill-open { display: inline-flex; align-items: center; gap: 4px; padding: 3px 10px; border-radius: 999px; font-size: 12px; font-weight: 700; background: var(--ok-bg); color: var(--ok-text); }
  .pw-section { margin-top: 18px; padding-top: 16px; border-top: 1px solid var(--border); }
  .pw-input-wrap { position: relative; max-width: 420px; margin-top: 8px; }
  .pw-input-wrap input { width: 100%; padding: 10px 42px 10px 12px; border: 1.5px solid #94a3b8; border-radius: 9px; font-size: 14.5px; }
  .pw-eye { position: absolute; right: 6px; top: 50%; transform: translateY(-50%); border: none; background: transparent; padding: 6px; color: #64748b; }
  .step2-actions { margin-top: 20px; display: flex; align-items: center; justify-content: space-between; gap: 12px; flex-wrap: wrap; }
  .import-results { margin-top: 16px; display: flex; flex-direction: column; gap: 8px; }
  .footer-bar {
    padding: 0 24px 26px; font-size: 12.5px; color: var(--muted);
    display: flex; justify-content: space-between; flex-wrap: wrap; gap: 8px;
  }

</style>
</head>
<body>

<header class="topbar">
  <div class="topbar-left">
    <a class="brand" href="/">
      <svg width="21" height="21" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round" stroke-linejoin="round"><path d="M4 7h12l-3-3"/><path d="M20 17H8l3 3"/><rect x="3" y="3" width="18" height="18" rx="4" stroke-opacity="0.35"/></svg>
      거래추적기
    </a>
    <nav class="nav-tabs">
      <button type="button" class="nav-tab {% if active_tab == 'search' %}active{% endif %}" id="nav-search" onclick="switchTab('search')">거래 검색</button>
      <button type="button" class="nav-tab {% if active_tab == 'transfers' %}active{% endif %}" id="nav-transfers" onclick="switchTab('transfers')">
        내부이체 <span class="nav-badge" id="navTransferBadge">{{ transfer_pending_count }}</span>
      </button>
      <button type="button" class="nav-tab {% if active_tab in ('analysis', 'people') %}active{% endif %}" id="nav-people" onclick="switchTab('analysis')">거래 분석</button>
      <button type="button" class="nav-tab {% if active_tab == 'files' %}active{% endif %}" id="nav-files" onclick="switchTab('files')">파일 관리</button>
    </nav>
  </div>
  <div class="topbar-right">
    <span style="color:#cbd5e1; font-size:12.5px; margin-right:6px;">원본 {{ opts.bank_count }}건 · 파일 {{ opts.source_files|length }}개</span>
    <button type="button" class="nav-action" onclick="openModal('guideModal')">
      <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="12" cy="12" r="10"/><path d="M9.09 9a3 3 0 0 1 5.83 1c0 2-3 3-3 3"/><line x1="12" y1="17" x2="12.01" y2="17"/></svg>
      사용 가이드
    </button>
    {% if shutdown_enabled %}
    <span class="nav-divider"></span>
    <button type="button" class="nav-action" onclick="shutdownApp()">
      <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M18.36 6.64a9 9 0 1 1-12.73 0"/><line x1="12" y1="2" x2="12" y2="12"/></svg>
      종료
    </button>
    {% endif %}
  </div>
</header>

<main class="container">

  <!-- ==================== TAB 1: 거래 검색 ==================== -->
  <section id="tab-search" class="{% if active_tab != 'search' %}hidden{% endif %}">
    <div class="page-head">
      <div>
        <h1>거래 검색</h1>
        <p class="page-sub">이름·금액·기간·적요·메모로 모든 금융거래 원본을 한 번에 검색합니다. 거래 줄을 클릭하면 상세·메모·인물 연결 창이 열립니다.</p>
      </div>
      <div class="head-filters">
        <button type="button" id="tagAddSelectedBtn" onclick="openBulkTagModal('search', 'add')" disabled># 태그 추가</button>
        <button type="button" id="tagRemoveSelectedBtn" onclick="openBulkTagModal('search', 'remove')" disabled># 태그 삭제</button>
        <button type="button" id="markInternalSelectedBtn" onclick="markSelectedAsInternal()" disabled>⇄ 선택 행 내 계좌 이동 (0건)</button>
        <button type="button" onclick="exportExcel(false)" {% if result.total_count == 0 %}disabled{% endif %}>↓ 검색 결과 엑셀</button>
        <button type="button" id="exportSelectedBtn" onclick="exportExcel(true)" disabled>↓ 선택 행 엑셀 (0건)</button>
      </div>
    </div>

    <div class="card">
      <form id="searchForm" method="get" action="/">
        <input type="hidden" name="tab" value="search" />
        <div class="search-top">
          <input type="text" name="q" value="{{ params.q }}" placeholder="예: #이사 #계약금 / 홍길동, 김민수 (OR) / #이사 -이자 (제외)" />
          <button type="submit" class="btn-primary" style="min-width:90px;">검색</button>
          <button type="button" onclick="window.location.href='/?tab=search'">초기화</button>
        </div>
        {% if opts.years %}
        <div class="year-bar">
          <span class="muted" style="font-size:12px; margin-right:2px;">연도</span>
          <button type="button" class="year-btn {% if not params.date_from and not params.date_to %}active{% endif %}" onclick="setSearchYear('')">전체</button>
          {% for yr in opts.years %}
          <button type="button" class="year-btn {% if params.date_from == yr ~ '-01-01' and params.date_to == yr ~ '-12-31' %}active{% endif %}" onclick="setSearchYear('{{ yr }}')">{{ yr }}</button>
          {% endfor %}
        </div>
        {% endif %}
        {% if all_tags %}
        <div class="tag-chip-bar" id="searchTagBar">
          {% for tg in all_tags %}
          <button type="button" class="tag-chip {% if tg.name in active_tags %}active{% endif %} {% if loop.index > 8 %}extra-tag{% endif %}" onclick='toggleSearchTag({{ tg.name|tojson }})'>
            #{{ tg.name }} <span style="opacity:0.7; font-size:11px;">{{ tg.tx_count }}</span>
          </button>
          {% endfor %}
          {% if all_tags|length > 8 %}
          <button type="button" class="btn-sm" id="toggleMoreTagsBtn" onclick="toggleMoreTags()">더보기 ⌄</button>
          {% endif %}
        </div>
        {% endif %}
        <div class="filters">
          <input type="hidden" name="direction" id="searchDirInput" value="{{ params.direction }}" />
          <div class="seg-group" aria-label="입출금 필터">
            <button type="button" class="seg-btn {% if not params.direction %}active{% endif %}" onclick="setSearchDirection('')">전체</button>
            <button type="button" class="seg-btn {% if params.direction == 'in' %}active{% endif %}" onclick="setSearchDirection('in')">입금만</button>
            <button type="button" class="seg-btn {% if params.direction == 'out' %}active{% endif %}" onclick="setSearchDirection('out')">출금만</button>
          </div>
          <label>기간 <input type="date" name="date_from" id="searchDateFrom" min="1900-01-01" max="9999-12-31" value="{{ params.date_from }}" /> ~ <input type="date" name="date_to" id="searchDateTo" min="1900-01-01" max="9999-12-31" value="{{ params.date_to }}" /></label>
          <label>금액 <input type="text" name="amount_min" value="{{ params.amount_min }}" placeholder="최소 (예: 500만)" style="width:110px;" /> ~ <input type="text" name="amount_max" value="{{ params.amount_max }}" placeholder="최대" style="width:105px;" /></label>
          <details class="inst-picker">
            <summary>기관{% if params.institutions %} ({{ params.institutions|length }}개 선택){% else %} 전체{% endif %} ⌄</summary>
            <div class="inst-picker-menu">
              {% for inst in opts.institutions %}
              <label>
                <input type="checkbox" name="institutions" value="{{ inst }}" {% if inst in params.institutions %}checked{% endif %} onchange="document.getElementById('searchForm').submit()" />
                {{ inst }}
              </label>
              {% endfor %}
            </div>
          </details>
          <label>계좌
            <select name="account_id" onchange="document.getElementById('searchForm').submit()">
              <option value="">전체</option>
              {% for acc in opts.accounts %}
              <option value="{{ acc.id }}" {% if params.account_id == (acc.id|string) %}selected{% endif %}>
                {{ acc.institution }} · {{ acc.alias or acc.account_display }} ({{ acc.tx_count }}건)
              </option>
              {% endfor %}
            </select>
          </label>
          <label>통화
            <select name="currency" onchange="document.getElementById('searchForm').submit()">
              <option value="">전체</option>
              {% for cur in opts.currencies %}
              <option value="{{ cur }}" {% if params.currency == cur %}selected{% endif %}>{{ cur }}</option>
              {% endfor %}
            </select>
          </label>
          <select name="tag_filter" onchange="document.getElementById('searchForm').submit()" title="태그 유무 필터">
            <option value="" {% if not params.tag_filter %}selected{% endif %}>태그: 전체</option>
            <option value="untagged" {% if params.tag_filter == 'untagged' %}selected{% endif %}>태그 없는 거래만</option>
            <option value="tagged" {% if params.tag_filter == 'tagged' %}selected{% endif %}>태그 있는 거래만</option>
          </select>
          <select name="attachment_filter" onchange="document.getElementById('searchForm').submit()" title="증빙 첨부 필터">
            <option value="" {% if not params.attachment_filter %}selected{% endif %}>증빙: 전체</option>
            <option value="with_attachment" {% if params.attachment_filter == 'with_attachment' %}selected{% endif %}>증빙 있음</option>
            <option value="without_attachment" {% if params.attachment_filter == 'without_attachment' %}selected{% endif %}>증빙 없음</option>
          </select>
          <select name="sort" onchange="document.getElementById('searchForm').submit()" title="정렬 순서">
            <option value="date_desc" {% if params.sort == 'date_desc' %}selected{% endif %}>정렬: 최신순</option>
            <option value="date_asc" {% if params.sort == 'date_asc' %}selected{% endif %}>정렬: 오래된순</option>
            <option value="amount_desc" {% if params.sort == 'amount_desc' %}selected{% endif %}>정렬: 금액 큰순</option>
            <option value="amount_asc" {% if params.sort == 'amount_asc' %}selected{% endif %}>정렬: 금액 작은순</option>
          </select>
          <label class="toggle-pill {% if params.memo_filter == 'with_memo' %}active{% endif %}">
            <input type="checkbox" name="memo_filter" value="with_memo" {% if params.memo_filter == 'with_memo' %}checked{% endif %} onchange="document.getElementById('searchForm').submit()" />
            메모 있음만
          </label>
          <label class="toggle-pill {% if params.exclude_internal_transfers %}active{% endif %}">
            <input type="checkbox" name="exclude_internal_transfers" value="1" {% if params.exclude_internal_transfers %}checked{% endif %} onchange="document.getElementById('searchForm').submit()" />
            내 계좌 이동 제외
          </label>
          <label class="toggle-pill {% if params.include_banksalad %}active{% endif %}">
            <input type="checkbox" name="include_banksalad" value="1" {% if params.include_banksalad %}checked{% endif %} onchange="document.getElementById('searchForm').submit()" />
            뱅크샐러드 포함
          </label>
        </div>
      </form>
    </div>

    <div class="summary-bar">
      <div class="summary-cards">
        <div class="sum-card">
          <div class="sum-title">
            <span class="pill pill-blue">은행 원본</span> 검색 결과 {{ result.total_count }}건 · 통화별 합계
            {% if params.exclude_internal_transfers %}<span class="pill pill-ok">확정 내부이체 제외됨</span>{% endif %}
          </div>
          {% if result.summary.bank_original %}
            {% for b in result.summary.bank_original %}
            <div class="sum-line">
              <strong>{{ b.currency }}</strong>
              <span>{{ b.count }}건</span>
              <span class="amt-in">입금 +{{ b.in_formatted }}</span>
              <span class="amt-out">출금 -{{ b.out_formatted }}</span>
              <span>순액 <strong>{{ b.net_formatted }}</strong></span>
            </div>
            {% endfor %}
          {% else %}
            <div class="muted">해당 조건의 은행 원본 거래가 없습니다.</div>
          {% endif %}
        </div>

        {% if params.include_banksalad or result.summary.aggregator %}
        <div class="sum-card agg">
          <div class="sum-title"><span class="pill pill-gray">뱅크샐러드</span> 보조 합계 (원본과 분리)</div>
          {% if result.summary.aggregator %}
            {% for b in result.summary.aggregator %}
            <div class="sum-line">
              <strong>{{ b.currency }}</strong>
              <span>{{ b.count }}건</span>
              <span class="amt-in">+{{ b.in_formatted }}</span>
              <span class="amt-out">-{{ b.out_formatted }}</span>
            </div>
            {% endfor %}
          {% else %}
            <div class="muted">0건</div>
          {% endif %}
        </div>
        {% endif %}

        <div class="sum-card sel" id="selectedSumCard">
          <div class="sum-title">선택 행 합계 (<span id="selectedCount">0</span>건)</div>
          <div id="selectedSumLines" class="muted">거래를 체크하면 합계가 자동 계산됩니다.</div>
        </div>
      </div>
    </div>

    <div class="card" style="padding:0; overflow:hidden;">
      {% if result['items'] %}
      {% if result.truncated %}
      <div id="selectAllMatchedBanner" class="select-banner hidden">
        <span id="selectAllMatchedText">현재 화면의 {{ result['items']|length }}건이 선택되었습니다.</span>
        <button type="button" id="selectAllMatchedBtn" onclick="enableSelectAllMatched()">검색 결과 전체 {{ result.total_count }}건 모두 선택</button>
      </div>
      {% endif %}
      <div class="table-wrap">
        <table>
          <thead>
            <tr>
              <th style="width:40px; text-align:center;"><input type="checkbox" id="searchSelectAll" onclick="toggleSelectAll(this)" /></th>
              <th>거래일시</th>
              <th>기관 / 계좌</th>
              <th>적요 / 내용</th>
              <th class="num-col">금액</th>
              <th class="num-col">잔액</th>
              <th>메모</th>
            </tr>
          </thead>
          <tbody>
            {% for tx in result['items'] %}
            {% set binfo = bank_badge_map.get(tx.institution, {'badge': tx.institution[:2], 'bg': '#64748b', 'fg': '#fff'}) %}
            <tr class="clickable" onclick="openTxModal({{ tx.id }}, event)">
              <td style="text-align:center;" onclick="event.stopPropagation()">
                <input type="checkbox" class="tx-check"
                  data-id="{{ tx.id }}"
                  data-tier="{{ tx.source_tier }}"
                  data-currency="{{ tx.currency }}"
                  data-scale="{{ tx.currency_scale }}"
                  data-signed="{{ tx.signed_amount_minor }}"
                  onchange="updateSelectedSummary()" />
              </td>
              <td style="white-space:nowrap;">
                {{ tx.tx_date }}
                {% if tx.time_reliable and tx.tx_time != '00:00:00' %}
                <div class="acct-sub">{{ tx.tx_time }}</div>
                {% endif %}
              </td>
              <td>
                <span class="bank-cell">
                  <span class="bank-badge sm" style="background:{{ binfo.bg }};color:{{ binfo.fg }};">{{ binfo.badge }}</span>
                  <span>{{ tx.institution }}</span>
                </span>
                <div class="acct-sub">{{ tx.account_display }}</div>
              </td>
              <td>
                <div style="font-weight:600;">{{ tx.raw_description or tx.raw_type }}</div>
                <div class="acct-sub">
                  {{ tx.raw_type }}{% if tx.source_tier != 'bank_original' %} · 뱅크샐러드{% endif %}
                  {% if tx.id in confirmed_transfer_ids %}<span class="pill pill-ok" style="margin-left:4px;">내부이체</span>{% endif %}
                </div>
              </td>
              <td class="num-col {% if tx.direction == 'in' %}amt-in{% elif tx.direction == 'out' %}amt-out{% endif %}">
                {{ tx.amount_formatted }} <span class="acct-sub">{{ tx.currency }}</span>
              </td>
              <td class="num-col">
                {% if tx.balance_formatted %}{{ tx.balance_formatted }}{% else %}<span class="muted">-</span>{% endif %}
              </td>
              <td id="memo-cell-{{ tx.id }}">
                <span class="tx-tags-inline" id="tags-cell-{{ tx.id }}">
                  {% for tg in tx.tags %}<span class="tag-chip">#{{ tg }}</span> {% endfor %}
                </span>
                <span id="att-badge-{{ tx.id }}">{% if tx.attachment_count %}<span class="pill pill-gray" title="증빙 {{ tx.attachment_count }}건">📎 {{ tx.attachment_count }}</span> {% endif %}</span>
                <span id="memo-text-{{ tx.id }}">{{ tx.user_memo or tx.source_memo }}</span>
              </td>
            </tr>
            {% endfor %}
          </tbody>
        </table>
      </div>
      {% if result.truncated %}
      <div class="muted" style="padding:10px 14px; border-top:1px solid #f1f5f9;">
        화면에 최신 {{ result.limit }}건만 표시했습니다. 전체 {{ result.total_count }}건은 엑셀로 내려받을 수 있습니다.
      </div>
      {% endif %}
      {% else %}
      <div class="muted" style="padding:40px; text-align:center;">조건에 일치하는 거래내역이 없습니다.</div>
      {% endif %}
    </div>
  </section>

  <!-- ==================== TAB 2: 내부이체 ==================== -->
  <section id="tab-transfers" class="{% if active_tab != 'transfers' %}hidden{% endif %}">
    <div class="page-head">
      <div>
        <h1>내부이체</h1>
        <p class="page-sub">내 계좌끼리 옮긴 돈을 확인해 두면 거래 검색과 인물 합계에서 제외할 수 있어요. 자동 확정하지 않습니다.</p>
      </div>
      <div class="head-filters">
        <input type="date" id="trDateFrom" min="1900-01-01" max="9999-12-31" onchange="loadTransfers()" />
        <span class="muted">~</span>
        <input type="date" id="trDateTo" min="1900-01-01" max="9999-12-31" onchange="loadTransfers()" />
        <select id="trAccountId" onchange="loadTransfers()">
          <option value="">모든 계좌</option>
          {% for acc in opts.accounts %}
            {% if acc.source_tier == 'bank_original' %}
            <option value="{{ acc.id }}">{{ acc.institution }} · {{ acc.alias or acc.account_display }}</option>
            {% endif %}
          {% endfor %}
        </select>
      </div>
    </div>

    <div class="card">
      <div class="subtabs">
        <button type="button" class="subtab active" id="trSub-recommended" onclick="switchTransferSubtab('recommended')">
          추천 후보 <span class="subtab-count" id="trCountRec">0</span>
        </button>
        <button type="button" class="subtab" id="trSub-compare" onclick="switchTransferSubtab('compare')">
          비교 필요 <span class="subtab-count" id="trCountCmp">0</span>
        </button>
        <button type="button" class="subtab" id="trSub-single" onclick="switchTransferSubtab('single')">
          계좌 내 이동 <span class="subtab-count" id="trCountSingle">0</span>
        </button>
        <button type="button" class="subtab" id="trSub-history" onclick="switchTransferSubtab('history')">
          처리 내역 <span class="subtab-count" id="trCountHist">0</span>
        </button>
      </div>

      <!-- 추천 후보 (일괄 확인) -->
      <div id="trView-recommended">
        <div class="muted" style="margin-bottom:10px;">
          ⓘ 출금과 입금 양쪽에서 후보가 하나씩인 거래예요. 맞는 항목만 선택하세요. (기본 미선택 · 원화 차액 최대 5,000원까지 제안, 차액은 수수료로 단정하지 않고 그대로 표시)
        </div>
        <div class="table-wrap">
          <table>
            <thead>
              <tr>
                <th style="width:40px; text-align:center;"><input type="checkbox" id="trSelectAll" onclick="toggleTrSelectAll(this)" /></th>
                <th>거래일</th>
                <th>출금 계좌</th>
                <th style="width:32px;"></th>
                <th>입금 계좌</th>
                <th class="num-col">이체 금액</th>
                <th>시간 차이</th>
                <th style="width:44px;"></th>
              </tr>
            </thead>
            <tbody id="trRecBody"></tbody>
          </table>
        </div>
        <div class="action-bar">
          <div style="display:flex; align-items:center; gap:12px;">
            <strong style="color:var(--primary);"><span id="trSelCount">0</span>건 선택</strong>
            <span class="muted">합계</span>
            <strong id="trSelSum" style="font-size:17px; font-variant-numeric:tabular-nums;">0원</strong>
          </div>
          <div style="display:flex; gap:8px;">
            <button type="button" id="trRejectBtn" onclick="submitTrBulk('reject')" disabled>✕ 내 계좌 이체 아님</button>
            <button type="button" class="btn-primary" id="trConfirmBtn" onclick="submitTrBulk('confirm')" disabled>✓ 0건 내부이체로 확인</button>
          </div>
        </div>
      </div>

      <!-- 비교 필요 (후보 A/B/C...) -->
      <div id="trView-compare" class="hidden">
        <div id="trCmpBody"></div>
      </div>

      <!-- 계좌 내 이동 (단독 지정: 세이프박스, 플러스박스, 저금통 등) -->
      <div id="trView-single" class="hidden">
        <div class="muted" style="margin-bottom:10px;">
          ⓘ 같은 은행 안의 세이프박스·플러스박스·저금통처럼 상대 계좌 파일이 따로 없는 내 계좌 이동입니다. 이자 거래는 자동으로 제외됩니다. 원하는 항목만 선택해 확인하세요.
        </div>
        <div id="trSingleGroups" style="display:flex; flex-wrap:wrap; gap:8px; margin-bottom:12px;"></div>
        <div class="table-wrap">
          <table>
            <thead>
              <tr>
                <th style="width:40px; text-align:center;"><input type="checkbox" id="trSingleSelectAll" onclick="toggleTrSingleSelectAll(this)" /></th>
                <th>거래일</th>
                <th>기관 / 계좌</th>
                <th>구분</th>
                <th>항목</th>
                <th>통장 표시</th>
                <th class="num-col">금액</th>
                <th style="width:44px;"></th>
              </tr>
            </thead>
            <tbody id="trSingleBody"></tbody>
          </table>
        </div>
        <div class="action-bar">
          <div style="display:flex; align-items:center; gap:12px;">
            <strong style="color:var(--primary);"><span id="trSingleSelCount">0</span>건 선택</strong>
            <span class="muted">합계</span>
            <strong id="trSingleSelSum" style="font-size:17px; font-variant-numeric:tabular-nums;">0원</strong>
          </div>
          <div style="display:flex; gap:8px;">
            <button type="button" id="trSingleRejectBtn" onclick="submitTrSingleBulk('reject')" disabled>✕ 이체 아님</button>
            <button type="button" class="btn-primary" id="trSingleConfirmBtn" onclick="submitTrSingleBulk('confirm')" disabled>✓ 0건 내부이체로 확인</button>
          </div>
        </div>
      </div>

      <!-- 처리 내역 (취소 가능) -->
      <div id="trView-history" class="hidden">
        <div class="muted" style="margin-bottom:10px;">
          확인하거나 거절한 내역을 언제든 취소할 수 있어요. 취소 즉시 후보와 검색·인물 합계가 다시 계산됩니다.
        </div>
        <div class="table-wrap">
          <table>
            <thead>
              <tr>
                <th>상태</th>
                <th>거래일</th>
                <th>출금 계좌</th>
                <th></th>
                <th>입금 계좌</th>
                <th class="num-col">금액</th>
                <th>시간 차이</th>
                <th style="width:90px;">취소</th>
              </tr>
            </thead>
            <tbody id="trHistBody"></tbody>
          </table>
        </div>
      </div>
    </div>
  </section>

  <!-- ==================== TAB 3: 거래 분석 (사건별 / 인물별) ==================== -->
  <section id="tab-people" class="{% if active_tab not in ('analysis', 'people') %}hidden{% endif %}">
    <div class="page-head">
      <div>
        <h1>거래 분석</h1>
        <p class="page-sub">부동산·사건(태그)별 또는 인물별로 전체 자금 흐름, 소계, 증빙 자료를 한눈에 모아 봅니다.</p>
      </div>
      <div class="head-filters">
        <div class="seg-group" aria-label="분석 입출금 필터">
          <button type="button" class="seg-btn active" id="anDirBtn-" onclick="setAnalysisDirection('')">전체</button>
          <button type="button" class="seg-btn" id="anDirBtn-in" onclick="setAnalysisDirection('in')">입금만</button>
          <button type="button" class="seg-btn" id="anDirBtn-out" onclick="setAnalysisDirection('out')">출금만</button>
        </div>
        <input type="date" id="ppDateFrom" min="1900-01-01" max="9999-12-31" onchange="reloadAnalysis()" />
        <span class="muted">~</span>
        <input type="date" id="ppDateTo" min="1900-01-01" max="9999-12-31" onchange="reloadAnalysis()" />
        <select id="ppAccountId" onchange="reloadAnalysis()">
          <option value="">모든 계좌</option>
          {% for acc in opts.accounts %}
            {% if acc.source_tier == 'bank_original' %}
            <option value="{{ acc.id }}">{{ acc.institution }} · {{ acc.alias or acc.account_display }}</option>
            {% endif %}
          {% endfor %}
        </select>
        <select id="ppCurrency" onchange="onPeopleCurrencyChange()">
          <option value="KRW" selected>원화 KRW</option>
          <option value="USD">달러 USD</option>
        </select>
      </div>
    </div>

    <div class="subtabs" style="margin-bottom:14px;">
      <button type="button" class="subtab {% if active_tab != 'people' %}active{% endif %}" id="anSub-cases" onclick="switchAnalysisSubtab('cases')">
        사건(태그) 분석 <span class="subtab-count" id="caseTotalBadge">0</span>
      </button>
      <button type="button" class="subtab {% if active_tab == 'people' %}active{% endif %}" id="anSub-people" onclick="switchAnalysisSubtab('people')">
        인물 분석
      </button>
    </div>

    <!-- 사건(태그) 분석 -->
    <div id="anView-cases" class="{% if active_tab == 'people' %}hidden{% endif %}">
      <div class="people-grid">
        <div class="card">
          <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:10px;">
            <strong style="font-size:15.5px;">사건(태그) 목록 <span class="pill pill-gray" id="caseTotalCount">0</span></strong>
          </div>
          <input type="text" id="caseSearch" style="width:100%; margin-bottom:8px;" placeholder="태그 이름 검색 (예: 이사, 전세, 인테리어)" oninput="debounceLoadCases()" />
          <label style="display:inline-flex; align-items:center; gap:5px; font-size:12.5px; color:var(--muted); cursor:pointer; margin-bottom:6px;">
            <input type="checkbox" id="caseExcludeTransfers" checked onchange="loadCases()" />
            확정 내부이체 제외
          </label>
          <div class="people-list" id="caseList"></div>
        </div>
        <div class="card" id="caseDetailCard">
          <div class="muted" style="padding:50px 20px; text-align:center;">
            왼쪽에서 사건 태그(예: #이사, #전세, #인테리어)를 선택해 주세요.
          </div>
        </div>
      </div>
    </div>

    <!-- 인물 분석 -->
    <div id="anView-people" class="{% if active_tab != 'people' %}hidden{% endif %}">
      <div style="margin-bottom:10px; display:flex; justify-content:flex-end;">
        <select id="ppTagFilter" onchange="loadPeople()">
          <option value="">모든 태그</option>
          {% for tg in all_tags %}
          <option value="{{ tg.name }}">#{{ tg.name }} ({{ tg.tx_count }}건)</option>
          {% endfor %}
        </select>
      </div>
      <div class="people-grid">
        <!-- 좌측 인물 목록 -->
        <div class="card">
          <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:10px;">
            <strong style="font-size:15.5px;">인물 목록 <span class="pill pill-gray" id="ppTotalCount">0</span></strong>
            <button type="button" class="btn-sm" onclick="openAddPersonModal()">+ 추가</button>
          </div>
          <input type="text" id="ppSearch" style="width:100%; margin-bottom:8px;" placeholder="이름·거래처 또는 별칭 검색" oninput="debounceLoadPeople()" />
          <select id="ppMinVol" style="width:100%;" onchange="loadPeople()">
            <option value="0">전체 금액</option>
            <option value="1000000">누적 100만 원 이상</option>
            <option value="5000000" selected>누적 500만 원 이상</option>
            <option value="10000000">누적 1,000만 원 이상</option>
            <option value="50000000">누적 5,000만 원 이상</option>
            <option value="100000000">누적 1억 원 이상</option>
          </select>
          <div id="ppUsdNotice" class="muted hidden" style="margin-top:6px;">
            달러 선택 시 원화 금액 필터가 자동 해제됩니다.
          </div>
          <div class="people-list" id="ppList"></div>
          <div style="margin-top:10px; padding-top:10px; border-top:1px solid #f1f5f9; display:flex; justify-content:space-between; align-items:center; font-size:12.5px;">
            <label style="display:inline-flex; align-items:center; gap:5px; cursor:pointer; color:var(--muted);">
              <input type="checkbox" id="ppShowHidden" onchange="loadPeople()" />
              숨긴 인물 보기 (<span id="ppHiddenCount">0</span>)
            </label>
            <span class="muted">누적 거래액순</span>
          </div>
        </div>

        <!-- 우측 인물 상세 & 근거 거래 -->
        <div class="card" id="ppDetailCard">
          <div class="muted" style="padding:50px 20px; text-align:center;">
            왼쪽에서 인물을 선택해 주세요.
          </div>
        </div>
      </div>
    </div>
  </section>

  <!-- ==================== TAB 4: 파일 관리 ==================== -->
  <section id="tab-files" class="{% if active_tab != 'files' %}hidden{% endif %}">
    <input type="file" id="hiddenFileInput" multiple accept=".xls,.xlsx" class="hidden" onchange="handleFilesSelected(this.files)" />

    <!-- STEP 1: 파일 준비 (좌우 2컬럼) -->
    <div id="viewStep1">
      <div class="page-head">
        <div>
          <h1>거래내역 등록</h1>
          <p class="page-sub">은행과 자동으로 연결되지 않습니다. 은행에서 받은 엑셀 파일을 등록해 주세요.</p>
        </div>
        <div class="trust-pill">
          <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="#1d63dc" stroke-width="2.2"><path d="M12 22s8-4 8-10V5l-8-3-8 3v7c0 6 8 10 8 10z"/><path d="m9 12 2 2 4-4"/></svg>
          내 컴퓨터에서만 처리
        </div>
      </div>

      <div class="stepper">
        <div class="step-item active"><span class="step-circle">1</span> 파일 준비</div>
        <div class="step-line"></div>
        <div class="step-item"><span class="step-circle">2</span> 파일 등록</div>
        <div class="step-line"></div>
        <div class="step-item"><span class="step-circle">3</span> 거래 검색 · 분석</div>
      </div>

      <div class="two-col">
        <!-- 좌측: 은행별 다운로드 안내 -->
        <div>
          <div class="card">
            <h2 class="card-title">
              <svg width="21" height="21" viewBox="0 0 24 24" fill="none" stroke="#0f2744" stroke-width="2"><path d="M3 21h18"/><path d="M3 10h18"/><path d="M5 6l7-3 7 3"/><path d="M4 10v11"/><path d="M20 10v11"/><path d="M8 14v3"/><path d="M12 14v3"/><path d="M16 14v3"/></svg>
              은행별 다운로드 안내
            </h2>
            <p class="card-desc">은행을 선택하면 엑셀을 받는 방법을 안내합니다.</p>
            <div class="bank-list">
              {% for b in bank_guides %}
              {% set st = bank_status_map.get(b.name) %}
              <div class="bank-row" onclick="openBankGuide('{{ b.id }}')">
                <div class="bank-row-left">
                  <span class="bank-badge" style="background:{{ b.bg }};color:{{ b.fg }};">{{ b.badge }}</span>
                  <div class="bank-name-col">
                    <span>{{ b.name }}</span>
                    {% if st and st.date_max %}
                      <span class="bank-status ok" title="최근 파일 등록: {{ st.last_imported or '-' }}">&#9679; {{ st.date_max }}까지 등록 &middot; {{ "{:,}".format(st.tx_count) }}건</span>
                    {% elif opts.source_files|length > 0 %}
                      <span class="bank-status none">미등록</span>
                    {% endif %}
                  </div>
                </div>
                <span class="bank-action">받는 방법 &rsaquo;</span>
              </div>
              {% endfor %}
            </div>
          </div>
          <div class="below-hint">
            <span>&#9432; 목록에 없는 은행인가요?</span>
            <a href="{{ github_issues_url }}" target="_blank" rel="noopener">은행 추가 요청 &#8599;</a>
          </div>
        </div>

        <!-- 우측: 엑셀 파일 등록 -->
        <div>
          <div class="card" style="height:100%; display:flex; flex-direction:column; justify-content:space-between;">
            <div>
              <h2 class="card-title">
                <svg width="21" height="21" viewBox="0 0 24 24" fill="none" stroke="#0f2744" stroke-width="2"><path d="M22 19a2 2 0 0 1-2 2H4a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h5l2 3h9a2 2 0 0 1 2 2z"/></svg>
                엑셀 파일 등록
              </h2>
              <p class="card-desc">이미 파일이 있다면 바로 불러오세요.</p>

              <div class="dropzone" id="dropZone">
                <svg width="42" height="42" viewBox="0 0 24 24" fill="none" stroke="#0f2744" stroke-width="1.6"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><polyline points="14 2 14 8 20 8"/><line x1="12" y1="18" x2="12" y2="12"/><polyline points="9 15 12 12 15 15"/></svg>
                <p class="dropzone-title">여기에 파일을 끌어다 놓거나</p>
                <button type="button" class="btn-primary btn-lg" onclick="triggerFilePicker()">
                  <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M22 19a2 2 0 0 1-2 2H4a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h5l2 3h9a2 2 0 0 1 2 2z"/></svg>
                  엑셀 파일 선택
                </button>
                <p class="dropzone-sub">.xls, .xlsx &middot; 여러 파일 선택 가능</p>
              </div>
            </div>

            <div class="pw-hint-box">
              <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="#475569" stroke-width="2" style="flex-shrink:0;margin-top:2px;"><rect x="3" y="11" width="18" height="11" rx="2" ry="2"/><path d="M7 11V7a5 5 0 0 1 10 0v4"/></svg>
              <div>
                <strong>파일에 비밀번호가 있나요?</strong>
                <span>파일을 선택한 후 암호가 필요한 경우에만 입력할 수 있습니다.</span>
              </div>
            </div>
          </div>
        </div>
      </div>

      {% if opts.accounts %}
      <!-- 본인 이름 설정 (인물 추천 자동 제외) -->
      <div class="card" style="margin-top:20px;">
        <h3 style="margin:0 0 6px; font-size:16px;">본인 이름 설정 (인물 자동 추천 제외용)</h3>
        <p class="muted" style="margin:0 0 10px;">
          쉼표로 구분해 입력하면 거래 분석 → 인물 분석 목록에서 자동 제외됩니다. (원본 거래는 그대로 유지됩니다.)
        </p>
        <div style="display:flex; gap:8px; flex-wrap:wrap; align-items:center;">
          <input type="text" id="ownerNamesInput" value="{{ owner_names }}" placeholder="예: 홍길동" style="width:320px;" />
          <button type="button" class="btn-primary" onclick="saveOwnerNames()">저장</button>
          <span id="ownerNamesStatus" class="muted"></span>
        </div>
      </div>

      <!-- 내 계좌 관리 (별칭 / 본인 계좌 여부) -->
      <div class="card">
        <h3 style="margin:0 0 6px; font-size:16px;">내 계좌 관리</h3>
        <p class="muted" style="margin:0 0 12px;">
          별칭을 지정하면 내부이체·인물 분석 화면에서 알아보기 쉽습니다. <strong>본인 계좌</strong>로 체크된 계좌끼리만 내부이체를 찾습니다.
        </p>
        <div class="table-wrap">
          <table>
            <thead>
              <tr>
                <th>기관</th>
                <th>계좌</th>
                <th>수록 기간</th>
                <th class="num-col">건수</th>
                <th style="width:210px;">별칭</th>
                <th style="width:90px; text-align:center;">본인 계좌</th>
                <th style="width:80px;">저장</th>
              </tr>
            </thead>
            <tbody>
              {% for acc in opts.accounts %}
                {% if acc.source_tier == 'bank_original' %}
                <tr>
                  <td><strong>{{ acc.institution }}</strong></td>
                  <td class="muted">{{ acc.account_display }}</td>
                  <td class="muted">{{ acc.date_min or '-' }} ~ {{ acc.date_max or '-' }}</td>
                  <td class="num-col">{{ acc.tx_count }}</td>
                  <td><input type="text" id="acc-alias-{{ acc.id }}" value="{{ acc.alias or '' }}" placeholder="예: 주거래" style="width:100%; padding:6px 9px;" /></td>
                  <td style="text-align:center;"><input type="checkbox" id="acc-own-{{ acc.id }}" {% if acc.is_own_account %}checked{% endif %} /></td>
                  <td><button type="button" class="btn-sm" onclick="saveAccountMeta({{ acc.id }})">저장</button></td>
                </tr>
                {% endif %}
              {% endfor %}
            </tbody>
          </table>
        </div>
      </div>
      {% endif %}

      {% if opts.source_files %}
      <!-- 등록된 원본 파일 현황 -->
      <div class="card">
        <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:12px;">
          <h3 style="margin:0; font-size:16px;">등록된 원본 파일 ({{ opts.source_files|length }}개)</h3>
          <button type="button" class="btn-primary" onclick="switchTab('search')">거래 검색으로 이동 &rarr;</button>
        </div>
        <div class="table-wrap">
          <table>
            <thead>
              <tr>
                <th>기관</th>
                <th>원본 파일명</th>
                <th>기간</th>
                <th class="num-col">읽은 행</th>
                <th class="num-col">신규</th>
                <th class="num-col">중복 제외</th>
                <th>검증 상태</th>
              </tr>
            </thead>
            <tbody>
              {% for f in opts.source_files %}
              <tr>
                <td><strong>{{ f.institution }}</strong></td>
                <td>{{ f.original_filename }}</td>
                <td class="muted">{{ f.period_start or '-' }} ~ {{ f.period_end or '-' }}</td>
                <td class="num-col">{{ f.row_count }}</td>
                <td class="num-col">{{ f.inserted_count }}</td>
                <td class="num-col">{{ f.skipped_dup_count }}</td>
                <td>
                  {% if f.unverified_format %}
                    <span class="pill pill-warn">실거래 미검증</span>
                  {% elif f.balance_ok == 1 %}
                    <span class="pill pill-ok">잔액 연속성 OK</span>
                  {% elif f.balance_ok == 0 %}
                    <span class="pill pill-err">잔액 불일치 {{ f.balance_mismatch_count }}건</span>
                  {% else %}
                    <span class="muted">보조 데이터</span>
                  {% endif %}
                </td>
              </tr>
              {% endfor %}
            </tbody>
          </table>
        </div>
      </div>
      {% endif %}
    </div>

    <!-- 은행별 다운로드 상세 안내 -->
    <div id="viewBankGuide" class="hidden">
      <button type="button" class="back-link" onclick="closeBankGuide()">&larr; 파일 준비로 돌아가기</button>
      <div class="page-head" style="margin-bottom:20px;">
        <div style="display:flex; align-items:center; gap:14px;">
          <span class="bank-badge" id="guideBadge" style="width:44px;height:44px;font-size:15px;border-radius:11px;"></span>
          <div>
            <h1 id="guideTitle" style="font-size:24px;"></h1>
            <p class="page-sub" id="guideSubtitle" style="margin-top:3px;"></p>
          </div>
        </div>
        <a id="guideOfficialLink" class="btn-sm" style="text-decoration:none; border:1px solid #cbd5e1; border-radius:9px; padding:9px 14px; color:var(--text); background:#fff;" href="#" target="_blank" rel="noopener">은행 공식 사이트 &#8599;</a>
      </div>
      <div class="two-col">
        <div class="card">
          <h2 class="card-title" id="guideLeftTitle"></h2>
          <ol class="guide-steps" id="guideLeftSteps"></ol>
        </div>
        <div class="card">
          <h2 class="card-title" id="guideRightTitle"></h2>
          <ol class="guide-steps" id="guideRightSteps"></ol>
          <div class="format-pill" id="guideFormatNote"></div>
        </div>
      </div>
      <div class="guide-cta">
        <strong>파일을 저장하셨나요?</strong>
        <button type="button" class="btn-primary btn-lg" onclick="triggerFilePicker()">엑셀 파일 선택</button>
      </div>
    </div>

    <!-- STEP 2: 파일 등록 확인 & 조건부 비밀번호 입력 -->
    <div id="viewStep2" class="hidden">
      <div class="page-head">
        <div>
          <h1>거래내역 등록</h1>
          <p class="page-sub">선택한 파일을 확인하고 등록해 주세요.</p>
        </div>
        <div class="trust-pill">내 컴퓨터에서만 처리</div>
      </div>
      <div class="stepper">
        <div class="step-item done"><span class="step-circle">&#10003;</span> 파일 준비</div>
        <div class="step-line done"></div>
        <div class="step-item active"><span class="step-circle">2</span> 파일 등록</div>
        <div class="step-line"></div>
        <div class="step-item"><span class="step-circle">3</span> 거래 검색 · 분석</div>
      </div>
      <div class="card">
        <div class="staged-head">
          <h2 class="card-title" style="margin:0;"><span id="stagedCountTitle">선택한 파일 0개</span></h2>
          <button type="button" onclick="triggerFilePicker()">+ 파일 추가</button>
        </div>
        <div class="staged-list" id="stagedList"></div>
        <div class="pw-section hidden" id="pwSection">
          <div style="font-weight:700; font-size:15px;">&#128274; 엑셀 파일 비밀번호</div>
          <div class="pw-input-wrap">
            <input type="password" id="passwordInput" autocomplete="off" placeholder="비밀번호 입력 (저장해 두었다면 비워두셔도 됩니다)" />
            <button type="button" class="pw-eye" onclick="togglePasswordVisibility()" title="비밀번호 보기/숨기기">&#128065;</button>
          </div>
          <p class="muted" style="margin:6px 0 10px;">
            엑셀 파일을 열 때 사용하는 비밀번호입니다. (보통 생년월일 6자리 · 복호화는 메모리에서만 처리됩니다.)
          </p>
          {% if keychain_available %}
          <label style="display:inline-flex; align-items:center; gap:7px; font-size:13.5px; cursor:pointer;">
            <input type="checkbox" id="saveKeychainInput" value="1" />
            {{ keychain_label }}에 저장 (선택)
          </label>
          {% endif %}
        </div>
        <div class="step2-actions">
          <button type="button" onclick="cancelStep2()">이전</button>
          <button type="button" class="btn-primary btn-lg" id="submitImportBtn" onclick="submitStagedImport()">선택한 파일 등록하기 &rarr;</button>
        </div>
        <div class="import-results" id="importResults"></div>
        <div id="afterImportBar" class="hidden" style="margin-top:16px; display:flex; justify-content:flex-end; gap:10px;">
          <button type="button" onclick="resetToStep1()">다른 파일 더 올리기</button>
          <button type="button" class="btn-primary btn-lg" onclick="window.location.href='/?tab=search'">거래 검색하러 가기 &rarr;</button>
        </div>
      </div>
    </div>
  </section>

</main>

<!-- 거래 상세 · 메모 · 인물 연결 · 내부이체 취소 · 전후 5건 모달 -->
<div class="modal-backdrop" id="txModal" onclick="if(event.target===this) closeModal('txModal')">
  <div class="modal-box">
    <div class="modal-head">
      <h3>거래 상세 내역</h3>
      <button type="button" onclick="closeModal('txModal')">닫기</button>
    </div>
    <div id="txModalBody">불러오는 중...</div>
  </div>
</div>

<!-- 별칭 합치기 / 해제 모달 -->
<div class="modal-backdrop" id="aliasModal" onclick="if(event.target===this) closeModal('aliasModal')">
  <div class="modal-box" style="max-width:480px;">
    <div class="modal-head">
      <h3>별칭 합치기 · 관리</h3>
      <button type="button" onclick="closeModal('aliasModal')">닫기</button>
    </div>
    <div id="aliasModalBody"></div>
  </div>
</div>

<!-- 인물 분리 모달 -->
<div class="modal-backdrop" id="splitModal" onclick="if(event.target===this) closeModal('splitModal')">
  <div class="modal-box" style="max-width:460px;">
    <div class="modal-head">
      <h3>이 거래를 인물에서 분리</h3>
      <button type="button" onclick="closeModal('splitModal')">닫기</button>
    </div>
    <div id="splitModalBody"></div>
  </div>
</div>

<!-- 인물 직접 추가 모달 -->
<div class="modal-backdrop" id="addPersonModal" onclick="if(event.target===this) closeModal('addPersonModal')">
  <div class="modal-box" style="max-width:420px;">
    <div class="modal-head">
      <h3>인물 직접 추가</h3>
      <button type="button" onclick="closeModal('addPersonModal')">닫기</button>
    </div>
    <div style="display:flex; flex-direction:column; gap:10px;">
      <input type="text" id="newPersonName" placeholder="인물 이름 입력 (예: 엄마, 김민수)" />
      <div style="display:flex; justify-content:flex-end; gap:8px;">
        <button type="button" onclick="closeModal('addPersonModal')">취소</button>
        <button type="button" class="btn-primary" onclick="submitNewPerson()">추가</button>
      </div>
    </div>
  </div>
</div>

<!-- 일괄 태그 추가/삭제 모달 -->
<div class="modal-backdrop" id="bulkTagModal" onclick="if(event.target===this) closeModal('bulkTagModal')">
  <div class="modal-box" style="max-width:460px;">
    <div class="modal-head">
      <h3 id="bulkTagTitle">태그 일괄 추가</h3>
      <button type="button" onclick="closeModal('bulkTagModal')">닫기</button>
    </div>
    <div style="display:flex; flex-direction:column; gap:12px;">
      <div id="bulkTagTargetInfo" class="muted" style="font-size:13px;"></div>
      <input type="text" id="bulkTagInput" list="tagDatalist" placeholder="예: #이사 #대여금 (공백 또는 쉼표로 여러 개 입력)" onkeydown="if(event.key==='Enter' && !event.isComposing){ event.preventDefault(); submitBulkTag(); }" />
      <div id="bulkTagQuickChips" class="tag-chip-bar" style="margin-top:0;"></div>
      <div style="display:flex; justify-content:flex-end; gap:8px;">
        <button type="button" onclick="closeModal('bulkTagModal')">취소</button>
        <button type="button" class="btn-primary" id="bulkTagSubmitBtn" onclick="submitBulkTag()">적용</button>
      </div>
    </div>
  </div>
</div>

<!-- 이미지 미리보기 라이트박스 -->
<div class="modal-backdrop" id="imgPreviewModal" onclick="if(event.target===this) closeModal('imgPreviewModal')">
  <div class="modal-box" style="max-width:920px; width:96%;">
    <div class="modal-head">
      <h3 id="imgPreviewTitle" style="word-break:break-all;">증빙 미리보기</h3>
      <div style="display:flex; gap:8px;">
        <a id="imgPreviewDownload" href="#" class="btn-sm" style="text-decoration:none; border:1px solid var(--border); border-radius:8px; padding:5px 10px; color:var(--text);">↓ 다운로드</a>
        <button type="button" onclick="closeModal('imgPreviewModal')">닫기</button>
      </div>
    </div>
    <div style="text-align:center; background:#f1f5f9; border-radius:10px; padding:12px;">
      <img id="imgPreviewEl" src="" alt="증빙 이미지" style="max-width:100%; max-height:74vh; border-radius:6px;" />
    </div>
  </div>
</div>

<!-- 사용 가이드 모달 -->
<div class="modal-backdrop" id="guideModal" onclick="if(event.target===this) closeModal('guideModal')">
  <div class="modal-box" style="max-width:620px;">
    <div class="modal-head">
      <h3>거래추적기 2.0 사용 가이드</h3>
      <button type="button" onclick="closeModal('guideModal')">닫기</button>
    </div>
    <div style="display:flex; flex-direction:column; gap:14px; font-size:14px;">
      <div>
        <strong>1. 거래 검색</strong>
        <p style="margin:4px 0 0; color:#475569;">이름·금액·기간·적요·<code>#태그</code>로 여러 은행을 한 번에 검색합니다. 쉼표(<code>,</code>)로 OR 검색, <code>-단어</code>로 제외 검색을 할 수 있고, 여러 건을 체크해 태그를 한꺼번에 붙이거나 엑셀로 저장할 수 있습니다.</p>
      </div>
      <div>
        <strong>2. 내부이체 정리</strong>
        <p style="margin:4px 0 0; color:#475569;">내 계좌끼리 옮긴 돈이나 세이프박스·플러스박스 이동을 확인해 두면, 검색·합계·분석에서 중복 계산을 막을 수 있습니다.</p>
      </div>
      <div>
        <strong>3. 거래 분석 (사건별 · 인물별)</strong>
        <p style="margin:4px 0 0; color:#475569;">같은 <code>#태그</code>가 붙은 거래를 한 사건(예: <code>#이사</code>, <code>#전세</code>)으로 모아 세부 태그별·인물별 합계와 증빙 자료(이미지/PDF)를 관리하고, 인물별 누적 입출금도 확인합니다.</p>
      </div>
      <div>
        <strong>4. 데이터 저장 위치 및 보안</strong>
        <p style="margin:4px 0 0; color:#475569;">모든 파일·메모·태그·증빙 이미지는 100% 내 컴퓨터 <code>{{ data_dir }}</code> 폴더에만 저장됩니다. PC를 옮길 때 이 폴더만 복사하면 됩니다.</p>
      </div>
    </div>
  </div>
</div>

<footer class="footer-bar">
  <span>&#128274; 100% 내 컴퓨터 로컬 실행 (외부 서버 전송 없음) &middot; 법적 효력 없음 (개인 정리 참고용)</span>
  <span>데이터 저장 위치: <code>{{ data_dir }}</code></span>
</footer>

<datalist id="tagDatalist"></datalist>
<div class="toast hidden" id="toastBox"></div>

<script>
const BANK_BADGES = {{ bank_badge_map|tojson }};
let allTagsData = {{ all_tags|tojson }};
const SEARCH_TOTAL_COUNT = {{ result.total_count }};
const SEARCH_DISPLAY_COUNT = {{ result['items']|length }};
const SEARCH_TRUNCATED = {{ 'true' if result.truncated else 'false' }};
let selectAllMatched = false;
let bulkTagState = { source: 'search', action: 'add' };
let trData = { recommended: [], needs_comparison: [], single_candidates: [], single_groups: [], history: [], counts: {} };
let trSubtab = 'recommended';
let trSkippedOutIds = new Set();
let trCmpIndex = 0;

let analysisSubtab = '{{ "people" if active_tab == "people" else "cases" }}';
let analysisDirection = '';
let caseListData = [];
let selectedCaseTag = '';
let selectedCaseSubTag = '';
let selectedCaseSort = 'date_asc';
let caseDebounce = null;
let currentCaseDetail = null;

let ppListData = [];
let ppChoices = [];
let selectedPersonKey = '';
let selectedPersonDir = '';
let ppDebounce = null;
let currentPeopleDetail = null;

function esc(s) {
  return String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
}

function badgeHtml(inst) {
  const b = BANK_BADGES[inst] || { badge: (inst || '?').slice(0, 2), bg: '#64748b', fg: '#fff' };
  return `<span class="bank-badge sm" style="background:${b.bg};color:${b.fg};">${esc(b.badge)}</span>`;
}

function showToast(msg) {
  const el = document.getElementById('toastBox');
  el.textContent = msg;
  el.classList.remove('hidden');
  clearTimeout(el._t);
  el._t = setTimeout(() => el.classList.add('hidden'), 2400);
}

function openModal(id) { document.getElementById(id).classList.add('open'); }
function closeModal(id) { document.getElementById(id).classList.remove('open'); }

function switchTab(tab) {
  const normTab = tab === 'people' ? 'analysis' : tab;
  const domKey = normTab === 'analysis' ? 'people' : normTab;
  ['search', 'transfers', 'people', 'files'].forEach(t => {
    document.getElementById('tab-' + t).classList.toggle('hidden', t !== domKey);
    document.getElementById('nav-' + t).classList.toggle('active', t === domKey);
  });
  const url = new URL(window.location.href);
  url.searchParams.set('tab', normTab);
  window.history.replaceState({}, '', url.toString());
  if (normTab === 'transfers') loadTransfers();
  if (normTab === 'analysis') {
    if (tab === 'people') switchAnalysisSubtab('people');
    else reloadAnalysis();
  }
}

function setSearchDirection(dir) {
  document.getElementById('searchDirInput').value = dir;
  document.getElementById('searchForm').submit();
}

function setSearchYear(yr) {
  const df = document.getElementById('searchDateFrom');
  const dt = document.getElementById('searchDateTo');
  if (!yr) {
    df.value = '';
    dt.value = '';
  } else {
    df.value = `${yr}-01-01`;
    dt.value = `${yr}-12-31`;
  }
  document.getElementById('searchForm').submit();
}

function openImgPreview(url, downloadUrl, filename) {
  document.getElementById('imgPreviewTitle').textContent = filename || '증빙 미리보기';
  document.getElementById('imgPreviewEl').src = url;
  document.getElementById('imgPreviewDownload').href = downloadUrl || url;
  openModal('imgPreviewModal');
}

function renderAttachmentGallery(atts, deleteCallbackName) {
  if (!atts || !atts.length) return '<div class="muted" style="font-size:12.5px; margin-top:6px;">첨부된 증빙 파일이 없습니다.</div>';
  return `<div class="att-grid">${atts.map(a => {
    const thumb = a.is_image
      ? `<img src="${esc(a.view_url)}" alt="${esc(a.original_filename)}" loading="lazy" />`
      : '📄';
    const clickAction = a.is_image
      ? `openImgPreview(${JSON.stringify(a.view_url)}, ${JSON.stringify(a.download_url)}, ${JSON.stringify(a.original_filename)})`
      : `window.open(${JSON.stringify(a.view_url)}, '_blank')`;
    const delBtn = deleteCallbackName
      ? `<button type="button" class="btn-sm btn-danger-outline" style="padding:1px 6px; font-size:11px;" onclick="${deleteCallbackName}(${a.id})">삭제</button>`
      : '';
    return `
      <div class="att-card">
        <div class="att-thumb" onclick='${clickAction}' title="미리보기">${thumb}</div>
        <div class="att-meta">
          <div class="att-name" title="${esc(a.original_filename)}">${esc(a.original_filename)}</div>
          <div class="att-actions">
            <a href="${esc(a.download_url)}" style="color:var(--primary); text-decoration:none;">다운로드</a>
            ${delBtn}
          </div>
        </div>
      </div>
    `;
  }).join('')}</div>`;
}

// ===== Search tab =====
function refreshTagDatalist() {
  const dl = document.getElementById('tagDatalist');
  if (dl) {
    dl.innerHTML = (allTagsData || []).map(t => `<option value="#${esc(t.name)}"></option>`).join('');
  }
  const sel = document.getElementById('ppTagFilter');
  if (sel) {
    const prev = sel.value;
    sel.innerHTML = '<option value="">모든 태그</option>' +
      (allTagsData || []).map(t => `<option value="${esc(t.name)}">#${esc(t.name)} (${t.tx_count}건)</option>`).join('');
    if (prev && (allTagsData || []).some(t => t.name === prev)) sel.value = prev;
    else sel.value = '';
  }
}

function toggleMoreTags() {
  const bar = document.getElementById('searchTagBar');
  const btn = document.getElementById('toggleMoreTagsBtn');
  if (!bar || !btn) return;
  const expanded = bar.classList.toggle('expanded');
  btn.textContent = expanded ? '접기 ⌃' : '더보기 ⌄';
}

function toggleSearchTag(tagName) {
  const form = document.getElementById('searchForm');
  const qInput = form.querySelector('input[name="q"]');
  const tokens = (qInput.value || '').trim().split(/\\s+/).filter(Boolean);
  const idx = tokens.findIndex(tok => tok.startsWith('#') && tok.replace(/^#+/, '').replace(/\\s+/g, '_') === tagName);
  if (idx >= 0) {
    tokens.splice(idx, 1);
  } else {
    tokens.push('#' + tagName);
  }
  qInput.value = tokens.join(' ');
  form.submit();
}

function enableSelectAllMatched() {
  selectAllMatched = true;
  const text = document.getElementById('selectAllMatchedText');
  const btn = document.getElementById('selectAllMatchedBtn');
  if (text) text.innerHTML = `<strong>검색 결과 전체 ${SEARCH_TOTAL_COUNT.toLocaleString('ko-KR')}건</strong>이 선택되었습니다.`;
  if (btn) btn.classList.add('hidden');
  updateSelectedSummary(true);
}

function resetSelectAllMatched() {
  selectAllMatched = false;
  const text = document.getElementById('selectAllMatchedText');
  const btn = document.getElementById('selectAllMatchedBtn');
  if (text) text.textContent = `현재 화면의 ${SEARCH_DISPLAY_COUNT}건이 선택되었습니다.`;
  if (btn) btn.classList.remove('hidden');
}

function toggleSelectAll(master) {
  document.querySelectorAll('.tx-check').forEach(cb => {
    cb.checked = master.checked;
    const tr = cb.closest('tr');
    if (tr) tr.classList.toggle('selected', cb.checked);
  });
  resetSelectAllMatched();
  updateSelectedSummary();
}

function formatMinorJS(minor, scale) {
  const abs = Math.abs(minor);
  if (scale === 0) return abs.toLocaleString('ko-KR');
  return (abs / Math.pow(10, scale)).toLocaleString('ko-KR', { minimumFractionDigits: scale, maximumFractionDigits: scale });
}

function updateSelectedSummary(keepAllMatched) {
  const allChecks = Array.from(document.querySelectorAll('.tx-check'));
  const checks = allChecks.filter(cb => cb.checked);
  if (!keepAllMatched && checks.length < allChecks.length) {
    resetSelectAllMatched();
  }
  const master = document.getElementById('searchSelectAll');
  if (master) master.checked = allChecks.length > 0 && checks.length === allChecks.length;

  const banner = document.getElementById('selectAllMatchedBanner');
  if (banner && SEARCH_TRUNCATED) {
    banner.classList.toggle('hidden', !(checks.length === allChecks.length && allChecks.length > 0));
  }

  document.querySelectorAll('.tx-check').forEach(cb => {
    const tr = cb.closest('tr');
    if (tr) tr.classList.toggle('selected', cb.checked);
  });
  const effCount = selectAllMatched ? SEARCH_TOTAL_COUNT : checks.length;
  document.getElementById('selectedCount').textContent = effCount;
  const tagAddBtn = document.getElementById('tagAddSelectedBtn');
  const tagRmBtn = document.getElementById('tagRemoveSelectedBtn');
  if (tagAddBtn) tagAddBtn.disabled = effCount === 0;
  if (tagRmBtn) tagRmBtn.disabled = effCount === 0;
  const btn = document.getElementById('exportSelectedBtn');
  btn.disabled = checks.length === 0;
  btn.textContent = `↓ 선택 행 엑셀 (${checks.length}건)`;
  const bankOrigChecks = checks.filter(cb => cb.dataset.tier === 'bank_original');
  const markBtn = document.getElementById('markInternalSelectedBtn');
  if (markBtn) {
    markBtn.disabled = bankOrigChecks.length === 0;
    markBtn.textContent = `⇄ 선택 행 내 계좌 이동 (${bankOrigChecks.length}건)`;
  }
  const box = document.getElementById('selectedSumLines');
  if (!checks.length) {
    box.innerHTML = '<span class="muted">거래를 체크하면 합계가 자동 계산됩니다.</span>';
    return;
  }
  const byCurr = {};
  for (const cb of checks) {
    const c = cb.dataset.currency;
    const sc = parseInt(cb.dataset.scale, 10) || 0;
    const s = parseInt(cb.dataset.signed, 10) || 0;
    if (!byCurr[c]) byCurr[c] = { scale: sc, inM: 0, outM: 0, net: 0 };
    byCurr[c].net += s;
    if (s > 0) byCurr[c].inM += s;
    else if (s < 0) byCurr[c].outM += Math.abs(s);
  }
  box.innerHTML = Object.keys(byCurr).sort().map(c => {
    const b = byCurr[c];
    const sign = b.net > 0 ? '+' : (b.net < 0 ? '-' : '');
    return `<div class="sum-line"><strong>${esc(c)}</strong> <span class="amt-in">+${formatMinorJS(b.inM, b.scale)}</span> <span class="amt-out">-${formatMinorJS(b.outM, b.scale)}</span> <span>순액 <strong>${sign}${formatMinorJS(b.net, b.scale)}</strong></span></div>`;
  }).join('');
}

function exportExcel(selectedOnly) {
  const params = new URLSearchParams(window.location.search);
  params.delete('tab');
  if (selectedOnly) {
    const ids = Array.from(document.querySelectorAll('.tx-check:checked')).map(c => c.dataset.id);
    if (!ids.length) return;
    params.set('ids', ids.join(','));
  } else {
    params.delete('ids');
  }
  window.location.href = '/export.xlsx?' + params.toString();
}

async function markSelectedAsInternal() {
  const ids = Array.from(document.querySelectorAll('.tx-check:checked'))
    .filter(c => c.dataset.tier === 'bank_original')
    .map(c => parseInt(c.dataset.id, 10));
  if (!ids.length) return;
  if (!confirm(`선택한 은행 원본 ${ids.length}건을 '내 계좌 이동'으로 표시할까요? (언제든 취소할 수 있습니다.)`)) return;
  const resp = await fetch('/api/transfers/single/confirm', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ tx_ids: ids }),
  });
  const data = await resp.json();
  if (resp.ok && data.ok) {
    showToast(`${data.saved}건을 내 계좌 이동으로 표시했습니다.`);
    setTimeout(() => window.location.reload(), 400);
  } else {
    alert((data.errors && data.errors.join('\\n')) || data.error || '처리 실패');
  }
}

// ===== Transaction Detail Modal =====
async function openTxModal(txId, ev) {
  if (ev && ev.target && ev.target.tagName === 'INPUT') return;
  openModal('txModal');
  const body = document.getElementById('txModalBody');
  body.innerHTML = '<div class="muted" style="padding:20px;text-align:center;">불러오는 중...</div>';

  const resp = await fetch('/api/tx/' + txId);
  if (!resp.ok) {
    body.innerHTML = '<div class="res-item res-err">거래 상세를 불러오지 못했습니다.</div>';
    return;
  }
  const data = await resp.json();
  const t = data.tx;
  const it = data.internal_transfer;
  const ap = data.assigned_person;
  if (data.all_tags) {
    allTagsData = data.all_tags;
    refreshTagDatalist();
  }
  const txTags = t.tags || [];
  const tagsChipsHtml = txTags.length
    ? txTags.map(tg => `<span class="tag-chip">#${esc(tg)}<button type="button" class="tag-x" title="태그 삭제" onclick='removeModalTag(${t.id}, ${JSON.stringify(tg)})'>×</button></span>`).join(' ')
    : '<span class="muted" style="font-size:12.5px;">지정된 태그 없음</span>';

  const ctxHtml = (rows, isCur) => rows.map(r => `
    <div class="ctx-row ${isCur ? 'cur' : ''}" onclick="openTxModal(${r.id})">
      <span>${esc(r.tx_date)} ${esc(r.raw_description || r.raw_type)}</span>
      <span class="${r.direction === 'in' ? 'amt-in' : (r.direction === 'out' ? 'amt-out' : '')}">${esc(r.amount_formatted)} ${esc(r.currency)}</span>
    </div>
  `).join('');

  let itHtml = '';
  if (it && it.peer) {
    itHtml = `
      <div style="margin-top:14px; padding:10px 12px; border-radius:9px; background:#f0fdf4; border:1px solid #86efac; display:flex; justify-content:space-between; align-items:center; gap:10px; flex-wrap:wrap;">
        <div style="font-size:13px;">
          <strong style="color:#166534;">✓ 확정된 내부이체</strong>
          <div class="muted">상대 거래: ${esc(it.peer.tx_date)} ${esc(it.peer.institution)} (${esc(it.peer.account_label)}) ${esc(it.peer.amount_formatted)} ${esc(it.peer.currency)}</div>
        </div>
        <button type="button" class="btn-sm btn-danger-outline" onclick="cancelTransferFromModal(${it.transfer_id}, ${t.id})">이체 연결 취소</button>
      </div>
    `;
  } else if (it && it.kind === 'single') {
    itHtml = `
      <div style="margin-top:14px; padding:10px 12px; border-radius:9px; background:#f0fdf4; border:1px solid #86efac; display:flex; justify-content:space-between; align-items:center; gap:10px; flex-wrap:wrap;">
        <div style="font-size:13px;">
          <strong style="color:#166534;">✓ 확정된 내부이체 (단독 지정 · ${esc(it.label)})</strong>
          <div class="muted">상대 계좌 파일 없이 내 계좌 이동으로 표시한 거래입니다.</div>
        </div>
        <button type="button" class="btn-sm btn-danger-outline" onclick="cancelSingleTransferFromModal(${t.id})">내 계좌 이동 취소</button>
      </div>
    `;
  } else if (t.source_tier === 'bank_original' && t.direction !== 'zero') {
    itHtml = `
      <div style="margin-top:14px; padding:10px 12px; border-radius:9px; background:#f8fafc; border:1px solid var(--border); display:flex; justify-content:space-between; align-items:center; gap:10px; flex-wrap:wrap;">
        <div style="font-size:12.5px;" class="muted">세이프박스·플러스박스 등 상대 계좌 파일이 없는 내 계좌 이동인가요?</div>
        <button type="button" class="btn-sm" onclick="markTxSingleInternal(${t.id})">⇄ 내 계좌 이동으로 표시</button>
      </div>
    `;
  }

  let personSection = '';
  if (t.source_tier === 'bank_original') {
    const curName = (ap && ap.display_name) ? ap.display_name : '';
    const ovBadge = (ap && ap.override_action === 'assign')
      ? '<span class="pill pill-blue">직접 지정됨</span>'
      : ((ap && ap.override_action === 'exclude') ? '<span class="pill pill-warn">인물에서 분리됨</span>' : (curName ? '<span class="pill pill-gray">자동 인식</span>' : ''));
    personSection = `
      <div style="margin-top:14px; padding-top:12px; border-top:1px solid var(--border);">
        <div style="display:flex; align-items:center; gap:8px; margin-bottom:6px;">
          <strong style="font-size:13.5px;">인물 연결</strong> ${ovBadge}
        </div>
        <div style="display:flex; gap:8px; flex-wrap:wrap; align-items:center;">
          <input type="text" id="modalPersonInput" list="peopleDatalist" value="${esc(curName)}" placeholder="인물 이름 입력/선택 (예: 엄마)" style="flex:1; min-width:180px;" />
          <datalist id="peopleDatalist">${ppChoices.map(p => `<option value="${esc(p.display_name)}"></option>`).join('')}</datalist>
          <button type="button" class="btn-primary btn-sm" onclick="saveTxPerson(${t.id})">저장</button>
          <button type="button" class="btn-sm" onclick="clearTxPerson(${t.id})">해제</button>
        </div>
      </div>
    `;
  }

  body.innerHTML = `
    <div class="kv">
      <div class="k">거래일시</div><div><strong>${esc(t.tx_date)} ${esc(t.tx_time)}</strong>${t.time_reliable ? '' : ' <span class="pill pill-warn">시각 미제공</span>'}</div>
      <div class="k">은행 / 계좌</div><div>${esc(t.institution)} · ${esc(t.account_display)}</div>
      <div class="k">금액 / 잔액</div><div><strong>${esc(t.amount_formatted)} ${esc(t.currency)}</strong> (잔액 ${esc(t.balance_formatted)})</div>
      <div class="k">적요 / 내용</div><div>${esc(t.raw_type)} / ${esc(t.raw_description)}</div>
      <div class="k">원본 메모</div><div class="muted">${esc(t.source_memo || '-')}</div>
      <div class="k">원본 위치</div><div class="muted">${esc(t.original_filename)} (${esc(t.source_sheet)} #${t.source_row_no}행)</div>
    </div>
    ${itHtml}
    ${personSection}
    <div style="margin-top:14px; padding-top:12px; border-top:1px solid var(--border);">
      <strong style="font-size:13.5px;">태그</strong>
      <div id="modalTagsList" class="tag-chip-bar" style="margin-top:6px;">${tagsChipsHtml}</div>
      <div style="margin-top:8px; display:flex; gap:8px; flex-wrap:wrap; align-items:center;">
        <input type="text" id="modalTagInput" list="tagDatalist" placeholder="#이사 #대여금 (Enter로 추가)" style="flex:1; min-width:180px;" onkeydown="if(event.key==='Enter' && !event.isComposing){ event.preventDefault(); addModalTag(${t.id}); }" />
        <button type="button" class="btn-sm" onclick="addModalTag(${t.id})">+ 추가</button>
      </div>
      <strong style="font-size:13.5px; display:block; margin-top:12px;">사용자 메모</strong>
      <textarea id="modalMemoInput" rows="2" style="width:100%; margin-top:6px;">${esc(t.user_memo || '')}</textarea>
      <div style="margin-top:8px; display:flex; align-items:center; gap:8px;">
        <button type="button" class="btn-primary btn-sm" onclick="saveModalMemo(${t.id})">메모 저장</button>
        <span id="modalMemoStatus" class="muted"></span>
      </div>
    </div>
    <div style="margin-top:14px; padding-top:12px; border-top:1px solid var(--border);">
      <div style="display:flex; justify-content:space-between; align-items:center; gap:8px; flex-wrap:wrap;">
        <strong style="font-size:13.5px;">증빙 자료 (이미지·PDF)</strong>
        <label class="btn-sm" style="border:1px solid var(--border); border-radius:8px; padding:4px 10px; cursor:pointer; background:#fff; font-weight:600;">
          + 파일 첨부
          <input type="file" multiple accept=".jpg,.jpeg,.png,.webp,.gif,.heic,.pdf" style="display:none;" onchange="uploadTxAttachments(${t.id}, this.files)" />
        </label>
      </div>
      <div id="modalAttGallery">${renderAttachmentGallery(data.attachments || [], 'deleteTxAttachment')}</div>
    </div>
    <div style="margin-top:14px; padding-top:12px; border-top:1px solid var(--border);">
      <strong style="font-size:13.5px;">같은 계좌 앞뒤 거래 (전후 5건)</strong>
      <div style="margin-top:6px;">
        ${ctxHtml(data.prev_rows || [], false)}
        ${ctxHtml([t], true)}
        ${ctxHtml(data.next_rows || [], false)}
      </div>
    </div>
  `;
}

async function saveModalMemo(txId) {
  const memo = document.getElementById('modalMemoInput').value;
  const st = document.getElementById('modalMemoStatus');
  st.textContent = '저장 중...';
  const resp = await fetch('/api/tx/' + txId + '/memo', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ memo }),
  });
  if (resp.ok) {
    st.textContent = '저장 완료!';
    const cell = document.getElementById('memo-text-' + txId);
    if (cell) cell.textContent = memo.trim();
  } else {
    st.textContent = '저장 실패';
  }
}

async function uploadTxAttachments(txId, files) {
  if (!files || !files.length) return;
  const fd = new FormData();
  fd.append('tx_id', String(txId));
  for (const f of files) fd.append('files', f);
  const resp = await fetch('/api/attachments', { method: 'POST', body: fd });
  const data = await resp.json();
  if (resp.ok && data.ok) {
    showToast(`증빙 ${data.saved.length}건을 첨부했습니다.`);
    syncInlineAttBadge(txId, (data.count || 0));
    openTxModal(txId);
    if (!document.getElementById('tab-people').classList.contains('hidden')) reloadAnalysis();
  } else {
    alert(data.error || '파일 첨부 실패');
  }
}

async function deleteTxAttachment(attId) {
  if (!confirm('이 증빙 파일을 삭제할까요? (로컬 저장 파일도 함께 삭제됩니다.)')) return;
  const resp = await fetch('/api/attachments/' + attId + '/delete', { method: 'POST' });
  const data = await resp.json();
  if (resp.ok && data.ok) {
    showToast('증빙 파일을 삭제했습니다.');
    if (data.tx_id) {
      syncInlineAttBadge(data.tx_id, data.tx_att_count || 0);
      openTxModal(data.tx_id);
    }
    if (!document.getElementById('tab-people').classList.contains('hidden')) reloadAnalysis();
  }
}

function syncInlineAttBadge(txId, count) {
  const el = document.getElementById('att-badge-' + txId);
  if (!el) return;
  el.innerHTML = count > 0 ? `<span class="pill pill-gray" title="증빙 ${count}건">📎 ${count}</span> ` : '';
}

async function addModalTag(txId) {
  const inp = document.getElementById('modalTagInput');
  const raw = (inp ? inp.value : '').trim();
  if (!raw) return;
  const resp = await fetch('/api/tags/bulk', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ action: 'add', tx_ids: [txId], tags: raw }),
  });
  const data = await resp.json();
  if (resp.ok && data.ok) {
    allTagsData = data.all_tags || allTagsData;
    refreshTagDatalist();
    syncInlineTagsCell(txId, data.updated_tags_by_tx ? data.updated_tags_by_tx[String(txId)] : null);
    showToast('태그를 추가했습니다.');
    openTxModal(txId);
    if (!document.getElementById('tab-people').classList.contains('hidden') && selectedPersonKey) loadPersonDetail(selectedPersonKey);
  } else {
    alert(data.error || '태그 추가 실패');
  }
}

async function removeModalTag(txId, tagName) {
  const resp = await fetch('/api/tags/bulk', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ action: 'remove', tx_ids: [txId], tags: [tagName] }),
  });
  const data = await resp.json();
  if (resp.ok && data.ok) {
    allTagsData = data.all_tags || allTagsData;
    refreshTagDatalist();
    syncInlineTagsCell(txId, data.updated_tags_by_tx ? data.updated_tags_by_tx[String(txId)] : null);
    showToast(`#${tagName} 태그를 삭제했습니다.`);
    openTxModal(txId);
    if (!document.getElementById('tab-people').classList.contains('hidden') && selectedPersonKey) loadPersonDetail(selectedPersonKey);
  } else {
    alert(data.error || '태그 삭제 실패');
  }
}

function syncInlineTagsCell(txId, tagsList) {
  const cell = document.getElementById('tags-cell-' + txId);
  if (!cell || !Array.isArray(tagsList)) return;
  cell.innerHTML = tagsList.map(tg => `<span class="tag-chip">#${esc(tg)}</span> `).join('');
}

function openBulkTagModal(source, action) {
  bulkTagState = { source, action };
  const isAdd = action === 'add';
  document.getElementById('bulkTagTitle').textContent = isAdd ? '태그 일괄 추가' : '태그 일괄 삭제';
  const btn = document.getElementById('bulkTagSubmitBtn');
  btn.textContent = isAdd ? '태그 추가' : '태그 삭제';

  let count = 0;
  let note = '';
  if (source === 'search') {
    if (selectAllMatched) {
      count = SEARCH_TOTAL_COUNT;
      note = ' (검색 결과 전체 적용)';
    } else {
      count = document.querySelectorAll('.tx-check:checked').length;
    }
  } else {
    count = document.querySelectorAll('.pp-tx-check:checked').length;
  }
  if (count === 0) { showToast('먼저 거래를 선택해 주세요.'); return; }
  document.getElementById('bulkTagTargetInfo').textContent = `선택한 거래 ${count.toLocaleString('ko-KR')}건${note}에 적용합니다. 기존 메모와 다른 태그는 그대로 보존됩니다.`;
  document.getElementById('bulkTagInput').value = '';
  refreshTagDatalist();
  const quick = document.getElementById('bulkTagQuickChips');
  quick.innerHTML = (allTagsData || []).slice(0, 15).map(t =>
    `<button type="button" class="tag-chip" onclick='appendBulkTagInput(${JSON.stringify(t.name)})'>#${esc(t.name)}</button>`
  ).join('');
  openModal('bulkTagModal');
  setTimeout(() => document.getElementById('bulkTagInput').focus(), 50);
}

function appendBulkTagInput(tagName) {
  const inp = document.getElementById('bulkTagInput');
  const tokens = (inp.value || '').trim().split(/[\\s,;]+/).filter(Boolean);
  const exists = tokens.some(tok => tok.replace(/^#+/, '') === tagName);
  if (!exists) tokens.push('#' + tagName);
  inp.value = tokens.join(' ');
  inp.focus();
}

async function submitBulkTag() {
  const raw = (document.getElementById('bulkTagInput').value || '').trim();
  if (!raw) { showToast('태그를 입력해 주세요.'); return; }

  const payload = { action: bulkTagState.action, tags: raw };
  if (bulkTagState.source === 'search' && selectAllMatched) {
    const sp = new URLSearchParams(window.location.search);
    payload.apply_to_search = true;
    payload.search_params = {
      q: sp.get('q') || '',
      date_from: sp.get('date_from') || '',
      date_to: sp.get('date_to') || '',
      amount_exact: sp.get('amount_exact') || '',
      amount_min: sp.get('amount_min') || '',
      amount_max: sp.get('amount_max') || '',
      direction: sp.get('direction') || '',
      institution: sp.get('institution') || '',
      account_id: sp.get('account_id') || '',
      currency: sp.get('currency') || '',
      include_banksalad: sp.get('include_banksalad') === '1',
      exclude_internal_transfers: sp.get('exclude_internal_transfers') === '1',
    };
    if (SEARCH_TOTAL_COUNT > 500) {
      const verb = bulkTagState.action === 'add' ? '추가' : '삭제';
      if (!confirm(`검색 결과 전체 ${SEARCH_TOTAL_COUNT.toLocaleString('ko-KR')}건에 태그(${raw})를 ${verb}할까요?`)) return;
    }
  } else {
    const selector = bulkTagState.source === 'search' ? '.tx-check:checked' : (bulkTagState.source === 'case' ? '.case-tx-check:checked' : '.pp-tx-check:checked');
    payload.tx_ids = Array.from(document.querySelectorAll(selector)).map(c => parseInt(c.dataset.id, 10));
    if (!payload.tx_ids.length) { showToast('선택된 거래가 없습니다.'); return; }
  }

  const resp = await fetch('/api/tags/bulk', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(payload),
  });
  const data = await resp.json();
  if (resp.ok && data.ok) {
    closeModal('bulkTagModal');
    allTagsData = data.all_tags || allTagsData;
    refreshTagDatalist();
    const verb = bulkTagState.action === 'add' ? '추가' : '삭제';
    showToast(`${data.tx_count.toLocaleString('ko-KR')}건에 태그 ${verb} 완료!`);
    if (bulkTagState.source === 'search') {
      setTimeout(() => window.location.reload(), 350);
    } else if (bulkTagState.source === 'case') {
      loadCases();
    } else if (selectedPersonKey) {
      loadPeople();
    }
  } else {
    alert(data.error || '태그 적용 실패');
  }
}

async function saveTxPerson(txId) {
  const name = document.getElementById('modalPersonInput').value.trim();
  if (!name) { showToast('인물 이름을 입력해 주세요.'); return; }
  const resp = await fetch('/api/people/assign-tx', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ tx_id: txId, person_name: name }),
  });
  if (resp.ok) {
    showToast(`'${name}'에 연결했습니다.`);
    openTxModal(txId);
    if (!document.getElementById('tab-people').classList.contains('hidden')) loadPeople();
  }
}

async function clearTxPerson(txId) {
  const resp = await fetch('/api/people/assign-tx', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ tx_id: txId, person_name: '' }),
  });
  if (resp.ok) {
    showToast('직접 인물 연결을 해제했습니다.');
    openTxModal(txId);
    if (!document.getElementById('tab-people').classList.contains('hidden')) loadPeople();
  }
}

async function cancelTransferFromModal(transferId, txId) {
  if (!confirm('이 내부이체 연결을 취소할까요?')) return;
  const resp = await fetch('/api/transfers/' + transferId + '/cancel', { method: 'POST' });
  if (resp.ok) {
    showToast('내부이체 연결을 취소했습니다.');
    openTxModal(txId);
    loadTransfers();
  }
}

async function markTxSingleInternal(txId) {
  const resp = await fetch('/api/transfers/single/confirm', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ tx_ids: [txId] }),
  });
  const data = await resp.json();
  if (resp.ok && data.ok) {
    showToast('내 계좌 이동으로 표시했습니다.');
    openTxModal(txId);
    if (!document.getElementById('tab-transfers').classList.contains('hidden')) loadTransfers();
  } else {
    alert((data.errors && data.errors.join('\\n')) || data.error || '처리 실패');
  }
}

async function cancelSingleTransferFromModal(txId) {
  if (!confirm('이 내 계좌 이동 표시를 취소할까요?')) return;
  const resp = await fetch('/api/transfers/single/' + txId + '/cancel', { method: 'POST' });
  if (resp.ok) {
    showToast('내 계좌 이동 표시를 취소했습니다.');
    openTxModal(txId);
    if (!document.getElementById('tab-transfers').classList.contains('hidden')) loadTransfers();
  }
}

// ===== Transfers tab =====
function switchTransferSubtab(sub) {
  trSubtab = sub;
  ['recommended', 'compare', 'single', 'history'].forEach(s => {
    document.getElementById('trSub-' + s).classList.toggle('active', s === sub);
    document.getElementById('trView-' + s).classList.toggle('hidden', s !== sub);
  });
  if (sub === 'compare') renderTrCompare();
}

async function loadTransfers() {
  const params = new URLSearchParams();
  const df = document.getElementById('trDateFrom').value;
  const dt = document.getElementById('trDateTo').value;
  const acc = document.getElementById('trAccountId').value;
  if (df) params.set('date_from', df);
  if (dt) params.set('date_to', dt);
  if (acc) params.set('account_id', acc);

  const resp = await fetch('/api/transfers?' + params.toString());
  if (!resp.ok) return;
  trData = await resp.json();

  document.getElementById('trCountRec').textContent = trData.counts.recommended;
  document.getElementById('trCountCmp').textContent = trData.counts.needs_comparison;
  document.getElementById('trCountSingle').textContent = trData.counts.single_candidates || 0;
  document.getElementById('trCountHist').textContent = trData.history.length;
  document.getElementById('navTransferBadge').textContent = trData.counts.pending_total;

  renderTrRecommended();
  renderTrCompare();
  renderTrSingle();
  renderTrHistory();
}

function renderTrRecommended() {
  const body = document.getElementById('trRecBody');
  document.getElementById('trSelectAll').checked = false;
  if (!trData.recommended.length) {
    body.innerHTML = '<tr><td colspan="8" class="muted" style="padding:36px;text-align:center;">조건에 맞는 1:1 추천 후보가 없습니다.</td></tr>';
    updateTrSelection();
    return;
  }
  body.innerHTML = trData.recommended.map((item, idx) => {
    const o = item.out_tx;
    const i = item.in_tx;
    const diffBadge = item.amount_diff_minor > 0
      ? `<div class="acct-sub"><span class="pill pill-warn">${esc(item.amount_diff_formatted)} 차이</span></div>`
      : '';
    return `
      <tr>
        <td style="text-align:center;">
          <input type="checkbox" class="tr-check" data-idx="${idx}" data-out="${o.id}" data-in="${i.id}" data-amt="${item.out_amount_minor}" data-curr="${esc(item.currency)}" data-scale="${item.currency_scale}" onchange="updateTrSelection()" />
        </td>
        <td style="white-space:nowrap;">${esc(o.tx_date.replaceAll('-', '.'))}</td>
        <td>
          <span class="bank-cell">${badgeHtml(o.institution)} <div><strong>${esc(o.institution)}</strong><div class="acct-sub">${esc(o.account_label)}</div></div></span>
        </td>
        <td style="color:var(--primary); font-weight:800; text-align:center;">→</td>
        <td>
          <span class="bank-cell">${badgeHtml(i.institution)} <div><strong>${esc(i.institution)}</strong><div class="acct-sub">${esc(i.account_label)}</div></div></span>
        </td>
        <td class="num-col"><strong>${esc(o.abs_formatted)}</strong>${item.currency === 'KRW' ? '원' : ' ' + esc(item.currency)}${diffBadge}</td>
        <td style="white-space:nowrap;" class="muted">${esc(item.time_diff_label)}</td>
        <td style="text-align:center;"><button type="button" class="btn-sm" onclick="openTxModal(${o.id})" title="원본 상세">&rsaquo;</button></td>
      </tr>
    `;
  }).join('');
  updateTrSelection();
}

function toggleTrSelectAll(master) {
  document.querySelectorAll('.tr-check').forEach(cb => { cb.checked = master.checked; });
  updateTrSelection();
}

function updateTrSelection() {
  const checks = Array.from(document.querySelectorAll('.tr-check:checked'));
  document.getElementById('trSelCount').textContent = checks.length;
  document.getElementById('trRejectBtn').disabled = checks.length === 0;
  const cBtn = document.getElementById('trConfirmBtn');
  cBtn.disabled = checks.length === 0;
  cBtn.textContent = `✓ ${checks.length}건 내부이체로 확인`;

  if (!checks.length) {
    document.getElementById('trSelSum').textContent = '0원';
    return;
  }
  const byCurr = {};
  for (const cb of checks) {
    const c = cb.dataset.curr;
    const sc = parseInt(cb.dataset.scale, 10) || 0;
    const amt = parseInt(cb.dataset.amt, 10) || 0;
    if (!byCurr[c]) byCurr[c] = { sc, sum: 0 };
    byCurr[c].sum += amt;
  }
  document.getElementById('trSelSum').textContent = Object.keys(byCurr).sort().map(c => {
    const f = formatMinorJS(byCurr[c].sum, byCurr[c].sc);
    return c === 'KRW' ? `${f}원` : `${f} ${c}`;
  }).join(' / ');
}

async function submitTrBulk(action) {
  const pairs = Array.from(document.querySelectorAll('.tr-check:checked')).map(cb => [parseInt(cb.dataset.out, 10), parseInt(cb.dataset.in, 10)]);
  if (!pairs.length) return;
  const endpoint = action === 'confirm' ? '/api/transfers/confirm' : '/api/transfers/reject';
  const resp = await fetch(endpoint, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ pairs }),
  });
  const data = await resp.json();
  if (resp.ok && data.ok) {
    showToast(action === 'confirm' ? `${data.saved}건 내부이체로 확인했습니다.` : `${data.saved}건을 이체 아님으로 처리했습니다.`);
    loadTransfers();
  } else {
    alert((data.errors && data.errors.join('\\n')) || data.error || '처리 실패');
  }
}

function renderTrCompare() {
  const container = document.getElementById('trCmpBody');
  const activeGroups = trData.needs_comparison.filter(g => !trSkippedOutIds.has(g.out_tx.id));
  if (!activeGroups.length) {
    if (trSkippedOutIds.size > 0 && trData.needs_comparison.length > 0) {
      container.innerHTML = `<div style="padding:36px;text-align:center;" class="muted">건너뛴 후보 ${trSkippedOutIds.size}건이 있습니다. <button type="button" class="btn-sm" style="margin-left:8px;" onclick="trSkippedOutIds.clear();trCmpIndex=0;renderTrCompare();">건너뛴 항목 다시 보기</button></div>`;
    } else {
      container.innerHTML = '<div style="padding:36px;text-align:center;" class="muted">비교가 필요한 복수 후보가 없습니다.</div>';
    }
    return;
  }
  if (trCmpIndex >= activeGroups.length) trCmpIndex = 0;
  if (trCmpIndex < 0) trCmpIndex = activeGroups.length - 1;
  const g = activeGroups[trCmpIndex];
  const o = g.out_tx;

  const candsHtml = g.candidates.map((c, idx) => {
    const i = c.in_tx;
    const diffText = c.amount_diff_minor > 0
      ? `<span class="pill pill-warn">${esc(c.amount_diff_formatted)} 차이</span>`
      : '<span class="acct-sub">금액 일치</span>';
    return `
      <div class="cmp-cand ${idx === 0 ? 'top' : ''}">
        <span class="cmp-letter">${esc(c.label)}</span>
        <span class="bank-cell">${badgeHtml(i.institution)} <div><strong>${esc(i.institution)}</strong><div class="acct-sub">${esc(i.account_label)}</div></div></span>
        <div><strong>${i.time_reliable ? esc(i.tx_time) : '시각 없음'}</strong><div class="acct-sub" style="color:${idx === 0 ? '#1d63dc' : '#64748b'};">${esc(c.time_diff_label)}</div></div>
        <div style="font-weight:600;">${esc(i.raw_description || i.raw_type)}</div>
        <div class="num-col"><strong class="amt-in">+${esc(i.abs_formatted)}</strong>${i.currency === 'KRW' ? '원' : ' ' + esc(i.currency)}<div>${diffText}</div></div>
        <button type="button" class="${idx === 0 ? 'btn-primary' : ''}" onclick="confirmOnePair(${o.id}, ${i.id})">✓ 후보 ${esc(c.label)} 맞음</button>
        <button type="button" class="btn-sm" onclick="openTxModal(${i.id})" title="입금 거래 원본 확인">&rsaquo;</button>
      </div>
    `;
  }).join('');

  const allPairsJson = esc(JSON.stringify(g.candidates.map(c => [o.id, c.in_tx.id])));
  container.innerHTML = `
    <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:12px; flex-wrap:wrap; gap:10px;">
      <div style="display:flex; align-items:center; gap:10px;">
        <strong style="font-size:18px;">어느 계좌로 보냈나요?</strong>
        <span class="pill pill-warn">후보 ${g.candidate_count}건</span>
        <span class="muted">${esc(g.reason)}</span>
      </div>
      <div style="display:flex; align-items:center; gap:8px;">
        <span class="muted">${trCmpIndex + 1} / ${activeGroups.length}</span>
        <button type="button" class="btn-sm" onclick="trCmpIndex--; renderTrCompare();">&lsaquo;</button>
        <button type="button" class="btn-sm" onclick="trCmpIndex++; renderTrCompare();">&rsaquo;</button>
      </div>
    </div>

    <div class="cmp-source">
      <div>
        <div class="cmp-label">출금 원본</div>
        <span class="bank-cell">${badgeHtml(o.institution)} <div><strong>${esc(o.institution)}</strong><div class="acct-sub">${esc(o.account_label)}</div></div></span>
      </div>
      <div>
        <div class="cmp-label">출금 일시</div>
        <strong>${esc(o.tx_date.replaceAll('-', '.'))} ${o.time_reliable ? esc(o.tx_time) : '(시각 없음)'}</strong>
      </div>
      <div>
        <div class="cmp-label">통장 표시</div>
        <strong>${esc(o.raw_description || o.raw_type)}</strong>
      </div>
      <div class="num-col">
        <div class="cmp-label">출금액</div>
        <strong class="amt-out" style="font-size:19px;">-${esc(o.abs_formatted)}${o.currency === 'KRW' ? '원' : ' ' + esc(o.currency)}</strong>
      </div>
    </div>

    <div style="margin-bottom:8px; font-size:13px;"><strong>입금 후보</strong> <span class="muted">출금 시각과 금액, 통장에 찍힌 이름을 비교해 주세요.</span></div>
    ${candsHtml}

    <div style="margin-top:14px; display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:10px;">
      <span class="muted">ⓘ 화살표(&rsaquo;)를 누르면 해당 거래의 앞뒤 내역과 원본 위치를 볼 수 있어요.</span>
      <div style="display:flex; gap:8px;">
        ${trSkippedOutIds.size ? `<button type="button" class="btn-sm" onclick="trSkippedOutIds.clear();trCmpIndex=0;renderTrCompare();">건너뛴 항목 보기 (${trSkippedOutIds.size})</button>` : ''}
        <button type="button" onclick="trSkippedOutIds.add(${o.id}); renderTrCompare();">건너뛰기</button>
        <button type="button" onclick='rejectAllForSource(${allPairsJson})'>✕ 해당 없음</button>
      </div>
    </div>
  `;
}

async function confirmOnePair(outId, inId) {
  const resp = await fetch('/api/transfers/confirm', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ pairs: [[outId, inId]] }),
  });
  const data = await resp.json();
  if (resp.ok && data.ok) {
    showToast('내부이체로 확인했습니다.');
    loadTransfers();
  } else {
    alert((data.errors && data.errors.join('\\n')) || data.error || '처리 실패');
  }
}

async function rejectAllForSource(pairs) {
  const resp = await fetch('/api/transfers/reject', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ pairs }),
  });
  const data = await resp.json();
  if (resp.ok && data.ok) {
    showToast('해당 없음으로 처리했습니다.');
    loadTransfers();
  } else {
    alert((data.errors && data.errors.join('\\n')) || data.error || '처리 실패');
  }
}

function renderTrSingle() {
  const groupsBox = document.getElementById('trSingleGroups');
  const body = document.getElementById('trSingleBody');
  const selectAll = document.getElementById('trSingleSelectAll');
  if (selectAll) selectAll.checked = false;

  const groups = trData.single_groups || [];
  const items = trData.single_candidates || [];

  groupsBox.innerHTML = groups.map((g, gi) => `
    <button type="button" class="btn-sm" onclick="selectTrSingleGroup(${gi})">
      ${esc(g.institution)} ${esc(g.label)} (${g.count}건) 선택
    </button>
  `).join('');

  if (!items.length) {
    body.innerHTML = '<tr><td colspan="8" class="muted" style="padding:36px;text-align:center;">확인 대기 중인 세이프박스·플러스박스·저금통 거래가 없습니다. 다른 거래는 거래 검색이나 상세 창에서 직접 지정할 수 있습니다.</td></tr>';
    updateTrSingleSelection();
    return;
  }

  body.innerHTML = items.map(item => {
    const t = item.tx;
    const dirLabel = t.direction === 'in' ? '<span class="pill pill-ok">입금</span>' : '<span class="pill pill-warn">출금</span>';
    return `
      <tr>
        <td style="text-align:center;">
          <input type="checkbox" class="tr-single-check"
            data-id="${t.id}"
            data-inst="${esc(t.institution)}"
            data-label="${esc(item.label)}"
            data-amt="${item.abs_amount_minor}"
            data-curr="${esc(item.currency)}"
            data-scale="${item.currency_scale}"
            onchange="updateTrSingleSelection()" />
        </td>
        <td style="white-space:nowrap;">${esc(t.tx_date.replaceAll('-', '.'))}${t.time_reliable && t.tx_time !== '00:00:00' ? `<div class="acct-sub">${esc(t.tx_time)}</div>` : ''}</td>
        <td><span class="bank-cell">${badgeHtml(t.institution)} <div><strong>${esc(t.institution)}</strong><div class="acct-sub">${esc(t.account_label)}</div></div></span></td>
        <td>${dirLabel}</td>
        <td><span class="pill pill-blue">${esc(item.label)}</span></td>
        <td>${esc(t.raw_description || t.raw_type)}</td>
        <td class="num-col ${t.direction === 'in' ? 'amt-in' : 'amt-out'}"><strong>${esc(t.amount_formatted)}</strong>${item.currency === 'KRW' ? '원' : ' ' + esc(item.currency)}</td>
        <td style="text-align:center;"><button type="button" class="btn-sm" onclick="openTxModal(${t.id})" title="원본 상세">&rsaquo;</button></td>
      </tr>
    `;
  }).join('');
  updateTrSingleSelection();
}

function selectTrSingleGroup(groupIdx) {
  const g = (trData.single_groups || [])[groupIdx];
  if (!g) return;
  const idSet = new Set(g.tx_ids || []);
  document.querySelectorAll('.tr-single-check').forEach(cb => {
    cb.checked = idSet.has(parseInt(cb.dataset.id, 10));
  });
  updateTrSingleSelection();
}

function toggleTrSingleSelectAll(master) {
  document.querySelectorAll('.tr-single-check').forEach(cb => { cb.checked = master.checked; });
  updateTrSingleSelection();
}

function updateTrSingleSelection() {
  const checks = Array.from(document.querySelectorAll('.tr-single-check:checked'));
  document.getElementById('trSingleSelCount').textContent = checks.length;
  document.getElementById('trSingleRejectBtn').disabled = checks.length === 0;
  const cBtn = document.getElementById('trSingleConfirmBtn');
  cBtn.disabled = checks.length === 0;
  cBtn.textContent = `✓ ${checks.length}건 내부이체로 확인`;

  if (!checks.length) {
    document.getElementById('trSingleSelSum').textContent = '0원';
    return;
  }
  const byCurr = {};
  for (const cb of checks) {
    const c = cb.dataset.curr;
    const sc = parseInt(cb.dataset.scale, 10) || 0;
    const amt = parseInt(cb.dataset.amt, 10) || 0;
    if (!byCurr[c]) byCurr[c] = { sc, sum: 0 };
    byCurr[c].sum += amt;
  }
  document.getElementById('trSingleSelSum').textContent = Object.keys(byCurr).sort().map(c => {
    const f = formatMinorJS(byCurr[c].sum, byCurr[c].sc);
    return c === 'KRW' ? `${f}원` : `${f} ${c}`;
  }).join(' / ');
}

async function submitTrSingleBulk(action) {
  const tx_ids = Array.from(document.querySelectorAll('.tr-single-check:checked')).map(cb => parseInt(cb.dataset.id, 10));
  if (!tx_ids.length) return;
  const endpoint = action === 'confirm' ? '/api/transfers/single/confirm' : '/api/transfers/single/reject';
  const resp = await fetch(endpoint, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ tx_ids }),
  });
  const data = await resp.json();
  if (resp.ok && data.ok) {
    showToast(action === 'confirm' ? `${data.saved}건을 내 계좌 이동으로 확인했습니다.` : `${data.saved}건을 이체 아님으로 처리했습니다.`);
    loadTransfers();
  } else {
    alert((data.errors && data.errors.join('\\n')) || data.error || '처리 실패');
  }
}

function renderTrHistory() {
  const body = document.getElementById('trHistBody');
  if (!trData.history.length) {
    body.innerHTML = '<tr><td colspan="8" class="muted" style="padding:32px;text-align:center;">처리된 내부이체 내역이 없습니다.</td></tr>';
    return;
  }
  body.innerHTML = trData.history.map(h => {
    const pill = h.status === 'confirmed'
      ? '<span class="pill pill-ok">내부이체 확인</span>'
      : '<span class="pill pill-gray">이체 아님</span>';
    if (h.kind === 'single') {
      const t = h.tx;
      return `
        <tr>
          <td>${pill}</td>
          <td style="white-space:nowrap;">${esc(t.tx_date.replaceAll('-', '.'))}</td>
          <td><span class="bank-cell">${badgeHtml(t.institution)} <span>${esc(t.account_label)}</span></span></td>
          <td style="text-align:center;color:var(--muted);">⇄</td>
          <td><span class="pill pill-blue">${esc(h.label)}</span> <span class="acct-sub">${esc(t.raw_description || '')}</span></td>
          <td class="num-col"><strong>${esc(t.abs_formatted)}</strong>${h.currency === 'KRW' ? '원' : ' ' + esc(h.currency)}</td>
          <td class="muted">단독 지정</td>
          <td><button type="button" class="btn-sm btn-danger-outline" onclick="cancelSingleTransferRow(${h.tx_id})">취소</button></td>
        </tr>
      `;
    }
    const o = h.out_tx;
    const i = h.in_tx;
    const diff = h.amount_diff_minor > 0 ? `<div class="acct-sub">${esc(h.amount_diff_formatted)} 차이</div>` : '';
    return `
      <tr>
        <td>${pill}</td>
        <td style="white-space:nowrap;">${esc(o.tx_date.replaceAll('-', '.'))}</td>
        <td><span class="bank-cell">${badgeHtml(o.institution)} <span>${esc(o.account_label)}</span></span></td>
        <td style="text-align:center;color:var(--muted);">→</td>
        <td><span class="bank-cell">${badgeHtml(i.institution)} <span>${esc(i.account_label)}</span></span></td>
        <td class="num-col"><strong>${esc(o.abs_formatted)}</strong>${h.currency === 'KRW' ? '원' : ' ' + esc(h.currency)}${diff}</td>
        <td class="muted">${esc(h.time_diff_label)}</td>
        <td><button type="button" class="btn-sm btn-danger-outline" onclick="cancelTransferRow(${h.id})">취소</button></td>
      </tr>
    `;
  }).join('');
}

async function cancelTransferRow(id) {
  const resp = await fetch('/api/transfers/' + id + '/cancel', { method: 'POST' });
  if (resp.ok) {
    showToast('처리를 취소했습니다. 합계가 즉시 복원됩니다.');
    loadTransfers();
  }
}

async function cancelSingleTransferRow(txId) {
  const resp = await fetch('/api/transfers/single/' + txId + '/cancel', { method: 'POST' });
  if (resp.ok) {
    showToast('단독 지정 내 계좌 이동을 취소했습니다. 합계가 즉시 복원됩니다.');
    loadTransfers();
  }
}

// ===== Analysis tab (Cases / People) =====
function switchAnalysisSubtab(sub) {
  analysisSubtab = sub;
  document.getElementById('anSub-cases').classList.toggle('active', sub === 'cases');
  document.getElementById('anSub-people').classList.toggle('active', sub === 'people');
  document.getElementById('anView-cases').classList.toggle('hidden', sub !== 'cases');
  document.getElementById('anView-people').classList.toggle('hidden', sub !== 'people');
  reloadAnalysis();
}

function setAnalysisDirection(dir) {
  analysisDirection = dir;
  ['', 'in', 'out'].forEach(d => {
    const el = document.getElementById('anDirBtn-' + d);
    if (el) el.classList.toggle('active', d === dir);
  });
  reloadAnalysis();
}

function reloadAnalysis() {
  if (analysisSubtab === 'cases') loadCases();
  else loadPeople();
}

function debounceLoadCases() {
  clearTimeout(caseDebounce);
  caseDebounce = setTimeout(loadCases, 220);
}

function caseFilterParams() {
  const p = new URLSearchParams();
  p.set('currency', document.getElementById('ppCurrency').value);
  const df = document.getElementById('ppDateFrom').value;
  const dt = document.getElementById('ppDateTo').value;
  const acc = document.getElementById('ppAccountId').value;
  const q = document.getElementById('caseSearch').value.trim();
  if (df) p.set('date_from', df);
  if (dt) p.set('date_to', dt);
  if (acc) p.set('account_id', acc);
  if (analysisDirection) p.set('direction', analysisDirection);
  if (q) p.set('q', q);
  p.set('exclude_internal_transfers', document.getElementById('caseExcludeTransfers').checked ? '1' : '0');
  return p;
}

async function loadCases() {
  const resp = await fetch('/api/cases?' + caseFilterParams().toString());
  if (!resp.ok) return;
  const data = await resp.json();
  caseListData = data.items || [];
  document.getElementById('caseTotalCount').textContent = data.total_cases;
  document.getElementById('caseTotalBadge').textContent = data.total_cases;

  const listEl = document.getElementById('caseList');
  if (!caseListData.length) {
    listEl.innerHTML = '<div class="muted" style="padding:24px;text-align:center;">표시할 사건 태그가 없습니다. 거래 검색에서 #태그를 붙여보세요.</div>';
    document.getElementById('caseDetailCard').innerHTML = '<div class="muted" style="padding:40px;text-align:center;">조건에 맞는 사건이 없습니다.</div>';
    return;
  }

  listEl.innerHTML = caseListData.map(c => {
    const unit = c.currency === 'KRW' ? '원' : ' ' + c.currency;
    const active = c.tag_name === selectedCaseTag ? 'active' : '';
    const badges = `${c.tx_count}건${c.attachment_count ? ` · 📎${c.attachment_count}` : ''}${c.extra_count ? ' · 참고포함' : ''}`;
    return `
      <div class="person-item ${active}" onclick='selectCase(${JSON.stringify(c.tag_name)})'>
        <div class="person-item-main">
          <span class="person-avatar" style="background:#e0f2fe; color:#0369a1;">#</span>
          <div class="person-item-text">
            <div class="person-item-name">#${esc(c.tag_name)}</div>
            <div class="person-item-alias">${esc(badges)}</div>
          </div>
        </div>
        <div class="person-item-vol">${esc(c.volume_formatted)}${esc(unit)}</div>
      </div>
    `;
  }).join('');

  if (!caseListData.some(c => c.tag_name === selectedCaseTag)) {
    selectedCaseTag = caseListData[0].tag_name;
    selectedCaseSubTag = '';
  }
  loadCaseDetail(selectedCaseTag);
}

function selectCase(tagName) {
  selectedCaseTag = tagName;
  selectedCaseSubTag = '';
  document.querySelectorAll('#caseList .person-item').forEach(el => el.classList.remove('active'));
  const idx = caseListData.findIndex(c => c.tag_name === tagName);
  const els = document.querySelectorAll('#caseList .person-item');
  if (idx >= 0 && els[idx]) els[idx].classList.add('active');
  loadCaseDetail(tagName);
}

async function loadCaseDetail(tagName) {
  const p = caseFilterParams();
  p.set('tag', tagName);
  p.set('sort', selectedCaseSort);
  if (selectedCaseSubTag) p.set('sub_tag', selectedCaseSubTag);
  const resp = await fetch('/api/cases/detail?' + p.toString());
  if (!resp.ok) return;
  const d = await resp.json();
  currentCaseDetail = d;
  const s = d.summary;
  const cn = d.case_note || { summary_note: '', extra_items: [] };
  const cs = d.combined_summary || s;
  const unit = d.currency === 'KRW' ? '원' : ' ' + d.currency;

  const extraItemsHtml = (cn.extra_items || []).map(it => `
    <div style="display:flex; gap:6px; align-items:center; margin-bottom:6px; flex-wrap:wrap;">
      <input type="text" class="ce-label" value="${esc(it.label)}" placeholder="항목 (예: 대출 직송금)" style="flex:1; min-width:130px;" />
      <select class="ce-dir">
        <option value="out" ${it.direction === 'out' ? 'selected' : ''}>지출/매입(-)</option>
        <option value="in" ${it.direction === 'in' ? 'selected' : ''}>유입/회수(+)</option>
      </select>
      <input type="text" class="ce-amt" value="${esc(it.amount_formatted)}" placeholder="예: 2억1000만" style="width:130px;" />
      <input type="text" class="ce-note" value="${esc(it.note)}" placeholder="비고" style="width:140px;" />
      <button type="button" class="btn-sm btn-danger-outline" onclick="this.parentElement.remove()">삭제</button>
    </div>
  `).join('');

  const combinedBanner = (cn.extra_items && cn.extra_items.length)
    ? `<div class="case-combined-banner">
        <strong>통장 + 참고 합계</strong>
        <span>입금 <strong class="amt-in">+${esc(cs.in_formatted)}${esc(unit)}</strong></span>
        <span>출금 <strong class="amt-out">-${esc(cs.out_formatted)}${esc(unit)}</strong></span>
        <span>순액 <strong>${esc(cs.net_formatted)}${esc(unit)}</strong></span>
        <span class="muted">(은행 원본 외 참고 항목 ${cn.extra_items.length}건 포함)</span>
      </div>`
    : '';

  const subTagRows = (d.sub_tags || []).map(st => `
    <div class="mini-row clickable ${d.active_sub_tag === st.tag_name ? 'active' : ''}" onclick='toggleCaseSubTag(${JSON.stringify(st.tag_name)})'>
      <span><span class="tag-chip">#${esc(st.tag_name)}</span> <span class="muted">${st.tx_count}건</span></span>
      <span class="num-col" style="font-weight:700;">${esc(st.net_formatted)}${esc(unit)}</span>
    </div>
  `).join('');

  const peopleRows = (d.people_breakdown || []).slice(0, 12).map(pb => `
    <div class="mini-row">
      <span><strong>${esc(pb.name)}</strong> <span class="muted">${pb.tx_count}건</span></span>
      <span class="num-col" style="font-weight:700;">${esc(pb.net_formatted)}${esc(unit)}</span>
    </div>
  `).join('');

  const txRows = (d.transactions || []).map(tx => {
    const tgHtml = (tx.tags || []).filter(t => t !== d.tag_name).map(t => `<span class="tag-chip">#${esc(t)}</span>`).join(' ');
    const attHtml = tx.attachment_count ? `<span class="pill pill-gray">📎 ${tx.attachment_count}</span>` : '';
    return `
      <tr class="clickable" onclick="openTxModal(${tx.id}, event)">
        <td style="text-align:center;" onclick="event.stopPropagation()">
          <input type="checkbox" class="case-tx-check" data-id="${tx.id}" onchange="updateCaseSelection()" />
        </td>
        <td style="white-space:nowrap;">${esc(tx.tx_date.replaceAll('-', '.'))}</td>
        <td><span class="bank-cell">${badgeHtml(tx.institution)} <span>${esc(tx.account_label)}</span></span></td>
        <td>
          <strong>${esc(tx.raw_description || tx.raw_type)}</strong>
          <div class="acct-sub" style="display:flex; flex-wrap:wrap; gap:4px; align-items:center; margin-top:2px;">
            ${tgHtml}${attHtml}${tx.user_memo ? `<span>메모: ${esc(tx.user_memo)}</span>` : ''}
          </div>
        </td>
        <td class="num-col ${tx.direction === 'in' ? 'amt-in' : 'amt-out'}">${esc(tx.amount_formatted)}${esc(unit)}</td>
      </tr>
    `;
  }).join('');

  const allCaseAttCount = (d.case_attachments || []).length + (d.tx_attachments || []).length;
  const exportUrl = '/export.xlsx?q=' + encodeURIComponent('#' + d.tag_name) + (document.getElementById('caseExcludeTransfers').checked ? '&exclude_internal_transfers=1' : '');

  document.getElementById('caseDetailCard').innerHTML = `
    <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:10px;">
      <h2 style="margin:0; font-size:21px; font-weight:800;">#${esc(d.tag_name)} <span class="pill pill-gray">${s.tx_count}건</span></h2>
      <a href="${esc(exportUrl)}" class="btn-sm" style="text-decoration:none; border:1px solid var(--border); border-radius:8px; padding:6px 12px; color:var(--text); background:#fff;">↓ 이 사건 엑셀</a>
    </div>

    <div class="metric-cards">
      <div class="metric-card">
        <span class="metric-label">↙ 통장 총입금 (${s.in_count}건)</span>
        <span class="metric-val amt-in">+${esc(s.in_formatted)}${esc(unit)}</span>
      </div>
      <div class="metric-card">
        <span class="metric-label">↗ 통장 총출금 (${s.out_count}건)</span>
        <span class="metric-val amt-out">-${esc(s.out_formatted)}${esc(unit)}</span>
      </div>
      <div class="metric-card active">
        <span class="metric-label">통장 순현금흐름</span>
        <span class="metric-val">${esc(s.net_formatted)}${esc(unit)}</span>
      </div>
    </div>

    ${combinedBanner}

    <details class="case-extra-box" ${cn.summary_note || (cn.extra_items && cn.extra_items.length) ? 'open' : ''}>
      <summary style="cursor:pointer; font-weight:700; font-size:13.5px; color:#1e40af;">
        사건 메모 · 통장 외 참고 금액 (예: 대출 직송금, 보증금 승계, 계약 총액 대조)
      </summary>
      <div style="margin-top:10px;">
        <textarea id="caseSummaryNote" rows="2" style="width:100%; margin-bottom:10px;" placeholder="예: 매매계약 총액 5억4,700만원 (통장 출금 3억3,700만원 + 대출 직송금 2억1,000만원)">${esc(cn.summary_note || '')}</textarea>
        <div id="caseExtraRows">${extraItemsHtml}</div>
        <div style="display:flex; gap:8px; margin-top:6px; flex-wrap:wrap;">
          <button type="button" class="btn-sm" onclick="addCaseExtraRow()">+ 참고 항목 추가</button>
          <button type="button" class="btn-primary btn-sm" onclick='saveCaseNoteForm(${JSON.stringify(d.tag_name)})'>저장</button>
        </div>
      </div>
    </details>

    <div class="sub-grid-2">
      <details class="mini-card" ${d.active_sub_tag ? 'open' : ''}>
        <summary>
          <span>항목(세부 태그)별 소계 <span class="muted" style="font-weight:600;">${(d.sub_tags || []).length}개</span>${d.active_sub_tag ? ` <span class="tag-chip active">#${esc(d.active_sub_tag)}</span>` : ''}</span>
          <span style="display:inline-flex; align-items:center; gap:6px;">
            ${d.active_sub_tag ? `<button type="button" class="btn-sm" onclick="event.preventDefault(); event.stopPropagation(); toggleCaseSubTag('');">필터 해제</button>` : ''}
            <span class="fold-caret"></span>
          </span>
        </summary>
        ${subTagRows || '<div class="muted" style="font-size:12.5px;">함께 붙은 다른 태그가 없습니다.</div>'}
      </details>
      <details class="mini-card">
        <summary>
          <span>관련 인물 · 거래처별 소계 <span class="muted" style="font-weight:600;">${(d.people_breakdown || []).length}곳</span></span>
          <span class="fold-caret"></span>
        </summary>
        ${peopleRows || '<div class="muted" style="font-size:12.5px;">거래가 없습니다.</div>'}
      </details>
    </div>

    <details class="mini-card" style="margin-bottom:14px;" ${allCaseAttCount > 0 ? 'open' : ''}>
      <summary>
        <span>증빙 파일 <span class="muted" style="font-weight:600;">${allCaseAttCount}건</span></span>
        <span style="display:inline-flex; align-items:center; gap:8px;">
          <label class="btn-sm" style="border:1px solid var(--border); border-radius:8px; padding:4px 10px; cursor:pointer; background:#fff; font-weight:600;" onclick="event.stopPropagation()">
            + 사건 증빙 업로드 (JPG/PNG/PDF)
            <input type="file" multiple accept=".jpg,.jpeg,.png,.webp,.gif,.heic,.pdf" style="display:none;" onchange='uploadCaseAttachments(${JSON.stringify(d.tag_name)}, this.files)' />
          </label>
          <span class="fold-caret"></span>
        </span>
      </summary>
      ${renderAttachmentGallery(d.case_attachments || [], 'deleteCaseAttachment')}
      ${(d.tx_attachments && d.tx_attachments.length)
        ? `<div class="muted" style="font-size:12px; margin-top:10px; font-weight:700;">연결된 거래별 증빙 (${d.tx_attachments.length}건)</div>${renderAttachmentGallery(d.tx_attachments, '')}`
        : ''}
    </details>

    <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:8px; flex-wrap:wrap; gap:8px;">
      <strong style="font-size:15px;">사건 거래내역 <span style="color:var(--primary);">${(d.transactions || []).length}건</span>${d.active_sub_tag ? ` <span class="tag-chip active">#${esc(d.active_sub_tag)}</span>` : ''}</strong>
      <select onchange="selectedCaseSort=this.value; loadCaseDetail(selectedCaseTag);">
        <option value="date_asc" ${selectedCaseSort === 'date_asc' ? 'selected' : ''}>오래된순 (흐름)</option>
        <option value="date_desc" ${selectedCaseSort === 'date_desc' ? 'selected' : ''}>최신순</option>
        <option value="amount_desc" ${selectedCaseSort === 'amount_desc' ? 'selected' : ''}>금액 큰순</option>
        <option value="amount_asc" ${selectedCaseSort === 'amount_asc' ? 'selected' : ''}>금액 작은순</option>
      </select>
    </div>

    <div class="table-wrap">
      <table>
        <thead>
          <tr>
            <th style="width:38px; text-align:center;"><input type="checkbox" id="caseTxSelectAll" onclick="toggleCaseSelectAll(this)" /></th>
            <th style="width:105px;">거래일</th>
            <th style="width:170px;">내 계좌</th>
            <th>내용 / 세부 태그 / 메모</th>
            <th class="num-col" style="width:145px;">거래 금액</th>
          </tr>
        </thead>
        <tbody>
          ${txRows || '<tr><td colspan="5" class="muted" style="padding:28px;text-align:center;">해당 조건의 거래가 없습니다.</td></tr>'}
        </tbody>
      </table>
    </div>
    <div class="pp-sel-bar">
      <span><strong style="color:var(--primary);"><span id="caseSelCount">0</span>건</strong> 선택</span>
      <div style="display:flex; gap:8px;">
        <button type="button" class="btn-sm" id="caseTagAddBtn" onclick="openBulkTagModal('case', 'add')" disabled># 태그 추가</button>
        <button type="button" class="btn-sm" id="caseTagRemoveBtn" onclick="openBulkTagModal('case', 'remove')" disabled># 태그 삭제</button>
      </div>
    </div>
  `;
  updateCaseSelection();
}

function toggleCaseSubTag(sub) {
  selectedCaseSubTag = (selectedCaseSubTag === sub) ? '' : sub;
  loadCaseDetail(selectedCaseTag);
}

function addCaseExtraRow() {
  const box = document.getElementById('caseExtraRows');
  const row = document.createElement('div');
  row.style.cssText = 'display:flex; gap:6px; align-items:center; margin-bottom:6px; flex-wrap:wrap;';
  row.innerHTML = `
    <input type="text" class="ce-label" placeholder="항목 (예: 대출 직송금)" style="flex:1; min-width:130px;" />
    <select class="ce-dir">
      <option value="out">지출/매입(-)</option>
      <option value="in">유입/회수(+)</option>
    </select>
    <input type="text" class="ce-amt" placeholder="예: 2억1000만" style="width:130px;" />
    <input type="text" class="ce-note" placeholder="비고" style="width:140px;" />
    <button type="button" class="btn-sm btn-danger-outline" onclick="this.parentElement.remove()">삭제</button>
  `;
  box.appendChild(row);
}

async function saveCaseNoteForm(tagName) {
  const summary_note = document.getElementById('caseSummaryNote').value;
  const extra_items = [];
  document.querySelectorAll('#caseExtraRows > div').forEach(div => {
    const label = div.querySelector('.ce-label').value.trim();
    const direction = div.querySelector('.ce-dir').value;
    const amount = div.querySelector('.ce-amt').value.trim();
    const note = div.querySelector('.ce-note').value.trim();
    if (label && amount) extra_items.push({ label, direction, amount, note });
  });
  const resp = await fetch('/api/cases/note', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({
      tag_name: tagName,
      summary_note,
      extra_items,
      currency: document.getElementById('ppCurrency').value,
    }),
  });
  const data = await resp.json();
  if (resp.ok && data.ok) {
    showToast('사건 메모와 참고 금액을 저장했습니다.');
    loadCases();
  } else {
    alert(data.error || '저장 실패');
  }
}

async function uploadCaseAttachments(tagName, files) {
  if (!files || !files.length) return;
  const fd = new FormData();
  fd.append('case_tag', tagName);
  for (const f of files) fd.append('files', f);
  const resp = await fetch('/api/attachments', { method: 'POST', body: fd });
  const data = await resp.json();
  if (resp.ok && data.ok) {
    showToast(`사건 증빙 ${data.saved.length}건을 올렸습니다.`);
    loadCases();
  } else {
    alert(data.error || '업로드 실패');
  }
}

async function deleteCaseAttachment(attId) {
  if (!confirm('이 사건 증빙 파일을 삭제할까요?')) return;
  const resp = await fetch('/api/attachments/' + attId + '/delete', { method: 'POST' });
  if (resp.ok) {
    showToast('사건 증빙 파일을 삭제했습니다.');
    loadCases();
  }
}

function toggleCaseSelectAll(master) {
  document.querySelectorAll('.case-tx-check').forEach(cb => { cb.checked = master.checked; });
  updateCaseSelection();
}

function updateCaseSelection() {
  const allChecks = Array.from(document.querySelectorAll('.case-tx-check'));
  const checked = allChecks.filter(cb => cb.checked);
  const cnt = document.getElementById('caseSelCount');
  if (cnt) cnt.textContent = checked.length;
  const m = document.getElementById('caseTxSelectAll');
  if (m) m.checked = allChecks.length > 0 && checked.length === allChecks.length;
  const aBtn = document.getElementById('caseTagAddBtn');
  const rBtn = document.getElementById('caseTagRemoveBtn');
  if (aBtn) aBtn.disabled = checked.length === 0;
  if (rBtn) rBtn.disabled = checked.length === 0;
}

// ===== People subtab =====
function debounceLoadPeople() {
  clearTimeout(ppDebounce);
  ppDebounce = setTimeout(loadPeople, 220);
}

function onPeopleCurrencyChange() {
  const curr = document.getElementById('ppCurrency').value;
  const isUsd = curr !== 'KRW';
  document.getElementById('ppMinVol').disabled = isUsd;
  document.getElementById('ppUsdNotice').classList.toggle('hidden', !isUsd);
  reloadAnalysis();
}

function peopleFilterParams() {
  const p = new URLSearchParams();
  p.set('currency', document.getElementById('ppCurrency').value);
  p.set('min_volume_minor', document.getElementById('ppMinVol').value);
  const q = document.getElementById('ppSearch').value.trim();
  if (q) p.set('q', q);
  const df = document.getElementById('ppDateFrom').value;
  const dt = document.getElementById('ppDateTo').value;
  const acc = document.getElementById('ppAccountId').value;
  const tg = document.getElementById('ppTagFilter') ? document.getElementById('ppTagFilter').value : '';
  if (df) p.set('date_from', df);
  if (dt) p.set('date_to', dt);
  if (acc) p.set('account_id', acc);
  if (tg) p.set('tag', tg);
  if (analysisDirection) p.set('direction', analysisDirection);
  if (document.getElementById('ppShowHidden').checked) p.set('show_hidden', '1');
  return p;
}

async function loadPeople() {
  const resp = await fetch('/api/people?' + peopleFilterParams().toString());
  if (!resp.ok) return;
  const data = await resp.json();
  ppListData = data.items || [];
  ppChoices = data.all_people_choices || [];
  document.getElementById('ppTotalCount').textContent = data.total_people;
  document.getElementById('ppHiddenCount').textContent = data.hidden_count || 0;

  const listEl = document.getElementById('ppList');
  if (!ppListData.length) {
    listEl.innerHTML = '<div class="muted" style="padding:24px;text-align:center;">조건에 맞는 인물 후보가 없습니다.</div>';
    document.getElementById('ppDetailCard').innerHTML = '<div class="muted" style="padding:40px;text-align:center;">표시할 인물이 없습니다. 금액 필터를 낮추거나 이름을 검색해 보세요.</div>';
    return;
  }

  listEl.innerHTML = ppListData.map(p => {
    const unit = p.currency === 'KRW' ? '원' : ' ' + p.currency;
    const aliasText = (p.aliases && p.aliases.length > 1)
      ? `${p.aliases[0]} 외 ${p.aliases.length - 1}개`
      : (p.aliases && p.aliases[0] && p.aliases[0] !== p.display_name ? p.aliases[0] : `${p.tx_count}건`);
    const active = p.key === selectedPersonKey ? 'active' : '';
    return `
      <div class="person-item ${active}" onclick='selectPerson(${JSON.stringify(p.key)})'>
        <div class="person-item-main">
          <span class="person-avatar">${esc(p.display_name.slice(0, 1))}</span>
          <div class="person-item-text">
            <div class="person-item-name">${p.is_favorite ? '<span style="color:#f59e0b;">★</span>' : ''} ${esc(p.display_name)}${p.is_hidden ? ' <span class="pill pill-gray">숨김</span>' : ''}</div>
            <div class="person-item-alias">${esc(aliasText)}</div>
          </div>
        </div>
        <div class="person-item-vol">${esc(p.volume_formatted)}${esc(unit)}</div>
      </div>
    `;
  }).join('');

  const stillExists = ppListData.some(p => p.key === selectedPersonKey);
  if (!stillExists) {
    selectedPersonKey = ppListData[0].key;
    selectedPersonDir = '';
  }
  loadPersonDetail(selectedPersonKey);
}

function selectPerson(key) {
  selectedPersonKey = key;
  selectedPersonDir = '';
  document.querySelectorAll('.person-item').forEach(el => el.classList.remove('active'));
  loadPeopleDetailOnly(key);
  // Highlight without refetching whole list
  const items = Array.from(document.querySelectorAll('.person-item'));
  const idx = ppListData.findIndex(p => p.key === key);
  if (idx >= 0 && items[idx]) items[idx].classList.add('active');
}

function loadPeopleDetailOnly(key) {
  loadPersonDetail(key);
}

async function loadPersonDetail(key) {
  const p = peopleFilterParams();
  p.set('key', key);
  if (selectedPersonDir) p.set('direction', selectedPersonDir);
  const resp = await fetch('/api/people/detail?' + p.toString());
  if (!resp.ok) return;
  const d = await resp.json();
  currentPeopleDetail = d;
  const s = d.summary;
  const unit = d.currency === 'KRW' ? '원' : ' ' + d.currency;

  const aliasesHtml = (d.aliases && d.aliases.length)
    ? d.aliases.map(a => `<span class="alias-chip">${esc(a.alias_raw)}</span>`).join(' ')
    : '<span class="muted">별칭 미등록 (자동 묶음)</span>';

  const txRows = (d.transactions || []).map(tx => {
    const tgHtml = (tx.tags || []).map(t => `<span class="tag-chip">#${esc(t)}</span>`).join(' ');
    const attHtml = tx.attachment_count ? `<span class="pill pill-gray">📎 ${tx.attachment_count}</span>` : '';
    return `
    <tr class="clickable" onclick="openTxModal(${tx.id}, event)">
      <td style="text-align:center;" onclick="event.stopPropagation()">
        <input type="checkbox" class="pp-tx-check" data-id="${tx.id}" onchange="updatePpSelection()" />
      </td>
      <td style="white-space:nowrap;">${esc(tx.tx_date.replaceAll('-', '.'))}</td>
      <td><span class="bank-cell">${badgeHtml(tx.institution)} <span>${esc(tx.account_label)}</span></span></td>
      <td>${esc(tx.raw_description || tx.raw_type)}${tgHtml || attHtml || tx.user_memo ? `<div class="acct-sub" style="display:flex;flex-wrap:wrap;gap:4px;align-items:center;margin-top:2px;">${tgHtml}${attHtml}${tx.user_memo ? `<span>메모: ${esc(tx.user_memo)}</span>` : ''}</div>` : ''}</td>
      <td class="num-col ${tx.direction === 'in' ? 'amt-in' : 'amt-out'}">${esc(tx.amount_formatted)}${esc(unit)}</td>
      <td style="text-align:center;" onclick="event.stopPropagation()">
        <button type="button" class="btn-sm" onclick='openSplitModal(${tx.id}, ${JSON.stringify(d.key)}, ${JSON.stringify(tx.raw_description || tx.raw_type)})'>분리</button>
      </td>
    </tr>
  `;
  }).join('');

  document.getElementById('ppDetailCard').innerHTML = `
    <div style="display:flex; justify-content:space-between; align-items:flex-start; gap:12px; flex-wrap:wrap;">
      <div>
        <div style="display:flex; align-items:center; gap:8px; flex-wrap:wrap;">
          <button type="button" class="star-btn ${d.is_favorite ? 'on' : ''}" onclick='toggleFavorite(${JSON.stringify(d.key)})' title="즐겨찾기">★</button>
          <h2 style="margin:0; font-size:21px; font-weight:800;">${esc(d.display_name)}</h2>
          <span class="muted" style="margin-left:4px;">별칭</span>
          ${aliasesHtml}
        </div>
      </div>
      <div style="display:flex; gap:8px;">
        <button type="button" class="btn-sm" onclick='toggleHidePerson(${JSON.stringify(d.key)})'>${d.is_hidden ? '숨김 해제' : '목록에서 숨기기'}</button>
        <button type="button" class="btn-sm" onclick="openAliasModal()">+ 별칭 합치기</button>
      </div>
    </div>

    <div class="metric-cards">
      <button type="button" class="metric-card ${selectedPersonDir === 'in' ? 'active' : ''}" onclick="setPersonDir('in')">
        <span class="metric-label">↙ 총입금 (${s.in_count}건) &rsaquo;</span>
        <span class="metric-val amt-in">+${esc(s.in_formatted)}${esc(unit)}</span>
      </button>
      <button type="button" class="metric-card ${selectedPersonDir === 'out' ? 'active' : ''}" onclick="setPersonDir('out')">
        <span class="metric-label">↗ 총출금 (${s.out_count}건) &rsaquo;</span>
        <span class="metric-val amt-out">-${esc(s.out_formatted)}${esc(unit)}</span>
      </button>
      <button type="button" class="metric-card ${selectedPersonDir === '' ? 'active' : ''}" onclick="setPersonDir('')">
        <span class="metric-label">순입금 (입금 − 출금) &rsaquo;</span>
        <span class="metric-val">${esc(s.net_formatted)}${esc(unit)}</span>
      </button>
    </div>

    <div class="muted" style="margin-top:-8px; margin-bottom:14px;">
      누적 거래액 <strong>${esc(s.volume_formatted)}${esc(unit)}</strong> · 순입금은 단순 차액이며 대여금·미회수금·증여액으로 자동 해석하지 않습니다.
    </div>

    <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:8px; flex-wrap:wrap; gap:8px;">
      <strong style="font-size:15px;">거래내역 <span style="color:var(--primary);">${(d.transactions || []).length}건</span></strong>
      <select onchange="setPersonDir(this.value)">
        <option value="" ${selectedPersonDir === '' ? 'selected' : ''}>입출금 전체</option>
        <option value="in" ${selectedPersonDir === 'in' ? 'selected' : ''}>입금만</option>
        <option value="out" ${selectedPersonDir === 'out' ? 'selected' : ''}>출금만</option>
      </select>
    </div>

    <div class="table-wrap">
      <table>
        <thead>
          <tr>
            <th style="width:38px; text-align:center;"><input type="checkbox" id="ppTxSelectAll" onclick="togglePpSelectAll(this)" /></th>
            <th style="width:110px;">거래일</th>
            <th style="width:170px;">내 계좌</th>
            <th>통장 표시</th>
            <th class="num-col" style="width:150px;">거래 금액</th>
            <th style="width:80px; text-align:center;">인물 분리</th>
          </tr>
        </thead>
        <tbody>
          ${txRows || '<tr><td colspan="6" class="muted" style="padding:28px;text-align:center;">해당 조건의 근거 거래가 없습니다.</td></tr>'}
        </tbody>
      </table>
    </div>
    <div class="pp-sel-bar">
      <span><strong style="color:var(--primary);"><span id="ppSelCount">0</span>건</strong> 선택</span>
      <div style="display:flex; gap:8px;">
        <button type="button" class="btn-sm" id="ppTagAddBtn" onclick="openBulkTagModal('people', 'add')" disabled># 태그 추가</button>
        <button type="button" class="btn-sm" id="ppTagRemoveBtn" onclick="openBulkTagModal('people', 'remove')" disabled># 태그 삭제</button>
      </div>
    </div>
    <div class="muted" style="margin-top:10px;">
      ⓘ 다른 사람의 거래가 섞여 있으면 해당 줄에서 <strong>분리</strong>를 누르세요. 원본 거래는 그대로 남습니다.
    </div>
  `;
  updatePpSelection();
}

function togglePpSelectAll(master) {
  document.querySelectorAll('.pp-tx-check').forEach(cb => { cb.checked = master.checked; });
  updatePpSelection();
}

function updatePpSelection() {
  const allChecks = Array.from(document.querySelectorAll('.pp-tx-check'));
  const checked = allChecks.filter(cb => cb.checked);
  const cntEl = document.getElementById('ppSelCount');
  if (cntEl) cntEl.textContent = checked.length;
  const master = document.getElementById('ppTxSelectAll');
  if (master) master.checked = allChecks.length > 0 && checked.length === allChecks.length;
  const aBtn = document.getElementById('ppTagAddBtn');
  const rBtn = document.getElementById('ppTagRemoveBtn');
  if (aBtn) aBtn.disabled = checked.length === 0;
  if (rBtn) rBtn.disabled = checked.length === 0;
}

function setPersonDir(dir) {
  selectedPersonDir = dir;
  if (selectedPersonKey) loadPersonDetail(selectedPersonKey);
}

async function toggleFavorite(key) {
  const resp = await fetch('/api/people/favorite', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ key }),
  });
  const d = await resp.json();
  if (resp.ok && d.ok) {
    selectedPersonKey = d.person_key;
    loadPeople();
  }
}

async function toggleHidePerson(key) {
  const resp = await fetch('/api/people/hide', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ key }),
  });
  const d = await resp.json();
  if (resp.ok && d.ok) {
    showToast(d.is_hidden ? '목록에서 숨겼습니다. (숨긴 인물 보기에서 복구 가능)' : '숨김을 해제했습니다.');
    selectedPersonKey = d.is_hidden ? '' : d.person_key;
    loadPeople();
  }
}

function openAddPersonModal() {
  document.getElementById('newPersonName').value = '';
  openModal('addPersonModal');
}

async function submitNewPerson() {
  const name = document.getElementById('newPersonName').value.trim();
  if (!name) return;
  const resp = await fetch('/api/people/create', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ display_name: name }),
  });
  const d = await resp.json();
  if (resp.ok && d.ok) {
    closeModal('addPersonModal');
    selectedPersonKey = d.person_key;
    showToast(`'${name}'을(를) 추가했습니다.`);
    loadPeople();
  } else {
    alert(d.error || '추가 실패');
  }
}

function openAliasModal() {
  if (!currentPeopleDetail) return;
  const d = currentPeopleDetail;
  const existing = (d.aliases || []).map(a => `
    <div style="display:flex; justify-content:space-between; align-items:center; padding:6px 10px; border:1px solid #e2e8f0; border-radius:8px; margin-bottom:6px;">
      <span>${esc(a.alias_raw)}</span>
      <button type="button" class="btn-sm btn-danger-outline" onclick="doRemoveAlias(${a.id})">해제</button>
    </div>
  `).join('');

  const options = ppChoices
    .filter(c => c.key !== d.key)
    .map(c => `<option value="${esc(c.key)}">${esc(c.display_name)} (${c.tx_count}건)</option>`)
    .join('');

  document.getElementById('aliasModalBody').innerHTML = `
    <div style="margin-bottom:14px;">
      <strong>대상 인물:</strong> ${esc(d.display_name)}
    </div>
    <div style="margin-bottom:14px;">
      <label class="muted" style="display:block; margin-bottom:5px;">기존 인물/표기를 이 인물로 합치기</label>
      <div style="display:flex; gap:8px;">
        <select id="mergeSelect" style="flex:1;">
          <option value="">선택하세요...</option>
          ${options}
        </select>
        <button type="button" class="btn-primary" onclick="doMergeAliasFromSelect()">합치기</button>
      </div>
    </div>
    <div style="margin-bottom:16px;">
      <label class="muted" style="display:block; margin-bottom:5px;">또는 별칭 직접 입력</label>
      <div style="display:flex; gap:8px;">
        <input type="text" id="mergeTextInput" placeholder="예: 엄마(국민), 어머니" style="flex:1;" />
        <button type="button" class="btn-primary" onclick="doMergeAliasFromText()">추가</button>
      </div>
    </div>
    <div style="padding-top:12px; border-top:1px solid var(--border);">
      <strong style="font-size:13.5px; display:block; margin-bottom:8px;">등록된 별칭 (해제하면 자동 분리)</strong>
      ${existing || '<div class="muted">아직 등록된 별칭이 없습니다.</div>'}
    </div>
  `;
  openModal('aliasModal');
}

async function doMergeAliasFromSelect() {
  const val = document.getElementById('mergeSelect').value;
  if (!val) return;
  await submitMergeAlias(val);
}

async function doMergeAliasFromText() {
  const val = document.getElementById('mergeTextInput').value.trim();
  if (!val) return;
  await submitMergeAlias(val);
}

async function submitMergeAlias(aliasVal) {
  const resp = await fetch('/api/people/merge-alias', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ target_key: currentPeopleDetail.key, alias: aliasVal }),
  });
  const d = await resp.json();
  if (resp.ok && d.ok) {
    selectedPersonKey = d.person_key;
    closeModal('aliasModal');
    showToast(`별칭 '${d.alias}'을(를) 합쳤습니다.`);
    loadPeople();
  } else {
    alert(d.error || '합치기 실패');
  }
}

async function doRemoveAlias(aliasId) {
  const resp = await fetch('/api/people/remove-alias/' + aliasId, { method: 'POST' });
  if (resp.ok) {
    closeModal('aliasModal');
    showToast('별칭을 해제했습니다.');
    loadPeople();
  }
}

function openSplitModal(txId, currentKey, desc) {
  document.getElementById('splitModalBody').innerHTML = `
    <p style="margin:0 0 12px; font-size:13.5px;">선택 거래: <strong>${esc(desc)}</strong></p>
    <div style="display:flex; flex-direction:column; gap:12px;">
      <button type="button" class="btn-danger-outline" style="justify-content:flex-start; padding:12px 14px;" onclick='doSplitTx(${txId}, ${JSON.stringify(currentKey)}, "")'>
        ✕ 이 인물에서 빼기 (합계에서만 제외, 원본 유지)
      </button>
      <div style="border:1px solid var(--border); border-radius:10px; padding:12px 14px;">
        <div style="font-weight:700; font-size:13.5px; margin-bottom:6px;">→ 다른 인물로 옮기기</div>
        <div style="display:flex; gap:8px;">
          <input type="text" id="splitTargetName" placeholder="새 이름 또는 기존 인물 (예: 김민수(중개인))" style="flex:1;" />
          <button type="button" class="btn-primary" onclick='doSplitTxMove(${txId}, ${JSON.stringify(currentKey)})'>옮기기</button>
        </div>
      </div>
    </div>
  `;
  openModal('splitModal');
}

async function doSplitTxMove(txId, currentKey) {
  const target = document.getElementById('splitTargetName').value.trim();
  if (!target) { showToast('옮길 인물 이름을 입력해 주세요.'); return; }
  await doSplitTx(txId, currentKey, target);
}

async function doSplitTx(txId, currentKey, targetName) {
  const resp = await fetch('/api/people/split-tx', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ tx_id: txId, current_key: currentKey, target_person_name: targetName }),
  });
  if (resp.ok) {
    closeModal('splitModal');
    showToast(targetName ? `'${targetName}'(으)로 옮겼습니다.` : '이 인물에서 분리했습니다.');
    loadPeople();
  }
}

// ===== Files & Account Meta =====
async function handleUpload(e) {
  e.preventDefault();
  const btn = document.getElementById('uploadBtn');
  const box = document.getElementById('uploadResults');
  btn.disabled = true;
  btn.textContent = '처리 중...';
  const fd = new FormData(document.getElementById('uploadForm'));
  try {
    const resp = await fetch('/api/import', { method: 'POST', body: fd });
    const data = await resp.json();
    box.innerHTML = (data.results || []).map(r => {
      if (r.status === 'imported') {
        const bal = r.balance_ok === true ? ' · 잔액 연속성 OK' : (r.balance_ok === false ? ` · 잔액 불일치 ${r.balance_mismatch_count}건` : '');
        return `<div class="res-item res-ok"><strong>${esc(r.filename)}</strong> (${esc(r.institution)}) — 신규 ${r.inserted_count}건, 중복 제외 ${r.skipped_dup_count}건${bal}</div>`;
      } else if (r.status === 'already_imported') {
        return `<div class="res-item res-dup"><strong>${esc(r.filename)}</strong> — 이미 등록된 동일한 파일입니다.</div>`;
      }
      return `<div class="res-item res-err"><strong>${esc(r.filename)}</strong> — 오류: ${esc(r.error)}</div>`;
    }).join('');
    if (data.any_imported) {
      setTimeout(() => window.location.href = '/?tab=files', 1000);
    }
  } finally {
    btn.disabled = false;
    btn.textContent = '가져오기';
  }
}

async function saveAccountMeta(accId) {
  const alias = document.getElementById('acc-alias-' + accId).value.trim();
  const isOwn = document.getElementById('acc-own-' + accId).checked;
  const resp = await fetch('/api/accounts/' + accId, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ alias, is_own_account: isOwn }),
  });
  if (resp.ok) {
    showToast('계좌 정보를 저장했습니다.');
  } else {
    showToast('저장 실패');
  }
}

async function saveOwnerNames() {
  const val = document.getElementById('ownerNamesInput').value.trim();
  const st = document.getElementById('ownerNamesStatus');
  const resp = await fetch('/api/settings/owner-names', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ owner_names: val }),
  });
  if (resp.ok) {
    st.textContent = '저장 완료!';
    showToast('본인 이름 설정을 저장했습니다.');
  } else {
    st.textContent = '저장 실패';
  }
}

async function uploadTxAttachments(txId, files) {
  if (!files || !files.length) return;
  const fd = new FormData();
  fd.append('tx_id', String(txId));
  for (const f of files) fd.append('files', f);
  const resp = await fetch('/api/attachments', { method: 'POST', body: fd });
  const data = await resp.json();
  if (resp.ok && data.ok) {
    showToast(`증빙 ${data.saved.length}건을 첨부했습니다.`);
    syncInlineAttBadge(txId, (data.count || 0));
    openTxModal(txId);
    if (!document.getElementById('tab-people').classList.contains('hidden')) reloadAnalysis();
  } else {
    alert(data.error || '파일 첨부 실패');
  }
}

async function deleteTxAttachment(attId) {
  if (!confirm('이 증빙 파일을 삭제할까요? (로컬 저장 파일도 함께 삭제됩니다.)')) return;
  const resp = await fetch('/api/attachments/' + attId + '/delete', { method: 'POST' });
  const data = await resp.json();
  if (resp.ok && data.ok) {
    showToast('증빙 파일을 삭제했습니다.');
    if (data.tx_id) {
      syncInlineAttBadge(data.tx_id, data.tx_att_count || 0);
      openTxModal(data.tx_id);
    }
    if (!document.getElementById('tab-people').classList.contains('hidden')) reloadAnalysis();
  }
}

function syncInlineAttBadge(txId, count) {
  const el = document.getElementById('att-badge-' + txId);
  if (!el) return;
  el.innerHTML = count > 0 ? `<span class="pill pill-gray" title="증빙 ${count}건">📎 ${count}</span> ` : '';
}


const BANK_GUIDES = {{ bank_guides_json|safe }};
let stagedFiles = [];

function triggerFilePicker() {
  const inp = document.getElementById('hiddenFileInput');
  if (!inp) return;
  inp.value = '';
  inp.click();
}

const dz = document.getElementById('dropZone');
if (dz) {
  ['dragenter', 'dragover'].forEach(ev => dz.addEventListener(ev, e => {
    e.preventDefault();
    dz.classList.add('dragover');
  }));
  ['dragleave', 'drop'].forEach(ev => dz.addEventListener(ev, e => {
    e.preventDefault();
    dz.classList.remove('dragover');
  }));
  dz.addEventListener('drop', e => {
    if (e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files.length) {
      handleFilesSelected(e.dataTransfer.files);
    }
  });
}

function openBankGuide(bankId) {
  const b = BANK_GUIDES.find(x => x.id === bankId);
  if (!b) return;
  const badge = document.getElementById('guideBadge');
  badge.textContent = b.badge;
  badge.style.background = b.bg;
  badge.style.color = b.fg;
  document.getElementById('guideTitle').textContent = b.name + ' 거래내역 다운로드';
  document.getElementById('guideSubtitle').textContent = b.subtitle;
  document.getElementById('guideOfficialLink').href = b.official_url;
  document.getElementById('guideLeftTitle').textContent = b.left_title;
  document.getElementById('guideRightTitle').textContent = b.right_title;
  document.getElementById('guideLeftSteps').innerHTML = b.left_steps.map((s, idx) =>
    `<li><span class="guide-num">${idx + 1}</span><span>${esc(s)}</span></li>`
  ).join('');
  const offset = b.left_steps.length;
  document.getElementById('guideRightSteps').innerHTML = b.right_steps.map((s, idx) =>
    `<li><span class="guide-num">${offset + idx + 1}</span><span>${esc(s)}</span></li>`
  ).join('');
  document.getElementById('guideFormatNote').textContent = 'ⓘ 파일 형식: ' + b.format_note;
  document.getElementById('viewStep1').classList.add('hidden');
  document.getElementById('viewStep2').classList.add('hidden');
  document.getElementById('viewBankGuide').classList.remove('hidden');
  window.scrollTo({ top: 0, behavior: 'smooth' });
}

function closeBankGuide() {
  document.getElementById('viewBankGuide').classList.add('hidden');
  document.getElementById('viewStep1').classList.remove('hidden');
}

async function handleFilesSelected(fileList) {
  const incoming = Array.from(fileList || []).filter(f => /\\.(xls|xlsx)$/i.test(f.name));
  if (!incoming.length) {
    alert('.xls 또는 .xlsx 엑셀 파일만 선택해 주세요.');
    return;
  }
  const fd = new FormData();
  for (const f of incoming) fd.append('files', f);
  let encMap = {};
  try {
    const resp = await fetch('/api/inspect-files', { method: 'POST', body: fd });
    const data = await resp.json();
    for (const item of (data.files || [])) encMap[item.filename] = !!item.encrypted;
  } catch (e) {}
  for (const f of incoming) {
    const exists = stagedFiles.some(x => x.file.name === f.name && x.file.size === f.size);
    if (!exists) stagedFiles.push({ file: f, encrypted: !!encMap[f.name] });
  }
  renderStep2();
}

function renderStep2() {
  if (!stagedFiles.length) { cancelStep2(); return; }
  document.getElementById('viewStep1').classList.add('hidden');
  document.getElementById('viewBankGuide').classList.add('hidden');
  document.getElementById('viewStep2').classList.remove('hidden');
  document.getElementById('importResults').innerHTML = '';
  document.getElementById('afterImportBar').classList.add('hidden');
  document.getElementById('stagedCountTitle').textContent = `선택한 파일 ${stagedFiles.length}개`;
  const btn = document.getElementById('submitImportBtn');
  btn.disabled = false;
  btn.textContent = `선택한 파일 ${stagedFiles.length}개 등록하기 →`;
  document.getElementById('stagedList').innerHTML = stagedFiles.map((item, idx) => `
    <div class="staged-item">
      <div class="staged-info">
        <span style="display:inline-flex;align-items:center;justify-content:center;width:30px;height:30px;border-radius:7px;background:#dcfce7;color:#15803d;font-weight:800;font-size:12px;">XLS</span>
        <span class="staged-name">${esc(item.file.name)}</span>
        ${item.encrypted ? '<span class="pill-lock">&#128274; 비밀번호 필요</span>' : '<span class="pill-open">암호 없음</span>'}
      </div>
      <button type="button" style="padding:6px 12px;font-size:13px;" onclick="removeStagedFile(${idx})">목록에서 빼기</button>
    </div>
  `).join('');
  document.getElementById('pwSection').classList.toggle('hidden', !stagedFiles.some(x => x.encrypted));
  window.scrollTo({ top: 0, behavior: 'smooth' });
}

function removeStagedFile(idx) { stagedFiles.splice(idx, 1); renderStep2(); }
function cancelStep2() {
  stagedFiles = [];
  document.getElementById('viewStep2').classList.add('hidden');
  document.getElementById('viewStep1').classList.remove('hidden');
}
function resetToStep1() { window.location.href = '/?tab=files'; }
function togglePasswordVisibility() {
  const inp = document.getElementById('passwordInput');
  inp.type = inp.type === 'password' ? 'text' : 'password';
}

async function submitStagedImport() {
  if (!stagedFiles.length) return;
  const btn = document.getElementById('submitImportBtn');
  btn.disabled = true;
  btn.textContent = '등록 중...';
  const fd = new FormData();
  for (const item of stagedFiles) fd.append('files', item.file);
  const pwInput = document.getElementById('passwordInput');
  if (pwInput && pwInput.value) fd.append('password', pwInput.value);
  const kc = document.getElementById('saveKeychainInput');
  if (kc && kc.checked) fd.append('save_keychain', '1');
  try {
    const resp = await fetch('/api/import', { method: 'POST', body: fd });
    const data = await resp.json();
    const box = document.getElementById('importResults');
    let anyOk = false;
    box.innerHTML = (data.results || []).map(r => {
      if (r.status === 'imported') {
        anyOk = true;
        const bal = r.balance_ok === true ? ' · 잔액 연속성 OK' : (r.balance_ok === false ? ` · 잔액 불일치 ${r.balance_mismatch_count}건` : '');
        return `<div class="res-item res-ok"><strong>&#9989; ${esc(r.filename)}</strong> (${esc(r.institution)}) — 신규 <strong>${r.inserted_count}건</strong> 등록, 중복 제외 ${r.skipped_dup_count}건${bal}</div>`;
      } else if (r.status === 'already_imported') {
        anyOk = true;
        return `<div class="res-item res-dup"><strong>&#8505; ${esc(r.filename)}</strong> — 이미 등록된 동일한 파일입니다. 기존 내역과 메모를 유지했습니다.</div>`;
      } else {
        return `<div class="res-item res-err"><strong>&#10060; ${esc(r.filename)}</strong> — ${esc(r.error || '처리 실패')}</div>`;
      }
    }).join('');
    if (data.keychain_saved) box.innerHTML += '<div class="res-item res-ok">&#128273; 비밀번호가 이 PC에 안전하게 저장되었습니다.</div>';
    if (anyOk) {
      document.getElementById('afterImportBar').classList.remove('hidden');
      btn.textContent = '등록 완료';
    } else {
      btn.disabled = false;
      btn.textContent = '다시 등록하기 →';
    }
  } catch (err) {
    document.getElementById('importResults').innerHTML = `<div class="res-item res-err">오류가 발생했습니다: ${esc(String(err))}</div>`;
    btn.disabled = false;
    btn.textContent = `선택한 파일 ${stagedFiles.length}개 등록하기 →`;
  }
}

async function shutdownApp() {
  if (!confirm('거래추적기 프로그램을 종료할까요?')) return;
  try { await fetch('/api/shutdown', { method: 'POST' }); } catch (e) {}
  document.body.innerHTML = '<div style="max-width:460px;margin:90px auto;padding:32px;background:#fff;border:1px solid #e2e8f0;border-radius:14px;text-align:center;font-family:sans-serif;"><h2 style="margin:0 0 10px;">거래추적기가 종료되었습니다</h2><p style="color:#64748b;margin:0;">안전하게 종료되었으니 이 브라우저 창을 닫으셔도 됩니다.</p></div>';
}

document.addEventListener('DOMContentLoaded', () => {
  const active = '{{ active_tab }}';
  if (active === 'transfers') loadTransfers();
  if (active === 'analysis') reloadAnalysis();
  if (active === 'people') switchAnalysisSubtab('people');
});
</script>
</body>
</html>
"""


def _extract_search_params(args) -> dict:
    if hasattr(args, "getlist"):
        institutions = [s.strip() for s in args.getlist("institutions") if s and s.strip()]
    else:
        raw_insts = args.get("institutions") or []
        institutions = [str(s).strip() for s in raw_insts if str(s).strip()]
    sort_val = (args.get("sort") or "date_desc").strip()
    if sort_val not in ("date_desc", "date_asc", "amount_desc", "amount_asc"):
        sort_val = "date_desc"
    return {
        "q": args.get("q", ""),
        "date_from": args.get("date_from", ""),
        "date_to": args.get("date_to", ""),
        "amount_exact": args.get("amount_exact", ""),
        "amount_min": args.get("amount_min", ""),
        "amount_max": args.get("amount_max", ""),
        "direction": args.get("direction", ""),
        "institution": args.get("institution", ""),
        "institutions": institutions,
        "account_id": args.get("account_id", ""),
        "currency": args.get("currency", ""),
        "tag_filter": args.get("tag_filter", ""),
        "memo_filter": args.get("memo_filter", ""),
        "attachment_filter": args.get("attachment_filter", ""),
        "sort": sort_val,
        "include_banksalad": args.get("include_banksalad") in ("1", "true", "on", True),
        "exclude_internal_transfers": args.get("exclude_internal_transfers") in ("1", "true", "on", True),
    }


def _parse_pairs(raw_pairs) -> list[tuple[int, int]]:
    out: list[tuple[int, int]] = []
    if not isinstance(raw_pairs, list):
        return out
    for item in raw_pairs:
        if isinstance(item, (list, tuple)) and len(item) == 2:
            out.append((int(item[0]), int(item[1])))
        elif isinstance(item, dict) and "out_tx_id" in item and "in_tx_id" in item:
            out.append((int(item["out_tx_id"]), int(item["in_tx_id"])))
    return out


def create_app(
    db_path: Path = DEFAULT_DB_PATH,
    raw_dir: Path | None = None,
    attachments_dir: Path | None = None,
    on_shutdown: Callable[[], None] | None = None,
) -> Flask:
    app = Flask(__name__)
    app.config["DB_PATH"] = Path(db_path)
    app.config["RAW_DIR"] = Path(raw_dir) if raw_dir else Path(db_path).parent / "raw"
    app.config["ATTACHMENTS_DIR"] = Path(attachments_dir) if attachments_dir else Path(db_path).parent / "attachments"
    app.config["MAX_CONTENT_LENGTH"] = 200 * 1024 * 1024

    logging.getLogger("werkzeug").setLevel(logging.ERROR)
    init_db(app.config["DB_PATH"]).close()

    @app.after_request
    def _security_headers(resp: Response) -> Response:
        resp.headers["Cache-Control"] = "private, no-store"
        resp.headers["X-Content-Type-Options"] = "nosniff"
        resp.headers["X-Frame-Options"] = "DENY"
        return resp

    @app.get("/")
    def index():
        params = _extract_search_params(request.args)
        req_tab = (request.args.get("tab") or "").strip().lower()

        conn = init_db(app.config["DB_PATH"])
        try:
            opts = list_filter_options(conn)
            result = search_transactions(conn, **params, limit=500)
            tr_counts = find_transfer_candidates(conn)["counts"]
            confirmed_ids = get_confirmed_transfer_tx_ids(conn)
            owner_names = get_setting(conn, "owner_names", "")
            all_tags = list_tags_with_counts(conn)
        finally:
            conn.close()

        has_any_files = len(opts["source_files"]) > 0
        if req_tab in ("search", "transfers", "analysis", "people", "files"):
            active_tab = req_tab
        else:
            active_tab = "search" if has_any_files else "files"

        bank_status_map: dict[str, dict] = {}
        for a in opts["accounts"]:
            inst = a["institution"]
            entry = bank_status_map.setdefault(
                inst, {"date_max": "", "tx_count": 0, "last_imported": ""}
            )
            entry["tx_count"] += int(a["tx_count"] or 0)
            dmax = a.get("date_max") or ""
            if dmax and dmax > entry["date_max"]:
                entry["date_max"] = dmax
        for sf in opts["source_files"]:
            inst = sf["institution"]
            if inst in bank_status_map:
                imp = (sf.get("imported_at") or "")[:10]
                if imp and imp > bank_status_map[inst]["last_imported"]:
                    bank_status_map[inst]["last_imported"] = imp
        for entry in bank_status_map.values():
            if entry["date_max"]:
                entry["date_max"] = entry["date_max"].replace("-", ".")
            if entry["last_imported"]:
                entry["last_imported"] = entry["last_imported"].replace("-", ".")

        return render_template_string(
            HTML_TEMPLATE,
            params=params,
            opts=opts,
            result=result,
            active_tab=active_tab,
            bank_guides=BANK_GUIDES,
            bank_guides_json=json.dumps(BANK_GUIDES, ensure_ascii=False),
            bank_badge_map=BANK_BADGE_MAP,
            bank_status_map=bank_status_map,
            transfer_pending_count=tr_counts["pending_total"],
            confirmed_transfer_ids=confirmed_ids,
            owner_names=owner_names,
            all_tags=all_tags,
            active_tags=result.get("parsed_tags", []),
            keychain_available=is_keychain_available(),
            keychain_label=get_keychain_label(),
            supported_institutions=SUPPORTED_INSTITUTIONS,
            github_issues_url=GITHUB_ISSUES_URL,
            data_dir=str(app.config["DB_PATH"].parent),
            shutdown_enabled=on_shutdown is not None,
        )

    @app.post("/api/inspect-files")
    def api_inspect_files():
        """Inspect uploaded files strictly in memory to report whether each file needs a password."""
        files = request.files.getlist("files")
        out = []
        for storage in files:
            if not storage or not storage.filename:
                continue
            raw_bytes = storage.read()
            out.append({
                "filename": storage.filename,
                "size": len(raw_bytes),
                "encrypted": is_encrypted_office_bytes(raw_bytes),
            })
        return jsonify({"files": out})

    @app.post("/api/shutdown")
    def api_shutdown():
        if on_shutdown is None:
            return jsonify({"ok": False, "error": "종료 기능이 비활성화되어 있습니다."}), 400
        on_shutdown()
        return jsonify({"ok": True})

    # ===== Import & Tx Detail =====
    @app.post("/api/import")
    def api_import():
        files = request.files.getlist("files")
        typed_password = request.form.get("password") or ""
        save_to_keychain = request.form.get("save_keychain") == "1"
        saved_pw_loaded = False
        cached_saved_pw: str | None = None

        results = []
        any_imported = False
        any_succeeded = False
        for storage in files:
            if not storage or not storage.filename:
                continue
            raw_bytes = storage.read()
            effective_password = typed_password
            if not effective_password and is_encrypted_office_bytes(raw_bytes):
                if not saved_pw_loaded:
                    cached_saved_pw = get_saved_password()
                    saved_pw_loaded = True
                effective_password = cached_saved_pw
            res = ingest_bytes(
                raw_bytes,
                original_filename=storage.filename,
                password=effective_password,
                db_path=app.config["DB_PATH"],
                raw_dir=app.config["RAW_DIR"],
            )
            if res.status == "imported":
                any_imported = True
                any_succeeded = True
            elif res.status == "already_imported":
                any_succeeded = True
            results.append({
                "filename": res.filename,
                "status": res.status,
                "institution": res.institution,
                "parser_id": res.parser_id,
                "row_count": res.row_count,
                "inserted_count": res.inserted_count,
                "skipped_dup_count": res.skipped_dup_count,
                "skipped_notice_rows": res.skipped_notice_rows,
                "balance_ok": res.balance_ok,
                "balance_mismatch_count": res.balance_mismatch_count,
                "unverified_format": res.unverified_format,
                "warnings": res.warnings,
                "error": res.error,
            })

        keychain_saved = False
        if save_to_keychain and typed_password and any_succeeded:
            keychain_saved = save_password(typed_password)

        return jsonify({"results": results, "any_imported": any_imported, "keychain_saved": keychain_saved})

    @app.get("/api/tx/<int:tx_id>")
    def api_tx_detail(tx_id: int):
        conn = init_db(app.config["DB_PATH"])
        try:
            detail = get_transaction_detail(conn, tx_id, neighbors=5)
        finally:
            conn.close()
        if detail is None:
            return jsonify({"error": "거래를 찾을 수 없습니다."}), 404
        return jsonify(detail)

    @app.post("/api/tx/<int:tx_id>/memo")
    def api_tx_memo(tx_id: int):
        body = request.get_json(silent=True) or {}
        memo = str(body.get("memo", ""))
        conn = init_db(app.config["DB_PATH"])
        try:
            ok = update_user_memo(conn, tx_id, memo)
        finally:
            conn.close()
        if not ok:
            return jsonify({"error": "거래를 찾을 수 없습니다."}), 404
        return jsonify({"ok": True, "tx_id": tx_id, "memo": memo.strip()})

    # ===== Tags API =====
    @app.get("/api/tags")
    def api_tags_list():
        conn = init_db(app.config["DB_PATH"])
        try:
            tags = list_tags_with_counts(conn)
        finally:
            conn.close()
        return jsonify({"tags": tags})

    @app.post("/api/tags/bulk")
    def api_tags_bulk():
        body = request.get_json(silent=True) or {}
        action = str(body.get("action") or "add").strip().lower()
        if action not in ("add", "remove"):
            return jsonify({"ok": False, "error": "지원하지 않는 작업입니다."}), 400
        raw_tags = body.get("tags")

        conn = init_db(app.config["DB_PATH"])
        try:
            if body.get("apply_to_search"):
                sp = _extract_search_params(body.get("search_params") or {})
                matched = search_transactions(conn, **sp, limit=None)
                tx_ids = [int(item["id"]) for item in matched["items"]]
            else:
                raw_ids = body.get("tx_ids") or []
                tx_ids = [int(x) for x in raw_ids if str(x).isdigit()]

            if action == "add":
                res = bulk_add_tags(conn, tx_ids, raw_tags)
            else:
                res = bulk_remove_tags(conn, tx_ids, raw_tags)

            res["all_tags"] = list_tags_with_counts(conn)
            if len(tx_ids) <= 20:
                from .tags import get_tags_for_tx_ids
                tmap = get_tags_for_tx_ids(conn, tx_ids)
                res["updated_tags_by_tx"] = {str(tid): tmap.get(tid, []) for tid in tx_ids}
        except ValueError as exc:
            return jsonify({"ok": False, "error": str(exc)}), 400
        finally:
            conn.close()
        return jsonify(res)

    # ===== Transfers API =====
    @app.get("/api/transfers")
    def api_transfers():
        conn = init_db(app.config["DB_PATH"])
        try:
            data = find_transfer_candidates(
                conn,
                date_from=request.args.get("date_from", ""),
                date_to=request.args.get("date_to", ""),
                account_id=request.args.get("account_id", "") or None,
            )
        finally:
            conn.close()
        return jsonify(data)

    @app.post("/api/transfers/confirm")
    def api_transfers_confirm():
        body = request.get_json(silent=True) or {}
        pairs = _parse_pairs(body.get("pairs"))
        conn = init_db(app.config["DB_PATH"])
        try:
            res = confirm_transfers(conn, pairs)
        except ValueError as exc:
            return jsonify({"ok": False, "error": str(exc)}), 400
        finally:
            conn.close()
        return jsonify(res), (200 if res["ok"] else 400)

    @app.post("/api/transfers/reject")
    def api_transfers_reject():
        body = request.get_json(silent=True) or {}
        pairs = _parse_pairs(body.get("pairs"))
        conn = init_db(app.config["DB_PATH"])
        try:
            res = reject_transfers(conn, pairs)
        except ValueError as exc:
            return jsonify({"ok": False, "error": str(exc)}), 400
        finally:
            conn.close()
        return jsonify(res), (200 if res["ok"] else 400)

    @app.post("/api/transfers/<int:transfer_id>/cancel")
    def api_transfers_cancel(transfer_id: int):
        conn = init_db(app.config["DB_PATH"])
        try:
            ok = cancel_transfer(conn, transfer_id)
        finally:
            conn.close()
        if not ok:
            return jsonify({"ok": False, "error": "취소할 내역을 찾을 수 없습니다."}), 404
        return jsonify({"ok": True})

    @app.post("/api/transfers/single/confirm")
    def api_transfers_single_confirm():
        body = request.get_json(silent=True) or {}
        raw_ids = body.get("tx_ids") or []
        tx_ids = [int(x) for x in raw_ids if str(x).isdigit()]
        label = str(body.get("label", ""))
        conn = init_db(app.config["DB_PATH"])
        try:
            res = confirm_single_transfers(conn, tx_ids, label=label)
        except ValueError as exc:
            return jsonify({"ok": False, "error": str(exc)}), 400
        finally:
            conn.close()
        return jsonify(res), (200 if res["ok"] else 400)

    @app.post("/api/transfers/single/reject")
    def api_transfers_single_reject():
        body = request.get_json(silent=True) or {}
        raw_ids = body.get("tx_ids") or []
        tx_ids = [int(x) for x in raw_ids if str(x).isdigit()]
        label = str(body.get("label", ""))
        conn = init_db(app.config["DB_PATH"])
        try:
            res = reject_single_transfers(conn, tx_ids, label=label)
        except ValueError as exc:
            return jsonify({"ok": False, "error": str(exc)}), 400
        finally:
            conn.close()
        return jsonify(res), (200 if res["ok"] else 400)

    @app.post("/api/transfers/single/<int:tx_id>/cancel")
    def api_transfers_single_cancel(tx_id: int):
        conn = init_db(app.config["DB_PATH"])
        try:
            ok = cancel_single_transfer(conn, tx_id)
        finally:
            conn.close()
        if not ok:
            return jsonify({"ok": False, "error": "취소할 내역을 찾을 수 없습니다."}), 404
        return jsonify({"ok": True})

    # ===== People API =====
    @app.get("/api/people")
    def api_people():
        min_raw = request.args.get("min_volume_minor", "5000000")
        try:
            min_vol = int(min_raw)
        except ValueError:
            min_vol = 5_000_000
        conn = init_db(app.config["DB_PATH"])
        try:
            data = list_people_summary(
                conn,
                currency=request.args.get("currency", "KRW"),
                min_volume_minor=min_vol,
                q=request.args.get("q", ""),
                date_from=request.args.get("date_from", ""),
                date_to=request.args.get("date_to", ""),
                account_id=request.args.get("account_id", "") or None,
                show_hidden=request.args.get("show_hidden") in ("1", "true"),
                tag=request.args.get("tag", ""),
                direction=request.args.get("direction", ""),
            )
        finally:
            conn.close()
        return jsonify(data)

    # ===== Cases (Tag Analysis) API =====
    @app.get("/api/cases")
    def api_cases():
        conn = init_db(app.config["DB_PATH"])
        try:
            data = list_cases_summary(
                conn,
                currency=request.args.get("currency", "KRW"),
                date_from=request.args.get("date_from", ""),
                date_to=request.args.get("date_to", ""),
                account_id=request.args.get("account_id", "") or None,
                direction=request.args.get("direction", ""),
                q=request.args.get("q", ""),
                exclude_internal_transfers=request.args.get("exclude_internal_transfers", "1") not in ("0", "false"),
            )
        finally:
            conn.close()
        return jsonify(data)

    @app.get("/api/cases/detail")
    def api_cases_detail():
        tag_name = (request.args.get("tag") or "").strip()
        if not tag_name:
            return jsonify({"error": "사건 태그 이름이 필요합니다."}), 400
        conn = init_db(app.config["DB_PATH"])
        try:
            data = get_case_detail(
                conn,
                tag_name,
                currency=request.args.get("currency", "KRW"),
                date_from=request.args.get("date_from", ""),
                date_to=request.args.get("date_to", ""),
                account_id=request.args.get("account_id", "") or None,
                direction=request.args.get("direction", ""),
                sub_tag=request.args.get("sub_tag", ""),
                sort=request.args.get("sort", "date_asc"),
                exclude_internal_transfers=request.args.get("exclude_internal_transfers", "1") not in ("0", "false"),
            )
        finally:
            conn.close()
        if data is None:
            return jsonify({"error": "사건을 찾을 수 없습니다."}), 404
        return jsonify(data)

    @app.post("/api/cases/note")
    def api_cases_note():
        body = request.get_json(silent=True) or {}
        conn = init_db(app.config["DB_PATH"])
        try:
            note = save_case_note(
                conn,
                str(body.get("tag_name") or ""),
                summary_note=str(body.get("summary_note") or ""),
                extra_items=body.get("extra_items") or [],
                currency=str(body.get("currency") or "KRW"),
            )
        except ValueError as exc:
            return jsonify({"ok": False, "error": str(exc)}), 400
        finally:
            conn.close()
        return jsonify({"ok": True, "case_note": note})

    # ===== Attachments API =====
    @app.get("/api/attachments")
    def api_attachments_list():
        tx_raw = (request.args.get("tx_id") or "").strip()
        case_tag = (request.args.get("case_tag") or "").strip() or None
        tx_id = int(tx_raw) if tx_raw.isdigit() else None
        conn = init_db(app.config["DB_PATH"])
        try:
            items = list_attachments(conn, tx_id=tx_id, case_tag=case_tag)
        finally:
            conn.close()
        return jsonify({"items": items})

    @app.post("/api/attachments")
    def api_attachments_upload():
        tx_raw = (request.form.get("tx_id") or "").strip()
        case_tag = (request.form.get("case_tag") or "").strip()
        note = (request.form.get("note") or "").strip()
        tx_id = int(tx_raw) if tx_raw.isdigit() else None
        files = request.files.getlist("files")
        if not files:
            return jsonify({"ok": False, "error": "업로드할 파일을 선택해 주세요."}), 400

        conn = init_db(app.config["DB_PATH"])
        saved = []
        try:
            for storage in files:
                if not storage or not storage.filename:
                    continue
                item = save_attachment(
                    conn,
                    app.config["ATTACHMENTS_DIR"],
                    file_bytes=storage.read(),
                    original_filename=storage.filename,
                    mime_type=storage.mimetype or "",
                    tx_id=tx_id,
                    case_tag=case_tag,
                    note=note,
                )
                saved.append(item)
            if not saved:
                return jsonify({"ok": False, "error": "유효한 파일이 없습니다."}), 400
            count = len(list_attachments(conn, tx_id=tx_id, case_tag=case_tag or None))
        except ValueError as exc:
            return jsonify({"ok": False, "error": str(exc)}), 400
        finally:
            conn.close()
        return jsonify({"ok": True, "saved": saved, "count": count})

    @app.get("/api/attachments/<int:att_id>/view")
    def api_attachments_view(att_id: int):
        conn = init_db(app.config["DB_PATH"])
        try:
            found = get_attachment(conn, app.config["ATTACHMENTS_DIR"], att_id)
        finally:
            conn.close()
        if found is None:
            return jsonify({"error": "파일을 찾을 수 없습니다."}), 404
        meta, fpath = found
        return send_file(fpath, mimetype=meta["mime_type"], as_attachment=False, download_name=meta["original_filename"])

    @app.get("/api/attachments/<int:att_id>/download")
    def api_attachments_download(att_id: int):
        conn = init_db(app.config["DB_PATH"])
        try:
            found = get_attachment(conn, app.config["ATTACHMENTS_DIR"], att_id)
        finally:
            conn.close()
        if found is None:
            return jsonify({"error": "파일을 찾을 수 없습니다."}), 404
        meta, fpath = found
        return send_file(fpath, mimetype=meta["mime_type"], as_attachment=True, download_name=meta["original_filename"])

    @app.post("/api/attachments/<int:att_id>/delete")
    def api_attachments_delete(att_id: int):
        conn = init_db(app.config["DB_PATH"])
        try:
            row = conn.execute("SELECT tx_id, case_tag FROM attachments WHERE id = ?", (att_id,)).fetchone()
            tx_id = int(row["tx_id"]) if row and row["tx_id"] is not None else None
            ok = delete_attachment(conn, app.config["ATTACHMENTS_DIR"], att_id)
            tx_att_count = len(list_attachments(conn, tx_id=tx_id)) if (ok and tx_id is not None) else 0
        finally:
            conn.close()
        if not ok:
            return jsonify({"ok": False, "error": "파일을 찾을 수 없습니다."}), 404
        return jsonify({"ok": True, "tx_id": tx_id, "tx_att_count": tx_att_count})

    @app.get("/api/people/detail")
    def api_people_detail():
        key = (request.args.get("key") or "").strip()
        if not key:
            return jsonify({"error": "인물 키가 필요합니다."}), 400
        conn = init_db(app.config["DB_PATH"])
        try:
            data = get_person_detail(
                conn,
                key,
                currency=request.args.get("currency", "KRW"),
                date_from=request.args.get("date_from", ""),
                date_to=request.args.get("date_to", ""),
                account_id=request.args.get("account_id", "") or None,
                direction=request.args.get("direction", ""),
                tag=request.args.get("tag", ""),
            )
        finally:
            conn.close()
        if data is None:
            return jsonify({"error": "인물을 찾을 수 없습니다."}), 404
        return jsonify(data)

    @app.post("/api/people/create")
    def api_people_create():
        body = request.get_json(silent=True) or {}
        conn = init_db(app.config["DB_PATH"])
        try:
            pid = create_or_get_person(conn, str(body.get("display_name", "")))
        except ValueError as exc:
            return jsonify({"ok": False, "error": str(exc)}), 400
        finally:
            conn.close()
        return jsonify({"ok": True, "person_id": pid, "person_key": f"person:{pid}"})

    @app.post("/api/people/merge-alias")
    def api_people_merge_alias():
        body = request.get_json(silent=True) or {}
        conn = init_db(app.config["DB_PATH"])
        try:
            res = merge_alias(conn, str(body.get("target_key", "")), str(body.get("alias", "")))
        except ValueError as exc:
            return jsonify({"ok": False, "error": str(exc)}), 400
        finally:
            conn.close()
        return jsonify(res)

    @app.post("/api/people/remove-alias/<int:alias_id>")
    def api_people_remove_alias(alias_id: int):
        conn = init_db(app.config["DB_PATH"])
        try:
            ok = remove_alias(conn, alias_id)
        finally:
            conn.close()
        if not ok:
            return jsonify({"ok": False, "error": "별칭을 찾을 수 없습니다."}), 404
        return jsonify({"ok": True})

    @app.post("/api/people/split-tx")
    def api_people_split_tx():
        body = request.get_json(silent=True) or {}
        conn = init_db(app.config["DB_PATH"])
        try:
            res = split_transaction_from_person(
                conn,
                int(body["tx_id"]),
                str(body.get("current_key", "")),
                target_person_name=str(body.get("target_person_name", "")),
            )
        except Exception as exc:
            return jsonify({"ok": False, "error": str(exc)}), 400
        finally:
            conn.close()
        return jsonify(res)

    @app.post("/api/people/assign-tx")
    def api_people_assign_tx():
        body = request.get_json(silent=True) or {}
        conn = init_db(app.config["DB_PATH"])
        try:
            res = assign_transaction_person(conn, int(body["tx_id"]), str(body.get("person_name", "")))
        except Exception as exc:
            return jsonify({"ok": False, "error": str(exc)}), 400
        finally:
            conn.close()
        return jsonify(res)

    @app.post("/api/people/favorite")
    def api_people_favorite():
        body = request.get_json(silent=True) or {}
        conn = init_db(app.config["DB_PATH"])
        try:
            res = toggle_person_favorite(conn, str(body.get("key", "")))
        except ValueError as exc:
            return jsonify({"ok": False, "error": str(exc)}), 400
        finally:
            conn.close()
        return jsonify(res)

    @app.post("/api/people/hide")
    def api_people_hide():
        body = request.get_json(silent=True) or {}
        conn = init_db(app.config["DB_PATH"])
        try:
            res = toggle_person_hidden(conn, str(body.get("key", "")))
        except ValueError as exc:
            return jsonify({"ok": False, "error": str(exc)}), 400
        finally:
            conn.close()
        return jsonify(res)

    # ===== Accounts & Settings API =====
    @app.post("/api/accounts/<int:account_id>")
    def api_account_update(account_id: int):
        body = request.get_json(silent=True) or {}
        conn = init_db(app.config["DB_PATH"])
        try:
            ok = update_account_meta(
                conn,
                account_id,
                alias=str(body.get("alias", "")),
                is_own_account=bool(body.get("is_own_account", True)),
            )
        finally:
            conn.close()
        if not ok:
            return jsonify({"ok": False, "error": "계좌를 찾을 수 없습니다."}), 404
        return jsonify({"ok": True})

    @app.post("/api/settings/owner-names")
    def api_owner_names():
        body = request.get_json(silent=True) or {}
        conn = init_db(app.config["DB_PATH"])
        try:
            set_setting(conn, "owner_names", str(body.get("owner_names", "")))
        finally:
            conn.close()
        return jsonify({"ok": True})

    # ===== Excel Export =====
    @app.get("/export.xlsx")
    def export_xlsx_route():
        params = _extract_search_params(request.args)
        ids_raw = (request.args.get("ids") or "").strip()
        tx_ids = [int(x) for x in ids_raw.split(",") if x.strip().isdigit()] if ids_raw else None

        conn = init_db(app.config["DB_PATH"])
        try:
            result = search_transactions(conn, **params, tx_ids=tx_ids, limit=None)
        finally:
            conn.close()

        desc_parts = []
        if params["q"]:
            desc_parts.append(f"검색어='{params['q']}'")
        if params["date_from"] or params["date_to"]:
            desc_parts.append(f"기간={params['date_from'] or '*'}~{params['date_to'] or '*'}")
        if params["amount_min"] or params["amount_max"]:
            desc_parts.append(f"금액={params['amount_min'] or '*'}~{params['amount_max'] or '*'}")
        if params["direction"]:
            desc_parts.append(f"구분={params['direction']}")
        if params["institution"]:
            desc_parts.append(f"기관={params['institution']}")
        if params["exclude_internal_transfers"]:
            desc_parts.append("내계좌이동제외=예")
        desc_parts.append("뱅크샐러드포함=예" if params["include_banksalad"] else "은행원본만")

        xlsx_bytes = build_export_xlsx(
            result,
            filter_desc=" / ".join(desc_parts),
            selection_only=bool(tx_ids),
        )
        fname = f"거래추적기_검색결과_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        headers = {
            "Content-Disposition": f"attachment; filename*=UTF-8''{quote(fname)}",
            "Content-Type": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        }
        return Response(xlsx_bytes, headers=headers)

    return app
