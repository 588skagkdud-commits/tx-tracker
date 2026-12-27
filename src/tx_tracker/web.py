from __future__ import annotations

import json
import logging
from datetime import datetime
from pathlib import Path
from typing import Callable
from urllib.parse import quote

from flask import Flask, Response, jsonify, render_template_string, request

from .db import DEFAULT_DB_PATH, init_db
from .export_xlsx import build_export_xlsx
from .ingest import ingest_bytes
from .keychain import get_keychain_label, get_saved_password, is_keychain_available, save_password
from .parsers import SUPPORTED_INSTITUTIONS
from .parsers.crypto import is_encrypted_office_bytes
from .search import (
    get_transaction_detail,
    list_filter_options,
    search_transactions,
    update_user_memo,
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
<title>거래추적기 — 내 컴퓨터 계좌 통합 검색</title>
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
    font-family: -apple-system, BlinkMacSystemFont, "Malgun Gothic", "Apple SD Gothic Neo", "Noto Sans KR", sans-serif;
    background: var(--bg);
    color: var(--text);
    font-size: 14px;
    line-height: 1.5;
  }
  a { color: var(--primary); text-decoration: none; }
  a:hover { text-decoration: underline; }

  /* Top Navy Navigation Bar */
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
    box-shadow: 0 1px 4px rgba(15, 39, 68, 0.18);
  }
  .topbar-left { display: flex; align-items: center; gap: 36px; height: 100%; }
  .brand {
    display: flex;
    align-items: center;
    gap: 10px;
    color: #fff;
    font-size: 18px;
    font-weight: 800;
    letter-spacing: -0.02em;
    text-decoration: none;
  }
  .brand:hover { text-decoration: none; }
  .nav-tabs { display: flex; gap: 8px; height: 100%; align-items: stretch; }
  .nav-tab {
    display: inline-flex;
    align-items: center;
    padding: 0 16px;
    color: var(--nav-text);
    font-size: 15px;
    font-weight: 600;
    border: none;
    background: transparent;
    cursor: pointer;
    border-bottom: 3px solid transparent;
    transition: color 0.15s, border-color 0.15s;
  }
  .nav-tab:hover { color: #fff; background: rgba(255,255,255,0.05); }
  .nav-tab.active {
    color: #fff;
    border-bottom-color: var(--nav-active);
  }
  .topbar-right { display: flex; align-items: center; gap: 16px; }
  .nav-action {
    display: inline-flex;
    align-items: center;
    gap: 6px;
    background: transparent;
    border: none;
    color: #e2e8f0;
    font-size: 14px;
    font-weight: 500;
    cursor: pointer;
    padding: 6px 10px;
    border-radius: 7px;
  }
  .nav-action:hover { background: rgba(255,255,255,0.1); color: #fff; }
  .nav-divider { width: 1px; height: 16px; background: rgba(255,255,255,0.22); }

  /* Main container */
  .container {
    max-width: 1120px;
    margin: 0 auto;
    padding: 28px 24px 48px;
  }
  .container.wide { max-width: 1220px; }

  /* Shared buttons */
  button, .btn {
    font-family: inherit;
    font-size: 14px;
    font-weight: 600;
    padding: 9px 16px;
    border-radius: 9px;
    border: 1px solid #cbd5e1;
    background: #fff;
    color: var(--text);
    cursor: pointer;
    display: inline-flex;
    align-items: center;
    justify-content: center;
    gap: 7px;
    transition: background 0.15s, border-color 0.15s;
  }
  button:hover, .btn:hover { background: #f8fafc; text-decoration: none; }
  button:disabled { opacity: 0.45; cursor: not-allowed; }
  .btn-primary {
    background: var(--primary);
    border-color: var(--primary);
    color: #fff;
  }
  .btn-primary:hover { background: var(--primary-hover); border-color: var(--primary-hover); }
  .btn-lg { padding: 12px 24px; font-size: 15px; border-radius: 10px; }

  /* Page header */
  .page-head {
    display: flex;
    justify-content: space-between;
    align-items: flex-start;
    gap: 16px;
    margin-bottom: 22px;
    flex-wrap: wrap;
  }
  .page-title-row { display: flex; align-items: baseline; gap: 14px; flex-wrap: wrap; }
  .page-head h1 { margin: 0; font-size: 26px; font-weight: 800; letter-spacing: -0.02em; }
  .page-sub { margin: 5px 0 0; color: #475569; font-size: 15px; }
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

  /* 3-Step Stepper */
  .stepper {
    display: flex;
    align-items: center;
    justify-content: center;
    gap: 14px;
    margin: 4px 0 26px;
    flex-wrap: wrap;
  }
  .step-item {
    display: inline-flex;
    align-items: center;
    gap: 9px;
    font-size: 15px;
    font-weight: 600;
    color: #64748b;
  }
  .step-item.active { color: var(--primary); font-weight: 700; }
  .step-item.done { color: #1e293b; }
  .step-circle {
    width: 28px;
    height: 28px;
    border-radius: 999px;
    border: 1.5px solid #94a3b8;
    display: inline-flex;
    align-items: center;
    justify-content: center;
    font-size: 13px;
    font-weight: 700;
    background: #fff;
    color: #475569;
  }
  .step-item.active .step-circle,
  .step-item.done .step-circle {
    background: var(--primary);
    border-color: var(--primary);
    color: #fff;
  }
  .step-line { width: 96px; height: 2px; background: #cbd5e1; border-radius: 2px; }
  .step-line.done { background: #93c5fd; }

  /* Cards */
  .card {
    background: var(--card);
    border: 1px solid var(--border);
    border-radius: 14px;
    padding: 22px 24px;
    box-shadow: 0 2px 8px rgba(15, 23, 42, 0.04);
  }
  .card-title {
    display: flex;
    align-items: center;
    gap: 10px;
    font-size: 18px;
    font-weight: 800;
    margin: 0 0 4px;
  }
  .card-desc { color: var(--muted); font-size: 13.5px; margin: 0 0 18px; }

  /* Two-column layout for Step 1 & Bank Detail */
  .two-col {
    display: grid;
    grid-template-columns: 1fr 1fr;
    gap: 20px;
    align-items: stretch;
  }
  @media (max-width: 860px) {
    .two-col { grid-template-columns: 1fr; }
  }

  /* Bank guide list (left card) */
  .bank-list { display: flex; flex-direction: column; }
  .bank-row {
    display: flex;
    align-items: center;
    justify-content: space-between;
    padding: 13px 10px;
    border-bottom: 1px solid #f1f5f9;
    cursor: pointer;
    border-radius: 8px;
    transition: background 0.12s;
  }
  .bank-row:last-child { border-bottom: none; }
  .bank-row:hover { background: #f8fafc; }
  .bank-row-left { display: flex; align-items: center; gap: 12px; font-size: 15.5px; font-weight: 700; }
  .bank-name-col { display: flex; flex-direction: column; gap: 2px; }
  .bank-status { font-size: 12px; font-weight: 600; line-height: 1.25; }
  .bank-status.ok { color: #0f766e; }
  .bank-status.none { color: #94a3b8; font-weight: 500; }
  .bank-badge {
    width: 34px;
    height: 34px;
    border-radius: 9px;
    display: inline-flex;
    align-items: center;
    justify-content: center;
    font-size: 12px;
    font-weight: 800;
    letter-spacing: -0.03em;
    flex-shrink: 0;
  }
  .bank-badge.sm { width: 24px; height: 24px; border-radius: 6px; font-size: 10px; }
  .bank-action { color: var(--primary); font-size: 14px; font-weight: 600; }
  .below-hint {
    margin-top: 14px;
    display: flex;
    align-items: center;
    gap: 8px;
    color: #475569;
    font-size: 13.5px;
  }

  /* Dropzone (right card) */
  .dropzone {
    border: 2px dashed #93c5fd;
    background: #f8fbff;
    border-radius: 12px;
    padding: 40px 20px;
    text-align: center;
    display: flex;
    flex-direction: column;
    align-items: center;
    justify-content: center;
    gap: 14px;
    min-height: 250px;
    transition: background 0.15s, border-color 0.15s;
  }
  .dropzone.dragover {
    background: #dbeafe;
    border-color: var(--primary);
  }
  .dropzone-title { font-size: 16px; font-weight: 700; color: var(--text); margin: 0; }
  .dropzone-sub { font-size: 13px; color: var(--muted); margin: 0; }
  .pw-hint-box {
    margin-top: 16px;
    display: flex;
    align-items: flex-start;
    gap: 11px;
    padding: 12px 14px;
    background: #f8fafc;
    border: 1px solid var(--border);
    border-radius: 10px;
    font-size: 13px;
  }
  .pw-hint-box strong { display: block; font-size: 13.5px; color: var(--text); }
  .pw-hint-box span { color: var(--muted); }

  /* Screen 2: Bank Detail Guide */
  .back-link {
    display: inline-flex;
    align-items: center;
    gap: 6px;
    color: var(--primary);
    font-size: 14.5px;
    font-weight: 700;
    cursor: pointer;
    background: none;
    border: none;
    padding: 4px 0;
    margin-bottom: 14px;
  }
  .back-link:hover { text-decoration: underline; background: none; }
  .guide-steps { list-style: none; padding: 0; margin: 14px 0 0; display: flex; flex-direction: column; gap: 16px; }
  .guide-steps li {
    display: flex;
    align-items: flex-start;
    gap: 12px;
    font-size: 15px;
    font-weight: 600;
    color: #1e293b;
  }
  .guide-num {
    width: 26px;
    height: 26px;
    border-radius: 999px;
    background: var(--primary);
    color: #fff;
    font-size: 13px;
    font-weight: 700;
    display: inline-flex;
    align-items: center;
    justify-content: center;
    flex-shrink: 0;
    margin-top: 1px;
  }
  .format-pill {
    margin-top: 18px;
    padding: 10px 14px;
    border-radius: 9px;
    background: #eff6ff;
    color: #1e3a8a;
    font-size: 13.5px;
    font-weight: 600;
    display: flex;
    align-items: center;
    gap: 8px;
  }
  .guide-cta {
    margin-top: 20px;
    background: #e6effc;
    border: 1px solid #bfdbfe;
    border-radius: 12px;
    padding: 18px 24px;
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 16px;
    flex-wrap: wrap;
  }
  .guide-cta strong { font-size: 17px; color: #0f172a; }

  /* Screen 3: Step 2 Review & Password */
  .staged-head {
    display: flex;
    align-items: center;
    justify-content: space-between;
    padding-bottom: 14px;
    border-bottom: 1px solid var(--border);
    margin-bottom: 14px;
  }
  .staged-list { display: flex; flex-direction: column; gap: 10px; }
  .staged-item {
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 12px;
    padding: 12px 14px;
    border: 1px solid var(--border);
    border-radius: 10px;
    background: #fbfdff;
    flex-wrap: wrap;
  }
  .staged-info { display: flex; align-items: center; gap: 10px; flex-wrap: wrap; }
  .staged-name { font-size: 15px; font-weight: 700; }
  .pill-lock {
    display: inline-flex;
    align-items: center;
    gap: 4px;
    padding: 3px 10px;
    border-radius: 999px;
    font-size: 12px;
    font-weight: 700;
    background: var(--warn-bg);
    color: var(--warn-text);
  }
  .pill-open {
    display: inline-flex;
    align-items: center;
    gap: 4px;
    padding: 3px 10px;
    border-radius: 999px;
    font-size: 12px;
    font-weight: 700;
    background: var(--ok-bg);
    color: var(--ok-text);
  }
  .pw-section {
    margin-top: 20px;
    padding-top: 18px;
    border-top: 1px solid var(--border);
  }
  .pw-input-wrap {
    position: relative;
    max-width: 420px;
    margin-top: 8px;
  }
  .pw-input-wrap input {
    width: 100%;
    padding: 11px 44px 11px 14px;
    border: 1.5px solid #94a3b8;
    border-radius: 9px;
    font-size: 15px;
  }
  .pw-input-wrap input:focus { outline: none; border-color: var(--primary); }
  .pw-eye {
    position: absolute;
    right: 6px;
    top: 50%;
    transform: translateY(-50%);
    border: none;
    background: transparent;
    padding: 6px;
    color: #64748b;
  }
  .pw-eye:hover { background: #f1f5f9; color: var(--text); }
  .step2-actions {
    margin-top: 24px;
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 12px;
    flex-wrap: wrap;
  }
  .import-results { margin-top: 18px; display: flex; flex-direction: column; gap: 8px; }
  .res-item {
    padding: 11px 14px;
    border-radius: 9px;
    font-size: 13.5px;
    border: 1px solid var(--border);
  }
  .res-ok { border-color: #86efac; background: #f0fdf4; color: #14532d; }
  .res-dup { border-color: #cbd5e1; background: #f8fafc; color: #334155; }
  .res-err { border-color: #fca5a5; background: #fef2f2; color: #991b1b; }

  /* Screen 4: Search Tab */
  .search-card { padding: 18px 20px; margin-bottom: 20px; }
  .search-bar-row { display: flex; gap: 10px; flex-wrap: wrap; }
  .search-input-wrap {
    flex: 1;
    min-width: 240px;
    position: relative;
  }
  .search-input-wrap svg {
    position: absolute;
    left: 13px;
    top: 50%;
    transform: translateY(-50%);
    color: #64748b;
    pointer-events: none;
  }
  .search-input-wrap input {
    width: 100%;
    padding: 11px 14px 11px 40px;
    border: 1.5px solid #cbd5e1;
    border-radius: 9px;
    font-size: 15px;
  }
  .search-input-wrap input:focus { outline: none; border-color: var(--primary); }
  .filter-row {
    margin-top: 12px;
    display: flex;
    flex-wrap: wrap;
    gap: 10px;
    align-items: center;
  }
  .filter-row select, .filter-row input[type="date"], .filter-row input[type="text"] {
    padding: 8px 12px;
    border: 1px solid #cbd5e1;
    border-radius: 8px;
    font-size: 13.5px;
    background: #fff;
    color: var(--text);
  }
  .adv-filters {
    margin-top: 12px;
    padding-top: 12px;
    border-top: 1px dashed #e2e8f0;
    display: none;
    flex-wrap: wrap;
    gap: 12px;
    align-items: center;
    font-size: 13px;
    color: var(--muted);
  }
  .adv-filters.open { display: flex; }

  .result-bar {
    display: flex;
    align-items: center;
    justify-content: space-between;
    margin-bottom: 10px;
    flex-wrap: wrap;
    gap: 10px;
  }
  .result-bar h2 { margin: 0; font-size: 18px; font-weight: 800; }

  .table-card {
    background: #fff;
    border: 1px solid var(--border);
    border-radius: 12px;
    overflow: hidden;
    box-shadow: 0 2px 8px rgba(15, 23, 42, 0.04);
  }
  .table-scroll { overflow-x: auto; max-height: 58vh; }
  table { width: 100%; border-collapse: collapse; font-size: 14px; }
  th, td { padding: 12px 14px; border-bottom: 1px solid #f1f5f9; text-align: left; }
  th {
    background: #eef2f7;
    color: #334155;
    font-size: 13px;
    font-weight: 700;
    position: sticky;
    top: 0;
    z-index: 5;
  }
  tbody tr { cursor: pointer; transition: background 0.1s; }
  tbody tr:hover { background: #f8fbff; }
  tbody tr.selected { background: #eff6ff; }
  .num-col { text-align: right; font-variant-numeric: tabular-nums; white-space: nowrap; }
  .amt-in { color: var(--in-color); font-weight: 700; }
  .amt-out { color: var(--out-color); font-weight: 700; }
  .bank-cell { display: inline-flex; align-items: center; gap: 8px; font-weight: 700; white-space: nowrap; }
  .sub-meta { font-size: 12px; color: var(--muted); font-weight: 400; }

  /* Bottom Summary Bar (Screen 4) */
  .bottom-summary {
    margin-top: 16px;
    background: #fff;
    border: 1px solid var(--border);
    border-radius: 12px;
    padding: 16px 22px;
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 16px;
    flex-wrap: wrap;
    box-shadow: 0 2px 8px rgba(15, 23, 42, 0.04);
  }
  .sum-metrics { display: flex; align-items: center; gap: 22px; flex-wrap: wrap; }
  .sum-group { display: flex; align-items: baseline; gap: 8px; flex-wrap: wrap; }
  .sum-label { font-size: 14px; color: #475569; font-weight: 600; }
  .sum-val { font-size: 20px; font-weight: 800; font-variant-numeric: tabular-nums; }
  .sum-sep { width: 1px; height: 24px; background: #cbd5e1; }

  /* Modals (Tx Detail & User Guide) */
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
    max-width: 640px;
    width: 100%;
    max-height: 86vh;
    overflow-y: auto;
    padding: 22px 24px;
    box-shadow: 0 18px 40px rgba(15, 23, 42, 0.25);
  }
  .modal-head {
    display: flex;
    align-items: center;
    justify-content: space-between;
    padding-bottom: 12px;
    border-bottom: 1px solid var(--border);
    margin-bottom: 14px;
  }
  .modal-head h3 { margin: 0; font-size: 18px; font-weight: 800; }
  .kv { display: grid; grid-template-columns: 110px 1fr; gap: 6px 10px; font-size: 13.5px; }
  .kv .k { color: var(--muted); }
  .ctx-list { display: flex; flex-direction: column; gap: 5px; margin-top: 8px; }
  .ctx-row {
    display: flex;
    justify-content: space-between;
    gap: 10px;
    padding: 7px 10px;
    border-radius: 7px;
    border: 1px solid #f1f5f9;
    font-size: 13px;
    cursor: pointer;
  }
  .ctx-row:hover { background: #f8fafc; }
  .ctx-row.cur { background: #eff6ff; border-color: #93c5fd; font-weight: 700; }

  .hidden { display: none !important; }
  .footer-bar {
    max-width: 1220px;
    margin: 0 auto;
    padding: 0 24px 28px;
    font-size: 12.5px;
    color: var(--muted);
    display: flex;
    justify-content: space-between;
    flex-wrap: wrap;
    gap: 8px;
  }
</style>
</head>
<body>

<!-- 상단 네비게이션 -->
<header class="topbar">
  <div class="topbar-left">
    <a class="brand" href="/">
      <svg width="22" height="22" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round" stroke-linejoin="round"><path d="M4 7h12l-3-3"/><path d="M20 17H8l3 3"/><rect x="3" y="3" width="18" height="18" rx="4" stroke-opacity="0.35"/></svg>
      거래추적기
    </a>
    <nav class="nav-tabs">
      <button type="button" class="nav-tab {% if active_tab == 'search' %}active{% endif %}" id="navSearch" onclick="switchTab('search')">거래 검색</button>
      <button type="button" class="nav-tab {% if active_tab == 'files' %}active{% endif %}" id="navFiles" onclick="switchTab('files')">파일 관리</button>
    </nav>
  </div>
  <div class="topbar-right">
    <button type="button" class="nav-action" onclick="openModal('guideModal')">
      <svg width="17" height="17" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="12" cy="12" r="10"/><path d="M9.09 9a3 3 0 0 1 5.83 1c0 2-3 3-3 3"/><line x1="12" y1="17" x2="12.01" y2="17"/></svg>
      사용 가이드
    </button>
    {% if shutdown_enabled %}
    <span class="nav-divider"></span>
    <button type="button" class="nav-action" onclick="shutdownApp()">
      <svg width="17" height="17" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M18.36 6.64a9 9 0 1 1-12.73 0"/><line x1="12" y1="2" x2="12" y2="12"/></svg>
      종료
    </button>
    {% endif %}
  </div>
</header>

<!-- 숨겨진 공통 파일 선택 입력 -->
<input type="file" id="hiddenFileInput" multiple accept=".xls,.xlsx" class="hidden" onchange="handleFilesSelected(this.files)" />

<!-- ==================== TAB 1: 파일 관리 (Step 1 · 은행별 안내 · Step 2) ==================== -->
<div class="container {% if active_tab != 'files' %}hidden{% endif %}" id="tabFiles">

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
      <div class="step-item"><span class="step-circle">3</span> 거래 검색</div>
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

    {% if opts.source_files %}
    <!-- 이미 등록된 파일 현황 -->
    <div class="card" style="margin-top:22px;">
      <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:12px;">
        <h2 class="card-title" style="font-size:16px; margin:0;">등록된 원본 파일 ({{ opts.source_files|length }}개)</h2>
        <button type="button" class="btn-primary" onclick="switchTab('search')">거래 검색으로 이동 &rarr;</button>
      </div>
      <div style="overflow-x:auto;">
        <table>
          <thead>
            <tr>
              <th>기관</th>
              <th>원본 파일명</th>
              <th>기간</th>
              <th class="num-col">신규</th>
              <th class="num-col">중복 제외</th>
              <th>검증</th>
            </tr>
          </thead>
          <tbody>
            {% for f in opts.source_files %}
            <tr style="cursor:default;">
              <td><strong>{{ f.institution }}</strong></td>
              <td>{{ f.original_filename }}</td>
              <td class="sub-meta">{{ f.period_start or '-' }} ~ {{ f.period_end or '-' }}</td>
              <td class="num-col">{{ f.inserted_count }}</td>
              <td class="num-col">{{ f.skipped_dup_count }}</td>
              <td>
                {% if f.balance_ok == 1 %}
                  <span class="pill-open">잔액 연속성 OK</span>
                {% elif f.balance_ok == 0 %}
                  <span class="pill-lock">잔액 불일치 {{ f.balance_mismatch_count }}건</span>
                {% else %}
                  <span class="sub-meta">보조 데이터</span>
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

  <!-- 은행별 다운로드 상세 안내 (Screen 2) -->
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
      <a id="guideOfficialLink" class="btn" href="#" target="_blank" rel="noopener">은행 공식 사이트 &#8599;</a>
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
      <button type="button" class="btn-primary btn-lg" onclick="triggerFilePicker()">
        <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M22 19a2 2 0 0 1-2 2H4a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h5l2 3h9a2 2 0 0 1 2 2z"/></svg>
        엑셀 파일 선택
      </button>
    </div>
  </div>

  <!-- STEP 2: 파일 등록 확인 & 조건부 비밀번호 입력 (Screen 3) -->
  <div id="viewStep2" class="hidden">
    <div class="page-head">
      <div>
        <h1>거래내역 등록</h1>
        <p class="page-sub">선택한 파일을 확인하고 등록해 주세요.</p>
      </div>
      <div class="trust-pill">
        <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="#1d63dc" stroke-width="2.2"><path d="M12 22s8-4 8-10V5l-8-3-8 3v7c0 6 8 10 8 10z"/><path d="m9 12 2 2 4-4"/></svg>
        내 컴퓨터에서만 처리
      </div>
    </div>

    <div class="stepper">
      <div class="step-item done"><span class="step-circle">&#10003;</span> 파일 준비</div>
      <div class="step-line done"></div>
      <div class="step-item active"><span class="step-circle">2</span> 파일 등록</div>
      <div class="step-line"></div>
      <div class="step-item"><span class="step-circle">3</span> 거래 검색</div>
    </div>

    <div class="card">
      <div class="staged-head">
        <h2 class="card-title" style="margin:0;">
          <svg width="21" height="21" viewBox="0 0 24 24" fill="none" stroke="#1d63dc" stroke-width="2"><path d="M22 19a2 2 0 0 1-2 2H4a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h5l2 3h9a2 2 0 0 1 2 2z"/></svg>
          <span id="stagedCountTitle">선택한 파일 0개</span>
        </h2>
        <button type="button" onclick="triggerFilePicker()">+ 파일 추가</button>
      </div>

      <div class="staged-list" id="stagedList"></div>

      <!-- 암호화된 파일이 1개 이상일 때만 자동 표시 -->
      <div class="pw-section hidden" id="pwSection">
        <div style="display:flex; align-items:center; gap:8px; font-weight:700; font-size:15px;">
          <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="#0f2744" stroke-width="2"><rect x="3" y="11" width="18" height="11" rx="2"/><path d="M7 11V7a5 5 0 0 1 10 0v4"/></svg>
          엑셀 파일 비밀번호
        </div>
        <div class="pw-input-wrap">
          <input type="password" id="passwordInput" autocomplete="off" placeholder="비밀번호 입력 (저장해 두었다면 비워두셔도 됩니다)" />
          <button type="button" class="pw-eye" onclick="togglePasswordVisibility()" title="비밀번호 보기/숨기기">&#128065;</button>
        </div>
        <p class="sub-meta" style="margin:6px 0 10px;">
          엑셀 파일을 열 때 사용하는 비밀번호입니다. (보통 생년월일 6자리 &middot; 복호화는 메모리에서만 처리됩니다.)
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

      <div style="margin-top:18px; text-align:center; font-size:12.5px; color:var(--muted);">
        &#128737; 원본 파일은 그대로 보관됩니다.
      </div>
    </div>
  </div>
</div>

<!-- ==================== TAB 2: 거래 검색 (Screen 4) ==================== -->
<div class="container wide {% if active_tab != 'search' %}hidden{% endif %}" id="tabSearch">
  <div class="page-head">
    <div class="page-title-row">
      <h1>거래내역 검색</h1>
      <span class="sub-meta" style="font-size:14.5px;">
        은행 {{ bank_inst_count }}곳 &middot; 계좌 {{ bank_acc_count }}개 &middot; 원본 {{ opts.bank_count }}건
      </span>
    </div>
    <button type="button" onclick="switchTab('files')">
      <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M22 19a2 2 0 0 1-2 2H4a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h5l2 3h9a2 2 0 0 1 2 2z"/></svg>
      + 엑셀 파일 추가
    </button>
  </div>

  <!-- 검색 필터 카드 -->
  <div class="card search-card">
    <form id="searchForm" method="get" action="/">
      <input type="hidden" name="tab" value="search" />
      <div class="search-bar-row">
        <div class="search-input-wrap">
          <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2"><circle cx="11" cy="11" r="8"/><line x1="21" y1="21" x2="16.65" y2="16.65"/></svg>
          <input type="text" name="q" value="{{ params.q }}" placeholder="예: 홍길동 1000만원 / 계약금 / 500만 (이름·금액·적요·메모 자유 검색)" />
        </div>
        <button type="submit" class="btn-primary" style="min-width:90px;">검색</button>
        <button type="button" onclick="window.location.href='/?tab=search'">초기화</button>
      </div>

      <div class="filter-row">
        <select id="periodPreset" onchange="applyPeriodPreset(this.value)">
          <option value="">기간 선택 (직접/전체)</option>
          <option value="all" {% if not params.date_from and not params.date_to %}selected{% endif %}>전체 기간</option>
          <option value="3m">최근 3개월</option>
          <option value="1y">최근 1년</option>
          <option value="3y">최근 3년</option>
          <option value="custom" {% if params.date_from or params.date_to %}selected{% endif %}>기간 지정 ({{ params.date_from or '~' }} ~ {{ params.date_to or '~' }})</option>
        </select>

        <select name="institution" onchange="this.form.submit()">
          <option value="">모든 은행</option>
          {% for inst in opts.institutions %}
          <option value="{{ inst }}" {% if params.institution == inst %}selected{% endif %}>{{ inst }}</option>
          {% endfor %}
        </select>

        <select name="account_id" onchange="this.form.submit()">
          <option value="">모든 계좌</option>
          {% for acc in opts.accounts %}
          <option value="{{ acc.id }}" {% if params.account_id == (acc.id|string) %}selected{% endif %}>
            {{ acc.institution }} &middot; {{ acc.account_display }} ({{ acc.tx_count }}건)
          </option>
          {% endfor %}
        </select>

        <select name="direction" onchange="this.form.submit()">
          <option value="">입출금 전체</option>
          <option value="in" {% if params.direction == 'in' %}selected{% endif %}>입금</option>
          <option value="out" {% if params.direction == 'out' %}selected{% endif %}>출금</option>
        </select>

        <select name="currency" onchange="this.form.submit()">
          <option value="">모든 통화</option>
          {% for cur in opts.currencies %}
          <option value="{{ cur }}" {% if params.currency == cur %}selected{% endif %}>{{ cur }}</option>
          {% endfor %}
        </select>

        <button type="button" style="padding:7px 11px;font-size:13px;color:#475569;" onclick="toggleAdvFilters()">상세 필터 &#9662;</button>
      </div>

      <div class="adv-filters {% if params.date_from or params.date_to or params.amount_min or params.amount_max or params.include_banksalad %}open{% endif %}" id="advFilters">
        <label>기간 <input type="date" id="dateFrom" name="date_from" value="{{ params.date_from }}" /> ~ <input type="date" id="dateTo" name="date_to" value="{{ params.date_to }}" /></label>
        <label>금액 <input type="text" name="amount_min" value="{{ params.amount_min }}" placeholder="최소 (예: 500만)" style="width:120px;" /> ~ <input type="text" name="amount_max" value="{{ params.amount_max }}" placeholder="최대" style="width:120px;" /></label>
        <label style="display:inline-flex;align-items:center;gap:5px;color:var(--text);cursor:pointer;">
          <input type="checkbox" name="include_banksalad" value="1" {% if params.include_banksalad %}checked{% endif %} onchange="this.form.submit()" />
          뱅크샐러드 보조 내역 포함
        </label>
        <button type="submit" class="btn-primary" style="padding:6px 12px;font-size:13px;">적용</button>
      </div>
    </form>
  </div>

  <!-- 결과 헤더 & 엑셀 전체 저장 -->
  <div class="result-bar">
    <div style="display:flex; align-items:baseline; gap:10px;">
      <h2>검색 결과 {{ result.total_count }}건</h2>
      {% if result.truncated %}
      <span class="sub-meta">(화면에는 최신 {{ result.limit }}건 표시 · 엑셀 저장 시 전체 포함)</span>
      {% endif %}
    </div>
    <button type="button" onclick="exportExcel(false)" {% if result.total_count == 0 %}disabled{% endif %}>
      &#8595; 검색 결과 전체 저장
    </button>
  </div>

  <!-- 검색 결과 테이블 -->
  <div class="table-card">
    {% if result['items'] %}
    <div class="table-scroll">
      <table>
        <thead>
          <tr>
            <th style="width:44px;text-align:center;"><input type="checkbox" id="selectAllBox" onclick="toggleSelectAll(this)" title="전체 선택" /></th>
            <th style="width:115px;">거래일</th>
            <th style="width:165px;">은행</th>
            <th>내용</th>
            <th class="num-col" style="width:140px;">{% if params.direction == 'out' %}출금액{% elif params.direction == 'in' %}입금액{% else %}금액{% endif %}</th>
            <th class="num-col" style="width:140px;">거래 후 잔액</th>
            <th style="width:200px;">메모</th>
          </tr>
        </thead>
        <tbody>
          {% for tx in result['items'] %}
          {% set binfo = bank_badge_map.get(tx.institution, {'badge': tx.institution[:2], 'bg': '#64748b', 'fg': '#ffffff'}) %}
          <tr id="row-{{ tx.id }}" onclick="openTxModal({{ tx.id }}, event)">
            <td style="text-align:center;" onclick="event.stopPropagation()">
              <input type="checkbox" class="tx-check"
                data-id="{{ tx.id }}"
                data-currency="{{ tx.currency }}"
                data-scale="{{ tx.currency_scale }}"
                data-signed="{{ tx.signed_amount_minor }}"
                onchange="updateSelectedSummary()" />
            </td>
            <td style="white-space:nowrap;">
              {{ tx.tx_date.replace('-', '.') }}
              {% if tx.time_reliable and tx.tx_time != '00:00:00' %}
              <div class="sub-meta">{{ tx.tx_time[:5] }}</div>
              {% endif %}
            </td>
            <td>
              <span class="bank-cell">
                <span class="bank-badge sm" style="background:{{ binfo.bg }};color:{{ binfo.fg }};">{{ binfo.badge }}</span>
                <span>{{ tx.institution }}</span>
              </span>
              <div class="sub-meta">{{ tx.account_display }}</div>
            </td>
            <td>
              <div style="font-weight:600;">{{ tx.raw_description or tx.raw_type }}</div>
              {% if tx.raw_type and tx.raw_type != tx.raw_description %}
              <div class="sub-meta">{{ tx.raw_type }}{% if tx.source_tier != 'bank_original' %} · 뱅크샐러드{% endif %}</div>
              {% endif %}
            </td>
            <td class="num-col {% if tx.direction == 'in' %}amt-in{% elif tx.direction == 'out' %}amt-out{% endif %}">
              {% if tx.currency == 'KRW' %}
                {% if params.direction == 'out' %}{{ tx.amount_formatted.lstrip('-') }}원{% elif params.direction == 'in' %}{{ tx.amount_formatted.lstrip('+') }}원{% else %}{{ tx.amount_formatted }}원{% endif %}
              {% else %}
                {{ tx.amount_formatted }} {{ tx.currency }}
              {% endif %}
            </td>
            <td class="num-col">
              {% if tx.balance_formatted %}
                {% if tx.currency == 'KRW' %}{{ tx.balance_formatted }}원{% else %}{{ tx.balance_formatted }} {{ tx.currency }}{% endif %}
              {% else %}
                <span class="sub-meta">-</span>
              {% endif %}
            </td>
            <td id="memo-cell-{{ tx.id }}">
              {{ tx.user_memo or tx.source_memo }}
            </td>
          </tr>
          {% endfor %}
        </tbody>
      </table>
    </div>
    {% else %}
    <div style="padding:48px 20px; text-align:center; color:var(--muted);">
      {% if opts.source_files|length == 0 %}
        <p style="font-size:15px; font-weight:600; color:var(--text); margin:0 0 10px;">아직 등록된 거래내역 파일이 없습니다.</p>
        <button type="button" class="btn-primary" onclick="switchTab('files')">엑셀 파일 등록하러 가기 &rarr;</button>
      {% else %}
        조건에 맞는 거래내역이 없습니다. 검색어나 기간 필터를 조정해 보세요.
      {% endif %}
    </div>
    {% endif %}
  </div>

  <!-- 하단 합계 및 선택 저장 바 -->
  <div class="bottom-summary">
    <div class="sum-metrics">
      {% set bank_sums = result.summary.bank_original %}
      {% if bank_sums %}
        {% for b in bank_sums %}
        <div class="sum-group">
          {% if params.direction == 'out' %}
            <span class="sum-label">전체 출금{% if b.currency != 'KRW' %} ({{ b.currency }}){% endif %}</span>
            <span class="sum-val">{{ b.out_formatted }}{% if b.currency == 'KRW' %}원{% else %} {{ b.currency }}{% endif %}</span>
          {% elif params.direction == 'in' %}
            <span class="sum-label">전체 입금{% if b.currency != 'KRW' %} ({{ b.currency }}){% endif %}</span>
            <span class="sum-val">{{ b.in_formatted }}{% if b.currency == 'KRW' %}원{% else %} {{ b.currency }}{% endif %}</span>
          {% else %}
            <span class="sum-label">입금</span>
            <span class="sum-val amt-in" style="font-size:17px;">+{{ b.in_formatted }}{% if b.currency == 'KRW' %}원{% else %} {{ b.currency }}{% endif %}</span>
            <span class="sum-label" style="margin-left:8px;">출금</span>
            <span class="sum-val amt-out" style="font-size:17px;">-{{ b.out_formatted }}{% if b.currency == 'KRW' %}원{% else %} {{ b.currency }}{% endif %}</span>
          {% endif %}
        </div>
        {% endfor %}
      {% else %}
        <div class="sum-group"><span class="sum-label">합계</span><span class="sum-val">0원</span></div>
      {% endif %}

      <span class="sum-sep"></span>

      <div class="sum-group" id="selectedSumBox">
        <span class="sum-label" id="selectedLabel">선택한 0건 합계</span>
        <span class="sum-val" id="selectedVal">0원</span>
      </div>
    </div>

    <button type="button" class="btn-primary btn-lg" id="exportSelectedBtn" onclick="exportExcel(true)" disabled>
      &#8595; 선택한 거래 엑셀로 저장
    </button>
  </div>

  <div class="below-hint" style="margin-top:12px;">
    &#9432; 거래 행을 클릭하면 앞뒤 거래 내역과 원본 파일 위치를 확인하고 메모를 남길 수 있습니다.
  </div>
</div>

<!-- 거래 상세 · 전후 5건 · 메모 모달 -->
<div class="modal-backdrop" id="txModal" onclick="if(event.target===this) closeModal('txModal')">
  <div class="modal-box">
    <div class="modal-head">
      <h3>거래 상세 내역</h3>
      <button type="button" onclick="closeModal('txModal')">닫기</button>
    </div>
    <div id="txModalBody">불러오는 중...</div>
  </div>
</div>

<!-- 사용 가이드 모달 -->
<div class="modal-backdrop" id="guideModal" onclick="if(event.target===this) closeModal('guideModal')">
  <div class="modal-box">
    <div class="modal-head">
      <h3>거래추적기 사용 가이드</h3>
      <button type="button" onclick="closeModal('guideModal')">닫기</button>
    </div>
    <div style="display:flex; flex-direction:column; gap:14px; font-size:14px;">
      <div>
        <strong>1. 은행에 자동 접속하나요?</strong>
        <p style="margin:4px 0 0; color:#475569;">아니요. 금융정보 보호를 위해 로그인이나 인증서를 요구하지 않습니다. 각 은행에서 내려받은 엑셀 파일만 내 컴퓨터에서 읽어 정리합니다.</p>
      </div>
      <div>
        <strong>2. 비밀번호가 걸린 엑셀은 어떻게 하나요?</strong>
        <p style="margin:4px 0 0; color:#475569;">카카오·토스·케이뱅크·하나 등 암호가 걸린 파일을 선택하면 비밀번호 입력칸이 자동으로 나타납니다. 비밀번호는 메모리에서만 복호화에 쓰이며, <code>{{ keychain_label }}</code> 저장을 체크하면 다음부터 자동 입력됩니다.</p>
      </div>
      <div>
        <strong>3. 같은 파일을 또 올리면 중복되나요?</strong>
        <p style="margin:4px 0 0; color:#475569;">아니요. 기간이 겹치는 엑셀을 올려도 중복 거래는 자동으로 걸러지고 새 거래만 추가됩니다.</p>
      </div>
      <div>
        <strong>4. 내 데이터는 어디에 저장되나요?</strong>
        <p style="margin:4px 0 0; color:#475569;">100% 내 컴퓨터 <code>{{ data_dir }}</code> 폴더에만 저장되며 외부 서버로 절대 전송되지 않습니다. PC 교체 시 해당 폴더만 복사하면 그대로 옮길 수 있습니다.</p>
      </div>
    </div>
  </div>
</div>

<footer class="footer-bar">
  <span>&#128274; 100% 내 컴퓨터 로컬 실행 (외부 서버 전송 없음) &middot; 법적 효력 없음 (개인 정리 참고용)</span>
  <span>데이터 저장 위치: <code>{{ data_dir }}</code></span>
</footer>

<script>
const BANK_GUIDES = {{ bank_guides_json|safe }};
let stagedFiles = []; // [{file: File, encrypted: bool}]
let currentTxId = null;

function switchTab(tab) {
  document.getElementById('tabFiles').classList.toggle('hidden', tab !== 'files');
  document.getElementById('tabSearch').classList.toggle('hidden', tab !== 'search');
  document.getElementById('navFiles').classList.toggle('active', tab === 'files');
  document.getElementById('navSearch').classList.toggle('active', tab === 'search');
  const url = new URL(window.location.href);
  url.searchParams.set('tab', tab);
  window.history.replaceState({}, '', url.toString());
}

function openModal(id) { document.getElementById(id).classList.add('open'); }
function closeModal(id) { document.getElementById(id).classList.remove('open'); }

function triggerFilePicker() {
  const inp = document.getElementById('hiddenFileInput');
  inp.value = '';
  inp.click();
}

// Drag & Drop support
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

// Bank Detail Guide (Screen 2)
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

  const leftEl = document.getElementById('guideLeftSteps');
  leftEl.innerHTML = b.left_steps.map((s, idx) =>
    `<li><span class="guide-num">${idx + 1}</span><span>${esc(s)}</span></li>`
  ).join('');

  const offset = b.left_steps.length;
  const rightEl = document.getElementById('guideRightSteps');
  rightEl.innerHTML = b.right_steps.map((s, idx) =>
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

// Step 2: Inspect files for encryption & render staging screen (Screen 3)
async function handleFilesSelected(fileList) {
  const incoming = Array.from(fileList || []).filter(f => /\\.(xls|xlsx)$/i.test(f.name));
  if (!incoming.length) {
    alert('.xls 또는 .xlsx 엑셀 파일만 선택해 주세요.');
    return;
  }

  // Inspect encryption status in memory
  const fd = new FormData();
  for (const f of incoming) fd.append('files', f);
  let encMap = {};
  try {
    const resp = await fetch('/api/inspect-files', { method: 'POST', body: fd });
    const data = await resp.json();
    for (const item of (data.files || [])) {
      encMap[item.filename] = !!item.encrypted;
    }
  } catch (e) {}

  for (const f of incoming) {
    const exists = stagedFiles.some(x => x.file.name === f.name && x.file.size === f.size);
    if (!exists) {
      stagedFiles.push({ file: f, encrypted: !!encMap[f.name] });
    }
  }
  renderStep2();
}

function renderStep2() {
  if (!stagedFiles.length) {
    cancelStep2();
    return;
  }
  document.getElementById('viewStep1').classList.add('hidden');
  document.getElementById('viewBankGuide').classList.add('hidden');
  document.getElementById('viewStep2').classList.remove('hidden');
  document.getElementById('importResults').innerHTML = '';
  document.getElementById('afterImportBar').classList.add('hidden');

  document.getElementById('stagedCountTitle').textContent = `선택한 파일 ${stagedFiles.length}개`;
  const btn = document.getElementById('submitImportBtn');
  btn.disabled = false;
  btn.textContent = `선택한 파일 ${stagedFiles.length}개 등록하기 →`;

  const listEl = document.getElementById('stagedList');
  listEl.innerHTML = stagedFiles.map((item, idx) => `
    <div class="staged-item">
      <div class="staged-info">
        <span style="display:inline-flex;align-items:center;justify-content:center;width:30px;height:30px;border-radius:7px;background:#dcfce7;color:#15803d;font-weight:800;font-size:12px;">XLS</span>
        <span class="staged-name">${esc(item.file.name)}</span>
        ${item.encrypted
          ? '<span class="pill-lock">&#128274; 비밀번호 필요</span>'
          : '<span class="pill-open">암호 없음</span>'}
      </div>
      <button type="button" style="padding:6px 12px;font-size:13px;" onclick="removeStagedFile(${idx})">목록에서 빼기</button>
    </div>
  `).join('');

  const anyEncrypted = stagedFiles.some(x => x.encrypted);
  document.getElementById('pwSection').classList.toggle('hidden', !anyEncrypted);
  window.scrollTo({ top: 0, behavior: 'smooth' });
}

function removeStagedFile(idx) {
  stagedFiles.splice(idx, 1);
  renderStep2();
}

function cancelStep2() {
  stagedFiles = [];
  document.getElementById('viewStep2').classList.add('hidden');
  document.getElementById('viewStep1').classList.remove('hidden');
}

function resetToStep1() {
  window.location.href = '/?tab=files';
}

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

    if (data.keychain_saved) {
      box.innerHTML += '<div class="res-item res-ok">&#128273; 비밀번호가 이 PC에 안전하게 저장되었습니다.</div>';
    }
    if (anyOk) {
      document.getElementById('afterImportBar').classList.remove('hidden');
      btn.textContent = '등록 완료';
    } else {
      btn.disabled = false;
      btn.textContent = `다시 등록하기 →`;
    }
  } catch (err) {
    document.getElementById('importResults').innerHTML = `<div class="res-item res-err">오류가 발생했습니다: ${esc(String(err))}</div>`;
    btn.disabled = false;
    btn.textContent = `선택한 파일 ${stagedFiles.length}개 등록하기 →`;
  }
}

// Search tab helpers (Screen 4)
function toggleAdvFilters() {
  document.getElementById('advFilters').classList.toggle('open');
}

function applyPeriodPreset(val) {
  const fromEl = document.getElementById('dateFrom');
  const toEl = document.getElementById('dateTo');
  const form = document.getElementById('searchForm');
  if (val === 'all') {
    fromEl.value = '';
    toEl.value = '';
    form.submit();
    return;
  }
  if (val === 'custom') {
    document.getElementById('advFilters').classList.add('open');
    return;
  }
  const now = new Date();
  const toStr = now.toISOString().slice(0, 10);
  const start = new Date(now);
  if (val === '3m') start.setMonth(start.getMonth() - 3);
  else if (val === '1y') start.setFullYear(start.getFullYear() - 1);
  else if (val === '3y') start.setFullYear(start.getFullYear() - 3);
  fromEl.value = start.toISOString().slice(0, 10);
  toEl.value = toStr;
  form.submit();
}

function toggleSelectAll(master) {
  document.querySelectorAll('.tx-check').forEach(cb => {
    cb.checked = master.checked;
    const tr = cb.closest('tr');
    if (tr) tr.classList.toggle('selected', cb.checked);
  });
  updateSelectedSummary();
}

function formatMinorJS(minor, scale) {
  const abs = Math.abs(minor);
  if (scale === 0) return abs.toLocaleString('ko-KR');
  const div = Math.pow(10, scale);
  return (abs / div).toLocaleString('ko-KR', { minimumFractionDigits: scale, maximumFractionDigits: scale });
}

function updateSelectedSummary() {
  const checks = Array.from(document.querySelectorAll('.tx-check:checked'));
  document.querySelectorAll('.tx-check').forEach(cb => {
    const tr = cb.closest('tr');
    if (tr) tr.classList.toggle('selected', cb.checked);
  });
  const btn = document.getElementById('exportSelectedBtn');
  const lbl = document.getElementById('selectedLabel');
  const val = document.getElementById('selectedVal');
  lbl.textContent = `선택한 ${checks.length}건 합계`;
  if (!checks.length) {
    val.textContent = '0원';
    btn.disabled = true;
    btn.textContent = '↓ 선택한 거래 엑셀로 저장';
    return;
  }
  btn.disabled = false;
  btn.textContent = `↓ 선택한 ${checks.length}건 엑셀로 저장`;

  const byCurr = {};
  for (const cb of checks) {
    const c = cb.dataset.currency;
    const sc = parseInt(cb.dataset.scale, 10) || 0;
    const signed = parseInt(cb.dataset.signed, 10) || 0;
    if (!byCurr[c]) byCurr[c] = { scale: sc, absSum: 0, net: 0 };
    byCurr[c].absSum += Math.abs(signed);
    byCurr[c].net += signed;
  }
  const parts = Object.keys(byCurr).sort().map(c => {
    const b = byCurr[c];
    const fmt = formatMinorJS(b.absSum, b.scale);
    return c === 'KRW' ? `${fmt}원` : `${fmt} ${c}`;
  });
  val.textContent = parts.join(' / ');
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

// Transaction Detail Modal (context +-5 + memo)
async function openTxModal(txId, ev) {
  if (ev && ev.target && ev.target.tagName === 'INPUT') return;
  currentTxId = txId;
  openModal('txModal');
  const body = document.getElementById('txModalBody');
  body.innerHTML = '<div style="padding:20px;text-align:center;color:#64748b;">불러오는 중...</div>';

  const resp = await fetch('/api/tx/' + txId);
  if (!resp.ok) {
    body.innerHTML = '<div class="res-item res-err">거래 상세를 불러오지 못했습니다.</div>';
    return;
  }
  const data = await resp.json();
  const t = data.tx;

  const ctxHtml = (rows, isCur) => rows.map(r => `
    <div class="ctx-row ${isCur ? 'cur' : ''}" onclick="openTxModal(${r.id})">
      <span>${esc(r.tx_date)} ${esc(r.raw_description || r.raw_type)}</span>
      <span class="${r.direction === 'in' ? 'amt-in' : (r.direction === 'out' ? 'amt-out' : '')}">${esc(r.amount_formatted)} ${esc(r.currency)}</span>
    </div>
  `).join('');

  body.innerHTML = `
    <div class="kv">
      <div class="k">거래일시</div><div><strong>${esc(t.tx_date)} ${esc(t.tx_time)}</strong></div>
      <div class="k">은행 / 계좌</div><div>${esc(t.institution)} &middot; ${esc(t.account_display)}</div>
      <div class="k">금액 / 잔액</div><div><strong>${esc(t.amount_formatted)} ${esc(t.currency)}</strong> (잔액 ${esc(t.balance_formatted)})</div>
      <div class="k">적요 / 내용</div><div>${esc(t.raw_type)} / ${esc(t.raw_description)}</div>
      <div class="k">원본 위치</div><div class="sub-meta">${esc(t.original_filename)} (${esc(t.source_sheet)} #${t.source_row_no}행)</div>
    </div>

    <div style="margin-top:16px; padding-top:14px; border-top:1px solid var(--border);">
      <strong style="font-size:14px;">사용자 메모</strong>
      <textarea id="modalMemoInput" rows="2" style="width:100%;margin-top:6px;padding:8px 10px;border:1px solid #cbd5e1;border-radius:8px;font-family:inherit;font-size:13.5px;" placeholder="예: 부동산 계약금, 이사 잔금 등">${esc(t.user_memo || '')}</textarea>
      <div style="margin-top:8px; display:flex; align-items:center; gap:10px;">
        <button type="button" class="btn-primary" style="padding:7px 14px;" onclick="saveModalMemo(${t.id})">메모 저장</button>
        <span id="modalMemoStatus" class="sub-meta"></span>
      </div>
    </div>

    <div style="margin-top:16px; padding-top:14px; border-top:1px solid var(--border);">
      <strong style="font-size:14px;">같은 계좌 앞뒤 거래 (전후 5건)</strong>
      <div class="ctx-list">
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
    const cell = document.getElementById('memo-cell-' + txId);
    if (cell) cell.textContent = memo.trim();
  } else {
    st.textContent = '저장 실패';
  }
}

async function shutdownApp() {
  if (!confirm('거래추적기 프로그램을 종료할까요?')) return;
  try { await fetch('/api/shutdown', { method: 'POST' }); } catch (e) {}
  document.body.innerHTML = '<div style="max-width:460px;margin:90px auto;padding:32px;background:#fff;border:1px solid #e2e8f0;border-radius:14px;text-align:center;font-family:sans-serif;"><h2 style="margin:0 0 10px;">거래추적기가 종료되었습니다</h2><p style="color:#64748b;margin:0;">안전하게 종료되었으니 이 브라우저 창을 닫으셔도 됩니다.</p></div>';
}

function esc(s) {
  return String(s || '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
}
</script>
</body>
</html>
"""


def _extract_search_params(args) -> dict:
    return {
        "q": args.get("q", ""),
        "date_from": args.get("date_from", ""),
        "date_to": args.get("date_to", ""),
        "amount_exact": args.get("amount_exact", ""),
        "amount_min": args.get("amount_min", ""),
        "amount_max": args.get("amount_max", ""),
        "direction": args.get("direction", ""),
        "institution": args.get("institution", ""),
        "account_id": args.get("account_id", ""),
        "currency": args.get("currency", ""),
        "include_banksalad": args.get("include_banksalad") in ("1", "true", "on"),
    }


def create_app(
    db_path: Path = DEFAULT_DB_PATH,
    raw_dir: Path | None = None,
    on_shutdown: Callable[[], None] | None = None,
) -> Flask:
    app = Flask(__name__)
    app.config["DB_PATH"] = Path(db_path)
    app.config["RAW_DIR"] = Path(raw_dir) if raw_dir else Path(db_path).parent / "raw"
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
        finally:
            conn.close()

        has_any_files = len(opts["source_files"]) > 0
        if req_tab in ("files", "search"):
            active_tab = req_tab
        else:
            active_tab = "search" if has_any_files else "files"

        bank_accounts = [a for a in opts["accounts"] if a["source_tier"] == "bank_original"]
        bank_inst_count = len({a["institution"] for a in bank_accounts})

        # Per-institution latest transaction date & counts for the Files tab bank list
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
            bank_inst_count=bank_inst_count,
            bank_acc_count=len(bank_accounts),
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

    @app.post("/api/shutdown")
    def api_shutdown():
        if on_shutdown is None:
            return jsonify({"ok": False, "error": "종료 기능이 비활성화되어 있습니다."}), 400
        on_shutdown()
        return jsonify({"ok": True})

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
