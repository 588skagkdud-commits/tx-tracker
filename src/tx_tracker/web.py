from __future__ import annotations

import logging
from datetime import datetime
from pathlib import Path
from urllib.parse import quote

from typing import Callable

from flask import Flask, Response, jsonify, render_template_string, request

from .db import DEFAULT_DB_PATH, init_db
from .export_xlsx import build_export_xlsx
from .ingest import ingest_bytes
from .keychain import get_keychain_label, get_saved_password, is_keychain_available, save_password
from .parsers import SUPPORTED_INSTITUTIONS
from .search import (
    get_transaction_detail,
    list_filter_options,
    search_transactions,
    update_user_memo,
)

HTML_TEMPLATE = """<!doctype html>
<html lang="ko">
<head>
<meta charset="utf-8" />
<meta name="viewport" content="width=device-width, initial-scale=1" />
<title>거래추적기 — 내 PC 계좌 통합 검색</title>
<style>
  :root {
    --bg: #f5f7fb;
    --card: #ffffff;
    --border: #e2e8f0;
    --text: #0f172a;
    --muted: #64748b;
    --accent: #2563eb;
    --accent-hover: #1d4ed8;
    --in-color: #0f766e;
    --out-color: #be123c;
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
    font-family: -apple-system, BlinkMacSystemFont, "Apple SD Gothic Neo", "Noto Sans KR", sans-serif;
    background: var(--bg);
    color: var(--text);
    font-size: 14px;
    line-height: 1.45;
  }
  header {
    background: var(--card);
    border-bottom: 1px solid var(--border);
    padding: 12px 20px;
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 12px;
    position: sticky;
    top: 0;
    z-index: 20;
  }
  .brand { display: flex; align-items: center; gap: 10px; }
  .brand h1 { margin: 0; font-size: 17px; font-weight: 700; }
  .brand .stats { color: var(--muted); font-size: 12px; }
  .header-actions { display: flex; gap: 8px; align-items: center; }
  button, .btn {
    font-family: inherit;
    font-size: 13px;
    padding: 7px 12px;
    border-radius: 7px;
    border: 1px solid var(--border);
    background: var(--card);
    color: var(--text);
    cursor: pointer;
    font-weight: 500;
  }
  button:hover { background: #f1f5f9; }
  button.primary {
    background: var(--accent);
    border-color: var(--accent);
    color: #fff;
  }
  button.primary:hover { background: var(--accent-hover); }
  main { max-width: 1520px; margin: 0 auto; padding: 16px 20px 40px; }
  .panel {
    background: var(--card);
    border: 1px solid var(--border);
    border-radius: 10px;
    padding: 14px 16px;
    margin-bottom: 14px;
  }
  .upload-drawer { display: none; border-color: #93c5fd; background: #f8fbff; }
  .upload-drawer.open { display: block; }
  .upload-row { display: flex; flex-wrap: wrap; gap: 10px; align-items: center; }
  .upload-results { margin-top: 10px; display: flex; flex-direction: column; gap: 6px; }
  .res-item {
    padding: 8px 10px;
    border-radius: 6px;
    font-size: 13px;
    border: 1px solid var(--border);
    background: #fff;
  }
  .res-ok { border-color: #86efac; background: #f0fdf4; }
  .res-dup { border-color: #cbd5e1; background: #f8fafc; }
  .res-err { border-color: #fca5a5; background: #fef2f2; color: var(--err-text); }

  .search-grid { display: flex; flex-direction: column; gap: 10px; }
  .search-top { display: flex; gap: 8px; flex-wrap: wrap; }
  .search-top input[type="text"] {
    flex: 1;
    min-width: 240px;
    padding: 9px 12px;
    border: 1.5px solid #cbd5e1;
    border-radius: 8px;
    font-size: 14px;
  }
  .search-top input[type="text"]:focus { outline: none; border-color: var(--accent); }
  .filters {
    display: flex;
    flex-wrap: wrap;
    gap: 8px;
    align-items: center;
  }
  .filters label {
    display: inline-flex;
    align-items: center;
    gap: 4px;
    font-size: 12px;
    color: var(--muted);
  }
  .filters input, .filters select {
    padding: 5px 8px;
    border: 1px solid var(--border);
    border-radius: 6px;
    font-size: 12px;
    background: #fff;
    color: var(--text);
  }
  .filters input.num { width: 105px; }
  .toggle-bs {
    display: inline-flex;
    align-items: center;
    gap: 5px;
    padding: 5px 10px;
    border-radius: 6px;
    background: #f1f5f9;
    font-size: 12px;
    color: var(--text) !important;
    cursor: pointer;
    user-select: none;
  }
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
    background: var(--card);
    border: 1px solid var(--border);
    border-radius: 8px;
    padding: 8px 12px;
    font-size: 12px;
    min-width: 240px;
  }
  .sum-card.agg { border-style: dashed; background: #fafafa; }
  .sum-card.sel { border-color: #93c5fd; background: #eff6ff; }
  .sum-title { font-weight: 700; margin-bottom: 4px; display: flex; gap: 6px; align-items: center; }
  .sum-line { font-variant-numeric: tabular-nums; display: flex; gap: 10px; flex-wrap: wrap; }
  .export-actions { display: flex; gap: 6px; align-items: center; flex-wrap: wrap; }

  .workspace {
    display: grid;
    grid-template-columns: 1fr;
    gap: 14px;
    align-items: start;
  }
  .workspace.with-detail { grid-template-columns: minmax(0, 1.45fr) minmax(340px, 0.85fr); }
  @media (max-width: 1080px) {
    .workspace.with-detail { grid-template-columns: 1fr; }
  }
  .table-wrap {
    background: var(--card);
    border: 1px solid var(--border);
    border-radius: 10px;
    overflow: auto;
    max-height: calc(100vh - 280px);
  }
  table { width: 100%; border-collapse: collapse; font-size: 13px; }
  th, td {
    padding: 8px 10px;
    border-bottom: 1px solid #f1f5f9;
    text-align: left;
    vertical-align: middle;
  }
  th {
    position: sticky;
    top: 0;
    background: #f8fafc;
    font-weight: 600;
    font-size: 12px;
    color: var(--muted);
    border-bottom: 1px solid var(--border);
    z-index: 2;
    white-space: nowrap;
  }
  tbody tr { cursor: pointer; }
  tbody tr:hover { background: #f8fafc; }
  tbody tr.active-row { background: #eff6ff; }
  .num-col { text-align: right; font-variant-numeric: tabular-nums; white-space: nowrap; }
  .amt-in { color: var(--in-color); font-weight: 600; }
  .amt-out { color: var(--out-color); font-weight: 600; }
  .amt-zero { color: var(--muted); }
  .badge {
    display: inline-block;
    padding: 1px 6px;
    border-radius: 4px;
    font-size: 11px;
    font-weight: 600;
    white-space: nowrap;
  }
  .badge-bank { background: #e0f2fe; color: #0369a1; }
  .badge-agg { background: #f3e8ff; color: #7e22ce; }
  .badge-memo { background: #fef3c7; color: #92400e; }
  .badge-warn { background: var(--warn-bg); color: var(--warn-text); }
  .muted { color: var(--muted); font-size: 12px; }
  .desc-cell { max-width: 280px; word-break: break-word; }

  .detail-panel {
    background: var(--card);
    border: 1px solid var(--border);
    border-radius: 10px;
    padding: 14px 16px;
    position: sticky;
    top: 68px;
    max-height: calc(100vh - 90px);
    overflow-y: auto;
    display: none;
  }
  .detail-panel.open { display: block; }
  .detail-head { display: flex; justify-content: space-between; align-items: center; margin-bottom: 10px; }
  .detail-head h2 { margin: 0; font-size: 15px; }
  .kv { display: grid; grid-template-columns: 95px 1fr; gap: 5px 10px; font-size: 12.5px; margin-bottom: 12px; }
  .kv .k { color: var(--muted); }
  .memo-box { margin-bottom: 14px; }
  .memo-box textarea {
    width: 100%;
    min-height: 62px;
    padding: 8px;
    border: 1px solid #cbd5e1;
    border-radius: 6px;
    font-family: inherit;
    font-size: 13px;
    resize: vertical;
  }
  .memo-actions { display: flex; justify-content: space-between; align-items: center; margin-top: 6px; }
  .neighbor-list { border-top: 1px solid var(--border); padding-top: 10px; }
  .neighbor-list h3 { margin: 0 0 8px; font-size: 13px; }
  .nb-item {
    display: grid;
    grid-template-columns: 112px 1fr auto;
    gap: 6px;
    padding: 6px 8px;
    border-radius: 6px;
    font-size: 12px;
    cursor: pointer;
    border: 1px solid transparent;
  }
  .nb-item:hover { background: #f8fafc; }
  .nb-item.current { background: #eff6ff; border-color: #93c5fd; font-weight: 600; cursor: default; }
  .files-modal { display: none; }
  .files-modal.open { display: block; }
  .empty-state { padding: 36px 20px; text-align: center; color: var(--muted); }
</style>
</head>
<body>
<header>
  <div class="brand">
    <h1>거래추적기</h1>
    <span class="stats" id="headerStats">
      은행 원본 {{ opts.bank_count }}건 · 뱅크샐러드 {{ opts.agg_count }}건 · 등록 파일 {{ opts.source_files|length }}개
    </span>
  </div>
  <div class="header-actions">
    <button type="button" onclick="toggleSection('filesPanel')">등록 파일 ({{ opts.source_files|length }})</button>
    <button type="button" class="primary" onclick="toggleSection('uploadDrawer')">+ 파일 추가</button>
    {% if shutdown_enabled %}
    <button type="button" onclick="shutdownApp()" style="color:var(--muted);">종료</button>
    {% endif %}
  </div>
</header>

<main>
  <!-- 파일 추가 드로어 -->
  <section class="panel upload-drawer {% if opts.source_files|length == 0 %}open{% endif %}" id="uploadDrawer">
    <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:8px;">
      <strong>파일 일괄 추가 ({{ supported_institutions|join(' · ') }})</strong>
      <button type="button" onclick="toggleSection('uploadDrawer')">닫기</button>
    </div>
    <form id="uploadForm" onsubmit="handleUpload(event)">
      <div class="upload-row">
        <input type="file" id="fileInput" name="files" multiple accept=".xls,.xlsx" required />
        <input type="password" id="passwordInput" name="password" placeholder="암호화 파일 비밀번호 (저장 시 생략 가능)" autocomplete="off" style="padding:6px 10px; border:1px solid var(--border); border-radius:6px; width:275px;" />
        {% if keychain_available %}
        <label style="display:inline-flex; align-items:center; gap:4px; font-size:12px; color:var(--muted); cursor:pointer;">
          <input type="checkbox" id="saveKeychainInput" name="save_keychain" value="1" />
          {{ keychain_label }}에 저장
        </label>
        {% endif %}
        <button type="submit" class="primary" id="uploadBtn">가져오기</button>
      </div>
      <div class="muted" style="margin-top:6px;">
        🔒 <strong>100% 내 PC 로컬 처리</strong> — 금융거래 내역은 외부 서버로 전송되지 않으며, 원본 파일은 <code>{{ data_dir }}</code> 안에만 보관됩니다. 복호화는 메모리에서만 수행합니다.
      </div>
    </form>
    <div class="upload-results" id="uploadResults"></div>
  </section>

  <!-- 등록된 파일 목록 -->
  <section class="panel files-modal" id="filesPanel">
    <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:8px;">
      <strong>등록된 원본 파일 현황</strong>
      <button type="button" onclick="toggleSection('filesPanel')">닫기</button>
    </div>
    {% if opts.source_files %}
    <div style="overflow-x:auto;">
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
            <td>{{ f.institution }}</td>
            <td>{{ f.original_filename }}</td>
            <td class="muted">{{ f.period_start or '-' }} ~ {{ f.period_end or '-' }}</td>
            <td class="num-col">{{ f.row_count }}</td>
            <td class="num-col">{{ f.inserted_count }}</td>
            <td class="num-col">{{ f.skipped_dup_count }}</td>
            <td>
              {% if f.unverified_format %}
                <span class="badge badge-warn">실거래 미검증 (0건 표본)</span>
              {% elif f.balance_ok == 1 %}
                <span class="badge" style="background:var(--ok-bg);color:var(--ok-text);">잔액 연속성 OK</span>
              {% elif f.balance_ok == 0 %}
                <span class="badge" style="background:var(--err-bg);color:var(--err-text);">잔액 불일치 {{ f.balance_mismatch_count }}건</span>
              {% else %}
                <span class="muted">보조 데이터</span>
              {% endif %}
            </td>
          </tr>
          {% endfor %}
        </tbody>
      </table>
    </div>
    {% else %}
    <div class="muted">아직 등록된 파일이 없습니다. 우측 상단 <strong>+ 파일 추가</strong>로 거래내역을 올려주세요.</div>
    {% endif %}
  </section>

  <!-- 통합 검색 패널 -->
  <section class="panel">
    <form id="searchForm" method="get" action="/" class="search-grid">
      <div class="search-top">
        <input type="text" name="q" value="{{ params.q }}" placeholder="예: 홍길동 1000만원 / 길동 / 500만 / 계약금 (이름·적요·메모·금액 자유 검색)" />
        <button type="submit" class="primary">검색</button>
        <button type="button" onclick="window.location.href='/'">초기화</button>
      </div>
      <div class="filters">
        <label>기간 <input type="date" name="date_from" value="{{ params.date_from }}" /> ~ <input type="date" name="date_to" value="{{ params.date_to }}" /></label>
        <label>금액 <input type="text" class="num" name="amount_min" value="{{ params.amount_min }}" placeholder="최소 (예: 500만)" /> ~ <input type="text" class="num" name="amount_max" value="{{ params.amount_max }}" placeholder="최대" /></label>
        <label>구분
          <select name="direction">
            <option value="">전체</option>
            <option value="in" {% if params.direction == 'in' %}selected{% endif %}>입금</option>
            <option value="out" {% if params.direction == 'out' %}selected{% endif %}>출금</option>
            <option value="zero" {% if params.direction == 'zero' %}selected{% endif %}>0원</option>
          </select>
        </label>
        <label>은행/기관
          <select name="institution">
            <option value="">전체</option>
            {% for inst in opts.institutions %}
            <option value="{{ inst }}" {% if params.institution == inst %}selected{% endif %}>{{ inst }}</option>
            {% endfor %}
          </select>
        </label>
        <label>계좌
          <select name="account_id">
            <option value="">전체</option>
            {% for acc in opts.accounts %}
            <option value="{{ acc.id }}" {% if params.account_id == (acc.id|string) %}selected{% endif %}>
              {{ acc.institution }} · {{ acc.account_display }} ({{ acc.tx_count }}건)
            </option>
            {% endfor %}
          </select>
        </label>
        <label>통화
          <select name="currency">
            <option value="">전체</option>
            {% for cur in opts.currencies %}
            <option value="{{ cur }}" {% if params.currency == cur %}selected{% endif %}>{{ cur }}</option>
            {% endfor %}
          </select>
        </label>
        <label class="toggle-bs">
          <input type="checkbox" name="include_banksalad" value="1" {% if params.include_banksalad %}checked{% endif %} onchange="document.getElementById('searchForm').submit()" />
          뱅크샐러드 포함
        </label>
      </div>
    </form>
  </section>

  <!-- 건수·합계 및 엑셀 다운로드 바 -->
  <div class="summary-bar">
    <div class="summary-cards">
      <div class="sum-card">
        <div class="sum-title"><span class="badge badge-bank">은행 원본</span> 통화별 합계</div>
        {% if result.summary.bank_original %}
          {% for b in result.summary.bank_original %}
          <div class="sum-line">
            <strong>{{ b.currency }}</strong>
            <span>{{ b.count }}건</span>
            <span class="amt-in">입금 +{{ b.in_formatted }}</span>
            <span class="amt-out">출금 -{{ b.out_formatted }}</span>
            <span>순액 {{ b.net_formatted }}</span>
          </div>
          {% endfor %}
        {% else %}
          <div class="muted">0건</div>
        {% endif %}
      </div>

      {% if params.include_banksalad %}
      <div class="sum-card agg">
        <div class="sum-title"><span class="badge badge-agg">뱅크샐러드 (보조)</span> 별도 집계</div>
        {% if result.summary.aggregator %}
          {% for b in result.summary.aggregator %}
          <div class="sum-line">
            <strong>{{ b.currency }}</strong>
            <span>{{ b.count }}건</span>
            <span class="amt-in">입금 +{{ b.in_formatted }}</span>
            <span class="amt-out">출금 -{{ b.out_formatted }}</span>
            <span>순액 {{ b.net_formatted }}</span>
          </div>
          {% endfor %}
        {% else %}
          <div class="muted">0건</div>
        {% endif %}
      </div>
      {% endif %}

      <div class="sum-card sel" id="selectionCard" style="display:none;">
        <div class="sum-title">☑️ 선택 거래 합계 (분할 송금 확인)</div>
        <div id="selectionSummary"></div>
      </div>
    </div>

    <div class="export-actions">
      <button type="button" id="exportSelectedBtn" onclick="exportExcel(true)" style="display:none;">선택 거래 엑셀</button>
      <button type="button" onclick="exportExcel(false)">검색 결과 엑셀 다운로드</button>
    </div>
  </div>

  {% if result.truncated %}
  <div class="muted" style="margin-bottom:8px;">
    총 {{ result.total_count }}건 중 최신 {{ result.limit }}건만 표에 표시했습니다. (합계와 엑셀 다운로드는 전체 {{ result.total_count }}건 기준입니다.)
  </div>
  {% endif %}

  <!-- 메인 테이블 + 상세 패널 -->
  <div class="workspace" id="workspace">
    <div class="table-wrap">
      {% if result['items'] %}
      <table>
        <thead>
          <tr>
            <th style="width:32px;"><input type="checkbox" id="checkAll" onclick="toggleAllChecks(this)" /></th>
            <th>거래일시</th>
            <th>출처</th>
            <th>은행</th>
            <th>본인 계좌</th>
            <th class="num-col">입출금액</th>
            <th class="num-col">잔액</th>
            <th>적요</th>
            <th>내용 / 메모</th>
          </tr>
        </thead>
        <tbody>
          {% for tx in result['items'] %}
          <tr data-tx-id="{{ tx.id }}"
              data-tier="{{ tx.source_tier }}"
              data-currency="{{ tx.currency }}"
              data-scale="{{ tx.currency_scale }}"
              data-signed="{{ tx.signed_amount_minor }}"
              onclick="openDetail({{ tx.id }}, this)">
            <td onclick="event.stopPropagation()">
              <input type="checkbox" class="row-check" value="{{ tx.id }}" onchange="recalcSelection()" />
            </td>
            <td style="white-space:nowrap;">
              {{ tx.tx_date }} <span class="muted">{{ tx.tx_time }}</span>
              {% if not tx.time_reliable %}<span class="badge badge-warn" title="카드 승인/취소 일괄 기록 시각">자정</span>{% endif %}
            </td>
            <td>
              {% if tx.source_tier == 'bank_original' %}
                <span class="badge badge-bank">은행</span>
              {% else %}
                <span class="badge badge-agg">뱅샐</span>
              {% endif %}
            </td>
            <td style="white-space:nowrap;">{{ tx.institution }}</td>
            <td style="white-space:nowrap;">{{ tx.account_display }}</td>
            <td class="num-col {% if tx.direction == 'in' %}amt-in{% elif tx.direction == 'out' %}amt-out{% else %}amt-zero{% endif %}">
              {{ tx.amount_formatted }} <span class="muted">{{ tx.currency }}</span>
            </td>
            <td class="num-col">{{ tx.balance_formatted or '-' }}</td>
            <td class="muted">{{ tx.raw_type }}</td>
            <td class="desc-cell">
              <div>{{ tx.raw_description or '(내용 없음)' }}</div>
              <div class="row-memo-wrap" id="rowMemo-{{ tx.id }}">
                {% if tx.user_memo %}<span class="badge badge-memo">메모: {{ tx.user_memo }}</span>{% endif %}
              </div>
            </td>
          </tr>
          {% endfor %}
        </tbody>
      </table>
      {% else %}
      <div class="empty-state">
        {% if opts.all_count == 0 %}
          아직 등록된 거래내역이 없습니다. 상단 <strong>+ 파일 추가</strong> 버튼으로 은행 엑셀 파일을 올려보세요.
        {% else %}
          검색 조건에 맞는 거래내역이 없습니다.
        {% endif %}
      </div>
      {% endif %}
    </div>

    <aside class="detail-panel" id="detailPanel">
      <div class="detail-head">
        <h2>거래 상세 & 앞뒤 5건</h2>
        <button type="button" onclick="closeDetail()">닫기</button>
      </div>
      <div id="detailBody"></div>
    </aside>
  </div>
</main>

<script>
function toggleSection(id) {
  document.getElementById(id).classList.toggle('open');
}

function formatMinorJS(minor, scale, showSign) {
  const sign = (showSign && minor > 0) ? '+' : (minor < 0 ? '-' : '');
  const absVal = Math.abs(minor);
  if (scale === 0) return sign + absVal.toLocaleString('ko-KR');
  const div = Math.pow(10, scale);
  const whole = Math.floor(absVal / div);
  const frac = String(absVal % div).padStart(scale, '0');
  return sign + whole.toLocaleString('ko-KR') + '.' + frac;
}

function toggleAllChecks(master) {
  document.querySelectorAll('.row-check').forEach(cb => { cb.checked = master.checked; });
  recalcSelection();
}

function getSelectedIds() {
  return Array.from(document.querySelectorAll('.row-check:checked')).map(cb => Number(cb.value));
}

function recalcSelection() {
  const checked = Array.from(document.querySelectorAll('.row-check:checked'));
  const card = document.getElementById('selectionCard');
  const btn = document.getElementById('exportSelectedBtn');
  if (checked.length === 0) {
    card.style.display = 'none';
    btn.style.display = 'none';
    return;
  }
  const byCurr = {};
  checked.forEach(cb => {
    const tr = cb.closest('tr');
    const curr = tr.dataset.currency;
    const scale = Number(tr.dataset.scale);
    const signed = Number(tr.dataset.signed);
    if (!byCurr[curr]) byCurr[curr] = { scale, count: 0, inM: 0, outM: 0, netM: 0 };
    byCurr[curr].count += 1;
    byCurr[curr].netM += signed;
    if (signed > 0) byCurr[curr].inM += signed;
    else if (signed < 0) byCurr[curr].outM += Math.abs(signed);
  });
  const lines = Object.keys(byCurr).sort().map(curr => {
    const b = byCurr[curr];
    return `<div class="sum-line">
      <strong>${curr}</strong>
      <span>${b.count}건</span>
      <span class="amt-in">입금 +${formatMinorJS(b.inM, b.scale, false)}</span>
      <span class="amt-out">출금 -${formatMinorJS(b.outM, b.scale, false)}</span>
      <span>순액 ${formatMinorJS(b.netM, b.scale, true)}</span>
    </div>`;
  });
  document.getElementById('selectionSummary').innerHTML = lines.join('');
  card.style.display = 'block';
  btn.style.display = 'inline-block';
}

function escapeHtml(s) {
  return String(s || '')
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
}

async function handleUpload(ev) {
  ev.preventDefault();
  const input = document.getElementById('fileInput');
  if (!input.files.length) return;
  const btn = document.getElementById('uploadBtn');
  btn.disabled = true;
  btn.textContent = '처리 중...';
  const fd = new FormData();
  for (const f of input.files) fd.append('files', f);
  fd.append('password', document.getElementById('passwordInput').value);
  const saveCb = document.getElementById('saveKeychainInput');
  if (saveCb && saveCb.checked) fd.append('save_keychain', '1');

  try {
    const resp = await fetch('/api/import', { method: 'POST', body: fd });
    const data = await resp.json();
    const box = document.getElementById('uploadResults');
    box.innerHTML = data.results.map(r => {
      let cls = 'res-ok';
      let msg = '';
      if (r.status === 'error') {
        cls = 'res-err';
        msg = `❌ <strong>${escapeHtml(r.filename)}</strong> — ${escapeHtml(r.error)}`;
      } else if (r.status === 'already_imported') {
        cls = 'res-dup';
        msg = `⏭️ <strong>${escapeHtml(r.filename)}</strong> (${escapeHtml(r.institution)}) — 이미 등록된 파일 (기존 ${r.row_count}건·메모 유지)`;
      } else {
        const balTxt = r.balance_ok === true ? ' · 잔액 연속성 OK' : (r.balance_ok === false ? ` · ⚠️ 잔액 불일치 ${r.balance_mismatch_count}건` : '');
        const unvTxt = r.unverified_format ? ' · ⚠️ 실거래 미검증(0건 표본)' : '';
        msg = `✅ <strong>${escapeHtml(r.filename)}</strong> (${escapeHtml(r.institution)}) — 읽음 ${r.row_count}건 / 신규 ${r.inserted_count}건 / 중복 제외 ${r.skipped_dup_count}건${balTxt}${unvTxt}`;
      }
      const warns = (r.warnings || []).map(w => `<div class="muted" style="margin-top:3px;">※ ${escapeHtml(w)}</div>`).join('');
      return `<div class="res-item ${cls}">${msg}${warns}</div>`;
    }).join('');
    document.getElementById('passwordInput').value = '';
    if (data.keychain_saved) {
      box.innerHTML += `<div class="res-item res-ok">🔐 비밀번호를 macOS Keychain에 저장했습니다. 다음부터 비워 두어도 자동으로 복호화됩니다.</div>`;
    }
    if (data.any_imported) {
      box.innerHTML += `<div style="margin-top:6px;"><button type="button" class="primary" onclick="window.location.reload()">새로고침하여 검색 결과 보기</button></div>`;
    }
  } catch (e) {
    document.getElementById('uploadResults').innerHTML = `<div class="res-item res-err">업로드 오류: ${escapeHtml(e)}</div>`;
  } finally {
    btn.disabled = false;
    btn.textContent = '가져오기';
  }
}

async function openDetail(txId, rowEl) {
  document.querySelectorAll('tbody tr.active-row').forEach(tr => tr.classList.remove('active-row'));
  if (rowEl) rowEl.classList.add('active-row');
  document.getElementById('workspace').classList.add('with-detail');
  const panel = document.getElementById('detailPanel');
  panel.classList.add('open');
  document.getElementById('detailBody').innerHTML = '<div class="muted">불러오는 중...</div>';

  const resp = await fetch(`/api/tx/${txId}`);
  const data = await resp.json();
  if (!resp.ok) {
    document.getElementById('detailBody').innerHTML = `<div class="res-err">${escapeHtml(data.error || '조회 실패')}</div>`;
    return;
  }
  const tx = data.tx;
  const renderNb = (item, isCur) => {
    const amtCls = item.direction === 'in' ? 'amt-in' : (item.direction === 'out' ? 'amt-out' : 'amt-zero');
    return `<div class="nb-item ${isCur ? 'current' : ''}" ${isCur ? '' : `onclick="openDetail(${item.id}, document.querySelector('tr[data-tx-id=\\'${item.id}\\']'))"`}>
      <div>${escapeHtml(item.tx_date)}<br><span class="muted">${escapeHtml(item.tx_time)}</span></div>
      <div>${escapeHtml(item.raw_description || '(내용 없음)')}<br><span class="muted">${escapeHtml(item.raw_type)}${item.user_memo ? ' · 메모:' + escapeHtml(item.user_memo) : ''}</span></div>
      <div class="num-col ${amtCls}">${escapeHtml(item.amount_formatted)}<br><span class="muted">${escapeHtml(item.balance_formatted)}</span></div>
    </div>`;
  };

  document.getElementById('detailBody').innerHTML = `
    <div class="kv">
      <div class="k">출처</div><div>${escapeHtml(tx.source_tier_label)} · ${escapeHtml(tx.institution)}</div>
      <div class="k">본인 계좌</div><div>${escapeHtml(tx.account_display)}</div>
      <div class="k">거래일시</div><div>${escapeHtml(tx.tx_date)} ${escapeHtml(tx.tx_time)} ${tx.time_reliable ? '' : '<span class="badge badge-warn">자정 기록</span>'}</div>
      <div class="k">금액</div><div class="${tx.direction==='in'?'amt-in':(tx.direction==='out'?'amt-out':'amt-zero')}">${escapeHtml(tx.amount_formatted)} ${escapeHtml(tx.currency)}</div>
      <div class="k">거래후잔액</div><div>${escapeHtml(tx.balance_formatted)}</div>
      <div class="k">적요/유형</div><div>${escapeHtml(tx.raw_type)}</div>
      <div class="k">원문 내용</div><div>${escapeHtml(tx.raw_description || '(내용 없음)')}</div>
      ${tx.branch_or_channel ? `<div class="k">거래점/채널</div><div>${escapeHtml(tx.branch_or_channel)} <span class="muted">(참고용 · 상대은행 확정 아님)</span></div>` : ''}
      <div class="k">원본 출처</div><div><code>${escapeHtml(tx.original_filename)}</code><br><span class="muted">시트: ${escapeHtml(tx.source_sheet)} · ${tx.source_row_no}행</span></div>
      <div class="k">상대 계좌</div><div class="muted">원본 미제공 (필요 시 이체확인증 확인)</div>
    </div>
    <div class="memo-box">
      <label style="font-weight:600; font-size:12.5px; display:block; margin-bottom:4px;">사용자 메모</label>
      <textarea id="memoInput" placeholder="예: 방배동 부동산 계약금, 홍길동 대여금 회수">${escapeHtml(tx.user_memo)}</textarea>
      <div class="memo-actions">
        <span class="muted" id="memoStatus"></span>
        <button type="button" class="primary" onclick="saveMemo(${tx.id})">메모 저장</button>
      </div>
    </div>
    <div class="neighbor-list">
      <h3>같은 계좌 앞뒤 거래 (이전 ${data.prev_rows.length}건 · 이후 ${data.next_rows.length}건)</h3>
      ${data.prev_rows.map(r => renderNb(r, false)).join('')}
      ${renderNb({ id: tx.id, tx_date: tx.tx_date, tx_time: tx.tx_time, direction: tx.direction, amount_formatted: tx.amount_formatted, balance_formatted: tx.balance_formatted, raw_type: tx.raw_type, raw_description: tx.raw_description, user_memo: tx.user_memo }, true)}
      ${data.next_rows.map(r => renderNb(r, false)).join('')}
    </div>
  `;
}

function closeDetail() {
  document.getElementById('detailPanel').classList.remove('open');
  document.getElementById('workspace').classList.remove('with-detail');
  document.querySelectorAll('tbody tr.active-row').forEach(tr => tr.classList.remove('active-row'));
}

async function saveMemo(txId) {
  const memo = document.getElementById('memoInput').value;
  const st = document.getElementById('memoStatus');
  st.textContent = '저장 중...';
  const resp = await fetch(`/api/tx/${txId}/memo`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ memo }),
  });
  if (resp.ok) {
    st.textContent = '저장 완료 (검색 즉시 반영)';
    const wrap = document.getElementById(`rowMemo-${txId}`);
    if (wrap) {
      wrap.innerHTML = memo.trim() ? `<span class="badge badge-memo">메모: ${escapeHtml(memo.trim())}</span>` : '';
    }
  } else {
    st.textContent = '저장 실패';
  }
}

function exportExcel(selectedOnly) {
  const params = new URLSearchParams(window.location.search);
  if (selectedOnly) {
    const ids = getSelectedIds();
    if (!ids.length) return;
    params.set('ids', ids.join(','));
  } else {
    params.delete('ids');
  }
  window.location.href = '/export.xlsx?' + params.toString();
}

async function shutdownApp() {
  if (!confirm('거래추적기 프로그램을 종료할까요?')) return;
  try {
    await fetch('/api/shutdown', { method: 'POST' });
  } catch (e) {}
  document.body.innerHTML = '<div style="max-width:480px;margin:80px auto;padding:28px;background:#fff;border:1px solid #e2e8f0;border-radius:12px;text-align:center;font-family:sans-serif;"><h2>거래추적기가 종료되었습니다</h2><p style="color:#64748b;">안전하게 종료되었으니 이 브라우저 창을 닫으셔도 됩니다.</p></div>';
}
</script>
<footer style="max-width:1520px;margin:0 auto;padding:0 20px 28px;font-size:12px;color:#64748b;display:flex;flex-wrap:wrap;justify-content:space-between;gap:8px;">
  <span>🔒 100% 내 PC 로컬 실행 (외부 서버 전송 없음) · 법적 효력 없음 (개인 검색·정리 참고용)</span>
  <span>데이터 저장 위치: <code>{{ data_dir }}</code></span>
</footer>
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
    app.config["MAX_CONTENT_LENGTH"] = 200 * 1024 * 1024  # 200MB batch upload limit

    # Prevent search queries / financial params from leaking into terminal access logs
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
        conn = init_db(app.config["DB_PATH"])
        try:
            opts = list_filter_options(conn)
            result = search_transactions(conn, **params, limit=500)
        finally:
            conn.close()
        return render_template_string(
            HTML_TEMPLATE,
            params=params,
            opts=opts,
            result=result,
            keychain_available=is_keychain_available(),
            keychain_label=get_keychain_label(),
            supported_institutions=SUPPORTED_INSTITUTIONS,
            data_dir=str(app.config["DB_PATH"].parent),
            shutdown_enabled=on_shutdown is not None,
        )

    @app.post("/api/shutdown")
    def api_shutdown():
        if on_shutdown is None:
            return jsonify({"ok": False, "error": "종료 기능이 비활성화되어 있습니다."}), 400
        on_shutdown()
        return jsonify({"ok": True})

    @app.post("/api/import")
    def api_import():
        files = request.files.getlist("files")
        typed_password = request.form.get("password") or ""
        save_to_keychain = request.form.get("save_keychain") == "1"
        effective_password = typed_password or get_saved_password()

        results = []
        any_imported = False
        any_succeeded = False
        for storage in files:
            if not storage or not storage.filename:
                continue
            raw_bytes = storage.read()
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
