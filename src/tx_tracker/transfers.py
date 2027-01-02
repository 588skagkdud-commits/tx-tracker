from __future__ import annotations

import sqlite3
from collections import defaultdict
from datetime import datetime, timezone
from typing import Any

from .models import format_minor

KRW_MAX_DIFF_MINOR = 5000
MAX_EARLY_TIME_DIFF_SECONDS = 60  # 1 minute before withdrawal (clock skew tolerance)
MAX_TIME_DIFF_SECONDS = 600  # 10 minutes after withdrawal


def _utc_now_iso() -> str:
    return datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


def _to_epoch(tx_date: str, tx_time: str) -> int:
    dt = datetime.strptime(f"{tx_date} {tx_time or '00:00:00'}", "%Y-%m-%d %H:%M:%S")
    return int(dt.timestamp())


def _format_time_diff(seconds: int | None, both_reliable: bool) -> str:
    if not both_reliable or seconds is None:
        return "같은 날 (시각 없음)"
    abs_s = abs(seconds)
    if abs_s == 0:
        return "동시"
    mins, secs = divmod(abs_s, 60)
    hrs, mins = divmod(mins, 60)
    if hrs > 0:
        body = f"{hrs}시간 {mins}분" if mins else f"{hrs}시간"
    elif mins > 0:
        body = f"{mins}분 {secs}초" if secs else f"{mins}분"
    else:
        body = f"{secs}초"
    if seconds > 0:
        return f"{body} 후"
    return f"{body} 전"


def _tx_brief(r: sqlite3.Row) -> dict[str, Any]:
    curr = r["currency"]
    scale = int(r["currency_scale"])
    abs_amt = int(r["abs_amount_minor"])
    signed = int(r["signed_amount_minor"])
    bal = r["balance_after_minor"]
    return {
        "id": int(r["id"]),
        "account_id": int(r["account_id"]),
        "institution": r["institution"],
        "account_display": r["account_display"],
        "account_alias": r["account_alias"] or "",
        "account_label": r["account_alias"] or r["account_display"],
        "tx_date": r["tx_date"],
        "tx_time": r["tx_time"],
        "time_reliable": bool(r["time_reliable"]),
        "direction": r["direction"],
        "signed_amount_minor": signed,
        "abs_amount_minor": abs_amt,
        "amount_formatted": format_minor(signed, curr, scale, show_sign=True),
        "abs_formatted": format_minor(abs_amt, curr, scale),
        "currency": curr,
        "currency_scale": scale,
        "balance_formatted": format_minor(bal, curr, scale) if bal is not None else "",
        "raw_type": r["raw_type"],
        "raw_description": r["raw_description"],
        "source_memo": r["source_memo"],
        "user_memo": r["user_memo"],
        "original_filename": r["original_filename"],
        "source_sheet": r["source_sheet"],
        "source_row_no": int(r["source_row_no"]),
    }


def _table_exists(conn: sqlite3.Connection, name: str) -> bool:
    row = conn.execute(
        "SELECT 1 FROM sqlite_master WHERE type='table' AND name=?", (name,)
    ).fetchone()
    return row is not None


def _detect_sub_account_label(r: sqlite3.Row) -> str | None:
    """Detect own sub-account transfers (e.g. KakaoBank 세이프박스, KBank 플러스박스), excluding interest rows."""
    raw_type = r["raw_type"] or ""
    raw_desc = r["raw_description"] or ""
    combined = f"{raw_type} {raw_desc}"
    if "이자" in combined:
        return None
    for kw in ("세이프박스", "플러스박스", "저금통"):
        if kw in combined:
            return kw
    return None


def get_confirmed_transfer_tx_ids(conn: sqlite3.Connection) -> set[int]:
    ids: set[int] = set()
    if _table_exists(conn, "internal_transfers"):
        for r in conn.execute(
            "SELECT out_tx_id, in_tx_id FROM internal_transfers WHERE status = 'confirmed'"
        ).fetchall():
            ids.add(int(r["out_tx_id"]))
            ids.add(int(r["in_tx_id"]))
    if _table_exists(conn, "single_internal_transfers"):
        for r in conn.execute(
            "SELECT tx_id FROM single_internal_transfers WHERE status = 'confirmed'"
        ).fetchall():
            ids.add(int(r["tx_id"]))
    return ids


def get_tx_internal_transfer_info(conn: sqlite3.Connection, tx_id: int) -> dict[str, Any] | None:
    if _table_exists(conn, "internal_transfers"):
        row = conn.execute(
            """
            SELECT it.id, it.out_tx_id, it.in_tx_id, it.currency, it.amount_diff_minor,
                   it.time_diff_seconds, it.status, it.updated_at,
                   CASE WHEN it.out_tx_id = ? THEN it.in_tx_id ELSE it.out_tx_id END AS peer_tx_id
            FROM internal_transfers it
            WHERE it.status = 'confirmed' AND (it.out_tx_id = ? OR it.in_tx_id = ?)
            LIMIT 1
            """,
            (tx_id, tx_id, tx_id),
        ).fetchone()
        if row is not None:
            peer = conn.execute(
                """
                SELECT t.id, t.tx_date, t.tx_time, t.direction, t.signed_amount_minor,
                       t.currency, t.currency_scale, t.raw_description,
                       a.institution, a.account_display, a.alias AS account_alias
                FROM transactions t
                JOIN accounts a ON a.id = t.account_id
                WHERE t.id = ?
                """,
                (row["peer_tx_id"],),
            ).fetchone()
            peer_info = None
            if peer is not None:
                peer_info = {
                    "id": int(peer["id"]),
                    "tx_date": peer["tx_date"],
                    "tx_time": peer["tx_time"],
                    "direction": peer["direction"],
                    "amount_formatted": format_minor(int(peer["signed_amount_minor"]), peer["currency"], int(peer["currency_scale"]), show_sign=True),
                    "currency": peer["currency"],
                    "institution": peer["institution"],
                    "account_label": peer["account_alias"] or peer["account_display"],
                    "raw_description": peer["raw_description"],
                }
            return {
                "kind": "pair",
                "transfer_id": int(row["id"]),
                "status": row["status"],
                "role": "out" if int(row["out_tx_id"]) == int(tx_id) else "in",
                "amount_diff_minor": int(row["amount_diff_minor"]),
                "time_diff_seconds": row["time_diff_seconds"],
                "peer": peer_info,
            }
    if _table_exists(conn, "single_internal_transfers"):
        srow = conn.execute(
            """
            SELECT tx_id, label, status, updated_at
            FROM single_internal_transfers
            WHERE tx_id = ? AND status = 'confirmed'
            LIMIT 1
            """,
            (int(tx_id),),
        ).fetchone()
        if srow is not None:
            return {
                "kind": "single",
                "transfer_id": None,
                "tx_id": int(srow["tx_id"]),
                "label": srow["label"] or "계좌 내 이동",
                "status": srow["status"],
                "peer": None,
            }
    return None


def _match_pair(out_r: sqlite3.Row, in_r: sqlite3.Row) -> tuple[bool, int, int | None, bool]:
    """Return (matched, amount_diff_minor, time_diff_seconds, both_reliable)."""
    if int(out_r["account_id"]) == int(in_r["account_id"]):
        return False, 0, None, False
    if out_r["currency"] != in_r["currency"]:
        return False, 0, None, False

    out_amt = int(out_r["abs_amount_minor"])
    in_amt = int(in_r["abs_amount_minor"])
    diff_minor = out_amt - in_amt
    if out_r["currency"] == "KRW":
        if not (0 <= diff_minor <= KRW_MAX_DIFF_MINOR):
            return False, 0, None, False
    else:
        if diff_minor != 0:
            return False, 0, None, False

    both_reliable = bool(out_r["time_reliable"]) and bool(in_r["time_reliable"])
    if both_reliable:
        t_diff = _to_epoch(in_r["tx_date"], in_r["tx_time"]) - _to_epoch(out_r["tx_date"], out_r["tx_time"])
        if t_diff < -MAX_EARLY_TIME_DIFF_SECONDS or t_diff > MAX_TIME_DIFF_SECONDS:
            return False, 0, None, False
        return True, diff_minor, t_diff, True
    else:
        if out_r["tx_date"] != in_r["tx_date"]:
            return False, 0, None, False
        return True, diff_minor, None, False


def find_transfer_candidates(
    conn: sqlite3.Connection,
    *,
    date_from: str = "",
    date_to: str = "",
    account_id: int | str | None = None,
) -> dict[str, Any]:
    """
    Find internal transfer candidates between distinct own bank_original accounts.
    - Pure 1:1 (out_degree == 1 and in_degree == 1) -> 'recommended'
    - Ambiguous (out_degree >= 2 or linked to in_degree >= 2) -> 'needs_comparison'
    Never auto-confirms anything.
    """
    confirmed_ids = get_confirmed_transfer_tx_ids(conn)
    rejected_pairs: set[tuple[int, int]] = set()
    for r in conn.execute(
        "SELECT out_tx_id, in_tx_id FROM internal_transfers WHERE status = 'rejected'"
    ).fetchall():
        rejected_pairs.add((int(r["out_tx_id"]), int(r["in_tx_id"])))
    rejected_single_ids: set[int] = set()
    if _table_exists(conn, "single_internal_transfers"):
        for r in conn.execute(
            "SELECT tx_id FROM single_internal_transfers WHERE status = 'rejected'"
        ).fetchall():
            rejected_single_ids.add(int(r["tx_id"]))

    all_txs = conn.execute(
        """
        SELECT
            t.id, t.account_id, t.tx_date, t.tx_time, t.time_reliable,
            t.direction, t.signed_amount_minor, t.abs_amount_minor,
            t.currency, t.currency_scale, t.balance_after_minor,
            t.raw_type, t.raw_description, t.source_memo, t.user_memo,
            t.source_sheet, t.source_row_no,
            a.institution, a.account_display, a.alias AS account_alias,
            sf.original_filename
        FROM transactions t
        JOIN accounts a ON a.id = t.account_id
        JOIN source_files sf ON sf.id = t.source_file_id
        WHERE t.source_tier = 'bank_original'
          AND a.is_own_account = 1
          AND t.direction IN ('in', 'out')
          AND t.abs_amount_minor > 0
        ORDER BY t.tx_date DESC, t.tx_time DESC, t.id DESC
        """
    ).fetchall()

    tx_by_id: dict[int, sqlite3.Row] = {}
    outs: list[sqlite3.Row] = []
    # Index deposits by (currency, tx_date) for fast cross-account matching (including +-1 day edge near midnight)
    ins_by_curr_date: dict[tuple[str, str], list[sqlite3.Row]] = defaultdict(list)

    for r in all_txs:
        tid = int(r["id"])
        tx_by_id[tid] = r
        if tid in confirmed_ids:
            continue
        if r["direction"] == "out":
            outs.append(r)
        else:
            ins_by_curr_date[(r["currency"], r["tx_date"])].append(r)

    from datetime import date as _date, timedelta as _timedelta

    edges_by_out: dict[int, list[dict[str, Any]]] = defaultdict(list)
    out_degree: dict[int, int] = defaultdict(int)
    in_degree: dict[int, int] = defaultdict(int)

    for out_r in outs:
        out_id = int(out_r["id"])
        curr = out_r["currency"]
        d_str = out_r["tx_date"]
        # Check same date always; check adjacent dates only when exact timestamp is reliable (midnight boundary)
        dates_to_check = [d_str]
        if out_r["time_reliable"]:
            t_str = out_r["tx_time"] or "00:00:00"
            if t_str <= "00:01:00" or t_str >= "23:50:00":
                base_d = _date.fromisoformat(d_str)
                if t_str <= "00:01:00":
                    dates_to_check.append((base_d - _timedelta(days=1)).isoformat())
                if t_str >= "23:50:00":
                    dates_to_check.append((base_d + _timedelta(days=1)).isoformat())

        for cd in dates_to_check:
            for in_r in ins_by_curr_date.get((curr, cd), ()):
                in_id = int(in_r["id"])
                if (out_id, in_id) in rejected_pairs:
                    continue
                matched, diff_minor, t_diff, both_reliable = _match_pair(out_r, in_r)
                if not matched:
                    continue
                scale = int(out_r["currency_scale"])
                edges_by_out[out_id].append({
                    "out_tx_id": out_id,
                    "in_tx_id": in_id,
                    "currency": curr,
                    "currency_scale": scale,
                    "amount_diff_minor": diff_minor,
                    "amount_diff_formatted": format_minor(diff_minor, curr, scale) if diff_minor else "",
                    "time_diff_seconds": t_diff,
                    "both_reliable": both_reliable,
                    "time_diff_label": _format_time_diff(t_diff, both_reliable),
                })
                out_degree[out_id] += 1
                in_degree[in_id] += 1

    eff_acc_id = int(account_id) if account_id not in (None, "") else None
    d_from = (date_from or "").strip()
    d_to = (date_to or "").strip()

    def _edge_matches_filter(out_r: sqlite3.Row, in_r: sqlite3.Row) -> bool:
        if d_from and out_r["tx_date"] < d_from:
            return False
        if d_to and out_r["tx_date"] > d_to:
            return False
        if eff_acc_id is not None:
            if int(out_r["account_id"]) != eff_acc_id and int(in_r["account_id"]) != eff_acc_id:
                return False
        return True

    recommended: list[dict[str, Any]] = []
    needs_comparison: list[dict[str, Any]] = []

    for out_id, edges in edges_by_out.items():
        out_r = tx_by_id[out_id]
        # Pure 1:1 candidate
        if out_degree[out_id] == 1 and in_degree[edges[0]["in_tx_id"]] == 1:
            e = edges[0]
            in_r = tx_by_id[e["in_tx_id"]]
            if not _edge_matches_filter(out_r, in_r):
                continue
            recommended.append({
                "out_tx": _tx_brief(out_r),
                "in_tx": _tx_brief(in_r),
                "currency": e["currency"],
                "currency_scale": e["currency_scale"],
                "out_amount_minor": int(out_r["abs_amount_minor"]),
                "in_amount_minor": int(in_r["abs_amount_minor"]),
                "amount_diff_minor": e["amount_diff_minor"],
                "amount_diff_formatted": e["amount_diff_formatted"],
                "time_diff_seconds": e["time_diff_seconds"],
                "both_reliable": e["both_reliable"],
                "time_diff_label": e["time_diff_label"],
            })
        else:
            # Ambiguous group (multiple deposits for this out, or a deposit shared by multiple outs)
            visible_edges = [
                e for e in edges if _edge_matches_filter(out_r, tx_by_id[e["in_tx_id"]])
            ]
            if not visible_edges:
                continue
            # Sort candidates: exact amount first, then reliable timestamp, then smallest abs time diff
            visible_edges.sort(
                key=lambda e: (
                    0 if e["amount_diff_minor"] == 0 else 1,
                    e["amount_diff_minor"],
                    0 if e["both_reliable"] else 1,
                    abs(e["time_diff_seconds"]) if e["time_diff_seconds"] is not None else 999999,
                    e["in_tx_id"],
                )
            )
            candidates_out = []
            for idx, e in enumerate(visible_edges):
                in_r = tx_by_id[e["in_tx_id"]]
                label = chr(ord("A") + idx) if idx < 26 else str(idx + 1)
                candidates_out.append({
                    "label": label,
                    "in_tx": _tx_brief(in_r),
                    "amount_diff_minor": e["amount_diff_minor"],
                    "amount_diff_formatted": e["amount_diff_formatted"],
                    "time_diff_seconds": e["time_diff_seconds"],
                    "both_reliable": e["both_reliable"],
                    "time_diff_label": e["time_diff_label"],
                    "shared_deposit_candidates": in_degree[e["in_tx_id"]],
                })
            needs_comparison.append({
                "out_tx": _tx_brief(out_r),
                "candidate_count": len(candidates_out),
                "candidates": candidates_out,
                "reason": (
                    "입금 후보가 여러 건 있습니다."
                    if out_degree[out_id] >= 2
                    else "같은 입금 건에 연결 가능한 출금이 여러 건 있습니다."
                ),
            })

    recommended.sort(
        key=lambda x: (x["out_tx"]["tx_date"], x["out_tx"]["tx_time"], x["out_tx"]["id"]),
        reverse=True,
    )
    needs_comparison.sort(
        key=lambda x: (x["out_tx"]["tx_date"], x["out_tx"]["tx_time"], x["out_tx"]["id"]),
        reverse=True,
    )

    # Single-sided sub-account candidates (e.g., 세이프박스, 플러스박스, 저금통)
    single_candidates: list[dict[str, Any]] = []
    single_group_map: dict[tuple[str, str, str], dict[str, Any]] = {}
    for r in all_txs:
        tid = int(r["id"])
        if tid in confirmed_ids or tid in rejected_single_ids:
            continue
        label = _detect_sub_account_label(r)
        if not label:
            continue
        if d_from and r["tx_date"] < d_from:
            continue
        if d_to and r["tx_date"] > d_to:
            continue
        if eff_acc_id is not None and int(r["account_id"]) != eff_acc_id:
            continue
        curr = r["currency"]
        scale = int(r["currency_scale"])
        abs_amt = int(r["abs_amount_minor"])
        single_candidates.append({
            "tx": _tx_brief(r),
            "label": label,
            "currency": curr,
            "currency_scale": scale,
            "abs_amount_minor": abs_amt,
        })
        gk = (r["institution"], label, curr)
        if gk not in single_group_map:
            single_group_map[gk] = {
                "institution": r["institution"],
                "label": label,
                "currency": curr,
                "currency_scale": scale,
                "count": 0,
                "sum_minor": 0,
                "tx_ids": [],
            }
        g = single_group_map[gk]
        g["count"] += 1
        g["sum_minor"] += abs_amt
        g["tx_ids"].append(tid)

    single_groups = []
    for g in sorted(single_group_map.values(), key=lambda x: (-x["count"], x["institution"], x["label"])):
        g["sum_formatted"] = format_minor(g["sum_minor"], g["currency"], g["currency_scale"])
        single_groups.append(g)

    # Processing history (confirmed + rejected pairs and single-sided entries)
    hist_rows = conn.execute(
        """
        SELECT id, out_tx_id, in_tx_id, currency, amount_diff_minor, time_diff_seconds,
               status, note, created_at, updated_at
        FROM internal_transfers
        WHERE status IN ('confirmed', 'rejected')
        ORDER BY updated_at DESC, id DESC
        """
    ).fetchall()

    history: list[dict[str, Any]] = []
    for hr in hist_rows:
        out_r = tx_by_id.get(int(hr["out_tx_id"]))
        in_r = tx_by_id.get(int(hr["in_tx_id"]))
        if out_r is None or in_r is None:
            continue
        if not _edge_matches_filter(out_r, in_r):
            continue
        scale = int(out_r["currency_scale"])
        diff_minor = int(hr["amount_diff_minor"])
        both_rel = bool(out_r["time_reliable"]) and bool(in_r["time_reliable"])
        history.append({
            "kind": "pair",
            "id": int(hr["id"]),
            "status": hr["status"],
            "status_label": "내부이체 확인" if hr["status"] == "confirmed" else "이체 아님",
            "out_tx": _tx_brief(out_r),
            "in_tx": _tx_brief(in_r),
            "currency": hr["currency"],
            "amount_diff_minor": diff_minor,
            "amount_diff_formatted": format_minor(diff_minor, hr["currency"], scale) if diff_minor else "",
            "time_diff_seconds": hr["time_diff_seconds"],
            "time_diff_label": _format_time_diff(hr["time_diff_seconds"], both_rel),
            "updated_at": hr["updated_at"],
        })

    if _table_exists(conn, "single_internal_transfers"):
        shist_rows = conn.execute(
            """
            SELECT tx_id, label, status, updated_at
            FROM single_internal_transfers
            WHERE status IN ('confirmed', 'rejected')
            ORDER BY updated_at DESC, tx_id DESC
            """
        ).fetchall()
        for sr in shist_rows:
            tx_r = tx_by_id.get(int(sr["tx_id"]))
            if tx_r is None:
                continue
            if d_from and tx_r["tx_date"] < d_from:
                continue
            if d_to and tx_r["tx_date"] > d_to:
                continue
            if eff_acc_id is not None and int(tx_r["account_id"]) != eff_acc_id:
                continue
            history.append({
                "kind": "single",
                "id": None,
                "tx_id": int(sr["tx_id"]),
                "status": sr["status"],
                "status_label": "내부이체 확인" if sr["status"] == "confirmed" else "이체 아님",
                "label": sr["label"] or "계좌 내 이동",
                "tx": _tx_brief(tx_r),
                "currency": tx_r["currency"],
                "updated_at": sr["updated_at"],
            })

    history.sort(key=lambda x: x["updated_at"], reverse=True)

    return {
        "recommended": recommended,
        "needs_comparison": needs_comparison,
        "single_candidates": single_candidates,
        "single_groups": single_groups,
        "history": history,
        "counts": {
            "recommended": len(recommended),
            "needs_comparison": len(needs_comparison),
            "single_candidates": len(single_candidates),
            "pending_total": len(recommended) + len(needs_comparison) + len(single_candidates),
            "confirmed": sum(1 for h in history if h["status"] == "confirmed"),
            "rejected": sum(1 for h in history if h["status"] == "rejected"),
        },
    }


def _load_tx_for_transfer(conn: sqlite3.Connection, tx_id: int) -> sqlite3.Row:
    row = conn.execute(
        """
        SELECT t.id, t.account_id, t.tx_date, t.tx_time, t.time_reliable,
               t.direction, t.abs_amount_minor, t.currency, t.source_tier,
               a.is_own_account
        FROM transactions t
        JOIN accounts a ON a.id = t.account_id
        WHERE t.id = ?
        """,
        (int(tx_id),),
    ).fetchone()
    if row is None:
        raise ValueError(f"거래 ID {tx_id}를 찾을 수 없습니다.")
    return row


def confirm_transfers(conn: sqlite3.Connection, pairs: list[tuple[int, int]]) -> dict[str, Any]:
    if not pairs:
        raise ValueError("확인할 이체 쌍이 없습니다.")
    now_iso = _utc_now_iso()
    confirmed_ids = get_confirmed_transfer_tx_ids(conn)
    saved = 0
    errors: list[str] = []

    with conn:
        for out_id, in_id in pairs:
            out_id = int(out_id)
            in_id = int(in_id)
            if out_id == in_id:
                errors.append("같은 거래끼리는 연결할 수 없습니다.")
                continue
            try:
                out_r = _load_tx_for_transfer(conn, out_id)
                in_r = _load_tx_for_transfer(conn, in_id)
            except ValueError as exc:
                errors.append(str(exc))
                continue

            if out_r["direction"] != "out" or in_r["direction"] != "in":
                errors.append("출금 거래와 입금 거래만 연결할 수 있습니다.")
                continue
            if int(out_r["account_id"]) == int(in_r["account_id"]):
                errors.append("서로 다른 계좌끼리만 연결할 수 있습니다.")
                continue
            if out_r["currency"] != in_r["currency"]:
                errors.append("같은 통화 거래끼리만 연결할 수 있습니다.")
                continue
            if not (out_r["is_own_account"] and in_r["is_own_account"]):
                errors.append("본인 계좌로 표시된 계좌끼리만 내부이체로 확정할 수 있습니다.")
                continue

            # Allow re-confirming the exact same (out_id, in_id) pair, block if used in a different confirmed pair
            existing_same = conn.execute(
                "SELECT id, status FROM internal_transfers WHERE out_tx_id = ? AND in_tx_id = ?",
                (out_id, in_id),
            ).fetchone()
            conflict = conn.execute(
                """
                SELECT id FROM internal_transfers
                WHERE status = 'confirmed'
                  AND (out_tx_id IN (?, ?) OR in_tx_id IN (?, ?))
                  AND NOT (out_tx_id = ? AND in_tx_id = ?)
                LIMIT 1
                """,
                (out_id, in_id, out_id, in_id, out_id, in_id),
            ).fetchone()
            if conflict is not None:
                errors.append(f"이미 다른 내부이체로 확정된 거래가 포함되어 있습니다 (거래ID {out_id}/{in_id}).")
                continue

            diff_minor = int(out_r["abs_amount_minor"]) - int(in_r["abs_amount_minor"])
            t_diff = None
            if out_r["time_reliable"] and in_r["time_reliable"]:
                t_diff = _to_epoch(in_r["tx_date"], in_r["tx_time"]) - _to_epoch(out_r["tx_date"], out_r["tx_time"])

            if existing_same is not None:
                conn.execute(
                    """
                    UPDATE internal_transfers
                    SET currency = ?, amount_diff_minor = ?, time_diff_seconds = ?,
                        status = 'confirmed', updated_at = ?
                    WHERE id = ?
                    """,
                    (out_r["currency"], diff_minor, t_diff, now_iso, int(existing_same["id"])),
                )
            else:
                conn.execute(
                    """
                    INSERT INTO internal_transfers
                        (out_tx_id, in_tx_id, currency, amount_diff_minor, time_diff_seconds, status, created_at, updated_at)
                    VALUES (?, ?, ?, ?, ?, 'confirmed', ?, ?)
                    """,
                    (out_id, in_id, out_r["currency"], diff_minor, t_diff, now_iso, now_iso),
                )
            confirmed_ids.add(out_id)
            confirmed_ids.add(in_id)
            saved += 1

    return {"ok": saved > 0 or not errors, "saved": saved, "errors": errors}


def reject_transfers(conn: sqlite3.Connection, pairs: list[tuple[int, int]]) -> dict[str, Any]:
    if not pairs:
        raise ValueError("거절할 이체 쌍이 없습니다.")
    now_iso = _utc_now_iso()
    saved = 0
    errors: list[str] = []

    with conn:
        for out_id, in_id in pairs:
            out_id = int(out_id)
            in_id = int(in_id)
            try:
                out_r = _load_tx_for_transfer(conn, out_id)
                in_r = _load_tx_for_transfer(conn, in_id)
            except ValueError as exc:
                errors.append(str(exc))
                continue

            existing = conn.execute(
                "SELECT id, status FROM internal_transfers WHERE out_tx_id = ? AND in_tx_id = ?",
                (out_id, in_id),
            ).fetchone()
            if existing is not None and existing["status"] == "confirmed":
                errors.append(f"이미 확정된 이체입니다. 먼저 취소해 주세요 (ID {existing['id']}).")
                continue

            diff_minor = int(out_r["abs_amount_minor"]) - int(in_r["abs_amount_minor"])
            t_diff = None
            if out_r["time_reliable"] and in_r["time_reliable"]:
                t_diff = _to_epoch(in_r["tx_date"], in_r["tx_time"]) - _to_epoch(out_r["tx_date"], out_r["tx_time"])

            if existing is not None:
                conn.execute(
                    """
                    UPDATE internal_transfers
                    SET currency = ?, amount_diff_minor = ?, time_diff_seconds = ?,
                        status = 'rejected', updated_at = ?
                    WHERE id = ?
                    """,
                    (out_r["currency"], diff_minor, t_diff, now_iso, int(existing["id"])),
                )
            else:
                conn.execute(
                    """
                    INSERT INTO internal_transfers
                        (out_tx_id, in_tx_id, currency, amount_diff_minor, time_diff_seconds, status, created_at, updated_at)
                    VALUES (?, ?, ?, ?, ?, 'rejected', ?, ?)
                    """,
                    (out_id, in_id, out_r["currency"], diff_minor, t_diff, now_iso, now_iso),
                )
            saved += 1

    return {"ok": saved > 0 or not errors, "saved": saved, "errors": errors}


def cancel_transfer(conn: sqlite3.Connection, transfer_id: int) -> bool:
    now_iso = _utc_now_iso()
    with conn:
        cur = conn.execute(
            """
            UPDATE internal_transfers
            SET status = 'cancelled', updated_at = ?
            WHERE id = ? AND status IN ('confirmed', 'rejected')
            """,
            (now_iso, int(transfer_id)),
        )
    return cur.rowcount == 1


def confirm_single_transfers(
    conn: sqlite3.Connection,
    tx_ids: list[int],
    label: str = "",
) -> dict[str, Any]:
    if not tx_ids:
        raise ValueError("내부이체로 지정할 거래가 없습니다.")
    now_iso = _utc_now_iso()
    clean_label = (label or "").strip()
    saved = 0
    errors: list[str] = []

    with conn:
        for raw_id in tx_ids:
            tx_id = int(raw_id)
            row = conn.execute(
                """
                SELECT t.id, t.direction, t.source_tier, t.raw_type, t.raw_description, a.is_own_account
                FROM transactions t
                JOIN accounts a ON a.id = t.account_id
                WHERE t.id = ?
                """,
                (tx_id,),
            ).fetchone()
            if row is None:
                errors.append(f"거래 ID {tx_id}를 찾을 수 없습니다.")
                continue
            if row["source_tier"] != "bank_original":
                errors.append(f"은행 원본 거래만 지정할 수 있습니다 (거래ID {tx_id}).")
                continue
            if not row["is_own_account"]:
                errors.append(f"본인 계좌 거래만 지정할 수 있습니다 (거래ID {tx_id}).")
                continue
            if row["direction"] not in ("in", "out"):
                errors.append(f"입금/출금 거래만 지정할 수 있습니다 (거래ID {tx_id}).")
                continue
            pair_conflict = conn.execute(
                """
                SELECT id FROM internal_transfers
                WHERE status = 'confirmed' AND (out_tx_id = ? OR in_tx_id = ?)
                LIMIT 1
                """,
                (tx_id, tx_id),
            ).fetchone()
            if pair_conflict is not None:
                errors.append(f"이미 쌍으로 확정된 내부이체 거래입니다 (거래ID {tx_id}).")
                continue
            eff_label = clean_label or _detect_sub_account_label(row) or "직접 지정"
            conn.execute(
                """
                INSERT INTO single_internal_transfers (tx_id, label, status, updated_at)
                VALUES (?, ?, 'confirmed', ?)
                ON CONFLICT(tx_id) DO UPDATE SET
                    label = excluded.label,
                    status = 'confirmed',
                    updated_at = excluded.updated_at
                """,
                (tx_id, eff_label, now_iso),
            )
            saved += 1

    return {"ok": saved > 0 or not errors, "saved": saved, "errors": errors}


def reject_single_transfers(
    conn: sqlite3.Connection,
    tx_ids: list[int],
    label: str = "",
) -> dict[str, Any]:
    if not tx_ids:
        raise ValueError("거절할 거래가 없습니다.")
    now_iso = _utc_now_iso()
    clean_label = (label or "").strip()
    saved = 0
    errors: list[str] = []

    with conn:
        for raw_id in tx_ids:
            tx_id = int(raw_id)
            row = conn.execute(
                """
                SELECT t.id, t.raw_type, t.raw_description
                FROM transactions t
                WHERE t.id = ?
                """,
                (tx_id,),
            ).fetchone()
            if row is None:
                errors.append(f"거래 ID {tx_id}를 찾을 수 없습니다.")
                continue
            existing = conn.execute(
                "SELECT status FROM single_internal_transfers WHERE tx_id = ?",
                (tx_id,),
            ).fetchone()
            if existing is not None and existing["status"] == "confirmed":
                errors.append(f"이미 확정된 내 계좌 이동입니다. 먼저 취소해 주세요 (거래ID {tx_id}).")
                continue
            eff_label = clean_label or _detect_sub_account_label(row) or "직접 지정"
            conn.execute(
                """
                INSERT INTO single_internal_transfers (tx_id, label, status, updated_at)
                VALUES (?, ?, 'rejected', ?)
                ON CONFLICT(tx_id) DO UPDATE SET
                    label = excluded.label,
                    status = 'rejected',
                    updated_at = excluded.updated_at
                """,
                (tx_id, eff_label, now_iso),
            )
            saved += 1

    return {"ok": saved > 0 or not errors, "saved": saved, "errors": errors}


def cancel_single_transfer(conn: sqlite3.Connection, tx_id: int) -> bool:
    now_iso = _utc_now_iso()
    with conn:
        cur = conn.execute(
            """
            UPDATE single_internal_transfers
            SET status = 'cancelled', updated_at = ?
            WHERE tx_id = ? AND status IN ('confirmed', 'rejected')
            """,
            (now_iso, int(tx_id)),
        )
    return cur.rowcount == 1
