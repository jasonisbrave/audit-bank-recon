from __future__ import annotations

import difflib
import json
import re
from datetime import date, datetime
from pathlib import Path
from typing import Any

import pandas as pd

from . import __version__
from .io import read_bank, read_ledger, write_result

TOOL_ID = "bank-recon"
TOOL_NAME = "银行流水大额入账测试"

PARAMS: list[dict[str, Any]] = [
    {"name": "large_threshold", "label": "大额标准", "desc": "单笔金额 >= 该值；0=全部", "type": "number", "required": False},
    {"name": "date_window_days", "label": "日期窗口（天）", "desc": "前推/后推天数，默认 10", "type": "integer", "required": False},
    {"name": "amount_tolerance", "label": "金额容差", "desc": "默认 0.01", "type": "number", "required": False},
    {"name": "fee_tolerance", "label": "手续费/尾差容差", "desc": "默认 1.00；仅作匹配候选，不自动改账", "type": "number", "required": False},
    {"name": "name_threshold", "label": "名称相似度阈值", "desc": "默认 0.45", "type": "number", "required": False},
    {"name": "auto_match_threshold", "label": "自动匹配阈值", "desc": "默认 0.75；低于此值只作候选", "type": "number", "required": False},
    {"name": "period_start", "label": "期间开始", "desc": "YYYY-MM-DD；可选", "type": "date", "required": False},
    {"name": "period_end", "label": "期间结束", "desc": "YYYY-MM-DD；可选", "type": "date", "required": False},
    {"name": "sheet_bank", "label": "流水工作表", "desc": "Excel sheet 名；缺省第一个", "type": "string", "required": False},
    {"name": "sheet_ledger", "label": "明细账工作表", "desc": "Excel sheet 名；缺省第一个", "type": "string", "required": False},
    {"name": "columns_bank", "label": "流水列映射", "desc": "可选：{标准字段: 实际列名}", "type": "object", "required": False},
    {"name": "columns_ledger", "label": "明细账列映射", "desc": "可选：{标准字段: 实际列名}", "type": "object", "required": False},
]


def _parse_date(value: Any) -> date | None:
    if value in (None, ""):
        return None
    parsed = pd.to_datetime(value, errors="coerce")
    return None if pd.isna(parsed) else parsed.date()


def _normalize_name(value: Any) -> str:
    text = str(value or "").strip().lower()
    text = re.sub(r"\s+", "", text)
    text = re.sub(r"[（）()【】\[\]·.,，、:：]", "", text)
    for suffix in ("股份有限公司", "有限责任公司", "有限公司", "公司", "集团"):
        if text.endswith(suffix):
            return text[: -len(suffix)]
    return text


def _name_sim(left: Any, right: Any) -> float:
    a, b = _normalize_name(left), _normalize_name(right)
    if not a and not b:
        return 0.5
    if not a or not b:
        return 0.4
    return difflib.SequenceMatcher(None, a, b).ratio()


def _signed(row: dict[str, Any]) -> float:
    return row["amount"] if row["direction"] == "in" else -row["amount"]


def _check_completeness(bank: list[dict[str, Any]], tolerance: float) -> tuple[list[dict[str, Any]], int]:
    breaks: list[dict[str, Any]] = []
    previous: float | None = None
    checked = 0
    for row in bank:
        balance = row.get("balance")
        if balance is None:
            previous = None
            continue
        if previous is not None:
            expected = round(previous + _signed(row), 2)
            checked += 1
            if abs(expected - balance) > max(tolerance, 0.05):
                breaks.append(
                    {
                        "bank_id": row["id"],
                        "date": row["date"].isoformat(),
                        "previous_balance": previous,
                        "direction": row["direction"],
                        "amount": row["amount"],
                        "expected": expected,
                        "actual": balance,
                        "diff": round(balance - expected, 2),
                    }
                )
        previous = balance
    return breaks, checked


def compute(bank_rows: list[dict[str, Any]], ledger_rows: list[dict[str, Any]], params: dict[str, Any]) -> dict[str, Any]:
    threshold = float(params.get("large_threshold") or 0)
    window = int(params.get("date_window_days") or 10)
    tolerance = float(params.get("amount_tolerance") or 0.01)
    fee_tolerance = float(params.get("fee_tolerance") or 1.0)
    name_threshold = float(params.get("name_threshold") or 0.45)
    auto_threshold = float(params.get("auto_match_threshold") or 0.75)
    period_start = _parse_date(params.get("period_start"))
    period_end = _parse_date(params.get("period_end"))

    bank = [
        {**row, "id": f"B{index + 1:04d}"}
        for index, row in enumerate(bank_rows)
        if (not period_start or row["date"] >= period_start) and (not period_end or row["date"] <= period_end)
    ]
    ledger = [
        {**row, "id": f"L{index + 1:04d}"}
        for index, row in enumerate(ledger_rows)
        if (not period_start or row["date"] >= period_start) and (not period_end or row["date"] <= period_end)
    ]
    completeness_breaks, completeness_checked = _check_completeness(bank, tolerance)
    large = [row for row in bank if row["amount"] >= threshold] if threshold > 0 else list(bank)

    used: set[int] = set()
    matches: list[dict[str, Any]] = []
    candidates: list[dict[str, Any]] = []
    unmatched_bank: list[dict[str, Any]] = []

    def ledger_candidates(row: dict[str, Any]) -> list[dict[str, Any]]:
        result: list[dict[str, Any]] = []
        for index, item in enumerate(ledger):
            if index in used or item["direction"] != row["direction"]:
                continue
            days = abs((item["date"] - row["date"]).days)
            if days > window:
                continue
            diff = round(row["amount"] - item["amount"], 2)
            if abs(diff) <= tolerance:
                amount_score = 1.0
            elif abs(diff) <= fee_tolerance:
                amount_score = 0.7
            else:
                continue
            name_score = _name_sim(row.get("counterparty"), item.get("counterparty"))
            if name_score < name_threshold:
                continue
            date_score = 1.0 if window <= 0 else max(0.0, 1.0 - days / window)
            score = 0.55 * amount_score + 0.30 * date_score + 0.15 * name_score
            result.append(
                {
                    "index": index,
                    "ledger": item,
                    "days": days,
                    "amount_diff": diff,
                    "name_score": round(name_score, 3),
                    "score": round(score, 3),
                }
            )
        result.sort(key=lambda item: (-item["score"], item["days"], abs(item["amount_diff"])))
        return result

    def try_subset(row: dict[str, Any]) -> list[dict[str, Any]] | None:
        pool = [
            (index, item)
            for index, item in enumerate(ledger)
            if index not in used
            and item["direction"] == row["direction"]
            and abs((item["date"] - row["date"]).days) <= window
            and _name_sim(row.get("counterparty"), item.get("counterparty")) >= name_threshold
        ][:40]
        for left in range(len(pool)):
            for right in range(left + 1, len(pool)):
                total = pool[left][1]["amount"] + pool[right][1]["amount"]
                if abs(total - row["amount"]) <= tolerance:
                    return [pool[left], pool[right]]
        return None

    def matched_entry(row: dict[str, Any], items: list[dict[str, Any]], kind: str, score: float | None = None) -> dict[str, Any]:
        first = items[0]
        return {
            "bank_id": row["id"],
            "bank_date": row["date"].isoformat(),
            "direction": row["direction"],
            "amount": row["amount"],
            "counterparty": row.get("counterparty", ""),
            "ledger_ids": "+".join(item["id"] for item in items),
            "ledger_date": first["date"].isoformat(),
            "voucher": first.get("voucher", ""),
            "ledger_amount": round(sum(item["amount"] for item in items), 2),
            "amount_diff": round(row["amount"] - sum(item["amount"] for item in items), 2),
            "days": abs((first["date"] - row["date"]).days),
            "score": score,
            "type": kind,
        }

    for row in sorted(large, key=lambda item: (-item["amount"], item["date"])):
        options = ledger_candidates(row)
        if options:
            best = options[0]
            ambiguous = len(options) > 1 and abs(options[1]["score"] - best["score"]) < 0.03
            if best["score"] >= auto_threshold and not ambiguous:
                used.add(best["index"])
                matches.append(matched_entry(row, [best["ledger"]], "1:1" if abs(best["amount_diff"]) <= tolerance else "fee", best["score"]))
                continue
            candidates.append(
                {
                    "bank_id": row["id"],
                    "ledger_id": best["ledger"]["id"],
                    "score": best["score"],
                    "amount_diff": best["amount_diff"],
                    "days": best["days"],
                    "name_score": best["name_score"],
                    "reason": "多候选" if ambiguous else "低于自动阈值",
                }
            )
            unmatched_bank.append(
                {
                    "bank_id": row["id"],
                    "date": row["date"].isoformat(),
                    "direction": row["direction"],
                    "amount": row["amount"],
                    "counterparty": row.get("counterparty", ""),
                    "summary": row.get("summary", ""),
                    "reason": "多候选未自动确认" if ambiguous else "候选未达自动阈值",
                }
            )
            continue

        subset = try_subset(row)
        if subset:
            for index, _ in subset:
                used.add(index)
            matches.append(matched_entry(row, [item for _, item in subset], "1:2", 0.80))
            continue

        same_direction = any(item["direction"] == row["direction"] for item in ledger)
        same_window = any(
            item["direction"] == row["direction"] and abs((item["date"] - row["date"]).days) <= window
            for item in ledger
        )
        same_name = any(
            item["direction"] == row["direction"]
            and abs((item["date"] - row["date"]).days) <= window
            and _name_sim(row.get("counterparty"), item.get("counterparty")) >= name_threshold
            for item in ledger
        )
        if not same_direction:
            reason = "无同方向明细"
        elif not same_window:
            reason = "无同窗口明细"
        elif not same_name:
            reason = "无同对手方明细"
        else:
            reason = "金额不匹配/无 1:2 组合"
        unmatched_bank.append(
            {
                "bank_id": row["id"],
                "date": row["date"].isoformat(),
                "direction": row["direction"],
                "amount": row["amount"],
                "counterparty": row.get("counterparty", ""),
                "summary": row.get("summary", ""),
                "reason": reason,
            }
        )

    unmatched_ledger = [
        {
            "ledger_id": item["id"],
            "date": item["date"].isoformat(),
            "direction": item["direction"],
            "amount": item["amount"],
            "counterparty": item.get("counterparty", ""),
            "voucher": item.get("voucher", ""),
            "summary": item.get("summary", ""),
        }
        for index, item in enumerate(ledger)
        if index not in used
    ]

    large_count = len(large)
    matched_count = len(matches)
    status = "partial" if completeness_breaks else "success"
    return {
        "status": status,
        "summary": {
            "bank_rows": len(bank),
            "ledger_rows": len(ledger),
            "large_rows": large_count,
            "matched": matched_count,
            "unmatched_bank": len(unmatched_bank),
            "unmatched_ledger": len(unmatched_ledger),
            "match_rate": round(matched_count / large_count, 4) if large_count else 0,
            "completeness_checked": completeness_checked,
            "completeness_breaks": len(completeness_breaks),
            "threshold": threshold,
            "date_window_days": window,
            "amount_tolerance": tolerance,
            "fee_tolerance": fee_tolerance,
        },
        "matches": matches,
        "candidates": candidates,
        "unmatched_bank": unmatched_bank,
        "unmatched_ledger": unmatched_ledger,
        "completeness_breaks": completeness_breaks,
    }


def _sheets(payload: dict[str, Any]) -> dict[str, pd.DataFrame]:
    summary = payload["summary"]
    meta = pd.DataFrame(
        [
            {"项目": "工具", "值": f"{TOOL_NAME} ({TOOL_ID}) v{__version__}"},
            {"项目": "生成时间", "值": payload.get("generated_at", "")},
            {"项目": "参数", "值": json.dumps(payload.get("params") or {}, ensure_ascii=False)},
            {"项目": "源文件", "值": json.dumps(payload.get("inputs") or [], ensure_ascii=False)},
            {"项目": "状态", "值": payload.get("status", "")},
        ]
    )
    summary_frame = pd.DataFrame([{"指标": key, "值": value} for key, value in summary.items()])
    matches = pd.DataFrame(payload["matches"])
    if matches.empty:
        matches = pd.DataFrame(columns=["bank_id", "bank_date", "direction", "amount", "ledger_ids", "score", "type"])
    unmatched_bank = pd.DataFrame(payload["unmatched_bank"])
    if unmatched_bank.empty:
        unmatched_bank = pd.DataFrame(columns=["bank_id", "date", "direction", "amount", "reason"])
    unmatched_ledger = pd.DataFrame(payload["unmatched_ledger"])
    if unmatched_ledger.empty:
        unmatched_ledger = pd.DataFrame(columns=["ledger_id", "date", "direction", "amount"])
    completeness = pd.DataFrame(payload["completeness_breaks"])
    if completeness.empty:
        completeness = pd.DataFrame(columns=["bank_id", "date", "expected", "actual", "diff"])
    return {
        "说明": meta,
        "汇总": summary_frame,
        "匹配明细": matches,
        "未入账流水": unmatched_bank,
        "账上未达": unmatched_ledger,
        "余额校验": completeness,
    }


def run(job: dict[str, Any]) -> dict[str, Any]:
    params = dict(job.get("params") or {})
    inputs = list(job.get("inputs") or [])
    bank_input = next((item for item in inputs if item.get("kind") == "bank_statement"), None)
    ledger_input = next((item for item in inputs if item.get("kind") == "ledger"), None)
    if not bank_input or not ledger_input:
        raise ValueError("job.inputs 需要 bank_statement 与 ledger 两个输入")
    bank_path = Path(str(bank_input["path"]))
    ledger_path = Path(str(ledger_input["path"]))
    bank_rows = read_bank(bank_path, sheet=params.get("sheet_bank"), columns=params.get("columns_bank"))
    ledger_rows = read_ledger(ledger_path, sheet=params.get("sheet_ledger"), columns=params.get("columns_ledger"))
    result = compute(bank_rows, ledger_rows, params)
    payload = {
        "job_id": job.get("job_id", ""),
        "tool": TOOL_ID,
        "tool_version": __version__,
        "generated_at": datetime.now().astimezone().isoformat(timespec="seconds"),
        "status": result["status"],
        "inputs": inputs,
        "params": params,
        "summary": result["summary"],
        "matches": result["matches"],
        "candidates": result["candidates"],
        "unmatched_bank": result["unmatched_bank"],
        "unmatched_ledger": result["unmatched_ledger"],
        "completeness_breaks": result["completeness_breaks"],
        "outputs": [],
    }
    out_dir = Path(str(job.get("out_dir") or "."))
    write_result(out_dir, payload, _sheets(payload))
    return {
        "status": payload["status"],
        "summary": payload["summary"],
        "result_path": str(out_dir / "result.json"),
        "outputs": payload["outputs"],
    }


def selfcheck() -> dict[str, Any]:
    checks: list[dict[str, Any]] = []
    try:
        import openpyxl  # noqa: F401

        checks.append({"name": "openpyxl", "ok": True})
    except Exception as exc:  # noqa: BLE001
        checks.append({"name": "openpyxl", "ok": False, "error": str(exc)})
    bank = [
        {"date": date(2025, 1, 1), "direction": "in", "amount": 100.0, "counterparty": "甲公司", "summary": "", "balance": 100.0, "serial": "", "currency": "CNY"},
        {"date": date(2025, 1, 2), "direction": "in", "amount": 200.0, "counterparty": "甲公司", "summary": "", "balance": 300.0, "serial": "", "currency": "CNY"},
    ]
    ledger = [
        {"date": date(2025, 1, 1), "direction": "in", "amount": 100.0, "voucher": "记-1", "counterparty": "甲公司", "summary": "", "currency": "CNY"},
        {"date": date(2025, 1, 2), "direction": "in", "amount": 200.0, "voucher": "记-2", "counterparty": "甲公司", "summary": "", "currency": "CNY"},
    ]
    result = compute(bank, ledger, {"large_threshold": 0, "date_window_days": 10})
    ok = result["summary"]["matched"] == 2 and result["summary"]["completeness_breaks"] == 0
    checks.append({"name": "bank_match_sample", "ok": ok, "summary": result["summary"]})
    return {"ok": all(item["ok"] for item in checks), "checks": checks}


def describe() -> dict[str, Any]:
    return {
        "id": TOOL_ID,
        "name": TOOL_NAME,
        "version": __version__,
        "input_kinds": ["bank_statement", "ledger"],
        "params": PARAMS,
        "outputs": ["result.xlsx", "result.json"],
        "network": "none",
    }
