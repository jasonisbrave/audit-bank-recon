from __future__ import annotations

from datetime import date

from bank_recon_plugin.core import compute


def bank_row(day, direction, amount, balance, name):
    return {
        "date": day,
        "direction": direction,
        "amount": amount,
        "balance": balance,
        "counterparty": name,
        "summary": "",
        "serial": "",
        "currency": "CNY",
    }


def ledger_row(day, direction, amount, name, voucher):
    return {
        "date": day,
        "direction": direction,
        "amount": amount,
        "counterparty": name,
        "voucher": voucher,
        "summary": "",
        "currency": "CNY",
    }


def test_match_split_and_completeness():
    bank = [
        bank_row(date(2025, 1, 5), "in", 1_000_000, 1_000_000, "甲公司"),
        bank_row(date(2025, 1, 10), "in", 500_000, 1_500_000, "乙公司"),
        bank_row(date(2025, 1, 15), "out", 300_000, 1_200_000, "丙公司"),
        bank_row(date(2025, 1, 20), "in", 200_000, 1_400_000, "丁公司"),
    ]
    ledger = [
        ledger_row(date(2025, 1, 6), "in", 1_000_000, "甲公司", "记-1"),
        ledger_row(date(2025, 1, 11), "in", 250_000, "乙公司", "记-2"),
        ledger_row(date(2025, 1, 12), "in", 250_000, "乙公司", "记-3"),
        ledger_row(date(2025, 1, 16), "out", 300_000, "丙公司", "记-4"),
        ledger_row(date(2025, 1, 2), "out", 100_000, "无流水公司", "记-5"),
    ]
    result = compute(
        bank,
        ledger,
        {
            "large_threshold": 100_000,
            "date_window_days": 10,
            "name_threshold": 0.45,
            "auto_match_threshold": 0.75,
        },
    )
    summary = result["summary"]
    assert summary["large_rows"] == 4
    assert summary["matched"] == 3
    assert summary["unmatched_bank"] == 1
    assert summary["unmatched_ledger"] == 1
    assert summary["completeness_checked"] == 3
    assert summary["completeness_breaks"] == 0
    assert result["status"] == "success"
    types = sorted(item["type"] for item in result["matches"])
    assert types == ["1:1", "1:1", "1:2"]
    assert result["unmatched_bank"][0]["bank_id"] == "B0004"


def test_balance_break_is_partial():
    bank = [
        bank_row(date(2025, 1, 1), "in", 100, 100, "甲公司"),
        bank_row(date(2025, 1, 2), "in", 100, 250, "甲公司"),  # expected 200
    ]
    result = compute(bank, [], {"large_threshold": 0})
    assert result["summary"]["completeness_breaks"] == 1
    assert result["status"] == "partial"
    assert result["completeness_breaks"][0]["expected"] == 200


def test_candidate_not_auto_confirmed_on_different_name():
    bank = [bank_row(date(2025, 1, 1), "in", 100, 100, "甲公司")]
    ledger = [ledger_row(date(2025, 1, 1), "in", 100, "完全不同的公司", "记-1")]
    result = compute(bank, ledger, {"large_threshold": 0, "name_threshold": 0.45})
    assert result["summary"]["matched"] == 0
    assert result["summary"]["unmatched_bank"] == 1
    assert result["unmatched_bank"][0]["reason"]
