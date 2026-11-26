from __future__ import annotations

import hashlib
import json
from datetime import date, datetime
from pathlib import Path
from typing import Any

import pandas as pd


BANK_ALIASES: dict[str, tuple[str, ...]] = {
    "date": ("date", "日期", "交易日期", "记账日期", "发生日期"),
    "credit": ("credit", "贷方", "收入", "收入金额", "收款", "存入"),
    "debit": ("debit", "借方", "支出", "支出金额", "付款", "支取"),
    "amount": ("amount", "金额", "发生额"),
    "direction": ("direction", "方向", "收支", "借贷"),
    "counterparty": ("counterparty", "对方户名", "对方单位", "对方名称", "户名", "交易对手"),
    "summary": ("summary", "摘要", "用途", "备注"),
    "balance": ("balance", "余额"),
    "serial": ("serial", "流水号", "交易流水号", "交易编号"),
    "currency": ("currency", "币种"),
}

LEDGER_ALIASES: dict[str, tuple[str, ...]] = {
    "date": ("date", "日期", "记账日期", "发生日期", "交易日期"),
    "voucher": ("voucher", "凭证号", "凭证编号", "voucher_no"),
    "summary": ("summary", "摘要", "说明", "备注"),
    "debit": ("debit", "借方", "借方金额"),
    "credit": ("credit", "贷方", "贷方金额"),
    "amount": ("amount", "金额", "发生额"),
    "direction": ("direction", "方向", "借贷", "收支"),
    "counterparty": ("counterparty", "往来单位", "对方单位", "单位名称", "客户名称", "供应商名称"),
    "account": ("account", "科目", "科目编码"),
    "currency": ("currency", "币种"),
}


def _pick(df: pd.DataFrame, key: str, aliases: dict[str, tuple[str, ...]], columns: dict[str, str] | None) -> str | None:
    if columns and columns.get(key) in df.columns:
        return str(columns[key])
    for alias in aliases.get(key, ()):
        if alias in df.columns:
            return alias
    return None


def _to_number(value: Any) -> float:
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return 0.0
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip()
    if not text or text.lower() in {"nan", "none", "null"}:
        return 0.0
    negative = text.startswith("(") and text.endswith(")")
    text = text.strip("()").replace(",", "").replace("，", "").replace(" ", "")
    text = text.replace("¥", "").replace("￥", "").replace("元", "")
    try:
        number = float(text)
    except ValueError:
        return 0.0
    return -number if negative else number


def _to_date(value: Any) -> date | None:
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    parsed = pd.to_datetime(value, errors="coerce")
    if pd.isna(parsed):
        return None
    return parsed.date()


def _read_table(path: Path, sheet: str | None = None) -> pd.DataFrame:
    suffix = path.suffix.lower()
    if suffix == ".csv":
        return pd.read_csv(path, dtype=object, keep_default_na=False)
    if suffix in (".xlsx", ".xls"):
        return pd.read_excel(path, sheet_name=sheet or 0, dtype=object, keep_default_na=False)
    raise ValueError(f"不支持的格式：{suffix}（当前支持 .xlsx/.xls/.csv）")


def read_bank(path: Path, sheet: str | None = None, columns: dict[str, str] | None = None) -> list[dict[str, Any]]:
    df = _read_table(path, sheet)
    if df.empty:
        return []
    date_col = _pick(df, "date", BANK_ALIASES, columns)
    if not date_col:
        raise ValueError("流水找不到日期列")
    credit_col = _pick(df, "credit", BANK_ALIASES, columns)
    debit_col = _pick(df, "debit", BANK_ALIASES, columns)
    amount_col = _pick(df, "amount", BANK_ALIASES, columns)
    direction_col = _pick(df, "direction", BANK_ALIASES, columns)
    if not (credit_col or debit_col) and not (amount_col and direction_col):
        raise ValueError("流水找不到收入/支出列，也找不到金额+方向列")
    counterparty_col = _pick(df, "counterparty", BANK_ALIASES, columns)
    summary_col = _pick(df, "summary", BANK_ALIASES, columns)
    balance_col = _pick(df, "balance", BANK_ALIASES, columns)
    serial_col = _pick(df, "serial", BANK_ALIASES, columns)
    currency_col = _pick(df, "currency", BANK_ALIASES, columns)

    rows: list[dict[str, Any]] = []
    for _, raw in df.iterrows():
        day = _to_date(raw.get(date_col))
        if day is None:
            continue
        direction = "in"
        amount = 0.0
        if credit_col or debit_col:
            credit = _to_number(raw.get(credit_col)) if credit_col else 0.0
            debit = _to_number(raw.get(debit_col)) if debit_col else 0.0
            if credit != 0 or debit == 0:
                direction, amount = "in", abs(credit)
                if credit == 0 and debit != 0:
                    direction, amount = "out", abs(debit)
            else:
                direction, amount = "out", abs(debit)
        else:
            amount = abs(_to_number(raw.get(amount_col)))
            flag = str(raw.get(direction_col, "")).strip().lower()
            direction = "out" if flag in {"借", "借方", "支出", "付款", "出", "out"} else "in"
        rows.append(
            {
                "date": day,
                "direction": direction,
                "amount": round(amount, 2),
                "counterparty": str(raw.get(counterparty_col, "") or "").strip() if counterparty_col else "",
                "summary": str(raw.get(summary_col, "") or "").strip() if summary_col else "",
                "balance": _to_number(raw.get(balance_col)) if balance_col else None,
                "serial": str(raw.get(serial_col, "") or "").strip() if serial_col else "",
                "currency": (str(raw.get(currency_col, "") or "").strip() if currency_col else "") or "CNY",
            }
        )
    return rows


def read_ledger(path: Path, sheet: str | None = None, columns: dict[str, str] | None = None) -> list[dict[str, Any]]:
    df = _read_table(path, sheet)
    if df.empty:
        return []
    date_col = _pick(df, "date", LEDGER_ALIASES, columns)
    if not date_col:
        raise ValueError("明细账找不到日期列")
    debit_col = _pick(df, "debit", LEDGER_ALIASES, columns)
    credit_col = _pick(df, "credit", LEDGER_ALIASES, columns)
    amount_col = _pick(df, "amount", LEDGER_ALIASES, columns)
    direction_col = _pick(df, "direction", LEDGER_ALIASES, columns)
    if not (debit_col and credit_col) and not (amount_col and direction_col):
        raise ValueError("明细账找不到借/贷列，也找不到金额+方向列")
    voucher_col = _pick(df, "voucher", LEDGER_ALIASES, columns)
    summary_col = _pick(df, "summary", LEDGER_ALIASES, columns)
    counterparty_col = _pick(df, "counterparty", LEDGER_ALIASES, columns)
    currency_col = _pick(df, "currency", LEDGER_ALIASES, columns)

    rows: list[dict[str, Any]] = []
    for _, raw in df.iterrows():
        day = _to_date(raw.get(date_col))
        if day is None:
            continue
        debit = _to_number(raw.get(debit_col)) if debit_col else 0.0
        credit = _to_number(raw.get(credit_col)) if credit_col else 0.0
        if not (debit_col and credit_col):
            amount = _to_number(raw.get(amount_col))
            flag = str(raw.get(direction_col, "")).strip()
            debit, credit = (amount, 0.0) if flag in {"借", "借方", "收入", "收"} else (0.0, amount)
        if debit >= credit:
            direction, amount = "in", abs(debit)
        else:
            direction, amount = "out", abs(credit)
        rows.append(
            {
                "date": day,
                "direction": direction,
                "amount": round(amount, 2),
                "voucher": str(raw.get(voucher_col, "") or "").strip() if voucher_col else "",
                "summary": str(raw.get(summary_col, "") or "").strip() if summary_col else "",
                "counterparty": str(raw.get(counterparty_col, "") or "").strip() if counterparty_col else "",
                "currency": (str(raw.get(currency_col, "") or "").strip() if currency_col else "") or "CNY",
                "debit": debit,
                "credit": credit,
            }
        )
    return rows


def write_result(out_dir: Path, payload: dict[str, Any], sheets: dict[str, pd.DataFrame]) -> Path:
    out_dir.mkdir(parents=True, exist_ok=True)
    xlsx_path = out_dir / "result.xlsx"
    with pd.ExcelWriter(xlsx_path, engine="openpyxl") as writer:
        for name, frame in sheets.items():
            frame.to_excel(writer, sheet_name=name[:31], index=False)
    payload.setdefault("outputs", []).append(
        {"kind": "xlsx", "path": xlsx_path.name, "sha256": sha256_file(xlsx_path)}
    )
    (out_dir / "result.json").write_text(
        json.dumps(payload, ensure_ascii=False, indent=2, default=str) + "\n",
        encoding="utf-8",
    )
    return xlsx_path


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with open(path, "rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()
