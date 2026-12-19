//! 输入输出：Excel/CSV 读取、列映射、Excel/JSON 结果写出与 SHA-256。

use std::fs;
use std::path::Path;

use calamine::{open_workbook_auto, open_workbook_auto_from_rs, Data, Reader};
use chrono::NaiveDateTime;
use rust_xlsxwriter::{Workbook, Worksheet};
use serde_json::{json, Map, Value};
use sha2::{Digest, Sha256};

use crate::core::{parse_date_str, BankRow, Direction, LedgerRow};
use crate::{RunError, TOOL_ID, TOOL_NAME, VERSION};

const BANK_ALIASES: &[(&str, &[&str])] = &[
    ("date", &["date", "日期", "交易日期", "记账日期", "发生日期"]),
    ("credit", &["credit", "贷方", "收入", "收入金额", "收款", "存入"]),
    ("debit", &["debit", "借方", "支出", "支出金额", "付款", "支取"]),
    ("amount", &["amount", "金额", "发生额"]),
    ("direction", &["direction", "方向", "收支", "借贷"]),
    (
        "counterparty",
        &[
            "counterparty",
            "对方户名",
            "对方单位",
            "对方名称",
            "户名",
            "交易对手",
        ],
    ),
    ("summary", &["summary", "摘要", "用途", "备注"]),
    ("balance", &["balance", "余额"]),
    ("serial", &["serial", "流水号", "交易流水号", "交易编号"]),
    ("currency", &["currency", "币种"]),
];

const LEDGER_ALIASES: &[(&str, &[&str])] = &[
    ("date", &["date", "日期", "记账日期", "发生日期", "交易日期"]),
    ("voucher", &["voucher", "凭证号", "凭证编号", "voucher_no"]),
    ("summary", &["summary", "摘要", "说明", "备注"]),
    ("debit", &["debit", "借方", "借方金额"]),
    ("credit", &["credit", "贷方", "贷方金额"]),
    ("amount", &["amount", "金额", "发生额"]),
    ("direction", &["direction", "方向", "借贷", "收支"]),
    (
        "counterparty",
        &[
            "counterparty",
            "往来单位",
            "对方单位",
            "单位名称",
            "客户名称",
            "供应商名称",
        ],
    ),
    ("account", &["account", "科目", "科目编码"]),
    ("currency", &["currency", "币种"]),
];

/// 单元格标准化值。
#[derive(Debug, Clone)]
pub enum Cell {
    Empty,
    Text(String),
    Number(f64),
    Bool(bool),
    DateTime(NaiveDateTime),
}

static EMPTY_CELL: Cell = Cell::Empty;

struct Table {
    headers: Vec<String>,
    rows: Vec<Vec<Cell>>,
}

fn cell_at<'a>(row: &'a [Cell], index: Option<usize>) -> &'a Cell {
    index
        .and_then(|position| row.get(position))
        .unwrap_or(&EMPTY_CELL)
}

fn format_number(number: f64) -> String {
    if number.fract() == 0.0 && number.abs() < 1e15 {
        format!("{}", number as i64)
    } else {
        format!("{}", number)
    }
}

impl Cell {
    /// 与 Python `str(value or "").strip()` 对齐（0、False、空值视为空串）。
    fn as_text(&self) -> String {
        match self {
            Cell::Empty => String::new(),
            Cell::Text(text) => text.trim().to_string(),
            Cell::Bool(flag) => {
                if *flag {
                    "True".to_string()
                } else {
                    String::new()
                }
            }
            Cell::Number(number) => {
                if *number == 0.0 {
                    String::new()
                } else {
                    format_number(*number)
                }
            }
            Cell::DateTime(datetime) => datetime.format("%Y-%m-%d %H:%M:%S").to_string(),
        }
    }

    /// 与 Python `str(value)` 对齐（不做 falsy 处理）。
    fn python_str(&self) -> String {
        match self {
            Cell::Empty => String::new(),
            Cell::Text(text) => text.clone(),
            Cell::Bool(flag) => {
                if *flag {
                    "True".to_string()
                } else {
                    "False".to_string()
                }
            }
            Cell::Number(number) => format_number(*number),
            Cell::DateTime(datetime) => datetime.format("%Y-%m-%d %H:%M:%S").to_string(),
        }
    }

    fn as_number(&self) -> f64 {
        match self {
            Cell::Empty => 0.0,
            Cell::Number(number) => *number,
            Cell::Bool(flag) => {
                if *flag {
                    1.0
                } else {
                    0.0
                }
            }
            Cell::DateTime(_) => 0.0,
            Cell::Text(text) => parse_number(text),
        }
    }

    fn as_date(&self) -> Option<chrono::NaiveDate> {
        match self {
            Cell::DateTime(datetime) => Some(datetime.date()),
            Cell::Text(text) => parse_date_str(text),
            Cell::Empty | Cell::Number(_) | Cell::Bool(_) => None,
        }
    }
}

/// 与 Python `_to_number` 对齐：空/NaN 文本为 0，括号表示负数，去除千分位/币种符号。
fn parse_number(text: &str) -> f64 {
    let raw = text.trim();
    if raw.is_empty() {
        return 0.0;
    }
    let lower = raw.to_lowercase();
    if matches!(lower.as_str(), "nan" | "none" | "null") {
        return 0.0;
    }
    let negative = raw.starts_with('(') && raw.ends_with(')');
    let stripped: String = raw
        .trim_matches(|ch| ch == '(' || ch == ')')
        .chars()
        .filter(|ch| !matches!(ch, ',' | '，' | ' ' | '¥' | '￥' | '元'))
        .collect();
    match stripped.parse::<f64>() {
        Ok(number) if number.is_finite() => {
            if negative {
                -number
            } else {
                number
            }
        }
        _ => 0.0,
    }
}

fn cell_header_text(cell: &Cell) -> String {
    match cell {
        Cell::Empty => String::new(),
        Cell::Text(text) => text.clone(),
        Cell::Bool(flag) => {
            if *flag {
                "True".to_string()
            } else {
                "False".to_string()
            }
        }
        Cell::Number(number) => format_number(*number),
        Cell::DateTime(datetime) => datetime.format("%Y-%m-%d %H:%M:%S").to_string(),
    }
}

fn data_to_cell(data: &Data) -> Cell {
    match data {
        Data::Empty => Cell::Empty,
        Data::String(text) => Cell::Text(text.clone()),
        Data::Int(number) => Cell::Number(*number as f64),
        Data::Float(number) => Cell::Number(*number),
        Data::Bool(flag) => Cell::Bool(*flag),
        Data::DateTime(datetime) => match datetime.as_datetime() {
            Some(converted) => Cell::DateTime(converted),
            None => Cell::Empty,
        },
        Data::DateTimeIso(text) => Cell::Text(text.clone()),
        Data::DurationIso(text) => Cell::Text(text.clone()),
        Data::Error(_) => Cell::Empty,
    }
}

fn pick_column(
    headers: &[String],
    key: &str,
    aliases: &[(&str, &[&str])],
    columns: Option<&Map<String, Value>>,
) -> Option<usize> {
    if let Some(columns) = columns {
        if let Some(Value::String(name)) = columns.get(key) {
            if let Some(index) = headers.iter().position(|header| header == name) {
                return Some(index);
            }
        }
    }
    let (_, candidates) = aliases.iter().find(|(name, _)| *name == key)?;
    for alias in candidates.iter() {
        if let Some(index) = headers.iter().position(|header| header == alias) {
            return Some(index);
        }
    }
    None
}

fn decode_csv(bytes: &[u8]) -> String {
    if let Ok(text) = std::str::from_utf8(bytes) {
        return text.strip_prefix('\u{feff}').unwrap_or(text).to_string();
    }
    // 兼容 Excel 导出的 GBK/GB18030 中文 CSV。
    let (decoded, _, _) = encoding_rs::GB18030.decode(bytes);
    decoded.into_owned()
}

fn read_csv_table(path: &Path) -> Result<Table, RunError> {
    let bytes = fs::read(path)
        .map_err(|error| RunError::Internal(format!("FileNotFoundError: {error}")))?;
    let text = decode_csv(&bytes);
    if text.trim().is_empty() {
        // 与原实现一致：空 CSV 文件视为读取失败（仅有表头的文件则返回空行集）。
        return Err(RunError::Internal("CSV 解析失败：空文件".to_string()));
    }
    let mut reader = csv::ReaderBuilder::new()
        .has_headers(false)
        .flexible(true)
        .from_reader(text.as_bytes());
    let mut records: Vec<Vec<String>> = Vec::new();
    for record in reader.records() {
        let record = record.map_err(|error| RunError::Internal(format!("CSV 解析失败：{error}")))?;
        records.push(record.iter().map(|field| field.to_string()).collect());
    }
    if records.is_empty() {
        return Ok(Table {
            headers: Vec::new(),
            rows: Vec::new(),
        });
    }
    let headers = records.remove(0);
    let rows = records
        .into_iter()
        .map(|record| record.into_iter().map(Cell::Text).collect())
        .collect();
    Ok(Table { headers, rows })
}

fn read_excel_table(path: &Path, sheet: Option<&str>) -> Result<Table, RunError> {
    let mut workbook = open_workbook_auto(path)
        .map_err(|error| RunError::Internal(format!("无法读取 Excel 文件：{error}")))?;
    let names = workbook.sheet_names();
    let selected_sheet = match sheet.filter(|name| !name.is_empty()) {
        Some(requested) => {
            if !names.iter().any(|name| name == requested) {
                return Err(RunError::Value(format!("找不到工作表：{requested}")));
            }
            requested.to_string()
        }
        None => names
            .first()
            .cloned()
            .ok_or_else(|| RunError::Internal("Excel 文件没有工作表".to_string()))?,
    };
    let range = workbook
        .worksheet_range(&selected_sheet)
        .map_err(|error| RunError::Internal(format!("读取工作表失败：{error}")))?;
    let mut rows_iter = range.rows();
    let Some(header_row) = rows_iter.next() else {
        return Ok(Table {
            headers: Vec::new(),
            rows: Vec::new(),
        });
    };
    let headers: Vec<String> = header_row.iter().map(data_to_cell).map(|cell| cell_header_text(&cell)).collect();
    let rows: Vec<Vec<Cell>> = rows_iter
        .map(|row| row.iter().map(data_to_cell).collect())
        .collect();
    Ok(Table { headers, rows })
}

fn read_table(path: &Path, sheet: Option<&str>) -> Result<Table, RunError> {
    let suffix = path
        .extension()
        .and_then(|extension| extension.to_str())
        .map(|extension| format!(".{}", extension.to_lowercase()))
        .unwrap_or_default();
    match suffix.as_str() {
        ".csv" => read_csv_table(path),
        ".xlsx" | ".xls" => read_excel_table(path, sheet),
        _ => Err(RunError::Value(format!(
            "不支持的格式：{suffix}（当前支持 .xlsx/.xls/.csv）"
        ))),
    }
}

/// 读取银行流水并标准化列。
pub fn read_bank(
    path: &Path,
    sheet: Option<&str>,
    columns: Option<&Map<String, Value>>,
) -> Result<Vec<BankRow>, RunError> {
    let table = read_table(path, sheet)?;
    if table.rows.is_empty() || table.headers.is_empty() {
        return Ok(Vec::new());
    }
    let date_col = pick_column(&table.headers, "date", BANK_ALIASES, columns)
        .ok_or_else(|| RunError::Value("流水找不到日期列".to_string()))?;
    let credit_col = pick_column(&table.headers, "credit", BANK_ALIASES, columns);
    let debit_col = pick_column(&table.headers, "debit", BANK_ALIASES, columns);
    let amount_col = pick_column(&table.headers, "amount", BANK_ALIASES, columns);
    let direction_col = pick_column(&table.headers, "direction", BANK_ALIASES, columns);
    if (credit_col.is_none() && debit_col.is_none())
        && !(amount_col.is_some() && direction_col.is_some())
    {
        return Err(RunError::Value(
            "流水找不到收入/支出列，也找不到金额+方向列".to_string(),
        ));
    }
    let counterparty_col = pick_column(&table.headers, "counterparty", BANK_ALIASES, columns);
    let summary_col = pick_column(&table.headers, "summary", BANK_ALIASES, columns);
    let balance_col = pick_column(&table.headers, "balance", BANK_ALIASES, columns);
    let serial_col = pick_column(&table.headers, "serial", BANK_ALIASES, columns);
    let currency_col = pick_column(&table.headers, "currency", BANK_ALIASES, columns);

    let mut rows = Vec::new();
    for raw in &table.rows {
        let Some(day) = cell_at(raw, Some(date_col)).as_date() else {
            continue;
        };
        let (direction, amount) = if credit_col.is_some() || debit_col.is_some() {
            let credit = credit_col
                .map(|index| cell_at(raw, Some(index)).as_number())
                .unwrap_or(0.0);
            let debit = debit_col
                .map(|index| cell_at(raw, Some(index)).as_number())
                .unwrap_or(0.0);
            if credit != 0.0 {
                (Direction::In, credit.abs())
            } else if debit != 0.0 {
                (Direction::Out, debit.abs())
            } else {
                (Direction::In, 0.0)
            }
        } else {
            let amount = cell_at(raw, amount_col).as_number().abs();
            let flag = cell_at(raw, direction_col)
                .python_str()
                .trim()
                .to_lowercase();
            let direction = if matches!(
                flag.as_str(),
                "借" | "借方" | "支出" | "付款" | "出" | "out"
            ) {
                Direction::Out
            } else {
                Direction::In
            };
            (direction, amount)
        };
        let currency = currency_col
            .map(|index| cell_at(raw, Some(index)).as_text())
            .unwrap_or_default();
        rows.push(BankRow {
            date: day,
            direction,
            amount: crate::core::round2(amount),
            counterparty: counterparty_col
                .map(|index| cell_at(raw, Some(index)).as_text())
                .unwrap_or_default(),
            summary: summary_col
                .map(|index| cell_at(raw, Some(index)).as_text())
                .unwrap_or_default(),
            balance: balance_col.map(|index| cell_at(raw, Some(index)).as_number()),
            serial: serial_col
                .map(|index| cell_at(raw, Some(index)).as_text())
                .unwrap_or_default(),
            currency: if currency.is_empty() {
                "CNY".to_string()
            } else {
                currency
            },
        });
    }
    Ok(rows)
}

/// 读取银行存款明细账并标准化列。
pub fn read_ledger(
    path: &Path,
    sheet: Option<&str>,
    columns: Option<&Map<String, Value>>,
) -> Result<Vec<LedgerRow>, RunError> {
    let table = read_table(path, sheet)?;
    if table.rows.is_empty() || table.headers.is_empty() {
        return Ok(Vec::new());
    }
    let date_col = pick_column(&table.headers, "date", LEDGER_ALIASES, columns)
        .ok_or_else(|| RunError::Value("明细账找不到日期列".to_string()))?;
    let debit_col = pick_column(&table.headers, "debit", LEDGER_ALIASES, columns);
    let credit_col = pick_column(&table.headers, "credit", LEDGER_ALIASES, columns);
    let amount_col = pick_column(&table.headers, "amount", LEDGER_ALIASES, columns);
    let direction_col = pick_column(&table.headers, "direction", LEDGER_ALIASES, columns);
    if !(debit_col.is_some() && credit_col.is_some())
        && !(amount_col.is_some() && direction_col.is_some())
    {
        return Err(RunError::Value(
            "明细账找不到借/贷列，也找不到金额+方向列".to_string(),
        ));
    }
    let voucher_col = pick_column(&table.headers, "voucher", LEDGER_ALIASES, columns);
    let summary_col = pick_column(&table.headers, "summary", LEDGER_ALIASES, columns);
    let counterparty_col = pick_column(&table.headers, "counterparty", LEDGER_ALIASES, columns);
    let currency_col = pick_column(&table.headers, "currency", LEDGER_ALIASES, columns);

    let mut rows = Vec::new();
    for raw in &table.rows {
        let Some(day) = cell_at(raw, Some(date_col)).as_date() else {
            continue;
        };
        let (mut debit, mut credit) = match (debit_col, credit_col) {
            (Some(debit_index), Some(credit_index)) => (
                cell_at(raw, Some(debit_index)).as_number(),
                cell_at(raw, Some(credit_index)).as_number(),
            ),
            _ => {
                let amount = cell_at(raw, amount_col).as_number();
                let flag = cell_at(raw, direction_col)
                    .python_str()
                    .trim()
                    .to_string();
                if matches!(flag.as_str(), "借" | "借方" | "收入" | "收") {
                    (amount, 0.0)
                } else {
                    (0.0, amount)
                }
            }
        };
        if !debit.is_finite() {
            debit = 0.0;
        }
        if !credit.is_finite() {
            credit = 0.0;
        }
        let (direction, amount) = if debit >= credit {
            (Direction::In, debit.abs())
        } else {
            (Direction::Out, credit.abs())
        };
        let currency = currency_col
            .map(|index| cell_at(raw, Some(index)).as_text())
            .unwrap_or_default();
        rows.push(LedgerRow {
            date: day,
            direction,
            amount: crate::core::round2(amount),
            voucher: voucher_col
                .map(|index| cell_at(raw, Some(index)).as_text())
                .unwrap_or_default(),
            summary: summary_col
                .map(|index| cell_at(raw, Some(index)).as_text())
                .unwrap_or_default(),
            counterparty: counterparty_col
                .map(|index| cell_at(raw, Some(index)).as_text())
                .unwrap_or_default(),
            currency: if currency.is_empty() {
                "CNY".to_string()
            } else {
                currency
            },
        });
    }
    Ok(rows)
}

/// 与 Python json.dumps(value, ensure_ascii=False) 的默认紧凑分隔符对齐。
fn python_json_compact(value: &Value) -> String {
    match value {
        Value::Null => "null".to_string(),
        Value::Bool(flag) => {
            if *flag {
                "true".to_string()
            } else {
                "false".to_string()
            }
        }
        Value::Number(number) => number.to_string(),
        Value::String(text) => serde_json::to_string(text).unwrap_or_else(|_| "\"\"".to_string()),
        Value::Array(items) => format!(
            "[{}]",
            items
                .iter()
                .map(python_json_compact)
                .collect::<Vec<_>>()
                .join(", ")
        ),
        Value::Object(map) => format!(
            "{{{}}}",
            map.iter()
                .map(|(key, item)| format!(
                    "{}: {}",
                    serde_json::to_string(key).unwrap_or_else(|_| "\"\"".to_string()),
                    python_json_compact(item)
                ))
                .collect::<Vec<_>>()
                .join(", ")
        ),
    }
}

fn sheet_from_objects(entries: &[Value], default_headers: &[&str]) -> (Vec<String>, Vec<Vec<Value>>) {
    if entries.is_empty() {
        return (
            default_headers.iter().map(|item| item.to_string()).collect(),
            Vec::new(),
        );
    }
    let headers: Vec<String> = entries
        .first()
        .and_then(Value::as_object)
        .map(|map| map.keys().cloned().collect())
        .unwrap_or_default();
    let rows = entries
        .iter()
        .map(|entry| {
            headers
                .iter()
                .map(|header| entry.get(header).cloned().unwrap_or(Value::Null))
                .collect()
        })
        .collect();
    (headers, rows)
}

fn truncate_sheet_name(name: &str) -> String {
    name.chars().take(31).collect()
}

fn xlsx_error(error: rust_xlsxwriter::XlsxError) -> RunError {
    RunError::Internal(format!("写入 Excel 失败：{error}"))
}

fn write_cell(
    worksheet: &mut Worksheet,
    row: u32,
    column: u16,
    value: &Value,
) -> Result<(), RunError> {
    match value {
        Value::Null => Ok(()),
        Value::Bool(flag) => {
            worksheet
                .write_string(row, column, if *flag { "TRUE" } else { "FALSE" })
                .map_err(xlsx_error)?;
            Ok(())
        }
        Value::Number(number) => {
            if let Some(converted) = number.as_f64() {
                worksheet
                    .write_number(row, column, converted)
                    .map_err(xlsx_error)?;
            } else {
                worksheet
                    .write_string(row, column, number.to_string())
                    .map_err(xlsx_error)?;
            }
            Ok(())
        }
        Value::String(text) => {
            worksheet
                .write_string(row, column, text.clone())
                .map_err(xlsx_error)?;
            Ok(())
        }
        other => {
            worksheet
                .write_string(row, column, other.to_string())
                .map_err(xlsx_error)?;
            Ok(())
        }
    }
}

fn add_sheet(
    workbook: &mut Workbook,
    name: &str,
    headers: &[String],
    rows: &[Vec<Value>],
) -> Result<(), RunError> {
    let worksheet = workbook.add_worksheet();
    worksheet
        .set_name(truncate_sheet_name(name))
        .map_err(xlsx_error)?;
    for (column, header) in headers.iter().enumerate() {
        worksheet
            .write_string(0, column as u16, header.clone())
            .map_err(xlsx_error)?;
    }
    for (row_index, row) in rows.iter().enumerate() {
        for (column, value) in row.iter().enumerate() {
            write_cell(worksheet, (row_index + 1) as u32, column as u16, value)?;
        }
    }
    Ok(())
}

fn build_sheets(payload: &Value) -> Vec<(String, Vec<String>, Vec<Vec<Value>>)> {
    let tool_info = format!("{} ({}) v{}", TOOL_NAME, TOOL_ID, VERSION);
    let generated_at = payload
        .get("generated_at")
        .and_then(Value::as_str)
        .unwrap_or("")
        .to_string();
    let params_text = python_json_compact(
        payload
            .get("params")
            .filter(|value| !value.is_null())
            .unwrap_or(&json!({})),
    );
    let inputs_text = python_json_compact(
        payload
            .get("inputs")
            .filter(|value| !value.is_null())
            .unwrap_or(&json!([])),
    );
    let status = payload
        .get("status")
        .and_then(Value::as_str)
        .unwrap_or("")
        .to_string();
    let meta_rows: Vec<Vec<Value>> = vec![
        vec![json!("工具"), json!(tool_info)],
        vec![json!("生成时间"), json!(generated_at)],
        vec![json!("参数"), json!(params_text)],
        vec![json!("源文件"), json!(inputs_text)],
        vec![json!("状态"), json!(status)],
    ];
    let meta_headers = vec!["项目".to_string(), "值".to_string()];

    let summary_headers = vec!["指标".to_string(), "值".to_string()];
    let summary_rows: Vec<Vec<Value>> = payload
        .get("summary")
        .and_then(Value::as_object)
        .map(|map| {
            map.iter()
                .map(|(key, value)| vec![json!(key), value.clone()])
                .collect()
        })
        .unwrap_or_default();

    let matches = payload
        .get("matches")
        .and_then(Value::as_array)
        .cloned()
        .unwrap_or_default();
    let (match_headers, match_rows) = sheet_from_objects(
        &matches,
        &[
            "bank_id",
            "bank_date",
            "direction",
            "amount",
            "ledger_ids",
            "score",
            "type",
        ],
    );
    let unmatched_bank = payload
        .get("unmatched_bank")
        .and_then(Value::as_array)
        .cloned()
        .unwrap_or_default();
    let (unmatched_bank_headers, unmatched_bank_rows) = sheet_from_objects(
        &unmatched_bank,
        &["bank_id", "date", "direction", "amount", "reason"],
    );
    let unmatched_ledger = payload
        .get("unmatched_ledger")
        .and_then(Value::as_array)
        .cloned()
        .unwrap_or_default();
    let (unmatched_ledger_headers, unmatched_ledger_rows) = sheet_from_objects(
        &unmatched_ledger,
        &["ledger_id", "date", "direction", "amount"],
    );
    let completeness = payload
        .get("completeness_breaks")
        .and_then(Value::as_array)
        .cloned()
        .unwrap_or_default();
    let (completeness_headers, completeness_rows) = sheet_from_objects(
        &completeness,
        &["bank_id", "date", "expected", "actual", "diff"],
    );

    vec![
        ("说明".to_string(), meta_headers, meta_rows),
        ("汇总".to_string(), summary_headers, summary_rows),
        ("匹配明细".to_string(), match_headers, match_rows),
        (
            "未入账流水".to_string(),
            unmatched_bank_headers,
            unmatched_bank_rows,
        ),
        (
            "账上未达".to_string(),
            unmatched_ledger_headers,
            unmatched_ledger_rows,
        ),
        (
            "余额校验".to_string(),
            completeness_headers,
            completeness_rows,
        ),
    ]
}

fn write_xlsx(path: &Path, payload: &Value) -> Result<(), RunError> {
    let mut workbook = Workbook::new();
    for (name, headers, rows) in build_sheets(payload) {
        add_sheet(&mut workbook, &name, &headers, &rows)?;
    }
    workbook.save(path).map_err(xlsx_error)
}

/// 计算文件 SHA-256（小写十六进制）。
pub fn sha256_file(path: &Path) -> Result<String, RunError> {
    let bytes = fs::read(path)
        .map_err(|error| RunError::Internal(format!("读取文件失败：{error}")))?;
    let mut hasher = Sha256::new();
    hasher.update(&bytes);
    Ok(hasher
        .finalize()
        .iter()
        .map(|byte| format!("{:02x}", byte))
        .collect())
}

/// 写出 result.xlsx，记录 xlsx 的 SHA-256，再写出 result.json。
pub fn write_result(out_dir: &Path, payload: &mut Value) -> Result<(), RunError> {
    fs::create_dir_all(out_dir)
        .map_err(|error| RunError::Internal(format!("创建输出目录失败：{error}")))?;
    let xlsx_path = out_dir.join("result.xlsx");
    write_xlsx(&xlsx_path, payload)?;
    let digest = sha256_file(&xlsx_path)?;
    let outputs = payload
        .as_object_mut()
        .and_then(|map| map.get_mut("outputs"))
        .and_then(Value::as_array_mut)
        .ok_or_else(|| RunError::Internal("payload.outputs 缺失".to_string()))?;
    outputs.push(json!({
        "kind": "xlsx",
        "path": "result.xlsx",
        "sha256": digest,
    }));
    let json_text = serde_json::to_string_pretty(payload)
        .map_err(|error| RunError::Internal(format!("序列化 result.json 失败：{error}")))?;
    fs::write(out_dir.join("result.json"), json_text + "\n")
        .map_err(|error| RunError::Internal(format!("写入 result.json 失败：{error}")))?;
    Ok(())
}

/// xlsx 写入→回读自检（不落盘）。
pub fn xlsx_roundtrip() -> Result<(), String> {
    let mut workbook = Workbook::new();
    {
        let worksheet = workbook.add_worksheet();
        worksheet.set_name("自检").map_err(|error| error.to_string())?;
        worksheet
            .write_string(0, 0, "项目")
            .map_err(|error| error.to_string())?;
        worksheet
            .write_string(0, 1, "值")
            .map_err(|error| error.to_string())?;
        worksheet
            .write_string(1, 0, "工具")
            .map_err(|error| error.to_string())?;
        worksheet
            .write_string(1, 1, TOOL_ID)
            .map_err(|error| error.to_string())?;
        worksheet
            .write_number(2, 1, 123.45)
            .map_err(|error| error.to_string())?;
    }
    let buffer = workbook.save_to_buffer().map_err(|error| error.to_string())?;
    let cursor = std::io::Cursor::new(buffer);
    let mut workbook =
        open_workbook_auto_from_rs(cursor).map_err(|error| error.to_string())?;
    if !workbook.sheet_names().iter().any(|name| name == "自检") {
        return Err("回读工作表名称不一致".to_string());
    }
    let range = workbook
        .worksheet_range("自检")
        .map_err(|error| error.to_string())?;
    let rows: Vec<&[Data]> = range.rows().collect();
    let value = match rows.get(1).and_then(|row| row.get(1)) {
        Some(Data::String(text)) => Some(text.as_str()),
        _ => None,
    };
    if value != Some(TOOL_ID) {
        return Err("回读单元格内容不一致".to_string());
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::io::Write;

    #[test]
    fn parse_number_and_text_rules() {
        assert_eq!(parse_number("1,234.50"), 1234.5);
        assert_eq!(parse_number("（100）"), 0.0); // 中文括号不识别为负数
        assert_eq!(parse_number("(100)"), -100.0);
        assert_eq!(parse_number("¥ 1，234元"), 1234.0);
        assert_eq!(parse_number(""), 0.0);
        assert_eq!(parse_number("nan"), 0.0);
        assert_eq!(parse_number("abc"), 0.0);
        assert_eq!(Cell::Number(0.0).as_text(), "");
        assert_eq!(Cell::Number(100.0).as_text(), "100");
        assert_eq!(Cell::Text(" 甲公司 ".to_string()).as_text(), "甲公司");
        assert_eq!(Cell::Empty.as_number(), 0.0);
    }

    #[test]
    fn read_bank_csv_aliases_and_filters() {
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("bank.csv");
        let mut file = fs::File::create(&path).unwrap();
        writeln!(file, "交易日期,收入,支出,对方户名,摘要,余额,流水号,币种").unwrap();
        writeln!(file, "2025-01-05,1000,,甲公司,货款,1000,S1,").unwrap();
        writeln!(file, "2025-01-06,,300,乙公司,付款,700,S2,USD").unwrap();
        writeln!(file, "bad-date,10,,丙公司,x,1,S3,CNY").unwrap();
        writeln!(file, "2025-01-07,0,,丁公司,零,700,S4,CNY").unwrap();
        drop(file);
        let rows = read_bank(&path, None, None).unwrap();
        assert_eq!(rows.len(), 3);
        assert_eq!(rows[0].direction, Direction::In);
        assert_eq!(rows[0].amount, 1000.0);
        assert_eq!(rows[0].currency, "CNY");
        assert_eq!(rows[0].balance, Some(1000.0));
        assert_eq!(rows[1].direction, Direction::Out);
        assert_eq!(rows[1].amount, 300.0);
        assert_eq!(rows[1].currency, "USD");
        assert_eq!(rows[2].direction, Direction::In);
        assert_eq!(rows[2].amount, 0.0);
    }

    #[test]
    fn read_bank_amount_direction_and_column_mapping() {
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("bank.csv");
        let mut file = fs::File::create(&path).unwrap();
        writeln!(file, "发生日,发生额,收支,交易对手").unwrap();
        writeln!(file, "2025/1/5,\"1,000.00\",支出,丙公司").unwrap();
        writeln!(file, "2025/1/6,200,收入,丁公司").unwrap();
        drop(file);
        let columns = json!({"date": "发生日", "amount": "发生额", "direction": "收支", "counterparty": "交易对手"});
        let rows = read_bank(&path, None, columns.as_object()).unwrap();
        assert_eq!(rows.len(), 2);
        assert_eq!(rows[0].direction, Direction::Out);
        assert_eq!(rows[0].amount, 1000.0);
        assert_eq!(rows[0].counterparty, "丙公司");
        assert_eq!(rows[1].direction, Direction::In);
        assert_eq!(rows[1].amount, 200.0);
    }

    #[test]
    fn read_ledger_csv_debit_credit_and_amount_direction() {
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("ledger.csv");
        let mut file = fs::File::create(&path).unwrap();
        writeln!(file, "日期,凭证号,摘要,借方,贷方,往来单位").unwrap();
        writeln!(file, "2025-01-05,记-1,收款,1000,,甲公司").unwrap();
        writeln!(file, "2025-01-06,记-2,付款,,300,乙公司").unwrap();
        drop(file);
        let rows = read_ledger(&path, None, None).unwrap();
        assert_eq!(rows.len(), 2);
        assert_eq!(rows[0].direction, Direction::In);
        assert_eq!(rows[0].amount, 1000.0);
        assert_eq!(rows[0].voucher, "记-1");
        assert_eq!(rows[1].direction, Direction::Out);
        assert_eq!(rows[1].amount, 300.0);

        let path2 = dir.path().join("ledger2.csv");
        let mut file2 = fs::File::create(&path2).unwrap();
        writeln!(file2, "日期,金额,方向").unwrap();
        writeln!(file2, "2025-01-05,500,借").unwrap();
        writeln!(file2, "2025-01-06,600,贷").unwrap();
        drop(file2);
        let rows2 = read_ledger(&path2, None, None).unwrap();
        assert_eq!(rows2[0].direction, Direction::In);
        assert_eq!(rows2[1].direction, Direction::Out);
    }

    #[test]
    fn missing_columns_report_same_messages() {
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("bank.csv");
        fs::write(&path, "a,b\n1,2\n").unwrap();
        let error = read_bank(&path, None, None).unwrap_err();
        assert!(matches!(error, RunError::Value(message) if message == "流水找不到日期列"));

        let path = dir.path().join("ledger.csv");
        fs::write(&path, "日期,摘要\n2025-01-01,x\n").unwrap();
        let error = read_ledger(&path, None, None).unwrap_err();
        assert!(matches!(error, RunError::Value(message) if message == "明细账找不到借/贷列，也找不到金额+方向列"));

        let path = dir.path().join("data.txt");
        fs::write(&path, "x").unwrap();
        let error = read_bank(&path, None, None).unwrap_err();
        assert!(matches!(error, RunError::Value(message) if message == "不支持的格式：.txt（当前支持 .xlsx/.xls/.csv）"));
    }

    #[test]
    fn header_only_table_returns_empty_like_pandas() {
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("bank.csv");
        fs::write(&path, "日期,收入\n").unwrap();
        let rows = read_bank(&path, None, None).unwrap();
        assert!(rows.is_empty());
    }

    #[test]
    fn empty_csv_file_is_an_error_like_pandas() {
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("empty.csv");
        fs::write(&path, "").unwrap();
        let error = read_bank(&path, None, None).unwrap_err();
        assert!(matches!(error, RunError::Internal(_)));
    }

    #[test]
    fn gbk_csv_is_supported() {
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("bank.csv");
        let content = "日期,收入,对方户名\n2025-01-05,100,甲公司\n";
        let (encoded, _, _) = encoding_rs::GBK.encode(content);
        fs::write(&path, &encoded[..]).unwrap();
        let rows = read_bank(&path, None, None).unwrap();
        assert_eq!(rows.len(), 1);
        assert_eq!(rows[0].counterparty, "甲公司");
    }

    #[test]
    fn xlsx_bank_and_ledger_roundtrip_with_sheets() {
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("book.xlsx");
        let mut workbook = Workbook::new();
        {
            let ws = workbook.add_worksheet();
            ws.set_name("流水").unwrap();
            ws.write_string(0, 0, "日期").unwrap();
            ws.write_string(0, 1, "收入").unwrap();
            ws.write_string(0, 2, "支出").unwrap();
            ws.write_string(0, 3, "对方户名").unwrap();
            ws.write_string(0, 4, "余额").unwrap();
            ws.write_string(1, 0, "2025-01-05").unwrap();
            ws.write_number(1, 1, 1000.0).unwrap();
            ws.write_string(1, 3, "甲公司").unwrap();
            ws.write_number(1, 4, 1000.0).unwrap();
            ws.write_string(2, 0, "2025-01-06").unwrap();
            ws.write_number(2, 2, 300.0).unwrap();
            ws.write_string(2, 3, "乙公司").unwrap();
            ws.write_number(2, 4, 700.0).unwrap();
        }
        {
            let ws = workbook.add_worksheet();
            ws.set_name("明细账").unwrap();
            ws.write_string(0, 0, "日期").unwrap();
            ws.write_string(0, 1, "凭证号").unwrap();
            ws.write_string(0, 2, "借方").unwrap();
            ws.write_string(0, 3, "贷方").unwrap();
            ws.write_string(0, 4, "往来单位").unwrap();
            ws.write_string(1, 0, "2025-01-05").unwrap();
            ws.write_string(1, 1, "记-1").unwrap();
            ws.write_number(1, 2, 1000.0).unwrap();
            ws.write_string(1, 4, "甲公司").unwrap();
            ws.write_string(2, 0, "2025-01-06").unwrap();
            ws.write_string(2, 1, "记-2").unwrap();
            ws.write_number(2, 3, 300.0).unwrap();
            ws.write_string(2, 4, "乙公司").unwrap();
        }
        workbook.save(&path).unwrap();

        let bank = read_bank(&path, Some("流水"), None).unwrap();
        let ledger = read_ledger(&path, Some("明细账"), None).unwrap();
        assert_eq!(bank.len(), 2);
        assert_eq!(bank[0].direction, Direction::In);
        assert_eq!(bank[0].balance, Some(1000.0));
        assert_eq!(bank[1].direction, Direction::Out);
        assert_eq!(ledger.len(), 2);
        assert_eq!(ledger[0].amount, 1000.0);
        assert_eq!(ledger[1].direction, Direction::Out);
        let error = read_bank(&path, Some("不存在"), None).unwrap_err();
        assert!(matches!(error, RunError::Value(message) if message == "找不到工作表：不存在"));
    }

    #[test]
    fn write_result_creates_files_and_output_hash() {
        let dir = tempfile::tempdir().unwrap();
        let out = dir.path().join("out");
        let mut payload = json!({
            "job_id": "t1",
            "tool": TOOL_ID,
            "tool_version": VERSION,
            "generated_at": "2025-01-01T00:00:00+08:00",
            "status": "success",
            "inputs": [],
            "params": {"large_threshold": 0},
            "summary": {"bank_rows": 0, "match_rate": 0},
            "matches": [],
            "candidates": [],
            "unmatched_bank": [],
            "unmatched_ledger": [],
            "completeness_breaks": [],
            "outputs": [],
        });
        write_result(&out, &mut payload).unwrap();
        assert!(out.join("result.json").exists());
        assert!(out.join("result.xlsx").exists());
        let outputs = payload["outputs"].as_array().unwrap();
        assert_eq!(outputs.len(), 1);
        assert_eq!(outputs[0]["kind"], json!("xlsx"));
        assert_eq!(outputs[0]["path"], json!("result.xlsx"));
        let digest = outputs[0]["sha256"].as_str().unwrap();
        assert_eq!(digest.len(), 64);
        assert_eq!(digest, sha256_file(&out.join("result.xlsx")).unwrap());

        // 回读 xlsx：工作表顺序与空表头与 Python 版一致。
        let mut workbook = open_workbook_auto(out.join("result.xlsx")).unwrap();
        assert_eq!(
            workbook.sheet_names(),
            vec!["说明", "汇总", "匹配明细", "未入账流水", "账上未达", "余额校验"]
        );
        let range = workbook.worksheet_range("匹配明细").unwrap();
        let header: Vec<String> = range
            .rows()
            .next()
            .unwrap()
            .iter()
            .map(|cell| cell.to_string())
            .collect();
        assert_eq!(
            header,
            vec![
                "bank_id", "bank_date", "direction", "amount", "ledger_ids", "score", "type"
            ]
        );
        let saved = fs::read_to_string(out.join("result.json")).unwrap();
        let parsed: Value = serde_json::from_str(&saved).unwrap();
        assert_eq!(parsed["outputs"][0]["path"], json!("result.xlsx"));
        assert!(saved.ends_with('\n'));
    }

    #[test]
    fn python_json_compact_matches_python_dumps_style() {
        let value = json!({"a": 1, "b": "中 文", "c": [1, 2.5, null]});
        assert_eq!(
            python_json_compact(&value),
            "{\"a\": 1, \"b\": \"中 文\", \"c\": [1, 2.5, null]}"
        );
        assert_eq!(python_json_compact(&json!({})), "{}");
        assert_eq!(python_json_compact(&json!([])), "[]");
    }
}
