//! 业务核心：大额筛选、流水→明细账匹配、余额连续性校验、结果组装与自检。

use std::collections::HashMap;

use chrono::{DateTime, NaiveDate, NaiveDateTime};
use serde::Serialize;
use serde_json::{json, Map, Value};

use crate::io::{read_bank, read_ledger, write_result, xlsx_roundtrip};
use crate::{RunError, TOOL_ID, TOOL_NAME, VERSION};

/// 资金方向。`in` 对应银行流水收入 / 明细账借方，`out` 对应支出 / 贷方。
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Direction {
    In,
    Out,
}

impl Direction {
    pub fn as_str(&self) -> &'static str {
        match self {
            Direction::In => "in",
            Direction::Out => "out",
        }
    }
}

/// 银行流水行（列识别后的标准化结果）。
#[derive(Debug, Clone)]
pub struct BankRow {
    pub date: NaiveDate,
    pub direction: Direction,
    pub amount: f64,
    pub counterparty: String,
    pub summary: String,
    pub balance: Option<f64>,
    pub serial: String,
    pub currency: String,
}

/// 银行存款明细账行（列识别后的标准化结果）。
#[derive(Debug, Clone)]
pub struct LedgerRow {
    pub date: NaiveDate,
    pub direction: Direction,
    pub amount: f64,
    pub voucher: String,
    pub counterparty: String,
    pub summary: String,
    pub currency: String,
}

#[derive(Debug, Clone, Serialize)]
pub struct Summary {
    pub bank_rows: usize,
    pub ledger_rows: usize,
    pub large_rows: usize,
    pub matched: usize,
    pub unmatched_bank: usize,
    pub unmatched_ledger: usize,
    /// 无大额流水时与原实现一致输出整数 0，否则为保留 4 位小数的比例。
    pub match_rate: Value,
    pub completeness_checked: usize,
    pub completeness_breaks: usize,
    pub threshold: f64,
    pub date_window_days: i64,
    pub amount_tolerance: f64,
    pub fee_tolerance: f64,
}

#[derive(Debug, Clone, Serialize)]
pub struct MatchEntry {
    pub bank_id: String,
    pub bank_date: String,
    pub direction: String,
    pub amount: f64,
    pub counterparty: String,
    pub ledger_ids: String,
    pub ledger_date: String,
    pub voucher: String,
    pub ledger_amount: f64,
    pub amount_diff: f64,
    pub days: i64,
    pub score: Option<f64>,
    #[serde(rename = "type")]
    pub kind: String,
}

#[derive(Debug, Clone, Serialize)]
pub struct CandidateEntry {
    pub bank_id: String,
    pub ledger_id: String,
    pub score: f64,
    pub amount_diff: f64,
    pub days: i64,
    pub name_score: f64,
    pub reason: String,
}

#[derive(Debug, Clone, Serialize)]
pub struct UnmatchedBankEntry {
    pub bank_id: String,
    pub date: String,
    pub direction: String,
    pub amount: f64,
    pub counterparty: String,
    pub summary: String,
    pub reason: String,
}

#[derive(Debug, Clone, Serialize)]
pub struct UnmatchedLedgerEntry {
    pub ledger_id: String,
    pub date: String,
    pub direction: String,
    pub amount: f64,
    pub counterparty: String,
    pub voucher: String,
    pub summary: String,
}

#[derive(Debug, Clone, Serialize)]
pub struct CompletenessBreak {
    pub bank_id: String,
    pub date: String,
    pub previous_balance: f64,
    pub direction: String,
    pub amount: f64,
    pub expected: f64,
    pub actual: f64,
    pub diff: f64,
}

#[derive(Debug, Clone, Serialize)]
pub struct ComputeResult {
    pub status: String,
    pub summary: Summary,
    pub matches: Vec<MatchEntry>,
    pub candidates: Vec<CandidateEntry>,
    pub unmatched_bank: Vec<UnmatchedBankEntry>,
    pub unmatched_ledger: Vec<UnmatchedLedgerEntry>,
    pub completeness_breaks: Vec<CompletenessBreak>,
}

/// 保留 2 位小数，采用与 Python `round(x, 2)` 一致的十进制四舍六入五成双行为。
pub fn round2(value: f64) -> f64 {
    round_to(value, 2)
}

pub fn round3(value: f64) -> f64 {
    round_to(value, 3)
}

pub fn round4(value: f64) -> f64 {
    round_to(value, 4)
}

fn round_to(value: f64, digits: usize) -> f64 {
    if !value.is_finite() {
        return value;
    }
    let text = format!("{:.*}", digits, value);
    text.parse::<f64>().unwrap_or(value)
}

fn format_date(date: NaiveDate) -> String {
    date.format("%Y-%m-%d").to_string()
}

/// 名称归一化：去空白与常见标点、转小写，再按固定顺序去掉一个公司后缀。
pub fn normalize_name(value: &str) -> String {
    let mut text: String = value
        .trim()
        .chars()
        .filter(|ch| {
            !ch.is_whitespace()
                && !matches!(
                    ch,
                    '（' | '）'
                        | '('
                        | ')'
                        | '【'
                        | '】'
                        | '['
                        | ']'
                        | '·'
                        | '.'
                        | ','
                        | '，'
                        | '、'
                        | ':'
                        | '：'
                )
        })
        .collect::<String>()
        .to_lowercase();
    for suffix in ["股份有限公司", "有限责任公司", "有限公司", "公司", "集团"] {
        if text.ends_with(suffix) {
            let new_len = text.len() - suffix.len();
            text.truncate(new_len);
            return text;
        }
    }
    text
}

/// 与 Python `difflib.SequenceMatcher(None, a, b).ratio()` 一致的最长匹配块相似度。
pub fn sequence_ratio(a: &str, b: &str) -> f64 {
    let a: Vec<char> = a.chars().collect();
    let b: Vec<char> = b.chars().collect();
    let la = a.len();
    let lb = b.len();
    if la + lb == 0 {
        return 1.0;
    }
    let mut b2j: HashMap<char, Vec<usize>> = HashMap::new();
    for (index, ch) in b.iter().enumerate() {
        b2j.entry(*ch).or_default().push(index);
    }
    // difflib 默认 autojunk=True：b 不少于 200 个元素时，出现次数超过 n//100+1 的元素视为 popular 并剔除。
    if lb >= 200 {
        let ntest = lb / 100 + 1;
        let popular: Vec<char> = b2j
            .iter()
            .filter(|(_, indices)| indices.len() > ntest)
            .map(|(ch, _)| *ch)
            .collect();
        for ch in popular {
            b2j.remove(&ch);
        }
    }

    fn find_longest_match(
        a: &[char],
        b: &[char],
        b2j: &HashMap<char, Vec<usize>>,
        alo: usize,
        ahi: usize,
        blo: usize,
        bhi: usize,
    ) -> (usize, usize, usize) {
        let mut best_i = alo;
        let mut best_j = blo;
        let mut best_size = 0usize;
        let mut j2len: HashMap<usize, usize> = HashMap::new();
        for i in alo..ahi {
            let mut new_j2len: HashMap<usize, usize> = HashMap::new();
            if let Some(indices) = b2j.get(&a[i]) {
                for &j in indices {
                    if j < blo {
                        continue;
                    }
                    if j >= bhi {
                        break;
                    }
                    let k = j2len.get(&(j.wrapping_sub(1))).copied().unwrap_or(0) + 1;
                    new_j2len.insert(j, k);
                    if k > best_size {
                        best_i = i + 1 - k;
                        best_j = j + 1 - k;
                        best_size = k;
                    }
                }
            }
            j2len = new_j2len;
        }
        // 与 difflib 一致：即使最优块来自空匹配（例如 autojunk 移除了出现过多的字符），
        // 仍按普通相等关系向前/向后扩展匹配。popular 字符不等于 junk，可以被扩展纳入。
        while best_i > alo && best_j > blo && a[best_i - 1] == b[best_j - 1] {
            best_i -= 1;
            best_j -= 1;
            best_size += 1;
        }
        while best_i + best_size < ahi
            && best_j + best_size < bhi
            && a[best_i + best_size] == b[best_j + best_size]
        {
            best_size += 1;
        }
        (best_i, best_j, best_size)
    }

    let mut queue: Vec<(usize, usize, usize, usize)> = vec![(0, la, 0, lb)];
    let mut matched = 0usize;
    while let Some((alo, ahi, blo, bhi)) = queue.pop() {
        let (i, j, k) = find_longest_match(&a, &b, &b2j, alo, ahi, blo, bhi);
        if k > 0 {
            matched += k;
            if alo < i && blo < j {
                queue.push((alo, i, blo, j));
            }
            if i + k < ahi && j + k < bhi {
                queue.push((i + k, ahi, j + k, bhi));
            }
        }
    }
    2.0 * matched as f64 / (la + lb) as f64
}

/// 名称相似度：两侧均为空 0.5，一侧为空 0.4，否则取 SequenceMatcher 比例。
pub fn name_sim(left: &str, right: &str) -> f64 {
    let a = normalize_name(left);
    let b = normalize_name(right);
    if a.is_empty() && b.is_empty() {
        return 0.5;
    }
    if a.is_empty() || b.is_empty() {
        return 0.4;
    }
    sequence_ratio(&a, &b)
}

/// 解析日期字符串（兼容常见 Excel/CSV 日期格式）。
pub fn parse_date_str(value: &str) -> Option<NaiveDate> {
    let text = value.trim();
    if text.is_empty() {
        return None;
    }
    const DATE_FORMATS: &[&str] = &[
        "%Y-%m-%d",
        "%Y/%m/%d",
        "%Y.%m.%d",
        "%Y%m%d",
        "%Y年%m月%d日",
    ];
    const DATETIME_FORMATS: &[&str] = &[
        "%Y-%m-%d %H:%M:%S",
        "%Y/%m/%d %H:%M:%S",
        "%Y-%m-%dT%H:%M:%S",
        "%Y-%m-%d %H:%M",
        "%Y/%m/%d %H:%M",
        "%Y-%m-%dT%H:%M:%S%.f",
    ];
    for format in DATETIME_FORMATS {
        if let Ok(parsed) = NaiveDateTime::parse_from_str(text, format) {
            return Some(parsed.date());
        }
    }
    for format in DATE_FORMATS {
        if let Ok(parsed) = NaiveDate::parse_from_str(text, format) {
            return Some(parsed);
        }
    }
    if let Ok(parsed) = DateTime::parse_from_rfc3339(text) {
        return Some(parsed.date_naive());
    }
    // 兼容带时区/毫秒的字符串：取日期前缀再解析。
    let date_part = text
        .split(|ch: char| ch == ' ' || ch == 'T')
        .next()
        .unwrap_or(text);
    for format in ["%Y-%m-%d", "%Y/%m/%d", "%Y.%m.%d", "%Y%m%d", "%Y年%m月%d日"] {
        if let Ok(parsed) = NaiveDate::parse_from_str(date_part, format) {
            return Some(parsed);
        }
    }
    None
}

fn parse_period_date(value: Option<&Value>) -> Option<NaiveDate> {
    match value {
        Some(Value::String(text)) => parse_date_str(text),
        _ => None,
    }
}

/// 与 Python `float(params.get(key) or default)` 对齐：缺失/null/0/空串/False 取默认值。
fn number_param(params: &Map<String, Value>, key: &str, default: f64) -> Result<f64, RunError> {
    let Some(value) = params.get(key) else {
        return Ok(default);
    };
    let parsed: Option<f64> = match value {
        Value::Null => None,
        Value::Bool(flag) => {
            if *flag {
                Some(1.0)
            } else {
                None
            }
        }
        Value::Number(number) => number.as_f64().filter(|item| *item != 0.0),
        Value::String(text) => {
            let trimmed = text.trim();
            if trimmed.is_empty() {
                None
            } else {
                let number: f64 = trimmed.parse().map_err(|_| {
                    RunError::Value(format!("could not convert string to float: '{text}'"))
                })?;
                if !number.is_finite() {
                    return Err(RunError::Value(format!("参数 {key} 需要有限数字")));
                }
                if number == 0.0 {
                    None
                } else {
                    Some(number)
                }
            }
        }
        _ => return Err(RunError::Value(format!("参数 {key} 需要数字"))),
    };
    let value = match parsed {
        Some(value) => value,
        None => default,
    };
    if !value.is_finite() {
        return Err(RunError::Value(format!("参数 {key} 需要有限数字")));
    }
    Ok(value)
}

/// 与 Python `int(params.get(key) or default)` 对齐。
fn integer_param(params: &Map<String, Value>, key: &str, default: i64) -> Result<i64, RunError> {
    let Some(value) = params.get(key) else {
        return Ok(default);
    };
    let raw: f64 = match value {
        Value::Null => return Ok(default),
        Value::Bool(flag) => {
            if *flag {
                1.0
            } else {
                return Ok(default);
            }
        }
        Value::Number(number) => number.as_f64().unwrap_or(0.0),
        Value::String(text) => {
            let trimmed = text.trim();
            if trimmed.is_empty() {
                return Ok(default);
            }
            trimmed
                .parse::<i64>()
                .map_err(|_| RunError::Value(format!("invalid literal for int(): '{text}'")))?
                as f64
        }
        _ => return Err(RunError::Value(format!("参数 {key} 需要整数"))),
    };
    if raw == 0.0 {
        return Ok(default);
    }
    Ok(raw.trunc() as i64)
}

#[derive(Debug, Clone)]
struct BankEntry {
    id: String,
    row: BankRow,
}

#[derive(Debug, Clone)]
struct LedgerEntry {
    id: String,
    row: LedgerRow,
}

#[derive(Debug, Clone)]
struct LedgerCandidate {
    index: usize,
    days: i64,
    amount_diff: f64,
    name_score: f64,
    score: f64,
}

fn check_completeness(bank: &[BankEntry], tolerance: f64) -> (Vec<CompletenessBreak>, usize) {
    let mut breaks = Vec::new();
    let mut previous: Option<f64> = None;
    let mut checked = 0usize;
    for entry in bank {
        let Some(balance) = entry.row.balance else {
            previous = None;
            continue;
        };
        if let Some(prev) = previous {
            let signed = if entry.row.direction == Direction::In {
                entry.row.amount
            } else {
                -entry.row.amount
            };
            let expected = round2(prev + signed);
            checked += 1;
            if (expected - balance).abs() > tolerance.max(0.05) {
                breaks.push(CompletenessBreak {
                    bank_id: entry.id.clone(),
                    date: format_date(entry.row.date),
                    previous_balance: prev,
                    direction: entry.row.direction.as_str().to_string(),
                    amount: entry.row.amount,
                    expected,
                    actual: balance,
                    diff: round2(balance - expected),
                });
            }
        }
        previous = Some(balance);
    }
    (breaks, checked)
}

fn ledger_candidates(
    row: &BankRow,
    ledger: &[LedgerEntry],
    used: &[bool],
    window: i64,
    tolerance: f64,
    fee_tolerance: f64,
    name_threshold: f64,
) -> Vec<LedgerCandidate> {
    let mut options = Vec::new();
    for (index, item) in ledger.iter().enumerate() {
        if used[index] || item.row.direction != row.direction {
            continue;
        }
        let days = (item.row.date - row.date).num_days().abs();
        if days > window {
            continue;
        }
        let diff = round2(row.amount - item.row.amount);
        let amount_score = if diff.abs() <= tolerance {
            1.0
        } else if diff.abs() <= fee_tolerance {
            0.7
        } else {
            continue;
        };
        let name_score = name_sim(&row.counterparty, &item.row.counterparty);
        if name_score < name_threshold {
            continue;
        }
        let date_score = if window <= 0 {
            1.0
        } else {
            (1.0 - days as f64 / window as f64).max(0.0)
        };
        let score = round3(0.55 * amount_score + 0.30 * date_score + 0.15 * name_score);
        options.push(LedgerCandidate {
            index,
            days,
            amount_diff: diff,
            name_score: round3(name_score),
            score,
        });
    }
    options.sort_by(|left, right| {
        right
            .score
            .total_cmp(&left.score)
            .then_with(|| left.days.cmp(&right.days))
            .then_with(|| left.amount_diff.abs().total_cmp(&right.amount_diff.abs()))
    });
    options
}

fn try_subset(
    row: &BankRow,
    ledger: &[LedgerEntry],
    used: &[bool],
    window: i64,
    tolerance: f64,
    name_threshold: f64,
) -> Option<[usize; 2]> {
    let mut pool: Vec<usize> = Vec::new();
    for (index, item) in ledger.iter().enumerate() {
        if used[index] || item.row.direction != row.direction {
            continue;
        }
        if (item.row.date - row.date).num_days().abs() > window {
            continue;
        }
        if name_sim(&row.counterparty, &item.row.counterparty) < name_threshold {
            continue;
        }
        pool.push(index);
        if pool.len() == 40 {
            break;
        }
    }
    for left in 0..pool.len() {
        for right in (left + 1)..pool.len() {
            let total = ledger[pool[left]].row.amount + ledger[pool[right]].row.amount;
            if (total - row.amount).abs() <= tolerance {
                return Some([pool[left], pool[right]]);
            }
        }
    }
    None
}

fn matched_entry(
    row: &BankEntry,
    items: &[&LedgerEntry],
    kind: &str,
    score: Option<f64>,
) -> MatchEntry {
    let first = items[0];
    let ledger_sum: f64 = items.iter().map(|item| item.row.amount).sum();
    MatchEntry {
        bank_id: row.id.clone(),
        bank_date: format_date(row.row.date),
        direction: row.row.direction.as_str().to_string(),
        amount: row.row.amount,
        counterparty: row.row.counterparty.clone(),
        ledger_ids: items
            .iter()
            .map(|item| item.id.as_str())
            .collect::<Vec<_>>()
            .join("+"),
        ledger_date: format_date(first.row.date),
        voucher: first.row.voucher.clone(),
        ledger_amount: round2(ledger_sum),
        amount_diff: round2(row.row.amount - ledger_sum),
        days: (first.row.date - row.row.date).num_days().abs(),
        score,
        kind: kind.to_string(),
    }
}

fn unmatched_bank_entry(row: &BankEntry, reason: &str) -> UnmatchedBankEntry {
    UnmatchedBankEntry {
        bank_id: row.id.clone(),
        date: format_date(row.row.date),
        direction: row.row.direction.as_str().to_string(),
        amount: row.row.amount,
        counterparty: row.row.counterparty.clone(),
        summary: row.row.summary.clone(),
        reason: reason.to_string(),
    }
}

/// 核心计算：期间过滤、余额校验、大额筛选、1:1 → 尾差 → 1:2 → 候选 → 未匹配。
pub fn compute(
    bank_rows: &[BankRow],
    ledger_rows: &[LedgerRow],
    params: &Value,
) -> Result<ComputeResult, RunError> {
    let empty = Map::new();
    let params_map = params.as_object().unwrap_or(&empty);
    let threshold = number_param(params_map, "large_threshold", 0.0)?;
    let window = integer_param(params_map, "date_window_days", 10)?;
    let tolerance = number_param(params_map, "amount_tolerance", 0.01)?;
    let fee_tolerance = number_param(params_map, "fee_tolerance", 1.0)?;
    let name_threshold = number_param(params_map, "name_threshold", 0.45)?;
    let auto_threshold = number_param(params_map, "auto_match_threshold", 0.75)?;
    let period_start = parse_period_date(params_map.get("period_start"));
    let period_end = parse_period_date(params_map.get("period_end"));

    let in_period = |date: NaiveDate| -> bool {
        period_start.map_or(true, |start| date >= start)
            && period_end.map_or(true, |end| date <= end)
    };

    // 编号按原始行序号生成，期间过滤不重排编号（与原实现一致）。
    let bank: Vec<BankEntry> = bank_rows
        .iter()
        .enumerate()
        .filter(|(_, row)| in_period(row.date))
        .map(|(index, row)| BankEntry {
            id: format!("B{:04}", index + 1),
            row: row.clone(),
        })
        .collect();
    let ledger: Vec<LedgerEntry> = ledger_rows
        .iter()
        .enumerate()
        .filter(|(_, row)| in_period(row.date))
        .map(|(index, row)| LedgerEntry {
            id: format!("L{:04}", index + 1),
            row: row.clone(),
        })
        .collect();

    let (completeness_breaks, completeness_checked) = check_completeness(&bank, tolerance);

    let mut large: Vec<&BankEntry> = if threshold > 0.0 {
        bank.iter()
            .filter(|entry| entry.row.amount >= threshold)
            .collect()
    } else {
        bank.iter().collect()
    };
    large.sort_by(|left, right| {
        right
            .row
            .amount
            .total_cmp(&left.row.amount)
            .then_with(|| left.row.date.cmp(&right.row.date))
    });

    let mut used = vec![false; ledger.len()];
    let mut matches: Vec<MatchEntry> = Vec::new();
    let mut candidates: Vec<CandidateEntry> = Vec::new();
    let mut unmatched_bank: Vec<UnmatchedBankEntry> = Vec::new();

    for entry in &large {
        let options = ledger_candidates(
            &entry.row,
            &ledger,
            &used,
            window,
            tolerance,
            fee_tolerance,
            name_threshold,
        );
        if let Some(best) = options.first() {
            let ambiguous = options.len() > 1 && (options[1].score - best.score).abs() < 0.03;
            if best.score >= auto_threshold && !ambiguous {
                used[best.index] = true;
                let kind = if best.amount_diff.abs() <= tolerance {
                    "1:1"
                } else {
                    "fee"
                };
                matches.push(matched_entry(
                    entry,
                    &[&ledger[best.index]],
                    kind,
                    Some(best.score),
                ));
                continue;
            }
            candidates.push(CandidateEntry {
                bank_id: entry.id.clone(),
                ledger_id: ledger[best.index].id.clone(),
                score: best.score,
                amount_diff: best.amount_diff,
                days: best.days,
                name_score: best.name_score,
                reason: if ambiguous { "多候选" } else { "低于自动阈值" }.to_string(),
            });
            unmatched_bank.push(unmatched_bank_entry(
                entry,
                if ambiguous {
                    "多候选未自动确认"
                } else {
                    "候选未达自动阈值"
                },
            ));
            continue;
        }

        if let Some(subset) = try_subset(
            &entry.row,
            &ledger,
            &used,
            window,
            tolerance,
            name_threshold,
        ) {
            for index in subset {
                used[index] = true;
            }
            let items: Vec<&LedgerEntry> = subset.iter().map(|index| &ledger[*index]).collect();
            matches.push(matched_entry(entry, &items, "1:2", Some(0.80)));
            continue;
        }

        let same_direction = ledger
            .iter()
            .any(|item| item.row.direction == entry.row.direction);
        let same_window = ledger.iter().any(|item| {
            item.row.direction == entry.row.direction
                && (item.row.date - entry.row.date).num_days().abs() <= window
        });
        let same_name = ledger.iter().any(|item| {
            item.row.direction == entry.row.direction
                && (item.row.date - entry.row.date).num_days().abs() <= window
                && name_sim(&entry.row.counterparty, &item.row.counterparty) >= name_threshold
        });
        let reason = if !same_direction {
            "无同方向明细"
        } else if !same_window {
            "无同窗口明细"
        } else if !same_name {
            "无同对手方明细"
        } else {
            "金额不匹配/无 1:2 组合"
        };
        unmatched_bank.push(unmatched_bank_entry(entry, reason));
    }

    let unmatched_ledger: Vec<UnmatchedLedgerEntry> = ledger
        .iter()
        .enumerate()
        .filter(|(index, _)| !used[*index])
        .map(|(_, item)| UnmatchedLedgerEntry {
            ledger_id: item.id.clone(),
            date: format_date(item.row.date),
            direction: item.row.direction.as_str().to_string(),
            amount: item.row.amount,
            counterparty: item.row.counterparty.clone(),
            voucher: item.row.voucher.clone(),
            summary: item.row.summary.clone(),
        })
        .collect();

    let large_count = large.len();
    let matched_count = matches.len();
    let status = if completeness_breaks.is_empty() {
        "success"
    } else {
        "partial"
    };
    let match_rate = if large_count > 0 {
        json!(round4(matched_count as f64 / large_count as f64))
    } else {
        json!(0)
    };
    let summary = Summary {
        bank_rows: bank.len(),
        ledger_rows: ledger.len(),
        large_rows: large_count,
        matched: matched_count,
        unmatched_bank: unmatched_bank.len(),
        unmatched_ledger: unmatched_ledger.len(),
        match_rate,
        completeness_checked,
        completeness_breaks: completeness_breaks.len(),
        threshold,
        date_window_days: window,
        amount_tolerance: tolerance,
        fee_tolerance,
    };

    Ok(ComputeResult {
        status: status.to_string(),
        summary,
        matches,
        candidates,
        unmatched_bank,
        unmatched_ledger,
        completeness_breaks,
    })
}

fn python_scalar_str(value: &Value) -> String {
    match value {
        Value::Null => String::new(),
        Value::Bool(flag) => if *flag { "True" } else { "False" }.to_string(),
        Value::Number(number) => number.to_string(),
        Value::String(text) => text.clone(),
        other => other.to_string(),
    }
}

fn normalize_display_path(path: &std::path::Path) -> String {
    use std::path::Component;
    let mut cleaned = std::path::PathBuf::new();
    for component in path.components() {
        match component {
            Component::CurDir => {}
            other => cleaned.push(other.as_os_str()),
        }
    }
    if cleaned.as_os_str().is_empty() {
        path.to_string_lossy().to_string()
    } else {
        cleaned.to_string_lossy().to_string()
    }
}

/// 执行一个 job：读取两份输入、计算、写出 result.xlsx 与 result.json。
pub fn run_job(job: &Value) -> Result<Value, RunError> {
    let job_object = job
        .as_object()
        .ok_or_else(|| RunError::Value("job 需要对象".to_string()))?;
    let params: Map<String, Value> = match job_object.get("params") {
        None | Some(Value::Null) => Map::new(),
        Some(Value::Object(map)) => map.clone(),
        Some(_) => return Err(RunError::Value("job.params 需要对象".to_string())),
    };
    let inputs: Vec<Value> = match job_object.get("inputs") {
        None | Some(Value::Null) => Vec::new(),
        Some(Value::Array(items)) => items.clone(),
        Some(_) => return Err(RunError::Value("job.inputs 需要数组".to_string())),
    };
    let bank_input = inputs
        .iter()
        .find(|item| item.get("kind").and_then(Value::as_str) == Some("bank_statement"));
    let ledger_input = inputs
        .iter()
        .find(|item| item.get("kind").and_then(Value::as_str) == Some("ledger"));
    let (Some(bank_input), Some(ledger_input)) = (bank_input, ledger_input) else {
        return Err(RunError::Value(
            "job.inputs 需要 bank_statement 与 ledger 两个输入".to_string(),
        ));
    };
    let bank_path = bank_input
        .get("path")
        .and_then(Value::as_str)
        .ok_or_else(|| RunError::Value("bank_statement 输入缺少 path".to_string()))?;
    let ledger_path = ledger_input
        .get("path")
        .and_then(Value::as_str)
        .ok_or_else(|| RunError::Value("ledger 输入缺少 path".to_string()))?;

    let sheet_bank = params.get("sheet_bank").and_then(Value::as_str);
    let sheet_ledger = params.get("sheet_ledger").and_then(Value::as_str);
    let columns_bank = params.get("columns_bank").and_then(Value::as_object);
    let columns_ledger = params.get("columns_ledger").and_then(Value::as_object);

    let bank_rows = read_bank(
        std::path::Path::new(bank_path),
        sheet_bank,
        columns_bank,
    )?;
    let ledger_rows = read_ledger(
        std::path::Path::new(ledger_path),
        sheet_ledger,
        columns_ledger,
    )?;

    let params_value = Value::Object(params.clone());
    let result = compute(&bank_rows, &ledger_rows, &params_value)?;
    let summary = serde_json::to_value(&result.summary)
        .map_err(|error| RunError::Internal(error.to_string()))?;
    let matches = serde_json::to_value(&result.matches)
        .map_err(|error| RunError::Internal(error.to_string()))?;
    let candidates = serde_json::to_value(&result.candidates)
        .map_err(|error| RunError::Internal(error.to_string()))?;
    let unmatched_bank = serde_json::to_value(&result.unmatched_bank)
        .map_err(|error| RunError::Internal(error.to_string()))?;
    let unmatched_ledger = serde_json::to_value(&result.unmatched_ledger)
        .map_err(|error| RunError::Internal(error.to_string()))?;
    let completeness_breaks = serde_json::to_value(&result.completeness_breaks)
        .map_err(|error| RunError::Internal(error.to_string()))?;

    let mut payload = Map::new();
    payload.insert(
        "job_id".to_string(),
        job_object
            .get("job_id")
            .cloned()
            .unwrap_or_else(|| json!("")),
    );
    payload.insert("tool".to_string(), json!(TOOL_ID));
    payload.insert("tool_version".to_string(), json!(VERSION));
    payload.insert(
        "generated_at".to_string(),
        json!(chrono::Local::now().to_rfc3339_opts(chrono::SecondsFormat::Secs, false)),
    );
    payload.insert("status".to_string(), json!(result.status));
    payload.insert("inputs".to_string(), Value::Array(inputs));
    payload.insert("params".to_string(), params_value);
    payload.insert("summary".to_string(), summary.clone());
    payload.insert("matches".to_string(), matches);
    payload.insert("candidates".to_string(), candidates);
    payload.insert("unmatched_bank".to_string(), unmatched_bank);
    payload.insert("unmatched_ledger".to_string(), unmatched_ledger);
    payload.insert("completeness_breaks".to_string(), completeness_breaks);
    payload.insert("outputs".to_string(), json!([]));

    let out_dir = match job_object.get("out_dir") {
        None | Some(Value::Null) => ".".to_string(),
        Some(Value::String(text)) if text.is_empty() => ".".to_string(),
        Some(Value::String(text)) => text.clone(),
        Some(Value::Bool(flag)) => {
            if *flag {
                "True".to_string()
            } else {
                ".".to_string()
            }
        }
        Some(Value::Number(number)) if number.as_f64() == Some(0.0) => ".".to_string(),
        Some(other) => python_scalar_str(other),
    };
    let out_path = std::path::Path::new(&out_dir);
    let mut payload = Value::Object(payload);
    write_result(out_path, &mut payload)?;
    let outputs = payload
        .get("outputs")
        .cloned()
        .unwrap_or_else(|| json!([]));
    let result_path = normalize_display_path(&out_path.join("result.json"));

    Ok(json!({
        "status": result.status,
        "summary": summary,
        "result_path": result_path,
        "outputs": outputs,
    }))
}

/// describe：工具元数据、输入类型、参数说明与输出。
pub fn describe() -> Value {
    let params = json!([
        {"name": "large_threshold", "label": "大额标准", "desc": "单笔金额 >= 该值；0=全部", "type": "number", "required": false},
        {"name": "date_window_days", "label": "日期窗口（天）", "desc": "前推/后推天数，默认 10", "type": "integer", "required": false},
        {"name": "amount_tolerance", "label": "金额容差", "desc": "默认 0.01", "type": "number", "required": false},
        {"name": "fee_tolerance", "label": "手续费/尾差容差", "desc": "默认 1.00；仅作匹配候选，不自动改账", "type": "number", "required": false},
        {"name": "name_threshold", "label": "名称相似度阈值", "desc": "默认 0.45", "type": "number", "required": false},
        {"name": "auto_match_threshold", "label": "自动匹配阈值", "desc": "默认 0.75；低于此值只作候选", "type": "number", "required": false},
        {"name": "period_start", "label": "期间开始", "desc": "YYYY-MM-DD；可选", "type": "date", "required": false},
        {"name": "period_end", "label": "期间结束", "desc": "YYYY-MM-DD；可选", "type": "date", "required": false},
        {"name": "sheet_bank", "label": "流水工作表", "desc": "Excel sheet 名；缺省第一个", "type": "string", "required": false},
        {"name": "sheet_ledger", "label": "明细账工作表", "desc": "Excel sheet 名；缺省第一个", "type": "string", "required": false},
        {"name": "columns_bank", "label": "流水列映射", "desc": "可选：{标准字段: 实际列名}", "type": "object", "required": false},
        {"name": "columns_ledger", "label": "明细账列映射", "desc": "可选：{标准字段: 实际列名}", "type": "object", "required": false}
    ]);
    json!({
        "id": TOOL_ID,
        "name": TOOL_NAME,
        "version": VERSION,
        "input_kinds": ["bank_statement", "ledger"],
        "params": params,
        "outputs": ["result.xlsx", "result.json"],
        "network": "none",
    })
}

/// selfcheck：校验 xlsx 读写链路，并运行一个内置的匹配样例。
pub fn selfcheck() -> Value {
    let mut checks: Vec<Value> = Vec::new();
    match xlsx_roundtrip() {
        Ok(()) => checks.push(json!({"name": "xlsx", "ok": true})),
        Err(error) => checks.push(json!({"name": "xlsx", "ok": false, "error": error})),
    }

    let date = |day: u32| -> NaiveDate {
        NaiveDate::from_ymd_opt(2025, 1, day).expect("固定样例日期合法")
    };
    let bank = vec![
        BankRow {
            date: date(1),
            direction: Direction::In,
            amount: 100.0,
            counterparty: "甲公司".to_string(),
            summary: String::new(),
            balance: Some(100.0),
            serial: String::new(),
            currency: "CNY".to_string(),
        },
        BankRow {
            date: date(2),
            direction: Direction::In,
            amount: 200.0,
            counterparty: "甲公司".to_string(),
            summary: String::new(),
            balance: Some(300.0),
            serial: String::new(),
            currency: "CNY".to_string(),
        },
    ];
    let ledger = vec![
        LedgerRow {
            date: date(1),
            direction: Direction::In,
            amount: 100.0,
            voucher: "记-1".to_string(),
            counterparty: "甲公司".to_string(),
            summary: String::new(),
            currency: "CNY".to_string(),
        },
        LedgerRow {
            date: date(2),
            direction: Direction::In,
            amount: 200.0,
            voucher: "记-2".to_string(),
            counterparty: "甲公司".to_string(),
            summary: String::new(),
            currency: "CNY".to_string(),
        },
    ];
    let params = json!({"large_threshold": 0, "date_window_days": 10});
    match compute(&bank, &ledger, &params) {
        Ok(result) => {
            let ok = result.summary.matched == 2 && result.summary.completeness_breaks == 0;
            checks.push(json!({
                "name": "bank_match_sample",
                "ok": ok,
                "summary": serde_json::to_value(&result.summary).unwrap_or(Value::Null),
            }));
        }
        Err(error) => checks.push(
            json!({"name": "bank_match_sample", "ok": false, "error": error.message()}),
        ),
    }
    let ok = checks
        .iter()
        .all(|check| check.get("ok").and_then(Value::as_bool) == Some(true));
    json!({"ok": ok, "checks": checks})
}

#[cfg(test)]
mod tests {
    use super::*;
    use serde_json::json;

    fn bank_row(date: (i32, u32, u32), direction: Direction, amount: f64, balance: f64, name: &str) -> BankRow {
        BankRow {
            date: NaiveDate::from_ymd_opt(date.0, date.1, date.2).unwrap(),
            direction,
            amount,
            balance: Some(balance),
            counterparty: name.to_string(),
            summary: String::new(),
            serial: String::new(),
            currency: "CNY".to_string(),
        }
    }

    fn ledger_row(date: (i32, u32, u32), direction: Direction, amount: f64, name: &str, voucher: &str) -> LedgerRow {
        LedgerRow {
            date: NaiveDate::from_ymd_opt(date.0, date.1, date.2).unwrap(),
            direction,
            amount,
            counterparty: name.to_string(),
            voucher: voucher.to_string(),
            summary: String::new(),
            currency: "CNY".to_string(),
        }
    }

    fn params(value: Value) -> Value {
        value
    }

    #[test]
    fn match_split_and_completeness() {
        let bank = vec![
            bank_row((2025, 1, 5), Direction::In, 1_000_000.0, 1_000_000.0, "甲公司"),
            bank_row((2025, 1, 10), Direction::In, 500_000.0, 1_500_000.0, "乙公司"),
            bank_row((2025, 1, 15), Direction::Out, 300_000.0, 1_200_000.0, "丙公司"),
            bank_row((2025, 1, 20), Direction::In, 200_000.0, 1_400_000.0, "丁公司"),
        ];
        let ledger = vec![
            ledger_row((2025, 1, 6), Direction::In, 1_000_000.0, "甲公司", "记-1"),
            ledger_row((2025, 1, 11), Direction::In, 250_000.0, "乙公司", "记-2"),
            ledger_row((2025, 1, 12), Direction::In, 250_000.0, "乙公司", "记-3"),
            ledger_row((2025, 1, 16), Direction::Out, 300_000.0, "丙公司", "记-4"),
            ledger_row((2025, 1, 2), Direction::Out, 100_000.0, "无流水公司", "记-5"),
        ];
        let result = compute(
            &bank,
            &ledger,
            &params(json!({
                "large_threshold": 100_000,
                "date_window_days": 10,
                "name_threshold": 0.45,
                "auto_match_threshold": 0.75,
            })),
        )
        .unwrap();
        let summary = &result.summary;
        assert_eq!(summary.large_rows, 4);
        assert_eq!(summary.matched, 3);
        assert_eq!(summary.unmatched_bank, 1);
        assert_eq!(summary.unmatched_ledger, 1);
        assert_eq!(summary.completeness_checked, 3);
        assert_eq!(summary.completeness_breaks, 0);
        assert_eq!(result.status, "success");
        let mut types: Vec<String> = result.matches.iter().map(|item| item.kind.clone()).collect();
        types.sort();
        assert_eq!(types, vec!["1:1", "1:1", "1:2"]);
        assert_eq!(result.unmatched_bank[0].bank_id, "B0004");
    }

    #[test]
    fn balance_break_is_partial() {
        let bank = vec![
            bank_row((2025, 1, 1), Direction::In, 100.0, 100.0, "甲公司"),
            bank_row((2025, 1, 2), Direction::In, 100.0, 250.0, "甲公司"),
        ];
        let result = compute(&bank, &[], &params(json!({"large_threshold": 0}))).unwrap();
        assert_eq!(result.summary.completeness_breaks, 1);
        assert_eq!(result.status, "partial");
        assert_eq!(result.completeness_breaks[0].expected, 200.0);
    }

    #[test]
    fn candidate_not_auto_confirmed_on_different_name() {
        let bank = vec![bank_row((2025, 1, 1), Direction::In, 100.0, 100.0, "甲公司")];
        let ledger = vec![ledger_row((2025, 1, 1), Direction::In, 100.0, "完全不同的公司", "记-1")];
        let result = compute(
            &bank,
            &ledger,
            &params(json!({"large_threshold": 0, "name_threshold": 0.45})),
        )
        .unwrap();
        assert_eq!(result.summary.matched, 0);
        assert_eq!(result.summary.unmatched_bank, 1);
        assert!(!result.unmatched_bank[0].reason.is_empty());
    }

    #[test]
    fn name_similarity_matches_python_difflib() {
        // 以下期望值来自原 Python 实现 _name_sim / difflib.SequenceMatcher。
        assert_eq!(normalize_name("  甲 公 司 "), "甲");
        assert_eq!(normalize_name("甲股份有限公司"), "甲");
        assert_eq!(normalize_name("甲集团有限公司"), "甲集团");
        assert_eq!(normalize_name("集团"), "");
        assert_eq!(name_sim("甲公司", "甲公司"), 1.0);
        assert_eq!(name_sim("", ""), 0.5);
        assert_eq!(name_sim("甲公司", ""), 0.4);
        assert_eq!(name_sim("完全不同的公司", "甲公司"), 0.0);
        assert!((name_sim("上海甲乙贸易有限公司", "甲乙贸易") - 0.8).abs() < 1e-12);
        assert!((name_sim("ACME Corporation", "ACME Corp") - 0.6956521739130435).abs() < 1e-12);
        assert!((name_sim("甲乙丙丁", "甲丙丁") - 0.8571428571428571).abs() < 1e-12);
        assert_eq!(name_sim("某公司(北京)", "某公司（北京）"), 1.0);
        assert_eq!(name_sim("集团", "集团"), 0.5);
        assert!((name_sim("某某", "某某某") - 0.8).abs() < 1e-12);
        let long_a = format!("{}{}", "甲".repeat(150), "乙".repeat(60));
        let long_b = format!("{}{}{}", "甲".repeat(100), "丙".repeat(20), "乙".repeat(60));
        assert!((name_sim(&long_a, &long_b) - 0.8205128205128205).abs() < 1e-12);
        // b 长度 >= 200 触发 difflib autojunk，popular 字符仍可经扩展纳入匹配。
        let auto_a = format!("{}{}", "甲".repeat(250), "乙".repeat(80));
        let auto_b = format!("{}{}{}", "甲".repeat(150), "丙".repeat(30), "乙".repeat(80));
        assert!((name_sim(&auto_a, &auto_b) - 0.5084745762711864).abs() < 1e-12);
        let auto_c = "ab".repeat(120);
        let auto_d = format!("{}{}", "ab".repeat(80), "cd".repeat(40));
        assert!((name_sim(&auto_c, &auto_d) - 0.6666666666666666).abs() < 1e-12);
        assert_eq!(name_sim(&"甲".repeat(220), &format!("{}{}", "甲".repeat(110), "乙".repeat(110))), 0.5);
    }

    #[test]
    fn rounding_matches_python_round() {
        // 期望值来自 Python round(x, n)；采用银行家舍入。
        assert_eq!(round2(2.675), 2.67);
        assert_eq!(round2(1.005), 1.0);
        assert_eq!(round2(0.125), 0.12);
        assert_eq!(round2(0.135), 0.14);
        assert_eq!(round2(-2.675), -2.67);
        assert_eq!(round2(1234.564999), 1234.56);
        assert_eq!(round2(1.2345), 1.23);
        assert_eq!(round2(0.005), 0.01);
        assert_eq!(round3(0.7272727), 0.727);
        assert_eq!(round3(0.5555), 0.555);
        assert_eq!(round3(0.1235), 0.123);
        assert_eq!(round3(2.0005), 2.001);
        assert_eq!(round4(0.7272727), 0.7273);
        assert_eq!(round4(0.33333), 0.3333);
        assert_eq!(round4(0.66665), 0.6666);
    }

    #[test]
    fn selfcheck_passes() {
        let result = selfcheck();
        assert_eq!(result["ok"], json!(true));
        let checks = result["checks"].as_array().unwrap();
        assert!(checks.iter().any(|item| item["name"] == "xlsx" && item["ok"] == json!(true)));
        assert!(checks.iter().any(|item| item["name"] == "bank_match_sample" && item["ok"] == json!(true)));
    }

    #[test]
    fn describe_contract_fields() {
        let value = describe();
        assert_eq!(value["id"], json!("bank-recon"));
        assert_eq!(value["version"], json!(VERSION));
        assert_eq!(value["input_kinds"], json!(["bank_statement", "ledger"]));
        assert_eq!(value["outputs"], json!(["result.xlsx", "result.json"]));
        assert_eq!(value["params"].as_array().unwrap().len(), 12);
    }
}
