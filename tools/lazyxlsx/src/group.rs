//! 分组透视（T3.1）：按列 group by + count/sum/min/max。
//!
//! 结果作为「临时只读表」追加为一张工作表（不写回文件），因此渲染、移动、
//! 搜索、导出（`Ctrl+E` / `:export`）等能力全部复用。

use crate::model::{CellAddress, SheetModel};
use std::collections::BTreeMap;

/// 聚合方式。
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum AggKind {
    Count,
    Sum,
    Min,
    Max,
}

impl AggKind {
    pub fn label(self) -> &'static str {
        match self {
            AggKind::Count => "count",
            AggKind::Sum => "sum",
            AggKind::Min => "min",
            AggKind::Max => "max",
        }
    }

    /// 从命令参数解析（count/sum/min/max，不区分大小写）。
    pub fn parse(token: &str) -> Option<Self> {
        match token.to_ascii_lowercase().as_str() {
            "count" | "cnt" => Some(AggKind::Count),
            "sum" | "total" => Some(AggKind::Sum),
            "min" => Some(AggKind::Min),
            "max" => Some(AggKind::Max),
            _ => None,
        }
    }

    /// 是否需要值列（count 不需要）。
    pub fn needs_value_column(self) -> bool {
        self != AggKind::Count
    }
}

/// 分组结果。
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct GroupResult {
    /// 每组的 (键, 聚合值)
    pub rows: Vec<(String, String)>,
    /// 被跳过的非数值单元格数（sum/min/max）
    pub skipped_non_numeric: usize,
    /// 触达分组上限（结果被截断）
    pub truncated: bool,
    pub key_col: usize,
    pub agg: AggKind,
    pub value_col: Option<usize>,
}

/// 每组上限，避免异常数据把内存打爆。
pub const MAX_GROUPS: usize = 5000;
const EMPTY_KEY: &str = "(空)";

/// 按 `key_col` 分组并聚合（只统计已加载的行）。
pub fn group_by(
    sheet: &SheetModel,
    key_col: usize,
    agg: AggKind,
    value_col: Option<usize>,
) -> GroupResult {
    let rows = sheet.loaded_rows();
    let mut buckets: BTreeMap<String, (usize, usize, f64, f64, f64)> = BTreeMap::new();
    // (行数, 数值个数, sum, min, max)
    let mut skipped_non_numeric = 0usize;
    let mut truncated = false;

    for row in 0..rows {
        let key_raw = sheet.get(CellAddress { row, col: key_col }).unwrap_or("");
        let key = if key_raw.trim().is_empty() {
            String::from(EMPTY_KEY)
        } else {
            key_raw.trim().to_string()
        };
        let entry = buckets
            .entry(key)
            .or_insert((0, 0, 0.0, f64::NAN, f64::NAN));
        entry.0 += 1;
        if let Some(value_col) = value_col {
            let raw = sheet
                .get(CellAddress {
                    row,
                    col: value_col,
                })
                .unwrap_or("");
            match parse_number(raw) {
                Some(value) => {
                    entry.1 += 1;
                    entry.2 += value;
                    entry.3 = if entry.3.is_nan() {
                        value
                    } else {
                        entry.3.min(value)
                    };
                    entry.4 = if entry.4.is_nan() {
                        value
                    } else {
                        entry.4.max(value)
                    };
                }
                None => {
                    if !raw.trim().is_empty() {
                        skipped_non_numeric += 1;
                    }
                }
            }
        }
        if buckets.len() > MAX_GROUPS {
            truncated = true;
            break;
        }
    }

    let out = buckets
        .into_iter()
        .map(|(key, (count, numeric_count, sum, min, max))| {
            // 该组没有任何数值时，sum/min/max 一律留空，避免把「无数据」显示成 0
            let value = match agg {
                AggKind::Count => count.to_string(),
                AggKind::Sum => {
                    if numeric_count == 0 {
                        String::new()
                    } else {
                        format_number(sum)
                    }
                }
                AggKind::Min => {
                    if min.is_nan() {
                        String::new()
                    } else {
                        format_number(min)
                    }
                }
                AggKind::Max => {
                    if max.is_nan() {
                        String::new()
                    } else {
                        format_number(max)
                    }
                }
            };
            (key, value)
        })
        .collect::<Vec<_>>();

    GroupResult {
        rows: out,
        skipped_non_numeric,
        truncated,
        key_col,
        agg,
        value_col,
    }
}

/// 解析数值：允许前后空白；整数/小数都走 f64。
fn parse_number(raw: &str) -> Option<f64> {
    let trimmed = raw.trim();
    if trimmed.is_empty() {
        return None;
    }
    trimmed.parse::<f64>().ok()
}

/// 数值展示：整数不带小数点，其余保留原精度。
fn format_number(value: f64) -> String {
    if value.fract() == 0.0 && value.abs() < 1e15 {
        format!("{}", value as i64)
    } else {
        format!("{value}")
    }
}

/// 把分组结果做成一张临时工作表（键 + 聚合值两列）。
pub fn result_sheet(result: &GroupResult, key_label: &str) -> SheetModel {
    let header_key = format!(
        "{} ({})",
        key_col_label(key_label),
        column_letter(result.key_col)
    );
    let cells = std::iter::once(vec![header_key, result.agg.label().to_string()])
        .chain(
            result
                .rows
                .iter()
                .map(|(key, value)| vec![key.clone(), value.clone()]),
        )
        .collect::<Vec<_>>();
    SheetModel {
        name: format!(
            "分组:{key_label}·{}",
            match result.value_col {
                Some(col) => format!("{}/{}", result.agg.label(), column_letter(col)),
                None => result.agg.label().to_string(),
            }
        ),
        rows: cells.len(),
        cols: 2,
        cells,
        active_cell: None,
        top_left_cell: None,
    }
}

/// 列号 -> 字母（A=0）。
pub fn column_letter(col: usize) -> String {
    let mut index = col + 1;
    let mut out = String::new();
    while index > 0 {
        let rem = (index - 1) % 26;
        out.insert(0, (b'A' + rem as u8) as char);
        index = (index - 1) / 26;
    }
    out
}

fn key_col_label(label: &str) -> String {
    let cleaned = label.trim();
    if cleaned.is_empty() {
        String::from("键")
    } else {
        String::from(cleaned)
    }
}
