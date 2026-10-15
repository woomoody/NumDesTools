//! 表头行/表区域自动检测（T2.8）。
//!
//! 面向本项目表结构约定：表头块表现为若干行「表头行」——
//! - 首列常为 `#`（表名行 / 字段标记），而数据行首列为空；
//! - 其中必有一行是类型行（int/string/...）；
//! - 表头行基本不含纯数字值。
//!
//! 检测策略：从第 0 行开始逐行打分，取连续的「表头行」前缀；若整个前缀里
//! 没有任何强信号（首列 `#` 或类型行），则判定为「无表头」，避免把纯文本数据表误判。

use crate::model::SheetModel;

/// 最多向前检查多少行。
pub const MAX_HEADER_ROWS: usize = 8;
/// 单行被判为表头行的最低得分。
/// 取 0.4：纯文本行得分约 0.4，但「无强信号（首列 `#` 或类型行）」时整体仍判为无表头，
/// 因此不会把普通文本数据表误判成表头。
pub const HEADER_SCORE_THRESHOLD: f32 = 0.4;

const TYPE_TOKENS: &[&str] = &[
    "int", "int8", "int16", "int32", "int64", "uint", "uint32", "uint64", "float", "double",
    "number", "num", "string", "str", "bool", "boolean", "byte", "short", "long", "list", "array",
    "vec", "vector", "map", "dict", "object", "json", "table", "date", "time", "datetime",
];

/// 表头检测结果。
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct HeaderDetection {
    /// 检测到的表头行数（0 = 未检测到）。
    pub rows: usize,
    /// 置信度 0..1（表头行平均得分；无数据行跟随则减半）。
    pub confidence: f32,
}

impl HeaderDetection {
    /// 人类可读的摘要（状态栏/CLI 用）。
    pub fn describe(&self) -> String {
        if self.rows == 0 {
            format!("未检测到表头行（置信度 {:.2}）", self.confidence)
        } else {
            format!(
                "检测到 {} 行表头（置信度 {:.2}）",
                self.rows, self.confidence
            )
        }
    }
}

fn is_hash(value: &str) -> bool {
    let trimmed = value.trim();
    trimmed == "#" || trimmed == "＃"
}

fn is_type_token(value: &str) -> bool {
    let trimmed = value.trim();
    TYPE_TOKENS
        .iter()
        .any(|token| trimmed.eq_ignore_ascii_case(token))
}

/// 单行「像表头」的得分（0..1）。
pub fn row_score(cells: &[String]) -> f32 {
    let total = cells.len();
    if total == 0 {
        return 0.0;
    }
    let non_empty: Vec<&str> = cells
        .iter()
        .map(|cell| cell.trim())
        .filter(|cell| !cell.is_empty())
        .collect();
    if non_empty.is_empty() {
        return 0.0;
    }
    let fill = non_empty.len() as f32 / total as f32;

    // 数据行信号：首列为空但有其他内容 -> 明确不是表头
    if cells
        .first()
        .map(|cell| cell.trim().is_empty())
        .unwrap_or(true)
    {
        return (fill * 0.2).min(0.2) - 0.5;
    }

    let mut score = 0.0f32;
    if cells.first().map(|cell| is_hash(cell)).unwrap_or(false) {
        score += 0.45;
    }
    let numeric = non_empty
        .iter()
        .filter(|value| value.parse::<f64>().is_ok())
        .count() as f32
        / non_empty.len() as f32;
    // 数据行信号：过半是数字 -> 明确不是表头（真机上见过「每个数据行首列也是 #」的表）
    if numeric > 0.5 {
        return (fill * 0.2).min(0.2);
    }
    score += (1.0 - numeric) * 0.2;
    score += fill * 0.2;
    let type_ratio = non_empty
        .iter()
        .filter(|value| is_type_token(value))
        .count() as f32
        / non_empty.len() as f32;
    if type_ratio >= 0.5 {
        score += 0.35;
    }
    score.clamp(0.0, 1.0)
}

/// 该行是否「明显是数据行」：至少 2 个数字单元格，且数字占比不低于 1/3。
/// （真机样例：`+ / 7641019594 / 图9地标-B14 ...` 这类行只有部分列是数字）
fn is_numeric_row(cells: &[String]) -> bool {
    let non_empty: Vec<&str> = cells
        .iter()
        .map(|cell| cell.trim())
        .filter(|cell| !cell.is_empty())
        .collect();
    if non_empty.len() < 2 {
        return false;
    }
    let numeric = non_empty
        .iter()
        .filter(|value| value.parse::<f64>().is_ok())
        .count();
    numeric >= 2 && numeric * 3 >= non_empty.len()
}

/// 检测表头行数（只扫描已加载的行）。
pub fn detect_header(sheet: &SheetModel) -> HeaderDetection {
    let mut rows = 0usize;
    let mut scores: Vec<f32> = Vec::new();
    let mut strong = false;

    for row_index in 0..sheet.rows.min(MAX_HEADER_ROWS) {
        let Some(cells) = sheet.cells.get(row_index) else {
            break;
        };
        let score = row_score(cells);
        if score < HEADER_SCORE_THRESHOLD {
            break;
        }
        if cells.first().map(|cell| is_hash(cell)).unwrap_or(false)
            || cells
                .iter()
                .filter(|cell| !cell.trim().is_empty())
                .filter(|cell| is_type_token(cell))
                .count()
                * 2
                >= cells.iter().filter(|cell| !cell.trim().is_empty()).count()
        {
            strong = true;
        }
        rows += 1;
        scores.push(score);
    }

    // 表头块之后紧跟着「明显是数据行」的行，也算强信号
    // （覆盖「中文列名 + 数据行」这类没有 # 也没有类型行的表）
    if !strong && rows > 0 {
        if let Some(next) = sheet.cells.get(rows) {
            if is_numeric_row(next) {
                strong = true;
            }
        }
    }

    let mean = if scores.is_empty() {
        0.0
    } else {
        scores.iter().sum::<f32>() / scores.len() as f32
    };

    if !strong {
        // 没有强信号（首列 `#` 或类型行）：不认表头，只留一个很低的置信度
        return HeaderDetection {
            rows: 0,
            confidence: round2(mean * 0.3),
        };
    }

    // 表头块之后要有数据行，否则可能整张表都是文本
    let mut confidence = mean;
    if sheet.rows <= rows {
        confidence *= 0.5;
    }
    HeaderDetection {
        rows,
        confidence: round2(confidence),
    }
}

fn round2(value: f32) -> f32 {
    (value * 100.0).round() / 100.0
}
