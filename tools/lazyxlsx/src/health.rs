//! 表体检（T3.6）：对齐 excel-cli `check` 的四条质量规则。
//!
//! 规则只读，不改数据；结果用于「导表前的自检」场景。
//! 已实现：blank_headers / duplicate_headers / blank_rows / blank_columns
//! （保留扩展 null_ratio / duplicate_values / type_drift / formula_presence 的空间）

use crate::model::{CellAddress, SheetModel};

/// 单次体检最多记录多少条问题（超出只置截断标记）。
pub const MAX_ISSUES: usize = 200;

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Severity {
    Error,
    Warn,
    Info,
}

impl Severity {
    pub fn label(self) -> &'static str {
        match self {
            Self::Error => "错误",
            Self::Warn => "警告",
            Self::Info => "提示",
        }
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum IssueKind {
    /// 没检测到明确表头（提示，不是表的问题）
    HeaderUnknown,
    BlankHeader,
    DuplicateHeader,
    BlankRow,
    BlankColumn,
}

impl IssueKind {
    pub fn label(self) -> &'static str {
        match self {
            Self::HeaderUnknown => "header_unknown",
            Self::BlankHeader => "blank_headers",
            Self::DuplicateHeader => "duplicate_headers",
            Self::BlankRow => "blank_rows",
            Self::BlankColumn => "blank_columns",
        }
    }

    pub fn severity(self) -> Severity {
        match self {
            // 表头问题会直接毁掉导表（列名缺失/重复）
            Self::BlankHeader | Self::DuplicateHeader => Severity::Error,
            Self::BlankRow | Self::BlankColumn => Severity::Warn,
            Self::HeaderUnknown => Severity::Info,
        }
    }

    /// 参与计数与摘要的规则（HeaderUnknown 只是提示）。
    pub fn all() -> [IssueKind; 4] {
        [
            Self::BlankHeader,
            Self::DuplicateHeader,
            Self::BlankRow,
            Self::BlankColumn,
        ]
    }
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Issue {
    pub kind: IssueKind,
    /// 定位用的行号（0 基；空行问题必填）
    pub row: Option<usize>,
    /// 定位用的列号（0 基；表头/空列问题必填）
    pub col: Option<usize>,
    pub message: String,
}

impl Issue {
    /// 简短定位串，如 `C 列` / `第 12 行` / `C 列 · 第 12 行`。
    pub fn location(&self) -> String {
        match (self.col, self.row) {
            (Some(col), None) => format!("{} 列", crate::app::column_label(col)),
            (None, Some(row)) => format!("第 {} 行", row + 1),
            (Some(col), Some(row)) => {
                format!("{} 列 · 第 {} 行", crate::app::column_label(col), row + 1)
            }
            (None, None) => String::from("整表"),
        }
    }
}

#[derive(Debug, Clone, PartialEq, Eq, Default)]
pub struct HealthReport {
    pub issues: Vec<Issue>,
    /// 当作表头的行数
    pub header_rows: usize,
    /// 表头是否经过明确检测（false 时表头类规则被跳过）
    pub header_confident: bool,
    pub scanned_rows: usize,
    pub scanned_cols: usize,
    /// 问题数超过 MAX_ISSUES，只记录了前若干条
    pub truncated: bool,
}

impl HealthReport {
    pub fn is_clean(&self) -> bool {
        self.issues
            .iter()
            .all(|issue| issue.kind == IssueKind::HeaderUnknown)
    }

    pub fn count_of(&self, kind: IssueKind) -> usize {
        self.issues
            .iter()
            .filter(|issue| issue.kind == kind)
            .count()
    }

    pub fn has_severity(&self, severity: Severity) -> bool {
        self.issues
            .iter()
            .any(|issue| issue.kind.severity() == severity)
    }

    /// 一行摘要，如 `共 3 个问题：表头重名 2 · 空行 1`。
    pub fn summary(&self) -> String {
        let real = self
            .issues
            .iter()
            .filter(|issue| issue.kind != IssueKind::HeaderUnknown)
            .count();
        let note = if self.header_confident {
            ""
        } else {
            "（未检测到明确表头，已跳过表头类规则）"
        };
        if real == 0 {
            return format!(
                "表体检通过：{} 行 × {} 列未发现问题（表头 {} 行）{note}",
                self.scanned_rows, self.scanned_cols, self.header_rows
            );
        }
        let mut parts = Vec::new();
        for kind in IssueKind::all() {
            let count = self.count_of(kind);
            if count > 0 {
                let name = match kind {
                    IssueKind::BlankHeader => "空表头",
                    IssueKind::DuplicateHeader => "表头重名",
                    IssueKind::BlankRow => "空行",
                    IssueKind::BlankColumn => "空列",
                    IssueKind::HeaderUnknown => continue,
                };
                parts.push(format!("{name} {count}"));
            }
        }
        let suffix = if self.truncated {
            "（已截断）"
        } else {
            ""
        };
        format!(
            "共 {} 个问题：{}{suffix}",
            self.issues.len(),
            parts.join(" · ")
        )
    }

    /// 纯文本报告（复制到剪贴板 / CLI 输出）。
    pub fn to_text(&self) -> String {
        let mut out = String::new();
        out.push_str(&format!(
            "# 表体检：{} 行 × {} 列，表头 {} 行\n",
            self.scanned_rows, self.scanned_cols, self.header_rows
        ));
        out.push_str(&format!("# {}\n", self.summary()));
        for issue in &self.issues {
            out.push_str(&format!(
                "[{}] {} {}：{}\n",
                issue.kind.severity().label(),
                issue.kind.label(),
                issue.location(),
                issue.message
            ));
        }
        out
    }
}

/// 判断单元格是否为空（纯空白算空）。
fn is_blank(sheet: &SheetModel, row: usize, col: usize) -> bool {
    sheet
        .get(CellAddress { row, col })
        .map(|value| value.trim().is_empty())
        .unwrap_or(true)
}

fn is_row_blank(sheet: &SheetModel, row: usize) -> bool {
    (0..sheet.cols.max(1)).all(|col| is_blank(sheet, row, col))
}

fn is_column_blank(sheet: &SheetModel, col: usize, from_row: usize) -> bool {
    (from_row..sheet.rows.max(1)).all(|row| is_blank(sheet, row, col))
}

/// 头列的显示名：取表头区里该列最后一个非空值。
fn header_name(sheet: &SheetModel, col: usize, header_rows: usize) -> Option<String> {
    (0..header_rows)
        .rev()
        .filter_map(|row| sheet.get(CellAddress { row, col }))
        .map(str::trim)
        .find(|value| !value.is_empty())
        .map(String::from)
}

/// 体检一张工作表。`header_rows` 为表头行数（0 会按 1 行处理），表头视为可信。
pub fn check_sheet(sheet: &SheetModel, header_rows: usize) -> HealthReport {
    check_sheet_with(sheet, header_rows, true)
}

/// 体检一张工作表；`header_confident = false` 时跳过表头类规则（避免把「没检测到表头」
/// 误报成一堆空表头），并给出提示。
pub fn check_sheet_with(
    sheet: &SheetModel,
    header_rows: usize,
    header_confident: bool,
) -> HealthReport {
    let header_rows = header_rows.max(1).min(sheet.rows.max(1));
    let cols = sheet.cols.max(1);
    let rows = sheet.rows.max(1);
    let mut report = HealthReport {
        header_rows,
        header_confident,
        scanned_rows: rows,
        scanned_cols: cols,
        truncated: false,
        issues: Vec::new(),
    };
    if !header_confident {
        report.issues.push(Issue {
            kind: IssueKind::HeaderUnknown,
            row: None,
            col: None,
            message: format!(
                "未检测到明确表头，已按前 {header_rows} 行判读并跳过表头类规则（按 F9 手动检测表头后再体检）"
            ),
        });
    }
    let push = |issue: Issue, report: &mut HealthReport| {
        if report.issues.len() >= MAX_ISSUES {
            report.truncated = true;
            return;
        }
        report.issues.push(issue);
    };

    // blank_headers + blank_columns：表头全空
    for col in 0..cols {
        let header_blank = (0..header_rows).all(|row| is_blank(sheet, row, col));
        if !header_blank {
            continue;
        }
        let data_blank = is_column_blank(sheet, col, header_rows);
        if data_blank {
            push(
                Issue {
                    kind: IssueKind::BlankColumn,
                    row: None,
                    col: Some(col),
                    message: String::from("整列为空（表头与数据都没有内容）"),
                },
                &mut report,
            );
        } else if header_confident {
            push(
                Issue {
                    kind: IssueKind::BlankHeader,
                    row: None,
                    col: Some(col),
                    message: String::from("表头为空，但该列有数据"),
                },
                &mut report,
            );
        }
    }

    // duplicate_headers：同名列（忽略空表头）；表头不可信时跳过
    let mut groups: Vec<(String, Vec<usize>)> = Vec::new();
    if header_confident {
        for col in 0..cols {
            let Some(name) = header_name(sheet, col, header_rows) else {
                continue;
            };
            match groups.iter_mut().find(|(existing, _)| *existing == name) {
                Some((_, columns)) => columns.push(col),
                None => groups.push((name, vec![col])),
            }
        }
    }
    for (name, columns) in groups {
        if columns.len() < 2 {
            continue;
        }
        let labels = columns
            .iter()
            .map(|col| crate::app::column_label(*col))
            .collect::<Vec<_>>()
            .join("/");
        push(
            Issue {
                kind: IssueKind::DuplicateHeader,
                row: None,
                col: columns.first().copied(),
                message: format!("表头「{name}」重复 {} 次（{labels} 列）", columns.len()),
            },
            &mut report,
        );
    }

    // blank_rows：数据区的空行，只报「夹在数据之间」的；连续空行合并成一条
    let mut row = header_rows;
    while row < rows {
        if !is_row_blank(sheet, row) {
            row += 1;
            continue;
        }
        let start = row;
        while row < rows && is_row_blank(sheet, row) {
            row += 1;
        }
        let end = row - 1;
        let has_data_before = (header_rows..start).any(|r| !is_row_blank(sheet, r));
        let has_data_after = (row..rows).any(|r| !is_row_blank(sheet, r));
        if !(has_data_before && has_data_after) {
            // 只有尾部/头部的填充空行，不算问题（这些表尾部大量空行是常态）
            continue;
        }
        let message = if start == end {
            format!("第 {} 行为空行（夹在数据之间）", start + 1)
        } else {
            format!(
                "第 {}~{} 行连续 {} 行为空（夹在数据之间）",
                start + 1,
                end + 1,
                end - start + 1
            )
        };
        push(
            Issue {
                kind: IssueKind::BlankRow,
                row: Some(start),
                col: None,
                message,
            },
            &mut report,
        );
        break; // 同类问题只报第一处区间，避免刷屏
    }

    report
}
