use std::path::Path;

use unicode_width::{UnicodeWidthChar, UnicodeWidthStr};

use crate::model::{CellAddress, SheetModel, WorkbookModel};

/// 预览默认显示的数据行数（跳过整行为空的行后计数）。
const DEFAULT_PREVIEW_ROWS: usize = 30;
/// 未指定预览宽度时的总字符预算。
const DEFAULT_PREVIEW_WIDTH: usize = 120;
/// 单列最大/最小宽度（显示格）。
const MAX_CELL_WIDTH: usize = 32;
const MIN_CELL_WIDTH: usize = 4;
/// 行号列宽度（数字后补空格，随后一个空格再接 `|`）。
const ROW_HEADER_WIDTH: usize = 4;

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DumpOptions {
    /// 从第几个数据行开始（Yazi `job.skip`）
    pub row_skip: usize,
    /// 显示多少个「有数据的行」
    pub max_rows: usize,
    /// 预览区总宽度（字符）；None 用默认预算
    pub max_width: Option<usize>,
}

impl Default for DumpOptions {
    fn default() -> Self {
        DumpOptions {
            row_skip: 0,
            max_rows: DEFAULT_PREVIEW_ROWS,
            max_width: None,
        }
    }
}

pub fn render_dump(path: &Path, workbook: &WorkbookModel, options: DumpOptions) -> String {
    let mut out = String::new();
    out.push_str(&format!("Workbook: {}\n", path.display()));

    for (sheet_index, sheet) in workbook.sheets.iter().enumerate() {
        if sheet_index > 0 {
            out.push('\n');
        }
        render_sheet(&mut out, sheet, &options);
    }

    out
}

fn render_sheet(out: &mut String, sheet: &SheetModel, options: &DumpOptions) {
    let budget = options.max_width.unwrap_or(DEFAULT_PREVIEW_WIDTH).max(16);
    let start_row = options.row_skip.min(sheet.rows);
    let max_rows = options.max_rows.max(1);

    // 先挑出要显示的行：跳过整行为空的行，行号仍用真实行号
    let mut rows: Vec<usize> = Vec::new();
    let mut row = start_row;
    while row < sheet.rows && rows.len() < max_rows {
        if !is_row_empty(sheet, row) {
            rows.push(row);
        }
        row += 1;
    }

    // 列宽：内容自适应，再按总宽度预算贪心保留左侧列
    let (columns, widths) = plan_columns(sheet, &rows, budget);

    out.push_str(&format!(
        "Sheet: {} ({} rows x {} cols)\n",
        sheet.name, sheet.rows, sheet.cols
    ));
    if options.row_skip > 0 {
        out.push_str(&format!("(skipped first {} data row(s))\n", start_row));
    }
    if columns < sheet.cols {
        out.push_str(&format!(
            "(showing first {} of {} column(s))\n",
            columns, sheet.cols
        ));
    }

    let header: Vec<String> = (0..columns).map(column_letter).collect();
    out.push_str(&format_table_line(None, &header, &widths));
    out.push('\n');
    out.push_str(&separator_line(&widths));
    out.push('\n');

    for actual_row in &rows {
        let cells: Vec<String> = (0..columns)
            .map(|col| {
                sheet
                    .cells
                    .get(*actual_row)
                    .and_then(|line| line.get(col))
                    .cloned()
                    .unwrap_or_default()
            })
            .collect();
        out.push_str(&format_table_line(Some(actual_row + 1), &cells, &widths));
        out.push('\n');
    }

    out.push_str(&separator_line(&widths));
    out.push('\n');

    let next_row = rows.last().map_or(start_row, |last| last + 1);
    let remaining = sheet.rows.saturating_sub(next_row);
    if remaining > 0 {
        out.push_str(&format!("(... {} more row(s))\n", remaining));
    }
}

fn is_row_empty(sheet: &SheetModel, row: usize) -> bool {
    (0..sheet.cols.max(1)).all(|col| {
        sheet
            .get(CellAddress { row, col })
            .map(|value| value.trim().is_empty())
            .unwrap_or(true)
    })
}

/// 规划要显示的列数与每列宽度：内容自适应 → 按预算贪心取左侧列（至少 1 列）。
fn plan_columns(sheet: &SheetModel, rows: &[usize], budget: usize) -> (usize, Vec<usize>) {
    let total_cols = sheet.cols.max(1);
    let wanted: Vec<usize> = (0..total_cols)
        .map(|col| {
            let content = rows
                .iter()
                .filter_map(|row| sheet.cells.get(*row).and_then(|line| line.get(col)))
                .map(|value| UnicodeWidthStr::width(value.as_str()))
                .max()
                .unwrap_or(0);
            content
                .max(column_letter(col).len())
                .clamp(MIN_CELL_WIDTH, MAX_CELL_WIDTH)
        })
        .collect();

    // 行号列占 ROW_HEADER_WIDTH + 1（数字后一个空格）；每列额外占用「两侧空格 + 竖线」3 格
    let mut used = ROW_HEADER_WIDTH + 1;
    let mut columns = 0usize;
    for width in &wanted {
        let cost = width + 3;
        if columns > 0 && used + cost > budget {
            break;
        }
        used += cost;
        columns += 1;
    }
    (columns, wanted.into_iter().take(columns).collect())
}

fn format_table_line(row_number: Option<usize>, cells: &[String], widths: &[usize]) -> String {
    let mut line = String::new();
    match row_number {
        Some(number) => {
            let label = number.to_string();
            line.push_str(&label);
            line.push_str(&" ".repeat(ROW_HEADER_WIDTH.saturating_sub(label.len())));
            line.push(' ');
        }
        None => line.push_str(&" ".repeat(ROW_HEADER_WIDTH + 1)),
    }
    line.push('|');
    for (cell, width) in cells.iter().zip(widths) {
        line.push(' ');
        line.push_str(&pad_display(&truncate_display(cell, *width), *width));
        line.push(' ');
        line.push('|');
    }
    line
}

fn separator_line(widths: &[usize]) -> String {
    let mut line = "-".repeat(ROW_HEADER_WIDTH + 1);
    line.push('+');
    for width in widths {
        line.push_str(&"-".repeat(width + 2));
        line.push('+');
    }
    line
}

/// 0 → A、25 → Z、26 → AA（与单元格地址一致）。
fn column_letter(col: usize) -> String {
    CellAddress { row: 0, col }
        .to_a1()
        .chars()
        .take_while(|ch| ch.is_ascii_alphabetic())
        .collect()
}

fn truncate_display(input: &str, max_width: usize) -> String {
    if max_width == 0 {
        return String::new();
    }
    if UnicodeWidthStr::width(input) <= max_width {
        return input.to_string();
    }
    if max_width == 1 {
        return String::from('…');
    }

    let mut out = String::new();
    let mut used = 0usize;
    let target = max_width - 1;

    for ch in input.chars() {
        let width = UnicodeWidthChar::width(ch).unwrap_or(0);
        if width == 0 {
            out.push(ch);
            continue;
        }
        if used + width > target {
            break;
        }
        used += width;
        out.push(ch);
    }

    out.push('…');
    out
}

fn pad_display(input: &str, width: usize) -> String {
    let visible_width = UnicodeWidthStr::width(input);
    if visible_width >= width {
        return input.to_string();
    }
    let mut out = String::with_capacity(input.len() + (width - visible_width));
    out.push_str(input);
    out.push_str(&" ".repeat(width - visible_width));
    out
}
