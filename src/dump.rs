use std::path::Path;

use unicode_width::{UnicodeWidthChar, UnicodeWidthStr};

use crate::model::{CellAddress, WorkbookModel};

const MAX_PREVIEW_ROWS: usize = 20;
const MAX_PREVIEW_COLS: usize = 6;
const ROW_HEADER_WIDTH: usize = 6;
const CELL_WIDTH: usize = 12;

#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub struct DumpOptions {
    pub row_skip: usize,
}

pub fn render_dump(path: &Path, workbook: &WorkbookModel, options: DumpOptions) -> String {
    let mut out = String::new();
    out.push_str(&format!("Workbook: {}\n", path.display()));

    for (sheet_index, sheet) in workbook.sheets.iter().enumerate() {
        if sheet_index > 0 {
            out.push('\n');
        }

        out.push_str(&format!(
            "Sheet: {} (rows={} cols={})\n",
            sheet.name, sheet.rows, sheet.cols
        ));

        let start_row = options.row_skip.min(sheet.rows);
        let visible_rows = sheet.rows.saturating_sub(start_row).min(MAX_PREVIEW_ROWS);
        let visible_cols = sheet.cols.min(MAX_PREVIEW_COLS);

        if options.row_skip > 0 {
            out.push_str(&format!("(skipped first {} row(s))\n", start_row));
        }
        if sheet.cols > visible_cols {
            out.push_str(&format!(
                "(showing first {} of {} column(s))\n",
                visible_cols, sheet.cols
            ));
        }

        out.push_str(&build_separator(visible_cols));
        out.push('\n');
        out.push_str(&build_header_row(visible_cols));
        out.push('\n');
        out.push_str(&build_separator(visible_cols));
        out.push('\n');

        for row in 0..visible_rows {
            let actual_row = start_row + row;
            out.push_str(&build_data_row(sheet, actual_row, visible_cols));
            out.push('\n');
        }

        out.push_str(&build_separator(visible_cols));
        out.push('\n');

        let remaining_rows = sheet.rows.saturating_sub(start_row + visible_rows);
        if remaining_rows > 0 {
            out.push_str(&format!("(... {} more row(s))\n", remaining_rows));
        }
    }

    out
}

fn build_separator(visible_cols: usize) -> String {
    let mut line = String::new();
    line.push('+');
    line.push_str(&"-".repeat(ROW_HEADER_WIDTH + 2));
    line.push('+');

    for _ in 0..visible_cols {
        line.push_str(&"-".repeat(CELL_WIDTH + 2));
        line.push('+');
    }

    line
}

fn build_header_row(visible_cols: usize) -> String {
    let mut row = String::new();
    row.push('|');
    row.push(' ');
    row.push_str(&pad_display("Row", ROW_HEADER_WIDTH));
    row.push(' ');
    row.push('|');

    for col in 0..visible_cols {
        let col_name = CellAddress { row: 0, col }.to_a1();
        let header = col_name
            .chars()
            .take_while(|ch| ch.is_ascii_alphabetic())
            .collect::<String>();
        row.push(' ');
        row.push_str(&pad_display(&header, CELL_WIDTH));
        row.push(' ');
        row.push('|');
    }

    row
}

fn build_data_row(
    sheet: &crate::model::SheetModel,
    actual_row: usize,
    visible_cols: usize,
) -> String {
    let mut row = String::new();
    row.push('|');
    row.push(' ');
    row.push_str(&pad_display(
        &(actual_row + 1).to_string(),
        ROW_HEADER_WIDTH,
    ));
    row.push(' ');
    row.push('|');

    for col in 0..visible_cols {
        let raw_value = sheet
            .cells
            .get(actual_row)
            .and_then(|items| items.get(col))
            .map_or("", String::as_str);
        let truncated = truncate_display(raw_value, CELL_WIDTH);
        row.push(' ');
        row.push_str(&pad_display(&truncated, CELL_WIDTH));
        row.push(' ');
        row.push('|');
    }

    row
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
