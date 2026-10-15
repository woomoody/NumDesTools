use std::path::Path;

use lazyxlsx::dump::{render_dump, DumpOptions};
use lazyxlsx::model::{SheetModel, WorkbookModel};
use unicode_width::UnicodeWidthStr;

fn sample_workbook() -> WorkbookModel {
    WorkbookModel {
        sheets: vec![SheetModel {
            name: String::from("Sheet1"),
            rows: 24,
            cols: 8,
            cells: (0..24)
                .map(|row| {
                    (0..8)
                        .map(|col| match (row, col) {
                            (0, 0) => String::from("hello"),
                            (0, 1) => String::from("非常非常长的中文内容XYZ"),
                            (1, 0) => String::from("line2"),
                            (2, 2) => String::from("tail"),
                            _ => String::new(),
                        })
                        .collect::<Vec<_>>()
                })
                .collect::<Vec<_>>(),
            active_cell: None,
            top_left_cell: None,
        }],
        active_sheet_index: 0,
    }
}

#[test]
fn render_dump_contains_sheet_heading_and_table_headers() {
    let workbook = sample_workbook();
    let output = render_dump(Path::new("demo.xlsx"), &workbook, DumpOptions::default());

    assert!(output.contains("Workbook: demo.xlsx"));
    assert!(output.contains("Sheet: Sheet1 (rows=24 cols=8)"));
    assert!(output.contains("| Row"));
    assert!(output.contains("| A"));
    assert!(output.contains("| F"));
    assert!(output.contains("(showing first 6 of 8 column(s))"));
}

#[test]
fn render_dump_truncates_cjk_cells_with_ellipsis_within_cell_width() {
    let workbook = sample_workbook();
    let output = render_dump(Path::new("demo.xlsx"), &workbook, DumpOptions::default());
    let line = output
        .lines()
        .find(|l| l.contains("非常"))
        .expect("line containing cjk text");

    assert!(line.contains('…'));

    let mut parts = line.split('|').collect::<Vec<_>>();
    assert!(parts.len() > 3);
    let cjk_cell = parts
        .get_mut(3)
        .expect("cjk column segment")
        .trim()
        .to_string();
    assert!(UnicodeWidthStr::width(cjk_cell.as_str()) <= 12);
}

#[test]
fn render_dump_keeps_empty_cells_as_blank_columns() {
    let workbook = sample_workbook();
    let output = render_dump(Path::new("demo.xlsx"), &workbook, DumpOptions::default());
    let line = output
        .lines()
        .find(|l| l.contains("| 2      |"))
        .expect("second row line");

    assert!(line.contains("line2"));
    assert!(line.matches('|').count() >= 8);
}

#[test]
fn render_dump_bounded_rows_and_skip_offset() {
    let workbook = sample_workbook();
    let output = render_dump(
        Path::new("demo.xlsx"),
        &workbook,
        DumpOptions { row_skip: 5 },
    );

    assert!(output.contains("(skipped first 5 row(s))"));
    assert!(output.contains("| 6      |"));
    assert!(!output.contains("| 5      |"));
    assert!(!output.contains("more row(s)"));
}

#[test]
fn render_dump_reports_remaining_rows_when_over_limit() {
    let workbook = sample_workbook();
    let output = render_dump(Path::new("demo.xlsx"), &workbook, DumpOptions::default());
    assert!(output.contains("(... 4 more row(s))"));
}
