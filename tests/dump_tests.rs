use std::path::Path;

use lazyxlsx::dump::{render_dump, DumpOptions};
use lazyxlsx::model::{SheetModel, WorkbookModel};
use unicode_width::UnicodeWidthStr;

fn workbook_of(cells: Vec<Vec<&str>>, rows: usize, cols: usize) -> WorkbookModel {
    let cells = cells
        .into_iter()
        .map(|row| {
            let mut line: Vec<String> = row.into_iter().map(String::from).collect();
            line.resize(cols, String::new());
            line
        })
        .collect::<Vec<_>>();
    WorkbookModel {
        sheets: vec![SheetModel {
            name: String::from("Sheet1"),
            rows,
            cols,
            cells,
            active_cell: None,
            top_left_cell: None,
        }],
        active_sheet_index: 0,
    }
}

fn sample_workbook() -> WorkbookModel {
    let rows: Vec<Vec<&str>> = vec![
        vec!["hello", "非常非常长的中文内容XYZ非常非常长的中文", "", "d"],
        vec!["line2", "", "", ""],
        vec!["", "", "tail", ""],
    ];
    workbook_of(rows, 24, 8)
}

fn dump(workbook: &WorkbookModel, options: DumpOptions) -> String {
    render_dump(Path::new("demo.xlsx"), workbook, options)
}

#[test]
fn render_dump_contains_sheet_heading_and_column_letters() {
    let output = dump(&sample_workbook(), DumpOptions::default());

    assert!(output.contains("Workbook: demo.xlsx"));
    assert!(
        output.contains("Sheet: Sheet1 (24 rows x 8 cols)"),
        "{output}"
    );
    let header = output
        .lines()
        .find(|line| line.trim_start().starts_with("| A"))
        .expect("表头行");
    assert!(header.starts_with("     | A"), "行号列应留白: {header:?}");
    for letter in ["A", "B", "C", "D"] {
        assert!(header.contains(letter), "表头应含列 {letter}: {header}");
    }
    let separator = output
        .lines()
        .find(|line| line.starts_with("-----+"))
        .expect("分隔线");
    assert_eq!(
        UnicodeWidthStr::width(separator),
        UnicodeWidthStr::width(header),
        "分隔线与表头应等宽"
    );
}

#[test]
fn render_dump_keeps_table_borders_with_cjk_content() {
    let output = dump(&sample_workbook(), DumpOptions::default());
    let line = output
        .lines()
        .find(|l| l.contains("非常"))
        .expect("含中文的行");

    assert!(line.contains('…'), "超长中文应被截断: {line}");
    let cell = line.split('|').nth(2).expect("第二列").trim().to_string();
    assert!(UnicodeWidthStr::width(cell.as_str()) <= 32, "{cell:?}");

    // 每一数据行的竖线数量与表头一致（中文宽字符没有破坏表格边界）
    let header_bars = output
        .lines()
        .find(|line| line.trim_start().starts_with("| A"))
        .map(|line| line.matches('|').count())
        .unwrap_or(0);
    let data_rows: Vec<&str> = output
        .lines()
        .filter(|line| {
            line.chars().next().is_some_and(|ch| ch.is_ascii_digit()) && line.contains('|')
        })
        .collect();
    assert_eq!(data_rows.len(), 3, "{output}");
    for row in data_rows {
        assert_eq!(row.matches('|').count(), header_bars, "行 {row} 列数异常");
    }
}

#[test]
fn render_dump_keeps_empty_cells_as_blank_columns_and_skips_blank_rows() {
    let output = dump(&sample_workbook(), DumpOptions::default());
    let line2 = output
        .lines()
        .find(|l| l.starts_with("2 "))
        .expect("第 2 行");
    assert!(line2.contains("line2"));
    assert!(line2.matches('|').count() >= 5);
    // 第 4 行起全空：不渲染为数据行，但要报告剩余量
    assert!(!output.lines().any(|l| l.starts_with("4 ")), "{output}");
    assert!(output.contains("(... 21 more row(s))"), "{output}");
}

#[test]
fn render_dump_respects_row_skip() {
    let mut rows: Vec<Vec<&str>> = (0..10).map(|_| vec!["x"; 4]).collect();
    rows[0] = vec!["FIRSTMARK"; 4];
    let workbook = workbook_of(rows, 10, 4);

    let output = dump(
        &workbook,
        DumpOptions {
            row_skip: 5,
            ..Default::default()
        },
    );
    assert!(output.contains("(skipped first 5 data row(s))"), "{output}");
    assert!(!output.contains("FIRSTMARK"), "跳过的行不应出现: {output}");
    assert!(!output.lines().any(|l| l.starts_with("5 ")), "{output}");
    assert!(output.contains("6 "), "应从第 6 行开始: {output}");
}

#[test]
fn render_dump_defaults_to_30_data_rows() {
    let rows: Vec<Vec<&str>> = (0..100)
        .map(|row| vec![if row % 2 == 0 { "a" } else { "b" }])
        .collect();
    let workbook = workbook_of(rows, 100, 1);
    let output = dump(&workbook, DumpOptions::default());
    let data_rows = output
        .lines()
        .filter(|line| {
            line.chars().next().is_some_and(|ch| ch.is_ascii_digit()) && line.contains('|')
        })
        .count();
    assert_eq!(data_rows, 30, "默认显示 30 个有数据的行:\n{output}");
    assert!(output.contains("(... 70 more row(s))"), "{output}");

    let fewer = dump(
        &workbook,
        DumpOptions {
            max_rows: 5,
            ..Default::default()
        },
    );
    assert!(fewer.contains("(... 95 more row(s))"), "{fewer}");
}

#[test]
fn render_dump_fits_columns_to_preview_width() {
    let rows: Vec<Vec<&str>> = vec![vec!["aaaaaaaaaaaaaaaaaaaa"; 20]; 5];
    let workbook = workbook_of(rows, 5, 20);

    let wide = dump(
        &workbook,
        DumpOptions {
            max_width: Some(400),
            max_rows: 5,
            ..Default::default()
        },
    );
    let narrow = dump(
        &workbook,
        DumpOptions {
            max_width: Some(80),
            max_rows: 5,
            ..Default::default()
        },
    );

    let columns_in = |text: &str| {
        text.lines()
            .find(|line| line.trim_start().starts_with("| A"))
            .map(|line| line.matches('|').count() - 1)
            .unwrap_or(0)
    };
    assert!(
        columns_in(&wide) > columns_in(&narrow),
        "宽预览应显示更多列：宽={} 窄={}",
        columns_in(&wide),
        columns_in(&narrow)
    );
    assert!(narrow.contains("(showing first"), "{narrow}");
    assert!(columns_in(&narrow) >= 2, "至少保留几列: {narrow}");
    for line in narrow.lines().filter(|line| line.contains('|')) {
        assert!(
            UnicodeWidthStr::width(line) <= 80,
            "行宽超出预算（{}）: {line}",
            UnicodeWidthStr::width(line)
        );
    }
}

#[test]
fn render_dump_multi_sheet_sections_are_separated() {
    let mut workbook = sample_workbook();
    workbook.sheets.push(SheetModel {
        name: String::from("第二表"),
        rows: 2,
        cols: 2,
        cells: vec![
            vec![String::from("甲"), String::from("乙")],
            vec![String::from("1"), String::from("2")],
        ],
        active_cell: None,
        top_left_cell: None,
    });
    let output = dump(&workbook, DumpOptions::default());
    assert!(output.contains("Sheet: Sheet1"));
    assert!(output.contains("Sheet: 第二表"));
    assert!(output.contains("甲"), "{output}");
    assert_eq!(
        output
            .lines()
            .filter(|line| line.starts_with("-----+"))
            .count(),
        4,
        "每张表 2 条分隔线:\n{output}"
    );
}
