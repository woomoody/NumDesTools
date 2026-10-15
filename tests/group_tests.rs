//! 分组透视（T3.1）测试：按列 group by + count/sum/min/max，结果为只读临时表。

use lazyxlsx::app::{apply_action_with_clipboard, App, AppAction, Mode};
use lazyxlsx::clipboard::{Clipboard, ClipboardError};
use lazyxlsx::group::{group_by, AggKind};
use lazyxlsx::model::{CellAddress, SheetModel, WorkbookModel};

#[derive(Default)]
struct TestClipboard {
    text: String,
}

impl Clipboard for TestClipboard {
    fn set_text(&mut self, text: &str) -> Result<(), ClipboardError> {
        self.text = text.to_string();
        Ok(())
    }
    fn get_text(&mut self) -> Result<String, ClipboardError> {
        Ok(self.text.clone())
    }
}

fn sheet(rows: Vec<Vec<&str>>) -> SheetModel {
    let cols = rows.iter().map(|row| row.len()).max().unwrap_or(0);
    let cells = rows
        .iter()
        .map(|row| {
            let mut line: Vec<String> = row.iter().map(|value| String::from(*value)).collect();
            line.resize(cols, String::new());
            line
        })
        .collect::<Vec<_>>();
    let row_count = cells.len();
    SheetModel {
        name: String::from("Sheet1"),
        rows: row_count,
        cols,
        cells,
        active_cell: None,
        top_left_cell: None,
    }
}

fn sample() -> SheetModel {
    // 列 0 = 键（含一个空键），列 1 = 数值（含一个非数值）
    sheet(vec![
        vec!["攻击", "10"],
        vec!["防御", "5"],
        vec!["攻击", "20"],
        vec!["", "7"],
        vec!["防御", "abc"],
        vec!["攻击", "30"],
    ])
}

fn app_of(sheet: SheetModel) -> App {
    let mut app = App::new_with_settings(
        WorkbookModel {
            sheets: vec![sheet],
            active_sheet_index: 0,
        },
        None,
    )
    .expect("app");
    app.set_viewport(10, 4);
    app
}

#[test]
fn count_groups_rows_by_key() {
    let result = group_by(&sample(), 0, AggKind::Count, None);
    assert_eq!(
        result.rows,
        vec![
            (String::from("(空)"), String::from("1")),
            (String::from("攻击"), String::from("3")),
            (String::from("防御"), String::from("2")),
        ],
        "应按键分组并计数，空键单独成组"
    );
    assert!(result.skipped_non_numeric == 0, "count 不涉及数值解析");
    assert!(!result.truncated);
}

#[test]
fn sum_min_max_use_value_column() {
    let sum = group_by(&sample(), 0, AggKind::Sum, Some(1));
    assert_eq!(
        sum.rows,
        vec![
            (String::from("(空)"), String::from("7")),
            (String::from("攻击"), String::from("60")),
            (String::from("防御"), String::from("5")),
        ]
    );
    assert_eq!(sum.skipped_non_numeric, 1, "非数值单元格应被跳过并计数");

    let min = group_by(&sample(), 0, AggKind::Min, Some(1));
    assert_eq!(min.rows[1], (String::from("攻击"), String::from("10")));
    let max = group_by(&sample(), 0, AggKind::Max, Some(1));
    assert_eq!(max.rows[1], (String::from("攻击"), String::from("30")));
}

#[test]
fn group_with_no_data_reports_empty() {
    let empty = sheet(vec![]);
    let result = group_by(&empty, 0, AggKind::Count, None);
    assert!(result.rows.is_empty());
}

#[test]
fn shift_f_opens_readonly_group_sheet() {
    let mut app = app_of(sample());
    let mut clipboard = TestClipboard::default();
    app.cursor = CellAddress { row: 0, col: 0 };

    apply_action_with_clipboard(&mut app, AppAction::GroupCurrentColumn, &mut clipboard)
        .expect("group");
    assert_eq!(app.workbook.sheets.len(), 2, "分组结果应作为新表打开");
    assert_eq!(app.sheet_index, 1);
    assert!(app.is_temp_sheet());
    assert!(app.status.contains("3 组"), "状态: {}", app.status);

    let temp = &app.workbook.sheets[1];
    assert!(temp.name.starts_with("分组:"), "实际 {}", temp.name);
    // 无表头的表：列名取该列首个非空文本（此处是「攻击」），并附列字母
    assert_eq!(temp.cells[0], vec!["攻击 (A)", "count"], "首行是表头");
    assert_eq!(temp.cells[1], vec!["(空)", "1"]);
    assert_eq!(temp.cells[2], vec!["攻击", "3"]);
    assert_eq!(temp.cells[3], vec!["防御", "2"]);

    // 源数据未被改动
    assert_eq!(app.workbook.sheets[0].rows, 6);
}

#[test]
fn temp_group_sheet_is_read_only() {
    let mut app = app_of(sample());
    let mut clipboard = TestClipboard::default();
    app.open_group_view(AggKind::Count, None).expect("group");

    apply_action_with_clipboard(&mut app, AppAction::BeginEdit, &mut clipboard).expect("edit");
    assert_eq!(app.mode, Mode::Normal, "不应进入编辑态");
    assert!(app.status.contains("只读"), "状态: {}", app.status);
    assert!(app.redo_stack.is_empty() && !app.dirty, "不应产生改动");
}

#[test]
fn group_result_can_be_exported() {
    use std::fs;
    use tempfile::TempDir;

    let dir = TempDir::new().expect("tmpdir");
    let workbook_path = dir.path().join("book.xlsx");
    fs::write(&workbook_path, b"stub").expect("seed");

    let mut app = app_of(sample());
    app.set_workbook_path(&workbook_path);
    let mut clipboard = TestClipboard::default();
    app.open_group_view(AggKind::Count, None).expect("group");

    apply_action_with_clipboard(&mut app, AppAction::ExportView, &mut clipboard).expect("export");
    let exported = fs::read_to_string(dir.path().join("book.view.tsv")).expect("exported file");
    assert!(exported.contains("攻击\t3"), "导出应含分组结果: {exported}");
    assert_eq!(clipboard.text.lines().count(), 4, "表头 + 3 组");
}

#[test]
fn closing_group_sheet_restores_data_sheet() {
    let mut app = app_of(sample());
    let mut clipboard = TestClipboard::default();
    app.open_group_view(AggKind::Count, None).expect("group");
    assert_eq!(app.workbook.sheets.len(), 2);

    // :group close
    apply_action_with_clipboard(&mut app, AppAction::CommandBegin, &mut clipboard).expect("begin");
    for c in "group close".chars() {
        apply_action_with_clipboard(&mut app, AppAction::CommandChar(c), &mut clipboard)
            .expect("char");
    }
    apply_action_with_clipboard(&mut app, AppAction::CommandSubmit, &mut clipboard)
        .expect("submit");

    assert_eq!(app.workbook.sheets.len(), 1, "临时表应被移除");
    assert_eq!(app.sheet_index, 0);
    assert!(!app.is_temp_sheet());
    assert!(
        app.status.contains("已关闭分组结果表"),
        "状态: {}",
        app.status
    );
}

#[test]
fn group_command_parses_agg_and_value_column() {
    let mut app = app_of(sample());
    let mut clipboard = TestClipboard::default();

    fn run(app: &mut App, clipboard: &mut TestClipboard, line: &str) {
        apply_action_with_clipboard(app, AppAction::CommandBegin, clipboard).expect("begin");
        for c in line.chars() {
            apply_action_with_clipboard(app, AppAction::CommandChar(c), clipboard).expect("char");
        }
        apply_action_with_clipboard(app, AppAction::CommandSubmit, clipboard).expect("submit");
    }

    app.cursor = CellAddress { row: 0, col: 0 };
    // 缺值列的 sum -> 明确提示
    run(&mut app, &mut clipboard, "group sum");
    assert!(app.status.contains("需要值列"), "状态: {}", app.status);
    assert_eq!(app.workbook.sheets.len(), 1);

    // 未知聚合
    run(&mut app, &mut clipboard, "group avg");
    assert!(app.status.contains("未知聚合"), "状态: {}", app.status);

    // 正确姿势
    run(&mut app, &mut clipboard, "group sum B");
    assert!(
        app.status.contains("4 组") || app.status.contains("跳过"),
        "状态: {}",
        app.status
    );
    assert!(app.workbook.sheets[1].name.contains("sum/B"));
    assert_eq!(app.workbook.sheets[1].cells[2], vec!["攻击", "60"]);

    // 值列名非法
    run(&mut app, &mut clipboard, "group close");
    run(&mut app, &mut clipboard, "group sum 12");
    assert!(
        app.status.contains("无法识别的列名"),
        "状态: {}",
        app.status
    );
}

#[test]
fn group_on_value_column_with_only_text_reports_empty_values() {
    // 值列全是文本：sum 得到空值组，但分组本身仍成立
    let table = sheet(vec![vec!["a", "x"], vec!["a", "y"], vec!["b", "z"]]);
    let result = group_by(&table, 0, AggKind::Sum, Some(1));
    assert_eq!(result.rows.len(), 2);
    assert_eq!(result.rows[0], (String::from("a"), String::new()));
    assert_eq!(result.skipped_non_numeric, 3);
}

#[test]
fn group_uses_header_name_for_sheet_title() {
    let table = sheet(vec![
        vec!["#", "活动客户端表", "", ""],
        vec!["#", "id", "#备注", "等级"],
        vec!["#", "int", "string", "int"],
        vec!["#", "编号", "备注", "等级"],
        vec!["", "1001", "甲", "10"],
        vec!["", "1002", "乙", "20"],
        vec!["", "1003", "甲", "30"],
    ]);
    let mut app = app_of(table);
    app.frozen_rows = 4;
    app.cursor = CellAddress { row: 4, col: 2 };
    app.open_group_view(AggKind::Count, None).expect("group");
    let temp = &app.workbook.sheets[1];
    assert!(
        temp.name.contains("备注"),
        "临时表名应带上表头名，实际 {}",
        temp.name
    );
    assert!(temp.cells[0][0].contains("备注"));
}
