//! 表体检（T3.6）测试：四条规则 + 面板交互 + 渲染断言。

use lazyxlsx::app::{apply_action_with_clipboard, App, AppAction, Mode};
use lazyxlsx::clipboard::{Clipboard, ClipboardError};
use lazyxlsx::health::{check_sheet, HealthReport, IssueKind, Severity};
use lazyxlsx::model::{CellAddress, SheetModel, WorkbookModel};

#[derive(Default)]
struct TestClipboard {
    text: String,
    writes: usize,
}

impl Clipboard for TestClipboard {
    fn set_text(&mut self, text: &str) -> Result<(), ClipboardError> {
        self.text = text.to_string();
        self.writes += 1;
        Ok(())
    }
    fn get_text(&mut self) -> Result<String, ClipboardError> {
        Ok(self.text.clone())
    }
}

fn sheet_of(rows: Vec<Vec<&str>>) -> SheetModel {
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

fn app_of(sheet: SheetModel) -> App {
    let mut app = App::new_with_settings(
        WorkbookModel {
            sheets: vec![sheet],
            active_sheet_index: 0,
        },
        None,
    )
    .expect("app");
    app.set_viewport(20, 8);
    app.freeze_enabled = false;
    app.frozen_rows = 0;
    app.frozen_cols = 0;
    app
}

#[test]
fn detects_blank_header_and_blank_column() {
    // B 列表头空但有数据 → blank_headers；D 列整列空 → blank_columns
    let sheet = sheet_of(vec![
        vec!["#", "", "c", ""],
        vec!["id", "", "name", ""],
        vec!["1", "x", "a", ""],
        vec!["2", "y", "b", ""],
    ]);
    let report = check_sheet(&sheet, 1);
    assert_eq!(
        report.count_of(IssueKind::BlankHeader),
        1,
        "{:?}",
        report.issues
    );
    assert_eq!(
        report.count_of(IssueKind::BlankColumn),
        1,
        "{:?}",
        report.issues
    );
    let blank_header = report
        .issues
        .iter()
        .find(|issue| issue.kind == IssueKind::BlankHeader)
        .expect("blank header");
    assert_eq!(blank_header.col, Some(1));
    assert_eq!(blank_header.location(), "B 列");
    let blank_column = report
        .issues
        .iter()
        .find(|issue| issue.kind == IssueKind::BlankColumn)
        .expect("blank column");
    assert_eq!(blank_column.col, Some(3));
    // 表头问题是「错误」级别
    assert_eq!(IssueKind::BlankHeader.severity(), Severity::Error);
    assert!(report.has_severity(Severity::Error));
}

#[test]
fn detects_duplicate_headers_with_column_list() {
    let sheet = sheet_of(vec![
        vec!["#", "#", "#", "#"],
        vec!["id", "id", "name", "weight"],
        vec!["1", "2", "a", "3"],
        vec!["4", "5", "b", "6"],
    ]);
    let report = check_sheet(&sheet, 2);
    assert_eq!(
        report.count_of(IssueKind::DuplicateHeader),
        1,
        "{:?}",
        report.issues
    );
    let issue = report
        .issues
        .iter()
        .find(|issue| issue.kind == IssueKind::DuplicateHeader)
        .expect("duplicate");
    assert!(issue.message.contains("id"), "{}", issue.message);
    assert!(
        issue.message.contains('A') && issue.message.contains('B'),
        "{}",
        issue.message
    );
    assert_eq!(issue.col, Some(0));
}

#[test]
fn detects_only_internal_blank_rows_and_merges_runs() {
    let sheet = sheet_of(vec![
        vec!["#", "id"],
        vec!["1", "a"],
        vec!["", ""],
        vec!["", ""],
        vec!["4", "d"],
        vec!["", ""],
        vec!["", ""],
    ]);
    let report = check_sheet(&sheet, 1);
    assert_eq!(
        report.count_of(IssueKind::BlankRow),
        1,
        "{:?}",
        report.issues
    );
    let issue = report
        .issues
        .iter()
        .find(|issue| issue.kind == IssueKind::BlankRow)
        .expect("blank row");
    assert_eq!(issue.row, Some(2), "定位到空行区间起点");
    assert!(issue.message.contains("第 3~4 行"), "{}", issue.message);
    // 尾部填充空行不算问题
    let trailing = sheet_of(vec![vec!["#", "id"], vec!["1", "a"], vec!["", ""]]);
    assert!(check_sheet(&trailing, 1).is_clean());
}

#[test]
fn clean_and_truncated_reports() {
    let clean = sheet_of(vec![vec!["#", "id", "name"], vec!["1", "a", "b"]]);
    let report = check_sheet(&clean, 1);
    assert!(report.is_clean());
    assert!(
        report.summary().contains("表体检通过"),
        "{}",
        report.summary()
    );

    // 大量空表头列触发截断：表头行只有首列有值，数据行每列都有值
    let cols = 400;
    let mut header = vec![String::new(); cols];
    header[0] = String::from("#");
    let data: Vec<String> = (0..cols).map(|col| format!("v{col}")).collect();
    let sheet = SheetModel {
        name: String::from("Sheet1"),
        rows: 2,
        cols,
        cells: vec![header, data],
        active_cell: None,
        top_left_cell: None,
    };
    let report = check_sheet(&sheet, 1);
    assert!(
        report.truncated,
        "超过上限应标记截断: {:?}",
        report.issues.len()
    );
    assert_eq!(report.issues.len(), lazyxlsx::health::MAX_ISSUES);
}

#[test]
fn health_check_opens_panel_only_when_issues_exist() {
    let mut app = app_of(sheet_of(vec![
        vec!["#", "", "name"],
        vec!["1", "x", "a"],
        vec!["2", "y", "b"],
    ]));
    let report = app.run_health_check();
    assert!(!report.is_clean());
    assert_eq!(app.mode, Mode::Health, "有问题时打开面板");
    assert!(app.status.contains("问题"), "状态: {}", app.status);

    let mut clean = app_of(sheet_of(vec![vec!["#", "id"], vec!["1", "a"]]));
    let clean_report = clean.run_health_check();
    assert!(clean_report.is_clean());
    assert_eq!(clean.mode, Mode::Normal, "没问题时不开面板，只在状态栏汇报");
    assert!(clean.status.contains("通过"), "状态: {}", clean.status);
}

#[test]
fn panel_navigates_jumps_and_copies_report() {
    let mut app = app_of(sheet_of(vec![
        vec!["#", "", "id", "id"],
        vec!["1", "x", "2", "3"],
        vec!["", "", "", ""],
        vec!["4", "y", "5", "6"],
    ]));
    let mut clipboard = TestClipboard::default();
    app.run_health_check();
    assert_eq!(app.mode, Mode::Health);
    let issues = app.health_report.as_ref().expect("report").issues.len();
    assert!(issues >= 3, "应有空表头/重名/空行: {issues}");
    assert_eq!(app.health_lines().len(), issues);

    // j/k 选择边界
    apply_action_with_clipboard(&mut app, AppAction::HealthMove(-1), &mut clipboard).expect("up");
    assert_eq!(app.health_selected, 0);
    apply_action_with_clipboard(&mut app, AppAction::HealthMove(1), &mut clipboard).expect("down");
    assert_eq!(app.health_selected, 1);
    apply_action_with_clipboard(
        &mut app,
        AppAction::HealthMove(isize::MAX / 2),
        &mut clipboard,
    )
    .expect("end");
    assert_eq!(app.health_selected, issues - 1);

    // 跳转：选中第一条（空表头 B 列）→ 光标落到 B 列、模式回 Normal
    apply_action_with_clipboard(
        &mut app,
        AppAction::HealthMove(isize::MIN / 2),
        &mut clipboard,
    )
    .expect("home");
    let target = app.health_target().expect("target");
    apply_action_with_clipboard(&mut app, AppAction::HealthJump, &mut clipboard).expect("jump");
    assert_eq!(app.mode, Mode::Normal);
    assert_eq!(app.cursor.col, target.col.unwrap_or(0));
    assert!(app.status.contains("已定位"), "状态: {}", app.status);

    // 复制报告
    app.run_health_check();
    apply_action_with_clipboard(&mut app, AppAction::HealthCopy, &mut clipboard).expect("copy");
    assert_eq!(clipboard.writes, 1);
    assert!(clipboard.text.contains("表体检"), "{}", clipboard.text);
    assert!(
        clipboard.text.contains("blank_headers"),
        "{}",
        clipboard.text
    );
    assert_eq!(app.mode, Mode::Normal, "复制后关闭面板");

    // Esc 关闭
    app.run_health_check();
    apply_action_with_clipboard(&mut app, AppAction::HealthClose, &mut clipboard).expect("close");
    assert_eq!(app.mode, Mode::Normal);
}

#[test]
fn jump_to_filtered_row_clears_filter() {
    let mut app = app_of(sheet_of(vec![
        vec!["#", "", "id"],
        vec!["1", "x", "2"],
        vec!["", "", ""],
        vec!["4", "y", "5"],
    ]));
    let mut clipboard = TestClipboard::default();
    app.run_health_check();
    // 先筛选：只保留第 0 列以数字开头的行 → 空行被隐藏
    app.apply_filter(0, "^[0-9]").expect("filter");
    assert!(app.row_hidden(2), "空行应被筛选隐藏");
    // 找到空行那条问题并跳转
    let index = app
        .health_report
        .as_ref()
        .expect("report")
        .issues
        .iter()
        .position(|issue| issue.kind == IssueKind::BlankRow)
        .expect("blank row issue");
    app.health_selected = index;
    app.mode = Mode::Health;
    apply_action_with_clipboard(&mut app, AppAction::HealthJump, &mut clipboard).expect("jump");
    assert_eq!(app.cursor.row, 2);
    assert!(!app.view_active(), "跳转被筛掉的行时应清除筛选");
    assert!(app.status.contains("筛选"), "状态: {}", app.status);
}

#[test]
fn health_panel_is_rendered_with_issue_lines() {
    use ratatui::backend::TestBackend;
    use ratatui::Terminal;

    let mut app = app_of(sheet_of(vec![
        vec!["#", "", "id", "id"],
        vec!["1", "x", "2", "3"],
        vec!["", "", "", ""],
        vec!["4", "y", "5", "6"],
    ]));
    app.run_health_check();
    let mut terminal = Terminal::new(TestBackend::new(110, 24)).expect("terminal");
    terminal
        .draw(|frame| {
            lazyxlsx::tui::draw(frame, &app);
        })
        .expect("draw");
    let buffer = terminal.backend().buffer().clone();
    let mut screen = String::new();
    for y in 0..buffer.area.height {
        for x in 0..buffer.area.width {
            let index = (y * buffer.area.width + x) as usize;
            screen.push_str(buffer.content.get(index).map(|c| c.symbol()).unwrap_or(" "));
        }
        screen.push('\n');
    }
    // 宽字符在测试缓冲里每字后带一个空格，比较前先去掉空格
    let compact: String = screen.chars().filter(|c| !c.is_whitespace()).collect();
    assert!(
        compact.contains("表体检"),
        "标题栏应显示「表体检」:\n{screen}"
    );
    assert!(
        compact.contains("表体检"),
        "面板标题应显示表体检:\n{screen}"
    );
    assert!(
        compact.contains("blank_headers"),
        "应列出表头问题:\n{screen}"
    );
    assert!(compact.contains("Enter"), "应显示操作提示:\n{screen}");
}

#[test]
fn report_text_is_copyable_summary() {
    let sheet = sheet_of(vec![
        vec!["#", "", "id"],
        vec!["1", "x", "2"],
        vec!["", "", ""],
        vec!["4", "y", "5"],
    ]);
    let report: HealthReport = check_sheet(&sheet, 1);
    let text = report.to_text();
    assert!(text.contains("# 表体检"), "{text}");
    assert!(text.contains("blank_headers"), "{text}");
    assert!(text.contains("blank_rows"), "{text}");
    assert_eq!(text.lines().count(), report.issues.len() + 2, "{text}");
    // 汇总里带问题分类计数
    assert!(
        report.summary().contains("空表头 1"),
        "{}",
        report.summary()
    );
}

#[test]
fn header_rows_affects_detection() {
    // 2 行表头时，第 2 行的值算表头而不是数据
    let sheet = sheet_of(vec![vec!["#", "#"], vec!["id", "name"], vec!["1", "a"]]);
    assert!(check_sheet(&sheet, 2).is_clean());
    let as_one = check_sheet(&sheet, 1);
    assert_eq!(
        as_one.count_of(IssueKind::BlankHeader),
        0,
        "第 1 行有内容就不算空表头: {:?}",
        as_one.issues
    );
    assert_eq!(as_one.scanned_rows, 3);
    assert_eq!(as_one.header_rows, 1);
}

#[test]
fn health_check_works_on_temp_group_sheet_without_editing() {
    let mut app = app_of(sheet_of(vec![
        vec!["#", "kind"],
        vec!["1", "a"],
        vec!["2", "a"],
    ]));
    app.cursor = CellAddress { row: 0, col: 1 };
    app.open_group_view(lazyxlsx::group::AggKind::Count, None)
        .expect("group");
    let report = app.run_health_check();
    // 分组结果表是「键 + 聚合」两列，结构正常
    assert_eq!(report.scanned_cols, 2, "{:?}", report.issues);
    assert_eq!(app.mode, Mode::Normal, "干净的临时表不开面板");
}
