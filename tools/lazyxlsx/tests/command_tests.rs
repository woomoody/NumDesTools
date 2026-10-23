//! 命令模式（T2.7）测试：`:` 命令复用现有能力，模式切换与错误提示明确。

use lazyxlsx::app::{apply_action_with_clipboard, App, AppAction, Mode, SortDirection};
use lazyxlsx::clipboard::{Clipboard, ClipboardError};
use lazyxlsx::model::{CellAddress, SheetModel, WorkbookModel};
use tempfile::TempDir;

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

fn app_of(rows: Vec<Vec<&str>>) -> App {
    let mut app = App::new_with_settings(
        WorkbookModel {
            sheets: vec![sheet(rows)],
            active_sheet_index: 0,
        },
        None,
    )
    .expect("app");
    app.freeze_enabled = false;
    app.frozen_rows = 0;
    app.frozen_cols = 0;
    app.set_viewport(10, 5);
    app
}

/// 通过真实按键流执行一条命令：`:` → 字符 → Enter
fn run_command(app: &mut App, clipboard: &mut TestClipboard, line: &str) {
    apply_action_with_clipboard(app, AppAction::CommandBegin, clipboard).expect("begin");
    for c in line.chars() {
        apply_action_with_clipboard(app, AppAction::CommandChar(c), clipboard).expect("char");
    }
    apply_action_with_clipboard(app, AppAction::CommandSubmit, clipboard).expect("submit");
}

#[test]
fn colon_enters_command_mode_and_esc_cancels() {
    let mut app = app_of(vec![vec!["a"]]);
    let mut clipboard = TestClipboard::default();
    apply_action_with_clipboard(&mut app, AppAction::CommandBegin, &mut clipboard).expect("begin");
    assert_eq!(app.mode, Mode::Command);
    for c in "sort".chars() {
        apply_action_with_clipboard(&mut app, AppAction::CommandChar(c), &mut clipboard)
            .expect("char");
    }
    assert_eq!(app.command_buffer, "sort");
    apply_action_with_clipboard(&mut app, AppAction::CommandBackspace, &mut clipboard)
        .expect("backspace");
    assert_eq!(app.command_buffer, "sor");

    apply_action_with_clipboard(&mut app, AppAction::CommandCancel, &mut clipboard)
        .expect("cancel");
    assert_eq!(app.mode, Mode::Normal);
    assert!(app.command_buffer.is_empty());
    assert!(app.status.contains("已取消命令"), "状态: {}", app.status);
}

#[test]
fn sort_command_accepts_column_and_direction() {
    let mut app = app_of(vec![vec!["3", "c"], vec!["1", "a"], vec!["2", "b"]]);
    let mut clipboard = TestClipboard::default();

    run_command(&mut app, &mut clipboard, "sort desc");
    assert_eq!(app.mode, Mode::Normal);
    assert!(app.sort_active());
    let order: Vec<&str> = (0..3)
        .map(|visual| {
            app.workbook.sheets[0]
                .get(CellAddress {
                    row: app.data_row_at(visual),
                    col: 0,
                })
                .unwrap_or("")
        })
        .collect();
    assert_eq!(order, vec!["3", "2", "1"], "当前列降序");

    run_command(&mut app, &mut clipboard, "sort B asc");
    let order_b: Vec<&str> = (0..3)
        .map(|visual| {
            app.workbook.sheets[0]
                .get(CellAddress {
                    row: app.data_row_at(visual),
                    col: 1,
                })
                .unwrap_or("")
        })
        .collect();
    assert_eq!(order_b, vec!["a", "b", "c"], "按 B 列升序");
    assert_eq!(app.view.sort.map(|spec| spec.0), Some(1));
}

#[test]
fn filter_and_clear_commands_work() {
    let mut app = app_of(vec![vec!["keep"], vec!["drop"], vec!["keep"]]);
    let mut clipboard = TestClipboard::default();

    run_command(&mut app, &mut clipboard, "filter ^keep$");
    assert_eq!(app.view.visible_rows, 2);

    run_command(&mut app, &mut clipboard, "clear");
    assert!(!app.view_active());
    assert_eq!(app.view.visible_rows, 3);

    // 非法正则给出提示且不改变视图
    run_command(&mut app, &mut clipboard, "filter [");
    assert!(app.status.contains("正则无效"), "状态: {}", app.status);
}

#[test]
fn freeze_and_goto_commands_work() {
    let mut app = app_of(vec![
        vec!["a", "b", "c"],
        vec!["d", "e", "f"],
        vec!["g", "h", "i"],
        vec!["j", "k", "l"],
    ]);
    let mut clipboard = TestClipboard::default();

    run_command(&mut app, &mut clipboard, "freeze 2");
    assert!(app.freeze_enabled);
    assert_eq!(app.frozen_rows, 2);
    assert!(app.status.contains("已冻结前 2 行"), "状态: {}", app.status);

    run_command(&mut app, &mut clipboard, "freeze abc");
    assert!(app.status.contains("需要行数"), "状态: {}", app.status);

    run_command(&mut app, &mut clipboard, "goto C2");
    assert_eq!(app.cursor, CellAddress { row: 1, col: 2 });
    run_command(&mut app, &mut clipboard, "goto zzz");
    assert!(
        app.status.contains("需要 A1 形式地址"),
        "状态: {}",
        app.status
    );
}

#[test]
fn save_commands_set_existing_save_flags() {
    let mut app = app_of(vec![vec!["before"]]);
    let mut clipboard = TestClipboard::default();

    run_command(&mut app, &mut clipboard, "w");
    assert!(
        app.save_requested,
        ":w 应触发现有保存链（与 Ctrl+S 同一标志）"
    );
    assert!(!app.quit_after_save, ":w 不应退出");
    assert!(!app.save_in_place, ":w 默认是安全另存");
    assert!(app.status.contains("另存"), "状态: {}", app.status);

    run_command(&mut app, &mut clipboard, "wq");
    assert!(
        app.save_requested && app.quit_after_save,
        ":wq 应保存并退出"
    );
    assert!(!app.save_in_place, ":wq 默认也是安全另存");
}

#[test]
fn quit_commands_map_to_quit_flow() {
    let mut app = app_of(vec![vec!["a"]]);
    let mut clipboard = TestClipboard::default();

    app.dirty = true;
    run_command(&mut app, &mut clipboard, "q");
    assert_eq!(app.mode, Mode::QuitConfirm, "脏文件退出应先确认");
    assert!(!app.quit_requested);

    // 退出确认框里按 n 取消（回到 Normal），再执行 :q!
    apply_action_with_clipboard(&mut app, AppAction::ConfirmQuit(false), &mut clipboard)
        .expect("cancel quit");
    assert_eq!(app.mode, Mode::Normal);
    run_command(&mut app, &mut clipboard, "q!");
    assert!(app.quit_requested, ":q! 应直接放弃并退出");
}

#[test]
fn export_command_writes_file_via_shared_helper() {
    let dir = TempDir::new().expect("tmpdir");
    let workbook_path = dir.path().join("book.xlsx");
    std::fs::write(&workbook_path, b"stub").expect("seed");

    let mut app = app_of(vec![vec!["A", "B"], vec!["1", "2"]]);
    app.set_workbook_path(&workbook_path);
    let mut clipboard = TestClipboard::default();

    run_command(&mut app, &mut clipboard, "export");
    assert!(
        dir.path().join("book.view.tsv").exists(),
        ":export 应写出视图文件"
    );
    assert_eq!(clipboard.text, "A\tB\n1\t2\n");
    assert!(app.status.contains("已导出"), "状态: {}", app.status);
}

#[test]
fn unknown_command_reports_hint_and_returns_to_normal() {
    let mut app = app_of(vec![vec!["a"]]);
    let mut clipboard = TestClipboard::default();
    run_command(&mut app, &mut clipboard, "nope");
    assert_eq!(app.mode, Mode::Normal);
    assert!(app.status.contains("未知命令"), "状态: {}", app.status);
    assert!(
        app.status.contains(":help"),
        "应提示查看帮助: {}",
        app.status
    );
}

#[test]
fn empty_command_is_reported() {
    let mut app = app_of(vec![vec!["a"]]);
    let mut clipboard = TestClipboard::default();
    run_command(&mut app, &mut clipboard, "   ");
    assert!(app.status.contains("空命令"), "状态: {}", app.status);
}

#[test]
fn status_and_title_show_command_mode() {
    use ratatui::backend::TestBackend;
    use ratatui::Terminal;

    let mut app = app_of(vec![vec!["a", "b"]]);
    app.mode = Mode::Command;
    app.command_buffer = String::from("sort desc");
    app.caret_visible = false;
    let mut terminal = Terminal::new(TestBackend::new(70, 14)).expect("terminal");
    terminal
        .draw(|frame| {
            lazyxlsx::tui::draw(frame, &app);
        })
        .expect("draw");
    let text: String = terminal
        .backend()
        .buffer()
        .content
        .iter()
        .map(|cell| cell.symbol())
        .collect();
    let squeezed: String = text.chars().filter(|c| !c.is_whitespace()).collect();
    assert!(squeezed.contains("命令"), "标题应显示「命令」: {squeezed}");
    assert!(
        squeezed.contains(":sortdesc"),
        "状态栏应回显命令缓冲: {squeezed}"
    );
}

#[test]
fn command_sort_direction_defaults_to_ascending() {
    let mut app = app_of(vec![vec!["2"], vec!["1"]]);
    let mut clipboard = TestClipboard::default();
    run_command(&mut app, &mut clipboard, "sort");
    assert_eq!(
        app.view.sort.map(|spec| spec.1),
        Some(SortDirection::Ascending),
        "默认升序"
    );
}

fn typed_app(path: Option<&std::path::Path>) -> App {
    let mut app = app_of(vec![
        vec!["#", "name", "n"],
        vec!["", "名", "数"],
        vec!["", "string", "int"],
        vec!["1", "a", "5"],
        vec!["2", "b", "7"],
    ]);
    if let Some(p) = path {
        app.set_workbook_path(p);
    }
    app
}

#[test]
fn addrow_appends_row_with_next_id_and_supports_undo() {
    let mut app = typed_app(None);
    let mut clipboard = TestClipboard::default();
    run_command(&mut app, &mut clipboard, "addrow");
    let sheet = app.workbook.sheet(0).expect("sheet");
    assert_eq!(sheet.rows, 6);
    assert_eq!(sheet.cells[5], vec!["3", "", ""]);
    assert_eq!(app.cursor, CellAddress { row: 5, col: 1 });
    assert!(app.dirty);
    apply_action_with_clipboard(&mut app, AppAction::Undo, &mut clipboard).expect("undo");
    assert_eq!(app.workbook.sheet(0).expect("sheet").rows, 5);
}

#[test]
fn addrow_is_refused_on_sorted_view_and_temp_sheet_keeps_model_untouched() {
    let mut app = typed_app(None);
    let mut clipboard = TestClipboard::default();
    run_command(&mut app, &mut clipboard, "sort B desc");
    run_command(&mut app, &mut clipboard, "addrow");
    assert_eq!(app.workbook.sheet(0).expect("sheet").rows, 5);
    assert!(app.status.contains("排序"), "{}", app.status);
}
