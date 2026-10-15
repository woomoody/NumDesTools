//! 列隐藏 / 重排（T3.3）测试：视图态，不改动数据，也不写回文件。

use lazyxlsx::app::{apply_action_with_clipboard, App, AppAction, Mode, SortDirection};
use lazyxlsx::clipboard::{Clipboard, ClipboardError};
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
    sheet(vec![
        vec!["A1", "B1", "C1", "D1"],
        vec!["A2", "B2", "C2", "D2"],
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
fn hide_column_removes_it_from_visible_sequence() {
    let mut app = app_of(sample());
    let mut clipboard = TestClipboard::default();
    app.cursor = CellAddress { row: 0, col: 1 };

    apply_action_with_clipboard(&mut app, AppAction::HideColumn, &mut clipboard).expect("hide");
    assert!(app.view.hidden_cols.contains(&1));
    assert_eq!(app.visible_col_count(), 3);
    assert_eq!(app.data_col_at(0), Some(0));
    assert_eq!(app.data_col_at(1), Some(2), "第 2 个可见列应是 D 之外的 C");
    assert_eq!(app.visual_col_of(2), Some(1));
    assert_eq!(app.visual_col_of(1), None, "被隐藏的列没有可视位置");
    assert_ne!(app.cursor.col, 1, "光标必须离开被隐藏的列");
    assert!(app.status.contains("已隐藏"), "状态: {}", app.status);

    // 源数据未被改动
    assert_eq!(app.workbook.sheets[0].cols, 4);
    assert_eq!(app.workbook.sheets[0].cells[0][1], "B1");
}

#[test]
fn cannot_hide_last_visible_column() {
    let mut app = app_of(sheet(vec![vec!["only"]]));
    let mut clipboard = TestClipboard::default();
    apply_action_with_clipboard(&mut app, AppAction::HideColumn, &mut clipboard).expect("hide");
    assert!(app.status.contains("只剩一列"), "状态: {}", app.status);
    assert!(app.view.hidden_cols.is_empty());
    assert_eq!(app.visible_col_count(), 1);
}

#[test]
fn show_all_columns_restores_everything() {
    let mut app = app_of(sample());
    let mut clipboard = TestClipboard::default();
    app.cursor = CellAddress { row: 0, col: 0 };
    app.hide_current_column().expect("hide A");
    app.cursor = CellAddress { row: 0, col: 1 };
    app.hide_current_column().expect("hide B");
    assert_eq!(app.visible_col_count(), 2);
    assert_eq!(app.view.hidden_cols.len(), 2);

    apply_action_with_clipboard(&mut app, AppAction::ShowColumns, &mut clipboard).expect("show");
    assert!(app.view.hidden_cols.is_empty());
    assert_eq!(app.visible_col_count(), 4);
    assert!(
        app.status.contains("已取消隐藏 2 列"),
        "状态: {}",
        app.status
    );
    // 恢复后再按 U 应给出提示而非报错
    apply_action_with_clipboard(&mut app, AppAction::ShowColumns, &mut clipboard).expect("show");
    assert!(app.status.contains("没有隐藏的列"), "状态: {}", app.status);
}

#[test]
fn move_column_reorders_view_only() {
    let mut app = app_of(sample());
    let mut clipboard = TestClipboard::default();
    app.cursor = CellAddress { row: 0, col: 0 };

    apply_action_with_clipboard(&mut app, AppAction::MoveColumn { delta: 1 }, &mut clipboard)
        .expect("move right");
    assert_eq!(app.view.col_order, vec![1, 0, 2, 3], "A 列应移到第 2 位");
    assert_eq!(app.data_col_at(0), Some(1));
    assert!(app.status.contains("第 2 位"), "状态: {}", app.status);
    // 数据没动
    assert_eq!(app.workbook.sheets[0].cells[0][0], "A1");

    apply_action_with_clipboard(
        &mut app,
        AppAction::MoveColumn { delta: -1 },
        &mut clipboard,
    )
    .expect("move left");
    assert!(app.view.col_order.is_empty(), "移回原位后回到恒等表示");

    // 边界：最右不能再右移
    app.cursor = CellAddress { row: 0, col: 3 };
    apply_action_with_clipboard(&mut app, AppAction::MoveColumn { delta: 1 }, &mut clipboard)
        .expect("move right edge");
    assert!(app.status.contains("已经在最右"), "状态: {}", app.status);
    assert!(app.view.col_order.is_empty());
}

#[test]
fn colmove_command_moves_named_column() {
    let mut app = app_of(sample());
    let mut clipboard = TestClipboard::default();

    fn run(app: &mut App, clipboard: &mut TestClipboard, line: &str) {
        apply_action_with_clipboard(app, AppAction::CommandBegin, clipboard).expect("begin");
        for c in line.chars() {
            apply_action_with_clipboard(app, AppAction::CommandChar(c), clipboard).expect("char");
        }
        apply_action_with_clipboard(app, AppAction::CommandSubmit, clipboard).expect("submit");
    }

    run(&mut app, &mut clipboard, "colmove D -1");
    assert_eq!(app.view.col_order, vec![0, 1, 3, 2], "D 列左移一位");
    assert!(
        app.status.contains("D 列已移到第 3 位"),
        "状态: {}",
        app.status
    );

    run(&mut app, &mut clipboard, "colmove D");
    assert!(app.status.contains("需要偏移"), "状态: {}", app.status);
    run(&mut app, &mut clipboard, "colmove 9 1");
    assert!(
        app.status.contains("无法识别的列名"),
        "状态: {}",
        app.status
    );
}

#[test]
fn hidden_columns_are_excluded_from_export() {
    use std::fs;
    use tempfile::TempDir;

    let dir = TempDir::new().expect("tmpdir");
    let workbook_path = dir.path().join("book.xlsx");
    fs::write(&workbook_path, b"stub").expect("seed");

    let mut app = app_of(sample());
    app.set_workbook_path(&workbook_path);
    let mut clipboard = TestClipboard::default();
    app.cursor = CellAddress { row: 0, col: 1 };
    app.hide_current_column().expect("hide B");

    apply_action_with_clipboard(&mut app, AppAction::ExportView, &mut clipboard).expect("export");
    let exported = fs::read_to_string(dir.path().join("book.view.tsv")).expect("exported");
    assert!(!exported.contains("B1"), "隐藏列不应导出: {exported}");
    assert!(exported.contains("A1") && exported.contains("C1"));
    assert_eq!(
        exported.lines().next().unwrap().split('\t').count(),
        3,
        "导出应只有 3 列"
    );
}

#[test]
fn hidden_and_reordered_state_resets_on_sheet_switch() {
    let mut app = App::new_with_settings(
        WorkbookModel {
            sheets: vec![sample(), sheet(vec![vec!["x", "y", "z"]])],
            active_sheet_index: 0,
        },
        None,
    )
    .expect("app");
    app.set_viewport(10, 4);
    let mut clipboard = TestClipboard::default();

    app.cursor = CellAddress { row: 0, col: 0 };
    app.hide_current_column().expect("hide");
    app.cursor = CellAddress { row: 0, col: 1 };
    app.move_current_column(1).expect("move");
    assert!(!app.view.hidden_cols.is_empty() || !app.view.col_order.is_empty());

    apply_action_with_clipboard(&mut app, AppAction::SheetNext, &mut clipboard).expect("next");
    assert!(app.view.hidden_cols.is_empty(), "切表应清除列隐藏");
    assert!(app.view.col_order.is_empty(), "切表应清除列重排");
    assert_eq!(app.visible_col_count(), 3);
}

#[test]
fn frozen_columns_follow_visible_order() {
    let mut app = app_of(sample());
    app.frozen_cols = 2;
    app.freeze_enabled = true;
    app.cursor = CellAddress { row: 0, col: 0 };
    app.hide_current_column().expect("hide A");
    // 冻结列是「可见序列」的前 2 列 -> 数据列 B 与 C
    assert_eq!(app.data_col_at(0), Some(1));
    assert_eq!(app.data_col_at(1), Some(2));
    assert_eq!(app.data_col_at(2), Some(3));
}

#[test]
fn columns_and_row_filters_compose() {
    let mut app = app_of(sample());
    app.apply_filter(0, "^A1$").expect("filter");
    app.apply_sort(0, SortDirection::Ascending);
    app.cursor = CellAddress { row: 0, col: 2 };
    app.hide_current_column().expect("hide C");

    assert_eq!(app.view.visible_rows, 1, "行筛选不受列操作影响");
    assert_eq!(app.visible_col_count(), 3);
    assert_eq!(app.data_col_at(2), Some(3), "隐藏 C 后第 3 个可见列是 D");
}

#[test]
fn render_skips_hidden_columns_and_follows_order() {
    use ratatui::backend::TestBackend;
    use ratatui::Terminal;

    let mut app = app_of(sample());
    app.frozen_rows = 0;
    app.frozen_cols = 0;
    app.freeze_enabled = false;
    app.set_viewport(10, 4);
    app.cursor = CellAddress { row: 0, col: 2 };
    app.hide_current_column().expect("hide C");

    let render = |app: &App| {
        let mut terminal = Terminal::new(TestBackend::new(80, 14)).expect("terminal");
        terminal
            .draw(|frame| {
                lazyxlsx::tui::draw(frame, app);
            })
            .expect("draw");
        let text: String = terminal
            .backend()
            .buffer()
            .content
            .iter()
            .map(|cell| cell.symbol())
            .collect();
        text.chars()
            .filter(|c| !c.is_whitespace())
            .collect::<String>()
    };

    let text = render(&app);
    assert!(!text.contains("C1"), "隐藏列的单元格不应渲染: {text}");
    assert!(text.contains("A1") && text.contains("B1") && text.contains("D1"));
    // 表头顺序：A B D（C 消失）
    let a = text.find('A').expect("A 表头");
    let b = text.find('B').expect("B 表头");
    let d = text.rfind('D').expect("D 表头");
    assert!(a < b && b < d, "表头顺序应保持 A < B < D: {text}");
}

#[test]
fn column_key_mapping() {
    use crossterm::event::{Event, KeyCode, KeyEvent, KeyModifiers};
    use lazyxlsx::input::{map_event, GridGeometry};

    let grid = GridGeometry {
        x: 0,
        y: 0,
        row_header_width: 6,
        col_width: 10,
        col_widths: [10; 256],
        col_ids: std::array::from_fn(|i| i),
        row_height: 1,
        visible_rows: 10,
        visible_cols: 4,
        frozen_rows: 0,
        frozen_cols: 0,
        row_offset: 0,
        col_offset: 0,
        picker_active: false,
        picker_x: 0,
        picker_y: 0,
        picker_width: 0,
        picker_height: 0,
        picker_list_y: 0,
        picker_visible_rows: 0,
        picker_items_len: 0,
        picker_window_start: 0,
        picker_selected: 0,
    };
    let press = |code: KeyCode| {
        map_event(
            Event::Key(KeyEvent::new(code, KeyModifiers::NONE)),
            Mode::Normal,
            grid,
        )
    };
    assert_eq!(press(KeyCode::Char('h')), Some(AppAction::HideColumn));
    assert_eq!(press(KeyCode::Char('U')), Some(AppAction::ShowColumns));
    assert_eq!(
        press(KeyCode::Char('<')),
        Some(AppAction::MoveColumn { delta: -1 })
    );
    assert_eq!(
        press(KeyCode::Char('>')),
        Some(AppAction::MoveColumn { delta: 1 })
    );

    // 鼠标点击按映射落到正确的数据列
    let mapped = GridGeometry {
        col_ids: {
            let mut ids = [0usize; 256];
            ids[0] = 5;
            ids[1] = 7;
            ids
        },
        ..grid
    };
    assert_eq!(mapped.col_at(0), 5);
    assert_eq!(mapped.col_at(1), 7);
}
