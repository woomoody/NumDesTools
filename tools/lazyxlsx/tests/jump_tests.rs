//! 跳转增强（T2.4）测试：Ctrl+Home/End、行首/行尾、下一个非空边界。

use lazyxlsx::app::{apply_action, App, AppAction};
use lazyxlsx::model::{CellAddress, SheetModel, WorkbookModel};

fn sheet_with(rows: usize, cols: usize, filled: &[(usize, usize, &str)]) -> SheetModel {
    let mut cells = vec![vec![String::new(); cols]; rows];
    for (row, col, value) in filled {
        cells[*row][*col] = String::from(*value);
    }
    SheetModel {
        name: String::from("Sheet1"),
        rows,
        cols,
        cells,
        active_cell: None,
        top_left_cell: None,
    }
}

fn app(sheet: SheetModel) -> App {
    let mut app = App::new_with_settings(
        WorkbookModel {
            sheets: vec![sheet],
            active_sheet_index: 0,
        },
        None,
    )
    .expect("app");
    app.freeze_enabled = false;
    app.frozen_rows = 0;
    app.frozen_cols = 0;
    app.set_viewport(10, 4);
    app
}

#[test]
fn last_non_empty_cell_finds_sheet_tail() {
    let mut app = app(sheet_with(
        50,
        5,
        &[(0, 0, "A1"), (49, 3, "D50"), (20, 4, "E21")],
    ));
    assert_eq!(
        app.last_non_empty_cell(),
        Some(CellAddress { row: 49, col: 3 })
    );
    apply_action(&mut app, AppAction::LastCell).expect("last cell");
    assert_eq!(app.cursor, CellAddress { row: 49, col: 3 });
    assert!(app.status.contains("D50"), "状态: {}", app.status);

    apply_action(&mut app, AppAction::FirstCell).expect("first cell");
    assert_eq!(app.cursor, CellAddress { row: 0, col: 0 });
}

#[test]
fn last_cell_on_empty_sheet_reports_hint() {
    let mut app = app(sheet_with(5, 3, &[]));
    assert_eq!(app.last_non_empty_cell(), None);
    apply_action(&mut app, AppAction::LastCell).expect("last cell");
    assert!(
        app.status.contains("没有非空单元格"),
        "状态: {}",
        app.status
    );
}

#[test]
fn row_start_and_row_end_use_last_non_empty_column() {
    let mut app = app(sheet_with(
        4,
        6,
        &[(1, 0, "a"), (1, 2, "b"), (1, 3, "c"), (2, 0, "only")],
    ));
    app.cursor = CellAddress { row: 1, col: 5 };
    apply_action(&mut app, AppAction::RowEnd).expect("row end");
    assert_eq!(app.cursor, CellAddress { row: 1, col: 3 });

    apply_action(&mut app, AppAction::RowStart).expect("row start");
    assert_eq!(app.cursor, CellAddress { row: 1, col: 0 });

    // 整行只有第一列有内容时，行尾回落到第 0 列
    app.cursor = CellAddress { row: 2, col: 4 };
    apply_action(&mut app, AppAction::RowEnd).expect("row end 2");
    assert_eq!(app.cursor, CellAddress { row: 2, col: 0 });
}

#[test]
fn jump_non_empty_skips_blank_runs() {
    let mut app = app(sheet_with(3, 8, &[(0, 0, "a"), (0, 4, "b"), (0, 7, "c")]));
    app.cursor = CellAddress { row: 0, col: 0 };
    // 前进：跳过 1..=3 的空格块，落在第 4 列
    apply_action(&mut app, AppAction::JumpNonEmpty { forward: true }).expect("fwd");
    assert_eq!(app.cursor.col, 4);
    apply_action(&mut app, AppAction::JumpNonEmpty { forward: true }).expect("fwd");
    assert_eq!(app.cursor.col, 7);
    // 已到最后一个非空：前进不动并提示
    apply_action(&mut app, AppAction::JumpNonEmpty { forward: true }).expect("fwd");
    assert_eq!(app.cursor.col, 7);
    assert!(
        app.status.contains("没有非空单元格"),
        "状态: {}",
        app.status
    );
    // 后退回到第 4 列，再回第 0 列
    apply_action(&mut app, AppAction::JumpNonEmpty { forward: false }).expect("back");
    assert_eq!(app.cursor.col, 4);
    apply_action(&mut app, AppAction::JumpNonEmpty { forward: false }).expect("back");
    assert_eq!(app.cursor.col, 0);
    apply_action(&mut app, AppAction::JumpNonEmpty { forward: false }).expect("back");
    assert_eq!(app.cursor.col, 0, "已到行首，不应移动");
}

#[test]
fn last_cell_scrolls_cursor_into_view() {
    let mut app = app(sheet_with(200, 6, &[(199, 5, "corner")]));
    apply_action(&mut app, AppAction::LastCell).expect("last cell");
    assert_eq!(app.cursor, CellAddress { row: 199, col: 5 });
    // 光标必须在可见范围内（含冻结行 0 的情况）
    assert!(
        app.cursor.row >= app.row_offset,
        "cursor.row={} row_offset={}",
        app.cursor.row,
        app.row_offset
    );
    assert!(
        app.cursor.row < app.row_offset + app.viewport_rows,
        "cursor.row={} row_offset={} viewport={}",
        app.cursor.row,
        app.row_offset,
        app.viewport_rows
    );
    assert!(
        app.cursor.col < app.col_offset + app.viewport_cols,
        "列也应在可见范围内"
    );
}

#[test]
fn last_cell_tolerates_unloaded_tail_rows() {
    // 懒加载场景：rows 报 100，但只物化了前 5 行
    let mut sheet = sheet_with(5, 3, &[(4, 2, "loaded-tail")]);
    sheet.rows = 100;
    let mut app = app(sheet);
    assert_eq!(
        app.last_non_empty_cell(),
        Some(CellAddress { row: 4, col: 2 }),
        "只应扫描已加载的行"
    );
    apply_action(&mut app, AppAction::LastCell).expect("last cell");
    assert_eq!(app.cursor, CellAddress { row: 4, col: 2 });
}

#[test]
fn keys_map_to_jump_actions() {
    use crossterm::event::Event;
    use crossterm::event::{KeyCode, KeyEvent, KeyModifiers};
    use lazyxlsx::input::{map_event, GridGeometry};

    let geometry = GridGeometry {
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

    let ctrl = |code| {
        map_event(
            Event::Key(KeyEvent::new(code, KeyModifiers::CONTROL)),
            lazyxlsx::app::Mode::Normal,
            geometry,
        )
    };
    let plain = |code| {
        map_event(
            Event::Key(KeyEvent::new(code, KeyModifiers::NONE)),
            lazyxlsx::app::Mode::Normal,
            geometry,
        )
    };
    assert_eq!(ctrl(KeyCode::Home), Some(AppAction::FirstCell));
    assert_eq!(ctrl(KeyCode::End), Some(AppAction::LastCell));
    assert_eq!(
        ctrl(KeyCode::Left),
        Some(AppAction::JumpNonEmpty { forward: false })
    );
    assert_eq!(
        ctrl(KeyCode::Right),
        Some(AppAction::JumpNonEmpty { forward: true })
    );
    assert_eq!(plain(KeyCode::Home), Some(AppAction::RowStart));
    assert_eq!(plain(KeyCode::End), Some(AppAction::RowEnd));
}
