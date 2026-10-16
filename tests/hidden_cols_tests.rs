//! 列隐藏（`h`）是纯视图态 —— 界面上必须常驻提示，否则用户会以为「表少了几列」查不到原因。

use crossterm::event::{Event, KeyCode, KeyEvent, KeyModifiers};
use lazyxlsx::app::{apply_action, App, AppAction, Mode};
use lazyxlsx::input::{map_event, GridGeometry};
use lazyxlsx::model::{SheetModel, WorkbookModel};
use ratatui::backend::TestBackend;
use ratatui::Terminal;

fn app_of(cols: usize) -> App {
    let cells = vec![
        (1..=cols).map(|i| format!("h{i}")).collect::<Vec<_>>(),
        (1..=cols).map(|i| format!("v{i}")).collect::<Vec<_>>(),
    ];
    let sheet = SheetModel {
        name: String::from("Sheet1"),
        rows: cells.len(),
        cols,
        cells,
        active_cell: None,
        top_left_cell: None,
    };
    let mut app = App::new_with_settings(
        WorkbookModel {
            sheets: vec![sheet],
            active_sheet_index: 0,
        },
        None,
    )
    .expect("app");
    app.set_viewport(20, 6);
    app
}

fn render(app: &App) -> String {
    let mut terminal = Terminal::new(TestBackend::new(100, 24)).expect("terminal");
    terminal
        .draw(|frame| {
            lazyxlsx::tui::draw(frame, app);
        })
        .expect("draw");
    let buffer = terminal.backend().buffer().clone();
    let mut screen = String::new();
    for y in 0..buffer.area.height {
        for x in 0..buffer.area.width {
            let index = (y * buffer.area.width + x) as usize;
            screen.push_str(
                buffer
                    .content
                    .get(index)
                    .map(|cell| cell.symbol())
                    .unwrap_or(" "),
            );
        }
        screen.push('\n');
    }
    screen
}

/// 渲染结果去掉所有空白再比：测试缓冲里 CJK 每字占一格并带空格，直接 contains 会永远失配。
fn render_compact(app: &App) -> String {
    render(app).chars().filter(|c| !c.is_whitespace()).collect()
}

fn grid() -> GridGeometry {
    GridGeometry {
        x: 0,
        y: 0,
        row_header_width: 6,
        col_width: 10,
        col_widths: [10; 256],
        col_ids: std::array::from_fn(|i| i),
        row_height: 1,
        visible_rows: 10,
        visible_cols: 5,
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
    }
}

#[test]
fn h_and_u_keys_are_mapped() {
    let key = |code| Event::Key(KeyEvent::new(code, KeyModifiers::NONE));
    assert_eq!(
        map_event(key(KeyCode::Char('h')), Mode::Normal, grid()),
        Some(AppAction::HideColumn)
    );
    assert_eq!(
        map_event(key(KeyCode::Char('U')), Mode::Normal, grid()),
        Some(AppAction::ShowColumns)
    );
}

#[test]
fn hiding_a_column_is_announced_on_the_status_line() {
    let mut app = app_of(6);
    assert_eq!(app.hidden_cols_note(), None, "没隐藏时不能有提示");

    app.cursor.col = 2; // C
    apply_action(&mut app, AppAction::HideColumn).expect("hide C");

    assert_eq!(app.visible_col_count(), 5);
    assert_eq!(
        app.hidden_cols_note().as_deref(),
        Some("⚠ 已隐藏 C 列（U 恢复）")
    );
    let screen = render_compact(&app);
    assert!(
        screen.contains("已隐藏C列"),
        "隐藏列必须在状态行常驻提示（用户看不见列会以为是 bug）\n{screen}"
    );
    assert!(screen.contains("U恢复"), "提示要告诉怎么恢复\n{screen}");
}

#[test]
fn two_hidden_columns_are_listed_by_name_and_restore_clears_the_note() {
    let mut app = app_of(6);
    app.cursor.col = 2; // C
    apply_action(&mut app, AppAction::HideColumn).expect("hide C");
    app.cursor.col = 3; // D
    apply_action(&mut app, AppAction::HideColumn).expect("hide D");

    assert_eq!(app.visible_col_count(), 4);
    assert_eq!(
        app.hidden_cols_note().as_deref(),
        Some("⚠ 已隐藏 C,D 列（U 恢复）")
    );
    let screen = render_compact(&app);
    assert!(screen.contains("已隐藏C,D列"), "要写明是哪几列\n{screen}");

    apply_action(&mut app, AppAction::ShowColumns).expect("show all");
    assert_eq!(app.visible_col_count(), 6, "U 应恢复全部列");
    assert_eq!(app.hidden_cols_note(), None);
    let screen = render_compact(&app);
    assert!(!screen.contains("已隐藏"), "恢复后提示要消失\n{screen}");
}

#[test]
fn more_than_four_hidden_columns_fall_back_to_a_count() {
    let mut app = app_of(8);
    for col in [1usize, 2, 3, 4, 5] {
        app.cursor.col = col;
        apply_action(&mut app, AppAction::HideColumn).expect("hide");
    }
    assert_eq!(
        app.hidden_cols_note().as_deref(),
        Some("⚠ 已隐藏 5 列（U 恢复）"),
        "列太多时退回计数，避免状态行被撑爆"
    );
}

#[test]
fn reordered_columns_show_up_in_the_view_badge() {
    let mut app = app_of(4);
    app.cursor.col = 1;
    app.move_current_column(1).expect("move");
    let badge = app.view_badge();
    assert!(
        badge.contains("列序已调整"),
        "列重排也是看不见的视图态，也要有徽标（现在是 {badge:?}）"
    );
    let screen = render_compact(&app);
    assert!(screen.contains("列序已调整"), "徽标要渲染出来\n{screen}");
}
