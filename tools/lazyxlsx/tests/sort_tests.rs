//! 视图态排序（T2.1）测试：排序不改动数据，只改变显示/移动顺序。

use lazyxlsx::app::{apply_action, App, AppAction, SortDirection};
use lazyxlsx::model::{CellAddress, SheetModel, WorkbookModel};

fn app_with_values(values: &[&str]) -> App {
    let cells = values
        .iter()
        .map(|value| vec![String::from(*value)])
        .collect::<Vec<_>>();
    let sheet = SheetModel {
        name: String::from("Sheet1"),
        rows: cells.len(),
        cols: 1,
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
    app.set_viewport(10, 3);
    app
}

fn visual_order(app: &App) -> Vec<String> {
    (0..5)
        .map(|visual| {
            app.workbook.sheets[0]
                .get(CellAddress {
                    row: app.data_row_at(visual),
                    col: 0,
                })
                .unwrap_or("")
                .to_string()
        })
        .collect()
}

#[test]
fn ascending_sort_is_numeric_aware_and_keeps_empty_last() {
    let mut app = app_with_values(&["10", "9", "abc", "", "2"]);
    app.apply_sort(0, SortDirection::Ascending);

    assert!(app.sort_active());
    // 数值感知：2 < 9 < 10（而不是字符串序 "10" < "2" < "9"），文本在数值之后，空值恒最后
    assert_eq!(visual_order(&app), vec!["2", "9", "10", "abc", ""]);
    assert_eq!(app.data_row_at(0), 4);
    assert_eq!(app.visual_row_of(4), 0);
    // 数据本身未被改动
    assert_eq!(
        app.workbook.sheets[0].get(CellAddress { row: 0, col: 0 }),
        Some("10")
    );
}

#[test]
fn descending_sort_reverses_values_but_keeps_empty_last() {
    let mut app = app_with_values(&["10", "9", "abc", "", "2"]);
    app.apply_sort(0, SortDirection::Descending);
    assert_eq!(visual_order(&app), vec!["10", "9", "2", "abc", ""]);
}

#[test]
fn clearing_sort_restores_data_order() {
    let mut app = app_with_values(&["10", "9", "abc", "", "2"]);
    app.apply_sort(0, SortDirection::Ascending);
    app.clear_sort();
    assert!(!app.sort_active());
    assert_eq!(visual_order(&app), vec!["10", "9", "abc", "", "2"]);
    assert_eq!(app.data_row_at(2), 2);
}

#[test]
fn move_follows_visual_order_while_sorted() {
    let mut app = app_with_values(&["10", "9", "abc", "", "2"]);
    app.apply_sort(0, SortDirection::Ascending);
    // 光标在数据行 4（"2"），排序后它是可视第 0 行；向下一步应到可视第 1 行 = 数据行 1（"9"）
    app.cursor = CellAddress { row: 4, col: 0 };
    apply_action(
        &mut app,
        AppAction::Move {
            row_delta: 1,
            col_delta: 0,
        },
    )
    .expect("move");
    assert_eq!(app.cursor.row, 1);
    // 再向下一步 → 可视第 2 行 = 数据行 0（"10"）
    apply_action(
        &mut app,
        AppAction::Move {
            row_delta: 1,
            col_delta: 0,
        },
    )
    .expect("move");
    assert_eq!(app.cursor.row, 0);
}

#[test]
fn entering_edit_resets_view_sort() {
    let mut app = app_with_values(&["10", "9", "abc", "", "2"]);
    app.apply_sort(0, SortDirection::Descending);
    apply_action(&mut app, AppAction::BeginEdit).expect("begin edit");
    assert!(!app.sort_active(), "编辑前应复位排序");
    assert!(app.status.contains("复位排序"));
}

#[test]
fn rendered_grid_follows_sorted_order_when_rows_are_not_frozen() {
    use ratatui::backend::TestBackend;
    use ratatui::Terminal;

    let mut app = app_with_values(&["10", "9", "2", "abc", "5"]);
    // 关掉冻结行，让数据行按排序视图渲染（冻结行永远钉住前 N 行数据）
    app.freeze_enabled = false;
    app.frozen_rows = 0;
    app.frozen_cols = 0;
    app.apply_sort(0, SortDirection::Ascending);
    // 把光标放到排序后的第一行（可视第 0 行），使视口从排序头部开始
    app.cursor = CellAddress {
        row: app.data_row_at(0),
        col: 0,
    };
    app.set_viewport(10, 3);

    let backend = TestBackend::new(24, 12);
    let mut terminal = Terminal::new(backend).expect("terminal");
    terminal
        .draw(|frame| {
            lazyxlsx::tui::draw(frame, &app);
        })
        .expect("draw");

    let buffer = terminal.backend().buffer().clone();
    // 收集「行号列」的可见文本，确认渲染顺序 = 排序顺序（数值升序，空值最后）
    let mut row_labels = Vec::new();
    for y in 0..buffer.area.height {
        let mut line = String::new();
        for x in 0..buffer.area.width {
            let index = (y * buffer.area.width + x) as usize;
            let symbol = buffer
                .content
                .get(index)
                .map(|cell| cell.symbol())
                .unwrap_or(" ");
            line.push_str(symbol);
        }
        if !line.trim().is_empty() {
            row_labels.push(line.trim().to_string());
        }
    }
    let joined = row_labels.join("|");
    let pos2 = joined.find("2").expect("值 2 出现在渲染中");
    let pos9 = joined.find("9").expect("值 9 出现在渲染中");
    let pos10 = joined.find("10").expect("值 10 出现在渲染中");
    assert!(
        pos2 < pos9 && pos9 < pos10,
        "渲染顺序应为 2 < 9 < 10，实际: {joined}"
    );
}
#[test]
fn sort_column_action_sorts_by_cursor_column() {
    let mut app = app_with_values(&["10", "9", "abc", "", "2"]);
    app.cursor = CellAddress { row: 0, col: 0 };
    apply_action(&mut app, AppAction::SortColumn { ascending: true }).expect("sort");
    assert!(app.sort_active());
    assert_eq!(visual_order(&app), vec!["2", "9", "10", "abc", ""]);
    apply_action(&mut app, AppAction::ClearSort).expect("clear");
    assert!(!app.sort_active());
}
