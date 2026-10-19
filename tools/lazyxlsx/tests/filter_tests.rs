//! 列筛选（T2.2）测试：筛选为视图态，只影响可见行/渲染，不改动数据。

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
    app.freeze_enabled = false;
    app.frozen_rows = 0;
    app.frozen_cols = 0;
    app.set_viewport(10, 3);
    app
}

fn visible_values(app: &App) -> Vec<String> {
    (0..app.view.visible_rows)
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
fn filter_keeps_only_matching_rows() {
    let mut app = app_with_values(&["apple", "Banana", "apricot", "", "cherry"]);
    let matches = app.apply_filter(0, "ap").expect("filter");
    assert_eq!(matches, 2);
    assert_eq!(visible_values(&app), vec!["apple", "apricot"]);
    assert!(app.view_active());
    assert!(app.row_hidden(1));
    assert!(!app.row_hidden(0));
    assert!(app.status.contains("筛选"));
    // 数据未被改动
    assert_eq!(app.workbook.sheets[0].rows, 5);
    assert_eq!(
        app.workbook.sheets[0].get(CellAddress { row: 1, col: 0 }),
        Some("Banana")
    );
}

#[test]
fn filter_is_case_insensitive_and_regex_capable() {
    let mut app = app_with_values(&["Banana", "banana split", "BANANA", "cherry"]);
    assert_eq!(app.apply_filter(0, "banana").expect("filter"), 3);
    // 正则锚点（不区分大小写：Banana 与 BANANA 都命中）
    assert_eq!(app.apply_filter(0, "^banana$").expect("filter"), 2);
}

#[test]
fn invalid_regex_is_reported_and_keeps_previous_view() {
    let mut app = app_with_values(&["a", "b"]);
    let err = app.apply_filter(0, "[").expect_err("非法正则应报错");
    assert!(!err.is_empty());
    assert!(!app.view_active(), "非法正则不应改变视图状态");
    assert_eq!(app.view.visible_rows, 0);
}

#[test]
fn empty_pattern_clears_filter() {
    let mut app = app_with_values(&["a", "b", "c"]);
    app.apply_filter(0, "a").expect("filter");
    assert_eq!(app.view.visible_rows, 1);
    app.apply_filter(0, "  ").expect("clear");
    assert!(!app.view_active());
}

#[test]
fn filter_and_sort_compose() {
    let mut app = app_with_values(&["10", "9", "2", "abc"]);
    app.apply_filter(0, r"^\d+$").expect("filter");
    assert_eq!(visible_values(&app), vec!["10", "9", "2"]);
    app.apply_sort(0, SortDirection::Descending);
    assert_eq!(visible_values(&app), vec!["10", "9", "2"]);
    app.apply_sort(0, SortDirection::Ascending);
    assert_eq!(visible_values(&app), vec!["2", "9", "10"]);
    // 排序不破坏筛选
    assert_eq!(app.view.visible_rows, 3);
}

#[test]
fn clear_view_drops_filter_and_sort() {
    let mut app = app_with_values(&["10", "9", "2"]);
    app.apply_filter(0, r"^\d$").expect("filter");
    app.apply_sort(0, SortDirection::Ascending);
    app.clear_view();
    assert!(!app.view_active());
    assert_eq!(app.view.visible_rows, 3);
    assert_eq!(visible_values(&app), vec!["10", "9", "2"]);
}

#[test]
fn move_skips_hidden_rows() {
    let mut app = app_with_values(&["a", "b", "a", "c"]);
    app.apply_filter(0, "a").expect("filter");
    app.cursor = CellAddress { row: 0, col: 0 };
    apply_action(
        &mut app,
        AppAction::Move {
            row_delta: 1,
            col_delta: 0,
        },
    )
    .expect("move");
    assert_eq!(app.cursor.row, 2, "应跳过被筛掉的第 1 行");
    apply_action(
        &mut app,
        AppAction::Move {
            row_delta: -1,
            col_delta: 0,
        },
    )
    .expect("move");
    assert_eq!(app.cursor.row, 0);
}

#[test]
fn zero_match_filter_reports_zero_rows() {
    let mut app = app_with_values(&["a", "b"]);
    let matches = app.apply_filter(0, "zzz").expect("filter");
    assert_eq!(matches, 0);
    assert_eq!(app.view.visible_rows, 0);
    assert!(app.row_hidden(0) && app.row_hidden(1));
}

#[test]
fn filter_mode_keys_apply_and_cancel() {
    let mut app = app_with_values(&["apple", "banana"]);
    apply_action(&mut app, AppAction::FilterBegin).expect("begin");
    assert_eq!(app.mode, lazyxlsx::app::Mode::Filter);
    for c in "ban".chars() {
        apply_action(&mut app, AppAction::FilterChar(c)).expect("char");
    }
    assert_eq!(app.filter_buffer, "ban");
    apply_action(&mut app, AppAction::FilterBackspace).expect("backspace");
    assert_eq!(app.filter_buffer, "ba");
    apply_action(&mut app, AppAction::FilterSubmit).expect("submit");
    assert_eq!(app.mode, lazyxlsx::app::Mode::Normal);
    assert_eq!(visible_values(&app), vec!["banana"]);

    // Esc 取消不改变已有筛选
    apply_action(&mut app, AppAction::FilterBegin).expect("begin");
    apply_action(&mut app, AppAction::FilterChar('x')).expect("char");
    apply_action(&mut app, AppAction::FilterCancel).expect("cancel");
    assert_eq!(app.mode, lazyxlsx::app::Mode::Normal);
    assert_eq!(visible_values(&app), vec!["banana"]);
}

#[test]
fn status_bar_shows_active_filter_badge() {
    use ratatui::backend::TestBackend;
    use ratatui::Terminal;

    let mut app = app_with_values(&["apple", "banana", "apricot"]);
    app.apply_filter(0, "ap").expect("filter");
    app.apply_sort(0, SortDirection::Ascending);

    let mut terminal = Terminal::new(TestBackend::new(60, 12)).expect("terminal");
    terminal
        .draw(|frame| {
            lazyxlsx::tui::draw(frame, &app);
        })
        .expect("draw");
    let buffer = terminal.backend().buffer().clone();
    let text: String = buffer.content.iter().map(|cell| cell.symbol()).collect();
    // 宽字符在 buffer 中占两个单元，拼接后会夹入空格，比较前先压缩空白
    let squeezed: String = text.chars().filter(|c| !c.is_whitespace()).collect();

    assert!(
        squeezed.contains("筛选A列~/ap/"),
        "状态栏应常显筛选条件，实际含: {squeezed}"
    );
    assert!(squeezed.contains("排序A列↑"), "状态栏应显示排序方向");
    assert!(squeezed.contains("可见2行"), "状态栏应显示可见行数");
    // 筛选后越界行不得回落成原始数据行（曾出现重复行）
    let apricot_count = squeezed.matches("apricot").count();
    assert_eq!(
        apricot_count, 1,
        "筛选后每个命中行只应渲染一次，实际: {squeezed}"
    );
}
