//! 搜索增强（T2.3）测试：提交后高亮 + n/N 循环 + 跨 sheet 范围。

use lazyxlsx::app::{apply_action, App, AppAction, Mode};
use lazyxlsx::model::{CellAddress, SheetModel, WorkbookModel};
use std::time::Instant;

fn sheet(name: &str, values: &[&str]) -> SheetModel {
    let cells = values
        .iter()
        .map(|value| vec![String::from(*value)])
        .collect::<Vec<_>>();
    SheetModel {
        name: String::from(name),
        rows: cells.len(),
        cols: 1,
        cells,
        active_cell: None,
        top_left_cell: None,
    }
}

fn app_with_sheets(sheets: Vec<SheetModel>) -> App {
    let mut app = App::new_with_settings(
        WorkbookModel {
            sheets,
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

fn search_for(app: &mut App, query: &str) {
    apply_action(app, AppAction::SearchBegin).expect("begin");
    for c in query.chars() {
        apply_action(app, AppAction::SearchChar(c)).expect("char");
    }
    apply_action(app, AppAction::SearchSubmit).expect("submit");
}

#[test]
fn n_and_shift_n_cycle_through_hits() {
    let mut app = app_with_sheets(vec![sheet("S1", &["hit", "miss", "hit", "hit"])]);
    app.cursor = CellAddress { row: 0, col: 0 };
    search_for(&mut app, "hit");
    assert_eq!(app.mode, Mode::Normal, "Enter 提交后回到 Normal");
    assert_eq!(app.search_query, "hit");
    assert_eq!(app.search_hit_count, 3);
    assert_eq!(
        app.cursor.row, 2,
        "Enter 已跳到光标之后的第一个命中（第 3 行）"
    );

    // n 前进：2 -> 3 -> 回绕 0
    apply_action(&mut app, AppAction::SearchNext).expect("next");
    assert_eq!(app.cursor.row, 3);
    apply_action(&mut app, AppAction::SearchNext).expect("next");
    assert_eq!(app.cursor.row, 0, "末尾回绕到首个命中");
    // N 后退：0 -> 3（回绕到末尾命中）
    apply_action(&mut app, AppAction::SearchPrev).expect("prev");
    assert_eq!(app.cursor.row, 3, "反向循环回绕到末尾命中");
    assert!(
        app.status.contains("命中 3/3"),
        "状态应显示计数: {}",
        app.status
    );
}

#[test]
fn highlight_matches_are_case_insensitive() {
    let mut app = app_with_sheets(vec![sheet("S1", &["Apple", "banana", "APRICOT"])]);
    app.commit_search("ap");
    assert_eq!(app.search_hit_count, 2);
    assert!(app.cell_highlighted("Apple"));
    assert!(app.cell_highlighted("APRICOT"));
    assert!(!app.cell_highlighted("banana"));
    app.clear_search_highlight();
    assert!(!app.cell_highlighted("Apple"));
}

#[test]
fn search_scope_can_span_sheets() {
    let mut app = app_with_sheets(vec![
        sheet("S1", &["hit-a", "x"]),
        sheet("S2", &["y", "hit-b"]),
    ]);
    app.commit_search("hit");
    assert_eq!(app.search_hit_count, 1, "默认只搜当前 sheet");
    assert_eq!(app.committed_matches().len(), 1);

    app.search_all_sheets = true;
    app.commit_search("hit");
    assert_eq!(app.search_hit_count, 2, "开启范围后包含其他 sheet 的命中");

    // 从 S1 最后一个命中 n 前进 → 切到 S2 的命中
    app.cursor = CellAddress { row: 0, col: 0 };
    apply_action(&mut app, AppAction::SearchNext).expect("next");
    assert_eq!(app.sheet_index, 1, "跨表命中应自动切换工作表");
    assert_eq!(app.cursor.row, 1);
    assert!(
        app.status.contains("切到第 2 个工作表"),
        "状态: {}",
        app.status
    );
}

#[test]
fn clear_view_clears_search_highlight() {
    let mut app = app_with_sheets(vec![sheet("S1", &["hit", "x"])]);
    app.commit_search("hit");
    assert!(app.cell_highlighted("hit"));
    app.clear_view();
    assert!(app.search_query.is_empty());
    assert_eq!(app.search_hit_count, 0);
    assert!(!app.view_active());
}

#[test]
fn n_without_committed_search_reports_hint() {
    let mut app = app_with_sheets(vec![sheet("S1", &["a"])]);
    apply_action(&mut app, AppAction::SearchNext).expect("next");
    assert!(app.status.contains("没有可循环的搜索"));
}

#[test]
fn search_over_2493_rows_is_fast() {
    // 验收指标：2493 行表内命中 < 100ms
    let rows = 2493;
    let cols = 34;
    let cells: Vec<Vec<String>> = (0..rows)
        .map(|row| {
            (0..cols)
                .map(|col| {
                    if row == 2000 && col == 33 {
                        String::from("needle-目标")
                    } else {
                        format!("r{row}c{col}")
                    }
                })
                .collect()
        })
        .collect();
    let wide = SheetModel {
        name: String::from("Big"),
        rows,
        cols,
        cells,
        active_cell: None,
        top_left_cell: None,
    };
    let mut app = app_with_sheets(vec![wide]);
    let start = Instant::now();
    app.commit_search("needle-目标");
    let elapsed = start.elapsed();
    assert_eq!(app.search_hit_count, 1);
    assert!(
        elapsed.as_millis() < 100,
        "2493x34 命中耗时 {:?}，应 < 100ms",
        elapsed
    );
}

#[test]
fn status_bar_shows_search_badge() {
    use ratatui::backend::TestBackend;
    use ratatui::Terminal;

    let mut app = app_with_sheets(vec![sheet("S1", &["apple", "apricot", "banana"])]);
    app.commit_search("ap");

    let mut terminal = Terminal::new(TestBackend::new(60, 12)).expect("terminal");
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
    assert!(
        squeezed.contains("搜索/ap/2命中"),
        "状态栏应显示搜索关键字与命中数，实际: {squeezed}"
    );
}
