//! 横向滚动：必须按列宽算、必须有右滚上限、状态行必须显示当前位置。
//! 真实背景：FindTargetTemplateData.xlsx 列宽 2~45 字符，光标移到最后一列时视图不跟着滚，
//! 用户看不到最后两列；同时 Excel 的 16384 列空区不该能一路滚进去。

use lazyxlsx::app::{apply_action, App, AppAction};
use lazyxlsx::model::{SheetModel, WorkbookModel};
use ratatui::backend::TestBackend;
use ratatui::Terminal;

/// 造表：每列内容都是 `长文本`（→ 列宽被压到上限 24），可指定哪些列真的有数据。
fn app_of(cols: usize, data_cols: usize) -> App {
    let mut header = vec![String::new(); cols];
    let mut row = vec![String::new(); cols];
    for col in 0..cols.min(data_cols) {
        header[col] = format!("h{col}");
        row[col] = "很长的内容".repeat(6);
    }
    let sheet = SheetModel {
        name: String::from("Sheet1"),
        rows: 2,
        cols,
        cells: vec![header, row],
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
    app.set_viewport(20, 100);
    app
}

fn render_lines(app: &App, width: u16) -> Vec<String> {
    let mut terminal = Terminal::new(TestBackend::new(width, 24)).expect("terminal");
    terminal
        .draw(|frame| {
            lazyxlsx::tui::draw(frame, app);
        })
        .expect("draw");
    let buffer = terminal.backend().buffer().clone();
    (0..buffer.area.height)
        .map(|y| {
            (0..buffer.area.width)
                .map(|x| {
                    buffer
                        .content
                        .get((y * buffer.area.width + x) as usize)
                        .map(|c| c.symbol())
                        .unwrap_or(" ")
                })
                .collect::<String>()
        })
        .collect()
}

fn header_cells(app: &App, width: u16) -> Vec<String> {
    render_lines(app, width)
        .into_iter()
        .find(|line| line.trim_start().starts_with('│') && line.contains('#'))
        .map(|line| line.split_whitespace().map(str::to_string).collect())
        .unwrap_or_default()
}

#[test]
fn moving_right_reveals_the_last_columns() {
    let mut app = app_of(8, 8);
    for _ in 0..7 {
        apply_action(
            &mut app,
            AppAction::Move {
                row_delta: 0,
                col_delta: 1,
            },
        )
        .expect("move");
    }
    assert_eq!(app.cursor.col, 7, "光标应到最后一列 H");
    let cells = header_cells(&app, 100);
    assert!(
        cells.contains(&String::from("H")),
        "视图必须跟着右滚让最后一列露出来（现在列标是 {cells:?}）"
    );
    assert!(
        app.col_offset > app.effective_frozen_cols(),
        "宽列装不下时要真的滚动（col_offset={}）",
        app.col_offset
    );
}

#[test]
fn scrolling_right_is_capped_at_data_edge_plus_ten() {
    // 200 列，只有前 3 列有数据 → 光标最多到第 3+10 列（下标 12）
    let mut app = app_of(200, 3);
    for _ in 0..60 {
        apply_action(
            &mut app,
            AppAction::Move {
                row_delta: 0,
                col_delta: 1,
            },
        )
        .expect("move");
    }
    assert_eq!(app.max_data_col, Some(2));
    assert_eq!(
        app.cursor.col, 12,
        "光标应被夹在「数据右边界 + 10 列」，不能在 Excel 的空列里一直走"
    );
    assert!(
        app.col_offset <= 12,
        "右滚也要封顶（col_offset={}）",
        app.col_offset
    );
    assert_eq!(app.col_scroll_limit(), 12);
}

#[test]
fn status_line_shows_current_cell_address() {
    let mut app = app_of(4, 4);
    app.cursor.row = 2;
    app.cursor.col = 1;
    let lines = render_lines(&app, 100);
    let status = lines
        .iter()
        .find(|line| {
            let compact: String = line.chars().filter(|c| !c.is_whitespace()).collect();
            compact.contains("就绪")
        })
        .cloned()
        .unwrap_or_default();
    let compact: String = status.chars().filter(|c| !c.is_whitespace()).collect();
    assert!(
        compact.starts_with("B3"),
        "状态行要以当前地址开头（列号+行号），实际：{status:?}"
    );
}

#[test]
fn narrow_columns_do_not_scroll_unnecessarily() {
    // 6 列窄内容 + 宽视口：全部装得下时不该滚动
    let sheet = SheetModel {
        name: String::from("Sheet1"),
        rows: 2,
        cols: 6,
        cells: vec![
            (0..6).map(|i| format!("h{i}")).collect(),
            (0..6).map(|i| format!("v{i}")).collect(),
        ],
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
    app.set_viewport(20, 100);
    for _ in 0..5 {
        apply_action(
            &mut app,
            AppAction::Move {
                row_delta: 0,
                col_delta: 1,
            },
        )
        .expect("move");
    }
    assert_eq!(app.cursor.col, 5);
    assert_eq!(
        app.col_offset,
        app.effective_frozen_cols(),
        "装得下就不该滚动（col_offset={}）",
        app.col_offset
    );
    assert_eq!(app.col_scroll_note(), None);
}
