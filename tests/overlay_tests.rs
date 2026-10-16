//! 模态弹窗的背景遮挡（用户反馈：退出确认框没遮住后面的表格）。

use lazyxlsx::app::{App, Mode};
use lazyxlsx::model::{SheetModel, WorkbookModel};
use ratatui::backend::TestBackend;
use ratatui::Terminal;

const MARKER: &str = "UNIQUEMARKER13";

fn app_of(sheet: SheetModel) -> App {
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

#[test]
fn quit_dialog_covers_the_grid_behind_it() {
    let mut app = app_of(sheet_of(vec![
        vec!["#", "id"],
        vec!["", MARKER],
        vec!["", "1002"],
    ]));

    // 先确认正常状态下表格确实在画面上（否则下面的断言没意义）
    let normal = render(&app);
    assert!(
        normal.contains(MARKER),
        "前置条件：普通状态应能看到表格内容\n{normal}"
    );

    app.mode = Mode::QuitConfirm;
    let quit = render(&app);

    let compact: String = quit.chars().filter(|c| !c.is_whitespace()).collect();
    assert!(
        compact.contains("退出确认"),
        "退出确认框应显示（中文标题）\n{quit}"
    );
    assert!(
        !quit.contains(MARKER),
        "退出确认框应遮挡后面的表格内容（现在还能看见）\n{quit}"
    );
}

#[test]
fn open_confirm_dialog_covers_the_grid_behind_it() {
    let mut app = app_of(sheet_of(vec![
        vec!["#", "id"],
        vec!["", MARKER],
        vec!["", "1002"],
    ]));

    app.mode = Mode::OpenConfirm;
    let screen = render(&app);

    let compact: String = screen.chars().filter(|c| !c.is_whitespace()).collect();
    assert!(
        compact.contains("打开确认"),
        "打开确认框应显示（中文标题）\n{screen}"
    );
    assert!(!screen.contains(MARKER), "打开确认框也应遮挡表格\n{screen}");
}
