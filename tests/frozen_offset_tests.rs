//! 冻结行列 + 存档滚动偏移：偏移小于冻结数时，映射不得回退（否则冻结区最后一列/行会被渲染两遍）。
//! 真实案例：FindTargetTemplateData.xlsx 的 sheetView 存档 topLeftCell=B63407，而默认冻结 2 列。

use crossterm::event::{Event, KeyCode, KeyEvent, KeyModifiers};
use lazyxlsx::app::{App, Mode};
use lazyxlsx::input::{map_event, GridGeometry};
use lazyxlsx::model::{SheetModel, WorkbookModel};
use ratatui::backend::TestBackend;
use ratatui::Terminal;

fn app_of(cols: usize, rows: usize) -> App {
    let cells = (0..rows)
        .map(|r| (0..cols).map(|c| format!("r{}c{}", r + 1, c + 1)).collect())
        .collect();
    let sheet = SheetModel {
        name: String::from("Sheet1"),
        rows,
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

fn geometry_of(app: &App) -> GridGeometry {
    // 用与渲染一致的方式造几何：冻结与偏移都取自 App
    GridGeometry {
        x: 0,
        y: 0,
        row_header_width: 6,
        col_width: 10,
        col_widths: [10; 256],
        col_ids: std::array::from_fn(|i| i),
        row_height: 1,
        visible_rows: 6,
        visible_cols: 6,
        frozen_rows: app.frozen_rows,
        frozen_cols: app.frozen_cols,
        row_offset: app.row_offset,
        col_offset: app.col_offset,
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

/// 渲染成逐行字符串（保留空白，便于按列切）。
fn render_lines(app: &App) -> Vec<String> {
    let mut terminal = Terminal::new(TestBackend::new(90, 24)).expect("terminal");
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

fn render_compact(app: &App) -> String {
    let mut terminal = Terminal::new(TestBackend::new(90, 24)).expect("terminal");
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
        .collect::<Vec<_>>()
        .join("\n")
        .chars()
        .filter(|c| !c.is_whitespace())
        .collect()
}

#[test]
fn offset_inside_frozen_region_does_not_duplicate_columns() {
    let mut app = app_of(8, 10);
    app.frozen_cols = 2; // 默认冻结 2 列
    app.col_offset = 1; // 文件存档 topLeftCell=B（落在冻结区内）

    // 鼠标命中映射不能回退
    let grid = geometry_of(&app);
    assert_eq!(
        (0..6).map(|v| grid.col_at(v)).collect::<Vec<_>>(),
        vec![0, 1, 2, 3, 4, 5],
        "偏移落在冻结区内时列序列应保持恒等，不能把 B 列渲染/命中两遍"
    );

    // 渲染出的列标也应该是 A B C D E F（无重复）
    let screen = render_compact(&app);
    let header: String = screen
        .lines()
        .find(|l| l.contains('A') && l.contains('B'))
        .unwrap_or("")
        .to_string();
    assert!(
        header.contains("#ABCDEF"),
        "表头列标必须是 A B C D E F 顺序且不重复，实际：{header:?}"
    );
}

#[test]
fn offset_beyond_frozen_region_still_scrolls() {
    let mut app = app_of(10, 10);
    app.frozen_cols = 2;
    app.col_offset = 4; // 正常滚动：冻结 A,B，其后从 E 开始
    let grid = geometry_of(&app);
    assert_eq!(
        (0..4).map(|v| grid.col_at(v)).collect::<Vec<_>>(),
        vec![0, 1, 4, 5],
        "偏移大于冻结数时要照常滚动（A,B 冻结 + 从第 5 列继续）"
    );
}

#[test]
fn row_offset_inside_frozen_region_does_not_duplicate_rows() {
    let mut app = app_of(4, 10);
    app.frozen_rows = 4; // 表头 4 行冻结
    app.row_offset = 2; // 存档 topLeftCell 落在冻结行内

    // 行号列（最左 6 格）应连续：1 2 3 4 5 6…，不能把行 3/4 重复一遍
    let numbers: Vec<usize> = render_lines(&app)
        .iter()
        .filter(|line| line.starts_with('│')) // 只看表格区，跳过工作表标签行（"Sheet1" 里也有数字）
        .filter_map(|line| line.get(..8).map(str::to_string))
        .filter_map(|cell| {
            // 行号格前面可能有表格边框字符（│），只取其中的数字
            let digits: String = cell.chars().filter(char::is_ascii_digit).collect();
            digits.parse::<usize>().ok()
        })
        .collect();
    assert!(
        numbers.starts_with(&[1, 2, 3, 4, 5, 6]),
        "冻结 4 行 + 偏移 2 时行号必须连续（现在是 {numbers:?}）"
    );
}

#[test]
fn mouse_and_keyboard_use_the_same_geometry() {
    // 健全性：几何映射（鼠标）与渲染（列标）必须给出同一列序列
    let mut app = app_of(6, 6);
    app.frozen_cols = 2;
    app.col_offset = 1;
    let grid = geometry_of(&app);
    let cols: Vec<usize> = (0..5).map(|v| grid.col_at(v)).collect();
    assert_eq!(cols, vec![0, 1, 2, 3, 4]);

    // 按键命中（方向键走的是 App 层，不经过几何）——确保几何不干扰基本按键映射
    assert_eq!(
        map_event(
            Event::Key(KeyEvent::new(KeyCode::Right, KeyModifiers::NONE)),
            Mode::Normal,
            grid
        ),
        Some(lazyxlsx::app::AppAction::Move {
            row_delta: 0,
            col_delta: 1
        })
    );
}
