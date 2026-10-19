//! 列宽手动调整（T2.6）测试：+/- 调整、0 复位、按文件记忆、旧 settings 兼容、鼠标拖拽。

use crossterm::event::{
    Event, KeyCode, KeyEvent, KeyModifiers, MouseButton, MouseEvent, MouseEventKind,
};
use lazyxlsx::app::{apply_action, App, AppAction, MAX_MANUAL_COL_WIDTH, MIN_MANUAL_COL_WIDTH};
use lazyxlsx::input::{map_event, GridGeometry};
use lazyxlsx::model::{SheetModel, WorkbookModel};
use lazyxlsx::settings::SettingsStore;
use lazyxlsx::tui::view::effective_widths;
use tempfile::TempDir;

fn sheet(name: &str, rows: Vec<Vec<&str>>) -> SheetModel {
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
        name: String::from(name),
        rows: row_count,
        cols,
        cells,
        active_cell: None,
        top_left_cell: None,
    }
}

fn app_of(sheets: Vec<SheetModel>) -> App {
    let mut app = App::new_with_settings(
        WorkbookModel {
            sheets,
            active_sheet_index: 0,
        },
        None,
    )
    .expect("app");
    app.set_viewport(10, 6);
    app
}

fn geometry() -> GridGeometry {
    GridGeometry {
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
    }
}

#[test]
fn adjust_widens_and_narrows_current_column() {
    let mut app = app_of(vec![sheet("S1", vec![vec!["a", "b"], vec!["c", "d"]])]);
    let auto = app.effective_column_width(0);
    assert_eq!(app.column_width_override(0), None, "初始应为自适应");

    apply_action(&mut app, AppAction::AdjustColumnWidth { delta: 2 }).expect("widen");
    assert_eq!(app.column_width_override(0), Some(auto + 2));
    assert!(app.status.contains("宽度"), "状态: {}", app.status);

    apply_action(&mut app, AppAction::AdjustColumnWidth { delta: -2 }).expect("narrow");
    assert_eq!(app.column_width_override(0), Some(auto));

    // 连续收窄到下限后不再变小
    for _ in 0..40 {
        apply_action(&mut app, AppAction::AdjustColumnWidth { delta: -2 }).expect("narrow");
    }
    assert_eq!(app.column_width_override(0), Some(MIN_MANUAL_COL_WIDTH));
}

#[test]
fn width_is_clamped_to_manual_limits() {
    let mut app = app_of(vec![sheet("S1", vec![vec!["x"]])]);
    assert_eq!(app.set_column_width(0, 9999), MAX_MANUAL_COL_WIDTH);
    assert_eq!(app.set_column_width(0, 1), MIN_MANUAL_COL_WIDTH);
}

#[test]
fn reset_restores_auto_width() {
    let mut app = app_of(vec![sheet("S1", vec![vec!["x"]])]);
    let auto = app.effective_column_width(0);
    app.set_column_width(0, auto + 10);
    assert_eq!(app.effective_column_width(0), auto + 10);

    apply_action(&mut app, AppAction::ResetColumnWidth).expect("reset");
    assert_eq!(app.column_width_override(0), None);
    assert_eq!(app.effective_column_width(0), auto, "应回到内容自适应");
    assert!(app.status.contains("自适应"), "状态: {}", app.status);

    // 再次 reset（本来就是自适应）给出提示而不是报错
    apply_action(&mut app, AppAction::ResetColumnWidth).expect("reset again");
    assert!(
        app.status.contains("本来就是自适应"),
        "状态: {}",
        app.status
    );
}

#[test]
fn override_is_scoped_to_sheet_and_column() {
    let mut app = app_of(vec![
        sheet("S1", vec![vec!["a", "b"]]),
        sheet("S2", vec![vec!["a", "b"]]),
    ]);
    app.set_column_width(1, 40);
    let widths = effective_widths(&app);
    assert_eq!(widths[1], 40, "当前 sheet 的第 1 列应生效");
    assert_ne!(widths[0], 40, "其他列不受影响");

    app.sheet_index = 1;
    let other = effective_widths(&app);
    assert_ne!(other[1], 40, "另一个 sheet 不应继承覆盖");
}

#[test]
fn widths_persist_per_workbook_file() {
    let dir = TempDir::new().expect("tmpdir");
    let settings_path = dir.path().join("settings.json");
    let workbook_path = dir.path().join("book.xlsx");
    std::fs::write(&workbook_path, b"stub").expect("seed workbook");

    let mut app = App::new_with_settings(
        WorkbookModel {
            sheets: vec![sheet("S1", vec![vec!["a", "b"]])],
            active_sheet_index: 0,
        },
        Some(settings_path.clone()),
    )
    .expect("app");
    app.set_workbook_path(&workbook_path);
    app.set_column_width(1, 33);

    let raw = std::fs::read_to_string(&settings_path).expect("settings written");
    assert!(
        raw.contains("\"0:1\": 33") || raw.contains("\"0:1\":33"),
        "settings 应记录 sheet:col 宽度: {raw}"
    );

    // 重新加载同一文件 -> 覆盖宽度回来了
    let store = SettingsStore::from_path(settings_path.clone());
    let loaded = store.load(&workbook_path);
    assert_eq!(loaded.col_widths.get("0:1"), Some(&33));

    let mut reopened = App::new_with_settings(
        WorkbookModel {
            sheets: vec![sheet("S1", vec![vec!["a", "b"]])],
            active_sheet_index: 0,
        },
        Some(settings_path),
    )
    .expect("app");
    reopened.set_workbook_path(&workbook_path);
    assert_eq!(reopened.column_width_override(1), Some(33));
    assert_eq!(effective_widths(&reopened)[1], 33);
}

#[test]
fn legacy_settings_without_column_widths_still_load() {
    let dir = TempDir::new().expect("tmpdir");
    let settings_path = dir.path().join("settings.json");
    let workbook_path = dir.path().join("old.xlsx");
    std::fs::write(&workbook_path, b"stub").expect("seed");
    // 旧格式：没有 col_widths 字段
    std::fs::write(
        &settings_path,
        r#"{"spotlight_enabled":false,"frozen_rows":4,"frozen_cols":2,"freeze_enabled":true}"#,
    )
    .expect("seed settings");

    // 先用真实保存生成合法的 map 结构，再删掉 col_widths 字段模拟旧版本写入
    let mut app = App::new_with_settings(
        WorkbookModel {
            sheets: vec![sheet("S1", vec![vec!["a"]])],
            active_sheet_index: 0,
        },
        Some(settings_path.clone()),
    )
    .expect("app");
    app.set_workbook_path(&workbook_path);
    app.spotlight_enabled = false;
    app.save_settings();

    let raw = std::fs::read_to_string(&settings_path).expect("settings");
    let mut value: serde_json::Value = serde_json::from_str(&raw).expect("json");
    for entry in value.as_object_mut().expect("map").values_mut() {
        entry.as_object_mut().expect("entry").remove("col_widths");
    }
    std::fs::write(
        &settings_path,
        serde_json::to_string(&value).expect("serialize"),
    )
    .expect("rewrite legacy settings");

    let store = SettingsStore::from_path(settings_path);
    let loaded = store.load(&workbook_path);
    assert!(loaded.col_widths.is_empty(), "旧配置应得到空的手动列宽表");
    assert!(!loaded.spotlight_enabled, "旧字段仍然生效");
}

#[test]
fn keys_map_to_width_actions() {
    let grid = geometry();
    let plain = |c: char| {
        map_event(
            Event::Key(KeyEvent::new(KeyCode::Char(c), KeyModifiers::NONE)),
            lazyxlsx::app::Mode::Normal,
            grid,
        )
    };
    assert_eq!(plain('+'), Some(AppAction::AdjustColumnWidth { delta: 2 }));
    assert_eq!(plain('='), Some(AppAction::AdjustColumnWidth { delta: 2 }));
    assert_eq!(plain('-'), Some(AppAction::AdjustColumnWidth { delta: -2 }));
    assert_eq!(plain('0'), Some(AppAction::ResetColumnWidth));
}

#[test]
fn mouse_header_edge_starts_drag_and_drag_changes_width() {
    let mut app = app_of(vec![sheet("S1", vec![vec!["a", "b"]])]);
    let grid = geometry();
    // 第 0 列最右边界：x = 0 + 1(边框) + 6(行号) + 10 - 1 = 16；表头行 y = 1
    let edge_x = 1 + grid.row_header_width + grid.col_widths[0] - 1;
    let down = map_event(
        Event::Mouse(MouseEvent {
            kind: MouseEventKind::Down(MouseButton::Left),
            column: edge_x,
            row: 1,
            modifiers: KeyModifiers::NONE,
        }),
        lazyxlsx::app::Mode::Normal,
        grid,
    );
    assert_eq!(down, Some(AppAction::BeginColumnDrag { col: 0, x: edge_x }));
    apply_action(&mut app, down.unwrap()).expect("begin drag");
    assert!(app.col_drag.is_some());

    let start = app.effective_column_width(0);
    let drag_x = edge_x + 6;
    apply_action(&mut app, AppAction::ColumnDragTo { x: drag_x }).expect("drag");
    assert_eq!(
        app.effective_column_width(0),
        start + 6,
        "拖拽位移应换算成宽度增量"
    );

    apply_action(&mut app, AppAction::EndColumnDrag).expect("end drag");
    assert!(app.col_drag.is_none(), "松开后拖拽会话应结束");
    assert!(app.status.contains("已保存"), "状态: {}", app.status);
}

#[test]
fn click_inside_header_is_not_a_drag() {
    let grid = geometry();
    // 列标题中间（非最右格）不应触发拖拽
    let inside_x = 1 + grid.row_header_width + 3;
    let event = map_event(
        Event::Mouse(MouseEvent {
            kind: MouseEventKind::Down(MouseButton::Left),
            column: inside_x,
            row: 1,
            modifiers: KeyModifiers::NONE,
        }),
        lazyxlsx::app::Mode::Normal,
        grid,
    );
    assert!(
        !matches!(event, Some(AppAction::BeginColumnDrag { .. })),
        "表头中间点击不应开始拖拽，实际: {event:?}"
    );
}

#[test]
fn widened_column_shows_full_chinese_header() {
    use ratatui::backend::TestBackend;
    use ratatui::Terminal;

    // 20 个汉字 = 40 显示宽度，远超自适应上限（24）
    let long_header = "这是一个非常非常长的中文表头名称用来测试截断";
    let mut app = app_of(vec![sheet("S1", vec![vec![long_header, "b"]])]);
    app.frozen_rows = 0;
    app.frozen_cols = 0;
    app.freeze_enabled = false;
    // 解冻后必须重新计算视口（否则 row_offset 仍大于可见行数，数据行会被判为越界）
    app.set_viewport(10, 6);

    let render = |app: &App| {
        let mut terminal = Terminal::new(TestBackend::new(90, 8)).expect("terminal");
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

    let before = render(&app);
    assert!(
        !before.contains(long_header),
        "自适应宽度下长中文表头应被截断"
    );

    app.set_column_width(0, 60);
    let after = render(&app);
    assert!(
        after.contains(long_header),
        "手动加宽后中文表头应完整可见: {after}"
    );
}
