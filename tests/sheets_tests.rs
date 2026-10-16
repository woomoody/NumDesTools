//! sheet 栈（T3.2）测试：列表浮层、切表、关闭临时表、跨表搜索、切表复位视图。

use lazyxlsx::app::{apply_action_with_clipboard, App, AppAction, Mode, SortDirection};
use lazyxlsx::clipboard::{Clipboard, ClipboardError};
use lazyxlsx::group::AggKind;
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

fn workbook() -> WorkbookModel {
    WorkbookModel {
        sheets: vec![
            sheet("Sheet1", vec![vec!["a", "1"], vec!["b", "2"]]),
            sheet("Sheet2", vec![vec!["c", "3"]]),
            sheet("Sheet10", vec![vec!["d", "4"]]),
        ],
        active_sheet_index: 0,
    }
}

fn app_of(model: WorkbookModel) -> App {
    let mut app = App::new_with_settings(model, None).expect("app");
    app.set_viewport(10, 4);
    app
}

fn run_command(app: &mut App, clipboard: &mut TestClipboard, line: &str) {
    apply_action_with_clipboard(app, AppAction::CommandBegin, clipboard).expect("begin");
    for c in line.chars() {
        apply_action_with_clipboard(app, AppAction::CommandChar(c), clipboard).expect("char");
    }
    apply_action_with_clipboard(app, AppAction::CommandSubmit, clipboard).expect("submit");
}

#[test]
fn sheet_picker_lists_and_switches() {
    let mut app = app_of(workbook());
    let mut clipboard = TestClipboard::default();

    apply_action_with_clipboard(&mut app, AppAction::BeginSheetPicker, &mut clipboard)
        .expect("picker");
    assert_eq!(app.mode, Mode::Sheets);
    assert_eq!(app.sheet_picker_selected, 0, "默认选中当前表");

    let lines = app.sheet_list_lines();
    assert_eq!(lines.len(), 3);
    assert!(
        lines[0].contains("Sheet1") && lines[0].contains("← 当前"),
        "{lines:?}"
    );
    assert!(lines[1].contains("Sheet2"));

    apply_action_with_clipboard(&mut app, AppAction::SheetPickerMove(1), &mut clipboard)
        .expect("move");
    assert_eq!(app.sheet_picker_selected, 1);
    apply_action_with_clipboard(&mut app, AppAction::SheetPickerSubmit, &mut clipboard)
        .expect("submit");
    assert_eq!(app.mode, Mode::Normal);
    assert_eq!(app.sheet_index, 1);
    assert!(app.status.contains("Sheet2"), "状态: {}", app.status);
}

#[test]
fn sheet_picker_move_clamps_and_esc_cancels() {
    let mut app = app_of(workbook());
    let mut clipboard = TestClipboard::default();
    app.begin_sheet_picker();
    apply_action_with_clipboard(&mut app, AppAction::SheetPickerMove(-5), &mut clipboard)
        .expect("move up");
    assert_eq!(app.sheet_picker_selected, 0, "上界钳制");
    apply_action_with_clipboard(&mut app, AppAction::SheetPickerMove(99), &mut clipboard)
        .expect("move down");
    assert_eq!(app.sheet_picker_selected, 2, "下界钳制");

    apply_action_with_clipboard(&mut app, AppAction::SheetPickerCancel, &mut clipboard)
        .expect("cancel");
    assert_eq!(app.mode, Mode::Normal);
    assert_eq!(app.sheet_index, 0, "取消不应切表");
    assert!(app.status.contains("已取消切表"));
}

#[test]
fn sheet_command_switches_by_index_and_name() {
    let mut app = app_of(workbook());
    let mut clipboard = TestClipboard::default();

    run_command(&mut app, &mut clipboard, "sheet 3");
    assert_eq!(app.sheet_index, 2);
    assert!(app.status.contains("Sheet10"), "状态: {}", app.status);

    run_command(&mut app, &mut clipboard, "sheet Sheet2");
    assert_eq!(app.sheet_index, 1, "按表名切换（不区分大小写）");

    run_command(&mut app, &mut clipboard, "sheet sheet2");
    assert_eq!(app.sheet_index, 1);

    // 包含匹配命中多张（Sheet1 / Sheet10）
    run_command(&mut app, &mut clipboard, "sheet Sheet1");
    assert_eq!(app.sheet_index, 0, "精确匹配优先");

    run_command(&mut app, &mut clipboard, "sheet 9");
    assert!(app.status.contains("越界"), "状态: {}", app.status);
    assert_eq!(app.sheet_index, 0);

    run_command(&mut app, &mut clipboard, "sheet 不存在");
    assert!(app.status.contains("没有匹配"), "状态: {}", app.status);
}

#[test]
fn ambiguous_sheet_name_lists_candidates() {
    let mut app = app_of(WorkbookModel {
        sheets: vec![
            sheet("数据-A", vec![vec!["1"]]),
            sheet("数据-B", vec![vec!["2"]]),
        ],
        active_sheet_index: 0,
    });
    let mut clipboard = TestClipboard::default();
    run_command(&mut app, &mut clipboard, "sheet 数据");
    assert!(app.status.contains("匹配多张表"), "状态: {}", app.status);
    assert!(app.status.contains("数据-A") && app.status.contains("数据-B"));
    assert_eq!(app.sheet_index, 0, "歧义时不应切表");
}

#[test]
fn switching_sheet_resets_view_transforms() {
    let mut app = app_of(workbook());
    let mut clipboard = TestClipboard::default();

    // 在 Sheet1 上建立筛选 + 排序
    app.apply_filter(0, "a").expect("filter");
    app.apply_sort(0, SortDirection::Descending);
    assert!(app.view_active());
    assert_eq!(app.view.visible_rows, 1);

    // Tab 切到下一张表：视图变换必须复位，否则会按旧表的行序渲染新表
    apply_action_with_clipboard(&mut app, AppAction::SheetNext, &mut clipboard).expect("next");
    assert_eq!(app.sheet_index, 1);
    assert!(!app.view_active(), "切表应清除排序/筛选");
    // 复位后视图按新表重建：Sheet2 只有 1 行
    assert_eq!(app.view.visible_rows, 1);

    // 反向切换也能复位
    app.apply_filter(0, "c").expect("filter");
    apply_action_with_clipboard(&mut app, AppAction::SheetPrevious, &mut clipboard).expect("prev");
    assert_eq!(app.sheet_index, 0);
    assert!(!app.view_active());
}

#[test]
fn closing_sheet_only_allows_temp_views() {
    let mut app = app_of(workbook());
    let mut clipboard = TestClipboard::default();

    run_command(&mut app, &mut clipboard, "sheet close");
    assert!(app.status.contains("不能删除"), "状态: {}", app.status);
    assert_eq!(app.workbook.sheets.len(), 3);

    // 打开分组临时表后可以关闭
    app.open_group_view(AggKind::Count, None).expect("group");
    assert!(app.is_temp_sheet());
    run_command(&mut app, &mut clipboard, "sheet close");
    assert!(
        app.status.contains("已关闭临时视图表"),
        "状态: {}",
        app.status
    );
    assert_eq!(app.workbook.sheets.len(), 3);
    assert_eq!(app.sheet_index, 0);
}

#[test]
fn cross_sheet_search_jumps_between_sheets() {
    let mut app = app_of(WorkbookModel {
        sheets: vec![
            sheet("S1", vec![vec!["hit-a"], vec!["x"]]),
            sheet("S2", vec![vec!["y"], vec!["hit-b"]]),
        ],
        active_sheet_index: 0,
    });
    let mut clipboard = TestClipboard::default();
    app.search_all_sheets = true;
    apply_action_with_clipboard(&mut app, AppAction::SearchBegin, &mut clipboard).expect("begin");
    for c in "hit".chars() {
        apply_action_with_clipboard(&mut app, AppAction::SearchChar(c), &mut clipboard)
            .expect("char");
    }
    apply_action_with_clipboard(&mut app, AppAction::SearchSubmit, &mut clipboard).expect("submit");
    // 光标在 (0,0)，其后的第一个命中在第 2 张表 → 提交时就已经跨表
    assert_eq!(app.sheet_index, 1, "提交应跳到下一个命中（跨表）");
    assert!(
        app.status.contains("切到第 2 个工作表"),
        "状态: {}",
        app.status
    );
    // 再 n 前进应回绕到第 1 张表的命中
    apply_action_with_clipboard(&mut app, AppAction::SearchNext, &mut clipboard).expect("next");
    assert_eq!(app.sheet_index, 0, "n 回绕到第 1 张表");
}

#[test]
fn sheet_picker_overlay_renders_names() {
    use ratatui::backend::TestBackend;
    use ratatui::Terminal;

    let mut app = app_of(workbook());
    app.begin_sheet_picker();
    app.sheet_picker_selected = 2;
    let mut terminal = Terminal::new(TestBackend::new(80, 24)).expect("terminal");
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
        squeezed.contains("工作表"),
        "标题应显示「工作表」: {squeezed}"
    );
    assert!(
        squeezed.contains("工作表3/3"),
        "浮层标题应显示进度: {squeezed}"
    );
    assert!(
        squeezed.contains("Sheet1") && squeezed.contains("Sheet2") && squeezed.contains("Sheet10"),
        "浮层应列出全部工作表"
    );
    assert!(
        squeezed.contains("▸3.Sheet10"),
        "选中行应有标记: {squeezed}"
    );
}

#[test]
fn sheet_picker_key_mapping() {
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
    let press = |mode: Mode, code: KeyCode| {
        map_event(
            Event::Key(KeyEvent::new(code, KeyModifiers::NONE)),
            mode,
            grid,
        )
    };
    assert_eq!(
        press(Mode::Normal, KeyCode::F(10)),
        Some(AppAction::BeginSheetPicker)
    );
    assert_eq!(
        press(Mode::Sheets, KeyCode::Char('j')),
        Some(AppAction::SheetPickerMove(1))
    );
    assert_eq!(
        press(Mode::Sheets, KeyCode::Char('k')),
        Some(AppAction::SheetPickerMove(-1))
    );
    assert_eq!(
        press(Mode::Sheets, KeyCode::Enter),
        Some(AppAction::SheetPickerSubmit)
    );
    assert_eq!(
        press(Mode::Sheets, KeyCode::Esc),
        Some(AppAction::SheetPickerCancel)
    );
}

#[test]
fn tab_still_cycles_through_all_sheets() {
    let mut app = app_of(workbook());
    let mut clipboard = TestClipboard::default();
    apply_action_with_clipboard(&mut app, AppAction::SheetNext, &mut clipboard).expect("next");
    assert_eq!(app.sheet_index, 1);
    apply_action_with_clipboard(&mut app, AppAction::SheetNext, &mut clipboard).expect("next");
    assert_eq!(app.sheet_index, 2);
    apply_action_with_clipboard(&mut app, AppAction::SheetNext, &mut clipboard).expect("wrap");
    assert_eq!(app.sheet_index, 0, "Tab 应回绕");
    apply_action_with_clipboard(&mut app, AppAction::SheetPrevious, &mut clipboard).expect("prev");
    assert_eq!(app.sheet_index, 2, "Shift+Tab 反向回绕");

    // 光标在新表范围内
    assert!(app.cursor.row < app.workbook.sheets[app.sheet_index].rows);
    assert!(app.cursor.col < app.workbook.sheets[app.sheet_index].cols);
    let _ = CellAddress { row: 0, col: 0 };
}
