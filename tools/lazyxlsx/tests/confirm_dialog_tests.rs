//! 确认弹窗（退出确认 / 打开确认）支持 ↑↓ + Enter（用户要求：lazygit 风格的方向键选择）。

use crossterm::event::{Event, KeyCode, KeyEvent, KeyModifiers};
use lazyxlsx::app::{apply_action, confirm_options, App, ConfirmChoice, Mode};
use lazyxlsx::input::{map_event, GridGeometry};
use lazyxlsx::model::{SheetModel, WorkbookModel};
use ratatui::backend::TestBackend;
use ratatui::Terminal;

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
        frozen_rows: 4,
        frozen_cols: 2,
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

fn app_of(mode: Mode) -> App {
    let sheet = SheetModel {
        name: String::from("Sheet1"),
        rows: 2,
        cols: 2,
        cells: vec![
            vec![String::from("#"), String::from("id")],
            vec![String::from(""), String::from("1002")],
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
    app.set_viewport(20, 6);
    app.mode = mode;
    app.dirty = true;
    app
}

fn key(code: KeyCode) -> Event {
    Event::Key(KeyEvent::new(code, KeyModifiers::NONE))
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

// ── 键位映射 ─────────────────────────────────────────────

#[test]
fn quit_dialog_arrow_keys_and_enter_are_mapped() {
    for mode in [Mode::QuitConfirm, Mode::OpenConfirm] {
        assert_eq!(
            map_event(key(KeyCode::Up), mode, grid()),
            Some(lazyxlsx::app::AppAction::ConfirmMove { delta: -1 }),
            "↑ 应上移（{mode:?}）"
        );
        assert_eq!(
            map_event(key(KeyCode::Char('k')), mode, grid()),
            Some(lazyxlsx::app::AppAction::ConfirmMove { delta: -1 }),
        );
        assert_eq!(
            map_event(key(KeyCode::Down), mode, grid()),
            Some(lazyxlsx::app::AppAction::ConfirmMove { delta: 1 }),
        );
        assert_eq!(
            map_event(key(KeyCode::Char('j')), mode, grid()),
            Some(lazyxlsx::app::AppAction::ConfirmMove { delta: 1 }),
        );
        assert_eq!(
            map_event(key(KeyCode::Enter), mode, grid()),
            Some(lazyxlsx::app::AppAction::ConfirmActivate),
            "Enter 应确认（{mode:?}）"
        );
    }
}

#[test]
fn quit_dialog_letter_shortcuts_still_work() {
    // 字母键不能被方向键改动影响：老用户习惯仍可用
    assert_eq!(
        map_event(key(KeyCode::Char('y')), Mode::QuitConfirm, grid()),
        Some(lazyxlsx::app::AppAction::ConfirmQuit(true))
    );
    assert_eq!(
        map_event(key(KeyCode::Char('n')), Mode::QuitConfirm, grid()),
        Some(lazyxlsx::app::AppAction::ConfirmQuit(false))
    );
    assert_eq!(
        map_event(key(KeyCode::Char('s')), Mode::QuitConfirm, grid()),
        Some(lazyxlsx::app::AppAction::ConfirmQuitSave)
    );
    assert_eq!(
        map_event(key(KeyCode::Char('S')), Mode::QuitConfirm, grid()),
        Some(lazyxlsx::app::AppAction::ConfirmQuitSaveInPlace)
    );
    assert_eq!(
        map_event(key(KeyCode::Char('1')), Mode::QuitConfirm, grid()),
        Some(lazyxlsx::app::AppAction::ConfirmQuitSave)
    );
    assert_eq!(
        map_event(key(KeyCode::Char('4')), Mode::QuitConfirm, grid()),
        Some(lazyxlsx::app::AppAction::ConfirmQuit(false))
    );
}

// ── 选中项行为 ───────────────────────────────────────────

#[test]
fn options_table_is_shared_between_dialogs() {
    let quit = confirm_options(Mode::QuitConfirm);
    assert_eq!(quit.len(), 4, "退出确认 4 个选项");
    assert_eq!(
        quit[0].0,
        ConfirmChoice::QuitSaveAs,
        "第一项=时间戳另存（非破坏）"
    );
    assert_eq!(quit[3].0, ConfirmChoice::Cancel, "最后一项=返回");
    let open = confirm_options(Mode::OpenConfirm);
    assert_eq!(open.len(), 3);
    assert_eq!(open[1].0, ConfirmChoice::OpenDiscard);
}

#[test]
fn enter_defaults_to_non_destructive_save() {
    let mut app = app_of(Mode::QuitConfirm);
    assert_eq!(app.confirm_selected, 0);
    apply_action(&mut app, lazyxlsx::app::AppAction::ConfirmActivate).expect("activate");
    assert!(app.save_requested, "Enter 默认应触发保存");
    assert!(!app.save_in_place, "默认必须是时间戳另存（原文件不动）");
    assert!(app.quit_after_save, "保存后退出");
}

#[test]
fn arrow_keys_move_highlight_and_wrap_around() {
    let mut app = app_of(Mode::QuitConfirm);
    apply_action(&mut app, lazyxlsx::app::AppAction::ConfirmMove { delta: 1 }).expect("down");
    assert_eq!(app.confirm_selected, 1);
    apply_action(
        &mut app,
        lazyxlsx::app::AppAction::ConfirmMove { delta: -1 },
    )
    .expect("up");
    assert_eq!(app.confirm_selected, 0);
    apply_action(
        &mut app,
        lazyxlsx::app::AppAction::ConfirmMove { delta: -1 },
    )
    .expect("up");
    assert_eq!(app.confirm_selected, 3, "在首项按 ↑ 应循环到最后一项");
    apply_action(&mut app, lazyxlsx::app::AppAction::ConfirmMove { delta: 1 }).expect("down");
    assert_eq!(app.confirm_selected, 0, "在末项按 ↓ 应循环回首项");
}

#[test]
fn enter_on_quit_row_discards_without_saving() {
    let mut app = app_of(Mode::QuitConfirm);
    apply_action(&mut app, lazyxlsx::app::AppAction::ConfirmMove { delta: 2 }).expect("down"); // → y 放弃并退出
    apply_action(&mut app, lazyxlsx::app::AppAction::ConfirmActivate).expect("activate");
    assert!(app.quit_requested, "应请求退出");
    assert!(!app.save_requested, "放弃时不得写文件");
}

#[test]
fn enter_on_cancel_row_returns_to_normal() {
    let mut app = app_of(Mode::QuitConfirm);
    apply_action(&mut app, lazyxlsx::app::AppAction::ConfirmMove { delta: 3 }).expect("down"); // → n 返回
    apply_action(&mut app, lazyxlsx::app::AppAction::ConfirmActivate).expect("activate");
    assert_eq!(app.mode, Mode::Normal);
    assert!(!app.quit_requested && !app.save_requested);
}

#[test]
fn open_dialog_enter_saves_then_opens() {
    let mut app = app_of(Mode::OpenConfirm); // 默认高亮第一项 = 另存并打开
    apply_action(&mut app, lazyxlsx::app::AppAction::ConfirmActivate).expect("activate");
    assert!(app.save_requested && !app.save_in_place);
    assert!(!app.quit_after_save, "打开确认不应退出程序");
}

#[test]
fn open_dialog_enter_on_discard_row_opens_without_saving() {
    let mut app = app_of(Mode::OpenConfirm);
    apply_action(&mut app, lazyxlsx::app::AppAction::ConfirmMove { delta: 1 }).expect("down"); // → y 放弃并打开
    apply_action(&mut app, lazyxlsx::app::AppAction::ConfirmActivate).expect("activate");
    assert!(!app.save_requested, "放弃时不得写文件");
}

#[test]
fn open_dialog_enter_on_cancel_row_returns_without_opening() {
    let mut app = app_of(Mode::OpenConfirm);
    apply_action(&mut app, lazyxlsx::app::AppAction::ConfirmMove { delta: 2 }).expect("down");
    apply_action(&mut app, lazyxlsx::app::AppAction::ConfirmActivate).expect("activate");
    assert_eq!(app.mode, Mode::Normal);
    assert!(!app.save_requested && !app.quit_requested);
}

// ── 渲染：高亮跟着走，且弹窗遮住背景 ─────────────────────

#[test]
fn highlight_marker_follows_the_selection() {
    let mut app = app_of(Mode::QuitConfirm);
    let first = render(&app);
    assert!(first.contains("▸"), "应有高亮标记\n{first}");
    assert!(
        first.contains("▸ 1 / s") || first.contains("▸1 / s"),
        "初始高亮在第一项（时间戳另存）\n{first}"
    );

    apply_action(&mut app, lazyxlsx::app::AppAction::ConfirmMove { delta: 1 }).expect("down");
    let second = render(&app);
    let compact: String = second.chars().filter(|c| !c.is_whitespace()).collect();
    assert!(
        compact.contains("▸2/S") && compact.contains("覆盖原文件并退出"),
        "高亮应移到第二项（原地覆盖）\n{second}"
    );
}

#[test]
fn open_dialog_shows_arrow_hint_and_still_covers_grid() {
    let app = app_of(Mode::OpenConfirm);
    let screen = render(&app);
    let compact: String = screen.chars().filter(|c| !c.is_whitespace()).collect();
    assert!(compact.contains("Enter执行"), "应提示 Enter 执行\n{screen}");
    assert!(compact.contains("打开确认"), "应有标题\n{screen}");
    assert!(!screen.contains("1002"), "弹窗必须遮住后面的表格\n{screen}");
}
