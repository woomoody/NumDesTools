//! 界面中文化 + lazygit 式快捷键面板 + 底部高频提示（用户要求）。
//!
//! 键位真源在 `src/keymap.rs`：帮助面板和底部提示都由它生成，
//! 这里验证「面板真的把所有键位画出来了」「底部只放状态+高频键」。

use lazyxlsx::app::{App, Mode};
use lazyxlsx::keymap::GROUPS;
use lazyxlsx::model::{SheetModel, WorkbookModel};
use ratatui::backend::TestBackend;
use ratatui::Terminal;

fn app_of(rows: Vec<Vec<&str>>) -> App {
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
    let mut app = App::new_with_settings(
        WorkbookModel {
            sheets: vec![SheetModel {
                name: String::from("Sheet1"),
                rows: row_count,
                cols,
                cells,
                active_cell: None,
                top_left_cell: None,
            }],
            active_sheet_index: 0,
        },
        None,
    )
    .expect("app");
    app.set_viewport(20, 6);
    app
}

/// 渲染成「去掉空白」的一行串：宽字符在 buffer 里占两格，空格判断会误伤，所以统一挤掉空白。
fn render_squeezed(app: &App, width: u16, height: u16) -> String {
    let mut terminal = Terminal::new(TestBackend::new(width, height)).expect("terminal");
    terminal
        .draw(|frame| {
            lazyxlsx::tui::draw(frame, app);
        })
        .expect("draw");
    let buffer = terminal.backend().buffer().clone();
    let raw: String = buffer
        .content
        .iter()
        .map(|cell| cell.symbol())
        .collect::<Vec<_>>()
        .join("");
    raw.chars().filter(|c| !c.is_whitespace()).collect()
}

#[test]
fn help_panel_lists_every_group_and_keybinding() {
    let mut app = app_of(vec![vec!["#", "id"], vec!["", "1001"]]);
    app.mode = Mode::Help;

    let screen = render_squeezed(&app, 150, 60);

    assert!(screen.contains("快捷键与功能总览"), "帮助面板标题应为中文");
    for group in GROUPS {
        assert!(
            screen.contains(group.title),
            "帮助面板缺少分组「{}」\n{screen}",
            group.title
        );
        for binding in group.bindings {
            let keys: String = binding
                .keys
                .chars()
                .filter(|c| !c.is_whitespace())
                .collect();
            assert!(
                screen.contains(&keys),
                "帮助面板缺少键位「{}」（分组 {}）\n{screen}",
                binding.keys,
                group.title
            );
            let what: String = binding
                .what
                .chars()
                .filter(|c| !c.is_whitespace())
                .collect();
            assert!(
                screen.contains(&what),
                "帮助面板缺少说明「{}」\n{screen}",
                binding.what
            );
        }
    }
    assert!(screen.contains("?或Esc关闭"), "面板底部应有中文关闭提示");
}

#[test]
fn help_panel_uses_two_columns_and_still_shows_everything_on_a_normal_terminal() {
    let mut app = app_of(vec![vec!["#", "id"], vec!["", "1001"]]);
    app.mode = Mode::Help;

    // 30 行的普通终端：单栏放不下 48 项，应自动分两栏且一项不漏
    let screen = render_squeezed(&app, 120, 30);

    for group in GROUPS {
        assert!(
            screen.contains(group.title),
            "两栏布局下缺少分组「{}」\n{screen}",
            group.title
        );
        for binding in group.bindings {
            let keys: String = binding
                .keys
                .chars()
                .filter(|c| !c.is_whitespace())
                .collect();
            assert!(
                screen.contains(&keys),
                "两栏布局下缺少键位「{}」\n{screen}",
                binding.keys
            );
        }
    }
    assert!(
        !screen.contains("拉高终端"),
        "30 行终端两栏应能看全，不该再提示截断\n{screen}"
    );
}

#[test]
fn footer_shows_status_and_hot_keys_and_points_to_help() {
    let app = app_of(vec![vec!["#", "id"], vec!["", "1001"]]);

    let screen = render_squeezed(&app, 150, 30);

    assert!(screen.contains("全部快捷键"), "底部应提示 ? 打开全部快捷键");
    // 高频键必须来自键位表，抽查几个
    assert!(screen.contains("就绪"), "底部应同时显示状态: {screen}");
    for expected in ["Ctrl+S", "搜索", "命令"] {
        assert!(
            screen.contains(expected),
            "底部缺少高频键相关文案 {expected}: {screen}"
        );
    }
    assert!(
        !screen.contains("quit") && !screen.contains("help") && !screen.contains("edit"),
        "底部不应残留英文键位说明: {screen}"
    );
}

#[test]
fn title_bar_mode_labels_are_chinese() {
    let mut app = app_of(vec![vec!["#", "id"], vec!["", "1001"]]);

    let normal = render_squeezed(&app, 100, 20);
    assert!(normal.contains("lazyxlsx·普通"), "普通模式标题: {normal}");
    assert!(!normal.contains("NORMAL"), "不应再出现英文模式名: {normal}");

    app.mode = Mode::Insert;
    let insert = render_squeezed(&app, 100, 20);
    assert!(insert.contains("lazyxlsx·编辑"), "编辑模式标题: {insert}");

    // 帮助面板是全屏模态：遮罩会把标题栏也盖住（这是有意的），所以标题只在面板出现前可见
    app.mode = Mode::Help;
    let help = render_squeezed(&app, 100, 30);
    assert!(
        help.contains("快捷键与功能总览"),
        "帮助模式应显示面板标题: {help}"
    );
    assert!(
        !help.contains("NORMAL"),
        "帮助面板不应再出现英文模式名: {help}"
    );
}

#[test]
fn unsaved_marker_is_chinese() {
    let mut app = app_of(vec![vec!["#", "id"], vec!["", "1001"]]);
    app.dirty = true;

    let screen = render_squeezed(&app, 100, 20);

    assert!(
        screen.contains("未保存"),
        "有改动时标题应显示「未保存」: {screen}"
    );
    assert!(!screen.contains("dirty"), "不应残留 *dirty: {screen}");
}

#[test]
fn quit_dialog_is_fully_chinese() {
    let mut app = app_of(vec![vec!["#", "id"], vec!["", "1001"]]);
    app.mode = Mode::QuitConfirm;

    let screen = render_squeezed(&app, 120, 30);

    for expected in [
        "退出确认",
        "有未保存的改动",
        "另存为并退出",
        "覆盖原文件并退出",
        "放弃改动并退出",
    ] {
        assert!(
            screen.contains(expected),
            "退出确认框缺少「{expected}」: {screen}"
        );
    }
    assert!(!screen.contains("Unsaved"), "不应残留英文文案: {screen}");
}
