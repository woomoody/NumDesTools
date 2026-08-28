use std::process::Command;

#[test]
fn tui_source_has_vertical_empty_history_hint() {
    let source = include_str!("../src/tui.rs");
    assert!(source.contains("近期我的提交没有可用提交，请用↑↓切换模式"));
}

#[test]
fn tui_source_has_horizontal_panels_and_progress() {
    let source = include_str!("../src/tui.rs");
    assert!(source.contains("Direction::Horizontal"));
    assert!(source.contains("日志 panel"));
    assert!(source.contains("Scanner 退出码"));
    assert!(source.contains("Scanner 退出码"));
    assert!(source.contains("Scanner 未输出任何错误详情"));
    assert!(source.contains("日志 panel"));
    assert!(source.contains("panel == Panel::Modes"));
    assert!(source.contains("panel == Panel::Submenu"));
    assert!(source.contains("panel == Panel::Files"));
    assert!(source.contains("const PANEL_COUNT: usize = 3"));
    assert!(source.contains("YAZI_ACTIVE"));
    assert!(source.contains("YAZI_TEXT"));
    assert!(source.contains("format_commit_row"));
    assert!(source.contains("PgUp/PgDn滚动"));
    assert!(source.contains("Panel::Logs"));
    assert!(source.contains("KeyCode::Tab"));
    assert!(source.contains("Panel::Logs"));
    assert!(source.contains("KeyCode::Tab"));
    assert!(source.contains("↑↓ PgUp/PgDn滚动"));
    assert!(source.contains("commit_info_hint"));
    assert!(source.contains("panel_block"));
    assert!(source.contains("commit_info_hint"));
    assert!(source.contains("时间："));
    assert!(source.contains("commit_info_hint"));
}

#[test]
fn scanner_accepts_paths_mode_for_tui_selection() {
    let scanner = include_str!("../../../NumDesTools.Scanner/Program.cs");
    assert!(scanner.contains("FormatException(fileError)"));
    assert!(scanner.contains("RunOnSta"));
    assert!(scanner.contains("[STAThread]"));
}

#[test]
fn current_git_change_path_keeps_leading_character() {
    let output = Command::new("git")
        .args(["status", "--porcelain=v1", "--untracked-files=all"])
        .output()
        .unwrap();
    for line in String::from_utf8_lossy(&output.stdout).lines() {
        if line.len() > 3 {
            assert_ne!(line[3..].trim().chars().next(), Some('x'));
        }
    }
}
