//! 文件提交历史的全屏 TUI。

mod git;
mod terminal;
mod view;

use std::{
    io::{self, stdout},
    path::{Path, PathBuf},
    process::{Command, Stdio},
};

use crossterm::event::{
    self, Event, KeyCode, KeyEvent, KeyEventKind, KeyModifiers, MouseButton, MouseEventKind,
};
use ratatui::{backend::CrosstermBackend, layout::Rect, widgets::TableState, Terminal};

use git::{
    filter_by_message, load_commits, pipe_diff_to_delta, pipe_diff_two_to_delta, resolve_file,
    Commit,
};
use terminal::{TerminalGuard, Tui};

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
enum Stage {
    CommitList,
    AuthorFilter,
    Search,
    Quit,
}

#[derive(Debug, PartialEq, Eq)]
enum CompareAction {
    Selected,
    Cancelled,
    Compare { first: String, second: String },
}

enum DiffAction {
    None,
    Workspace(String),
    Commits {
        first: String,
        second: String,
    },
    /// 用 lazyxlsx 打开选中提交里的这一版文件（T4.1 文件历史 → 版本感知）
    ViewVersion(String),
}

struct App {
    repo_root: PathBuf,
    file: PathBuf,
    display_file: String,
    commits: Vec<Commit>,
    visible: Vec<usize>,
    author_filter: String,
    search: String,
    stage: Stage,
    table_state: TableState,
    table_area: Rect,
    error: Option<String>,
    notice: Option<String>,
    first_compare_sha: Option<String>,
    loading_more: bool,
}

/// 无头验收：展示前两页的提交标识，不进入终端交互。
pub fn dump(file: &Path) -> io::Result<()> {
    let (repo, relative_file) = resolve_file(file)?;
    let first = load_commits(&repo, &relative_file, "")?;
    let next = if first.len() == 30 {
        git::load_more_commits(&repo, &relative_file, "", first.len())?
    } else {
        Vec::new()
    };
    println!(
        "{}",
        serde_json::json!({
            "first_page": first.iter().map(|commit| &commit.sha).collect::<Vec<_>>(),
            "next_page": next.iter().map(|commit| &commit.sha).collect::<Vec<_>>()
        })
    );
    Ok(())
}

pub fn run(file: &Path) -> io::Result<()> {
    let (repo_root, relative_file) = resolve_file(file)?;
    let commits = load_commits(&repo_root, &relative_file, "")?;
    if commits.is_empty() {
        return Err(io::Error::new(
            io::ErrorKind::NotFound,
            "没有找到该文件的提交记录",
        ));
    }
    let mut app = App {
        display_file: relative_file.display().to_string(),
        repo_root,
        file: relative_file,
        visible: (0..commits.len()).collect(),
        commits,
        author_filter: String::new(),
        search: String::new(),
        stage: Stage::CommitList,
        table_state: TableState::default().with_selected(Some(0)),
        table_area: Rect::default(),
        error: None,
        notice: None,
        first_compare_sha: None,
        loading_more: false,
    };

    let previous_hook = terminal::install_panic_hook();
    let mut guard = TerminalGuard::enter()?;
    let backend = CrosstermBackend::new(stdout());
    let mut terminal = Terminal::new(backend)?;
    let result = run_loop(&mut terminal, &mut guard, &mut app);
    let restore_result = guard.restore(&mut terminal);
    guard.active = false;
    std::panic::set_hook(previous_hook);
    result.and(restore_result)
}

fn run_loop(terminal: &mut Tui, guard: &mut TerminalGuard, app: &mut App) -> io::Result<()> {
    while app.stage != Stage::Quit {
        view::draw(terminal, app)?;
        match event::read()? {
            Event::Paste(text) => handle_paste(app, &text)?,
            Event::Key(key) if key.kind == KeyEventKind::Press => {
                if is_ctrl_c(key) {
                    app.stage = Stage::Quit;
                } else {
                    let action = handle_key(app, key)?;
                    show_diff(terminal, guard, app, action)?;
                }
            }
            Event::Mouse(mouse) if mouse.kind == MouseEventKind::Down(MouseButton::Left) => {
                select_clicked_row(app, mouse.row);
            }
            Event::FocusGained
            | Event::FocusLost
            | Event::Key(_)
            | Event::Mouse(_)
            | Event::Resize(_, _) => {}
        }
    }
    Ok(())
}

fn handle_key(app: &mut App, key: KeyEvent) -> io::Result<DiffAction> {
    app.error = None;
    app.notice = None;
    match app.stage {
        Stage::CommitList => match key.code {
            KeyCode::Up => move_selection(app, false),
            KeyCode::Down => {
                move_selection(app, true);
                if app
                    .table_state
                    .selected()
                    .is_some_and(|i| i + 1 >= app.visible.len())
                {
                    load_more_if_needed(app)?;
                }
            }
            KeyCode::Enter => {
                if let Some(commit) = selected_commit(app) {
                    return Ok(DiffAction::Workspace(commit.sha.clone()));
                }
            }
            KeyCode::Char('c') => {
                if let Some(commit) = selected_commit(app) {
                    let sha = commit.sha.clone();
                    match update_compare_selection(&mut app.first_compare_sha, &sha) {
                        CompareAction::Selected => {}
                        CompareAction::Cancelled => {
                            app.error = Some("已取消提交比对".to_string());
                        }
                        CompareAction::Compare { first, second } => {
                            return Ok(DiffAction::Commits { first, second });
                        }
                    }
                }
            }
            KeyCode::Char('o') => {
                // 用 lazyxlsx 打开该提交里的这一版（表格才有意义）
                if let Some(commit) = selected_commit(app) {
                    return Ok(DiffAction::ViewVersion(commit.sha.clone()));
                }
            }
            KeyCode::Char('a') => app.stage = Stage::AuthorFilter,
            KeyCode::Char('/') => app.stage = Stage::Search,
            KeyCode::Char('q') | KeyCode::Esc => app.stage = Stage::Quit,
            _ => {}
        },
        Stage::AuthorFilter => match key.code {
            KeyCode::Esc | KeyCode::Enter => app.stage = Stage::CommitList,
            KeyCode::Backspace => {
                app.author_filter.pop();
                reload_author(app)?;
            }
            KeyCode::Char(character) if !key.modifiers.contains(KeyModifiers::CONTROL) => {
                app.author_filter.push(character);
                reload_author(app)?;
            }
            _ => {}
        },
        Stage::Search => match key.code {
            KeyCode::Esc | KeyCode::Enter => app.stage = Stage::CommitList,
            KeyCode::Backspace => {
                app.search.pop();
                apply_search(app);
            }
            KeyCode::Char(character) if !key.modifiers.contains(KeyModifiers::CONTROL) => {
                app.search.push(character);
                apply_search(app);
            }
            _ => {}
        },
        Stage::Quit => {}
    }
    Ok(DiffAction::None)
}

fn handle_paste(app: &mut App, text: &str) -> io::Result<()> {
    let clean = text.replace(['\r', '\n'], "");
    match app.stage {
        Stage::AuthorFilter => {
            app.author_filter.push_str(&clean);
            reload_author(app)
        }
        Stage::Search => {
            app.search.push_str(&clean);
            apply_search(app);
            Ok(())
        }
        Stage::CommitList | Stage::Quit => Ok(()),
    }
}

fn load_more_if_needed(app: &mut App) -> io::Result<()> {
    if app.loading_more || app.commits.len() < 30 {
        return Ok(());
    }
    app.loading_more = true;
    let result = git::load_more_commits(
        &app.repo_root,
        &app.file,
        &app.author_filter,
        app.commits.len(),
    );
    app.loading_more = false;
    match result {
        Ok(more) => {
            let start = app.commits.len();
            app.commits.extend(more);
            app.visible.extend(start..app.commits.len());
        }
        Err(error) => app.error = Some(error.to_string()),
    }
    Ok(())
}

fn reload_author(app: &mut App) -> io::Result<()> {
    match load_commits(&app.repo_root, &app.file, &app.author_filter) {
        Ok(commits) => {
            app.commits = commits;
            apply_search(app);
            app.error = None;
        }
        Err(error) => app.error = Some(error.to_string()),
    }
    Ok(())
}

fn apply_search(app: &mut App) {
    app.visible = filter_by_message(&app.commits, &app.search);
    app.table_state
        .select((!app.visible.is_empty()).then_some(0));
}

fn move_selection(app: &mut App, forward: bool) {
    let len = app.visible.len();
    if len == 0 {
        app.table_state.select(None);
        return;
    }
    let current = app.table_state.selected().unwrap_or(0);
    let next = if forward {
        (current + 1).min(len - 1)
    } else {
        current.checked_sub(1).unwrap_or(len - 1)
    };
    app.table_state.select(Some(next));
}

fn select_clicked_row(app: &mut App, row: u16) {
    let first_data_row = app.table_area.y.saturating_add(3);
    if row < first_data_row || row >= app.table_area.bottom().saturating_sub(1) {
        return;
    }
    let clicked = usize::from(row - first_data_row) + app.table_state.offset();
    if clicked < app.visible.len() {
        app.table_state.select(Some(clicked));
    }
}

fn selected_commit(app: &App) -> Option<&Commit> {
    app.table_state
        .selected()
        .and_then(|position| app.visible.get(position))
        .and_then(|index| app.commits.get(*index))
}

fn update_compare_selection(first_compare_sha: &mut Option<String>, sha: &str) -> CompareAction {
    let Some(first) = first_compare_sha.take() else {
        *first_compare_sha = Some(sha.to_string());
        return CompareAction::Selected;
    };
    if first == sha {
        return CompareAction::Cancelled;
    }
    CompareAction::Compare {
        first,
        second: sha.to_string(),
    }
}

fn show_diff(
    terminal: &mut Tui,
    guard: &mut TerminalGuard,
    app: &mut App,
    action: DiffAction,
) -> io::Result<()> {
    let result = match action {
        DiffAction::None => return Ok(()),
        DiffAction::Workspace(sha) => {
            guard.suspend(terminal)?;
            print_loading("正在比对与工作区的差异");
            let r = pipe_diff_to_delta(&app.repo_root, &app.file, &sha);
            clear_loading();
            r
        }
        DiffAction::Commits { first, second } => {
            guard.suspend(terminal)?;
            print_loading("正在比对两个提交的差异");
            let r = pipe_diff_two_to_delta(&app.repo_root, &app.file, &first, &second);
            clear_loading();
            r
        }
        DiffAction::ViewVersion(sha) => {
            // 不 suspend：只起一个独立 WT 标签，不进本 TUI 的控制台
            return match open_version(app, &sha) {
                Ok(()) => {
                    app.notice = Some(format!(
                        "已用 lazyxlsx 打开 {} @{sha}（新标签页）",
                        app.display_file
                    ));
                    Ok(())
                }
                Err(error) => {
                    app.error = Some(error.to_string());
                    Ok(())
                }
            };
        }
    };
    guard.resume(terminal)?;
    if let Err(error) = result {
        app.error = Some(error.to_string());
    }
    Ok(())
}

/// 打印加载提示（suspend 后、diff 生成前，给用户即时反馈）
fn print_loading(label: &str) {
    use std::io::Write;
    print!("\r⏳ {label}...");
    let _ = std::io::stdout().flush();
}

/// 清除加载提示
fn clear_loading() {
    use std::io::Write;
    print!("\r{}\r", " ".repeat(60));
    let _ = std::io::stdout().flush();
}

fn is_ctrl_c(key: KeyEvent) -> bool {
    key.modifiers.contains(KeyModifiers::CONTROL) && key.code == KeyCode::Char('c')
}

/// 表格扩展名（只有这些才值得用 lazyxlsx 开历史版本）
fn is_table(path: &Path) -> bool {
    path.extension()
        .and_then(|extension| extension.to_str())
        .map(|extension| {
            matches!(
                extension.to_ascii_lowercase().as_str(),
                "xlsx" | "xlsm" | "xls"
            )
        })
        .unwrap_or(false)
}

/// 去掉 Windows `canonicalize()` 产生的 verbatim 前缀（`\\?\C:\…` / `\\?\UNC\…`）。
/// 交给 git / lazyxlsx / cmd 之前先转回普通路径：显示更干净，也少一层 cmd 转义风险。
fn plain_path(path: &Path) -> String {
    let text = path.display().to_string();
    if let Some(rest) = text.strip_prefix(r"\\?\UNC\") {
        return format!(r"\\{rest}");
    }
    match text.strip_prefix(r"\\?\") {
        Some(rest) => rest.to_string(),
        None => text,
    }
}

/// 构造「用 lazyxlsx 打开该提交里的这一版」的命令（纯函数，便于单测）。
///
/// 走新 Windows Terminal 标签：本 TUI 占着当前控制台，原地起 lazyxlsx 会
/// 「画得出来但按键进不去」（与 lazygit 侧同因）。
fn version_view_argv(abs_path: &Path, sha: &str) -> Vec<String> {
    let file_name = abs_path
        .file_name()
        .and_then(|name| name.to_str())
        .unwrap_or("workbook");
    vec![
        "wt.exe".to_string(),
        "new-tab".to_string(),
        "--title".to_string(),
        format!("lazyxlsx - {file_name}@{sha}"),
        "cmd".to_string(),
        "/c".to_string(),
        "lazyxlsx".to_string(),
        plain_path(abs_path),
        format!("@{sha}"),
    ]
}

/// 测试用开关：设 GIT_HISTORY_DRYRUN=1 时不真的开标签页，只把命令追加进日志文件
/// （自动化可验证「按键 → 选中提交 → 命令」整条链路，又不会弹窗抢前台）。
fn dry_run_enabled() -> bool {
    std::env::var("GIT_HISTORY_DRYRUN")
        .map(|value| {
            matches!(
                value.trim().to_ascii_lowercase().as_str(),
                "1" | "true" | "yes"
            )
        })
        .unwrap_or(false)
}

/// 用 lazyxlsx 打开选中提交里的这一版文件（T4.1）。
fn open_version(app: &App, sha: &str) -> io::Result<()> {
    let abs_path = app.repo_root.join(&app.file);
    if !is_table(&abs_path) {
        return Err(io::Error::new(
            io::ErrorKind::InvalidInput,
            format!(
                "「o」只对表格文件（.xlsx/.xlsm/.xls）生效：{}",
                app.display_file
            ),
        ));
    }
    let argv = version_view_argv(&abs_path, sha);
    if dry_run_enabled() {
        use std::io::Write;
        let log = std::env::temp_dir().join("git-history-open.log");
        let mut file = std::fs::OpenOptions::new()
            .create(true)
            .append(true)
            .open(log)?;
        writeln!(file, "{}", argv.join(" "))?;
        return Ok(());
    }
    Command::new(&argv[0])
        .args(&argv[1..])
        .stdin(Stdio::null())
        .stdout(Stdio::null())
        .stderr(Stdio::null())
        .spawn()?;
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::{is_table, plain_path, update_compare_selection, version_view_argv, CompareAction};
    use std::path::Path;

    #[test]
    fn plain_path_strips_windows_verbatim_prefix() {
        assert_eq!(
            plain_path(Path::new(r"\\?\C:\M1Work\Public\Excels\Tables\Item.xlsx")),
            r"C:\M1Work\Public\Excels\Tables\Item.xlsx"
        );
        assert_eq!(
            plain_path(Path::new(r"\\?\UNC\server\share\a.xlsx")),
            r"\\server\share\a.xlsx"
        );
        assert_eq!(
            plain_path(Path::new(r"C:\already\plain.xlsx")),
            r"C:\already\plain.xlsx"
        );
    }

    #[test]
    fn version_view_argv_has_no_verbatim_prefix() {
        let argv = version_view_argv(
            Path::new(r"\\?\C:\M1Work\Public\Excels\Tables\Item.xlsx"),
            "b70a4e2",
        );

        assert!(
            !argv.iter().any(|a| a.contains(r"\\?\")),
            "verbatim 前缀应被剥掉（cmd/lazyxlsx 都不喜欢它）: {argv:?}"
        );
        assert!(argv
            .iter()
            .any(|a| a == r"C:\M1Work\Public\Excels\Tables\Item.xlsx"));
    }

    #[test]
    fn version_view_argv_opens_lazyxlsx_at_that_commit() {
        let argv = version_view_argv(
            Path::new(r"C:\M1Work\Public\Excels\Tables\Item.xlsx"),
            "b70a4e2",
        );

        assert_eq!(argv[0], "wt.exe");
        assert_eq!(argv[1], "new-tab");
        assert!(argv.contains(&"lazyxlsx".to_string()), "{argv:?}");
        assert!(
            argv.iter().any(|a| a.ends_with("Item.xlsx")),
            "应带上工作区里的文件路径（lazyxlsx 用它定位仓库）: {argv:?}"
        );
        assert_eq!(
            argv.last().unwrap(),
            "@b70a4e2",
            "版本以 @<sha> 传给 lazyxlsx"
        );
        assert!(
            argv.iter().any(|a| a.contains("Item.xlsx@b70a4e2")),
            "标题带版本: {argv:?}"
        );
    }

    #[test]
    fn version_view_argv_uses_new_tab_not_in_place() {
        // 原地起 TUI 会跟本 TUI 抢控制台：必须新标签
        let argv = version_view_argv(Path::new(r"C:\t\a.xlsx"), "abc1234");
        assert!(argv.contains(&"new-tab".to_string()));
        assert!(!argv.contains(&"--workdir".to_string()));
    }

    #[test]
    fn is_table_accepts_excel_extensions_only() {
        assert!(is_table(Path::new(r"C:\a\b.XLSX")));
        assert!(is_table(Path::new(r"C:\a\b.xlsm")));
        assert!(is_table(Path::new(r"C:\a\b.xls")));
        assert!(!is_table(Path::new(r"C:\a\b.txt")));
        assert!(!is_table(Path::new(r"C:\a\b.rs")));
        assert!(!is_table(Path::new(r"C:\a\noext")));
    }

    #[test]
    fn selects_first_commit_when_compare_is_empty() {
        let mut first = None;

        let action = update_compare_selection(&mut first, "abc1234");

        assert_eq!(action, CompareAction::Selected);
        assert_eq!(first.as_deref(), Some("abc1234"));
    }

    #[test]
    fn cancels_compare_when_second_commit_matches_first() {
        let mut first = Some("abc1234".to_string());

        let action = update_compare_selection(&mut first, "abc1234");

        assert_eq!(action, CompareAction::Cancelled);
        assert_eq!(first, None);
    }

    #[test]
    fn compares_and_clears_selection_when_second_commit_differs() {
        let mut first = Some("abc1234".to_string());

        let action = update_compare_selection(&mut first, "def5678");

        assert_eq!(
            action,
            CompareAction::Compare {
                first: "abc1234".to_string(),
                second: "def5678".to_string(),
            }
        );
        assert_eq!(first, None);
    }
}
