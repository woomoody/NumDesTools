use crate::terminal::{install_panic_hook, TerminalGuard, Tui};
use crossterm::event::{self, Event, KeyCode, KeyEventKind};
use ratatui::{
    backend::CrosstermBackend,
    layout::{Constraint, Direction, Layout, Rect},
    style::{Color, Modifier, Style},
    text::Span,
    widgets::{Block, Borders, Clear, List, ListItem, ListState, Paragraph},
};
use std::{io, path::PathBuf, process::Command};

#[derive(Clone, Copy, PartialEq, Eq)]
enum Mode {
    Changed,
    History,
    Commit,
    All,
}
impl Mode {
    const ALL: [Mode; 4] = [Mode::Changed, Mode::History, Mode::Commit, Mode::All];
    fn label(self) -> &'static str {
        match self {
            Self::Changed => "当前 Git 变更 + 暂存区",
            Self::History => "近期我的提交",
            Self::Commit => "指定某次提交",
            Self::All => "全部配置表",
        }
    }
}
#[derive(Clone)]
struct CommitEntry {
    sha: String,
    label: String,
    author: String,
    date: String,
}
#[derive(Clone)]
struct FileEntry {
    path: String,
    label: String,
    exportable: bool,
    selected: bool,
}
#[derive(Clone, Copy, PartialEq, Eq)]
enum Panel {
    Modes,
    Submenu,
    Files,
    Logs,
}

const PANEL_COUNT: usize = 3;
const YAZI_BG: Color = Color::Rgb(22, 25, 29);
const YAZI_PANEL: Color = Color::Rgb(30, 34, 46);
const YAZI_ACTIVE: Color = Color::Rgb(69, 71, 90);
const YAZI_TEXT: Color = Color::Rgb(205, 214, 244);
const YAZI_MUTED: Color = Color::Rgb(127, 132, 156);

fn rotate_panel_content(panel: Panel, has_submenu: bool) -> usize {
    match (panel, has_submenu) {
        (Panel::Modes, _) => 0,
        (Panel::Submenu, true) => 1,
        (Panel::Files, true) => 2,
        (Panel::Files, false) => 1,
        (Panel::Submenu, false) => 0,
        (Panel::Logs, _) => 0,
    }
}

pub fn run(repo: PathBuf) -> io::Result<()> {
    install_panic_hook();
    let mut guard = TerminalGuard::enter()?;
    let mut terminal = ratatui::Terminal::new(CrosstermBackend::new(io::stdout()))?;
    let result = run_core(&mut terminal, repo);
    guard.restore(&mut terminal)?;
    result
}

fn run_core(terminal: &mut Tui, repo: PathBuf) -> io::Result<()> {
    let mut mode_index = 0;
    let mut panel = Panel::Modes;
    let mut submenu_index = 0;
    let mut file_index = 0;
    let mut commits = Vec::new();
    let mut files = load_files(&repo, Mode::Changed, None);
    let mut status =
        String::from("↑↓ 选择模式 · → 进入下一级 · ← 返回上一级 · Enter 导出 · Esc/q 退出");
    let mut progress = String::new();
    let mut logs = vec!["TUI 已启动".to_owned()];
    let mut log_offset = 0usize;
    loop {
        terminal.draw(|frame| {
            draw(
                frame,
                &repo,
                mode_index,
                panel,
                &commits,
                submenu_index,
                &files,
                file_index,
                &status,
                &progress,
                &logs,
                log_offset,
            )
        })?;
        let Event::Key(key) = event::read()? else {
            continue;
        };
        if key.kind != KeyEventKind::Press {
            continue;
        }
        if key.code == KeyCode::Esc || (key.code == KeyCode::Char('q') && panel != Panel::Files) {
            return Ok(());
        }
        match key.code {
            KeyCode::Tab => panel = next_panel(panel, !commits.is_empty()),
            KeyCode::Up if panel == Panel::Logs => log_offset = log_offset.saturating_sub(1),
            KeyCode::Down if panel == Panel::Logs => {
                log_offset = (log_offset + 1).min(logs.len().saturating_sub(1))
            }
            KeyCode::PageUp if panel == Panel::Logs => log_offset = log_offset.saturating_sub(8),
            KeyCode::PageDown if panel == Panel::Logs => {
                log_offset = (log_offset + 8).min(logs.len().saturating_sub(1))
            }
            KeyCode::Up => move_up(panel, &mut mode_index, &mut submenu_index, &mut file_index),
            KeyCode::Down => move_down(
                panel,
                &mut mode_index,
                &mut submenu_index,
                &mut file_index,
                commits.len(),
                files.len(),
            ),
            KeyCode::Left => panel = previous_panel(panel, !commits.is_empty()),
            KeyCode::Right => panel = next_panel(panel, !commits.is_empty()),
            KeyCode::Enter if panel == Panel::Files => {
                let selected: Vec<String> = files
                    .iter()
                    .filter(|e| e.selected && e.exportable)
                    .map(|e| e.path.clone())
                    .collect();
                if selected.is_empty() {
                    status = "[ERROR] 没有选择可导出的文件".into();
                    logs.push("[ERROR] 没有选择可导出的文件".into())
                } else {
                    progress = format!(
                        "⟳ 正在导出 1/{}：{}",
                        selected.len(),
                        selected.first().unwrap_or(&String::new())
                    );
                    terminal.draw(|frame| {
                        draw(
                            frame,
                            &repo,
                            mode_index,
                            panel,
                            &commits,
                            submenu_index,
                            &files,
                            file_index,
                            &status,
                            &progress,
                            &logs,
                            log_offset,
                        )
                    })?;
                    logs.push(format!("开始导出 {} 个文件", selected.len()));
                    status = execute(&repo, &selected, &mut progress, &mut logs, &mut log_offset)
                }
            }
            KeyCode::Char(' ')
                if panel == Panel::Files && !files.is_empty() && files[file_index].exportable =>
            {
                files[file_index].selected = !files[file_index].selected
            }
            _ => {}
        }
        if matches!(key.code, KeyCode::Up | KeyCode::Down) && panel == Panel::Modes {
            let mode = Mode::ALL[mode_index];
            commits = load_submenu(&repo, mode, 30);
            submenu_index = 0;
            files = load_files(&repo, mode, commits.first().map(|c| c.sha.as_str()));
            file_index = 0;
            status = if mode == Mode::History && commits.is_empty() {
                "近期我的提交没有可用提交，请用↑↓切换模式".into()
            } else {
                "↑↓选择 · →进入下一级 · ←返回上一级 · Enter导出".into()
            };
        } else if matches!(key.code, KeyCode::Up | KeyCode::Down) && panel == Panel::Submenu {
            let mode = Mode::ALL[mode_index];
            let sha = commits.get(submenu_index).map(|c| c.sha.as_str());
            files = load_files(&repo, mode, sha);
            file_index = 0;
        }
    }
}

fn move_up(panel: Panel, mode: &mut usize, submenu: &mut usize, file: &mut usize) {
    match panel {
        Panel::Modes => *mode = mode.saturating_sub(1),
        Panel::Submenu => *submenu = submenu.saturating_sub(1),
        Panel::Files => *file = file.saturating_sub(1),
        Panel::Logs => {}
    }
}
fn move_down(
    panel: Panel,
    mode: &mut usize,
    submenu: &mut usize,
    file: &mut usize,
    submenu_len: usize,
    file_len: usize,
) {
    match panel {
        Panel::Modes => *mode = (*mode + 1).min(Mode::ALL.len() - 1),
        Panel::Submenu if submenu_len > 0 => *submenu = (*submenu + 1).min(submenu_len - 1),
        Panel::Files if file_len > 0 => *file = (*file + 1).min(file_len - 1),
        Panel::Logs => {}
        _ => {}
    }
}
fn next_panel(panel: Panel, has_submenu: bool) -> Panel {
    match panel {
        Panel::Modes if has_submenu => Panel::Submenu,
        Panel::Modes => Panel::Files,
        Panel::Submenu => Panel::Files,
        Panel::Files => Panel::Logs,
        Panel::Logs => Panel::Modes,
    }
}
fn previous_panel(panel: Panel, has_submenu: bool) -> Panel {
    match panel {
        Panel::Modes => Panel::Modes,
        Panel::Submenu => Panel::Modes,
        Panel::Files if has_submenu => Panel::Submenu,
        Panel::Files => Panel::Modes,
        Panel::Logs => Panel::Files,
    }
}

fn load_submenu(repo: &PathBuf, mode: Mode, limit: usize) -> Vec<CommitEntry> {
    if !matches!(mode, Mode::History | Mode::Commit) {
        return Vec::new();
    }
    let n = limit.to_string();
    let author = if mode == Mode::History {
        git_lines(repo, &["config", "user.name"])
            .first()
            .cloned()
            .unwrap_or_default()
    } else {
        String::new()
    };
    let mut args = vec![
        "log".to_owned(),
        "-n".to_owned(),
        n,
        "--date=format:%Y-%m-%d %H:%M".to_owned(),
        "--format=%H%x09%h%x09%ad%x09%an%x09%s".to_owned(),
    ];
    if mode == Mode::History {
        if author.is_empty() {
            return Vec::new();
        }
        args.push("--author".to_owned());
        args.push(author);
    }
    match Command::new("git")
        .current_dir(repo)
        .args(args.iter().map(String::as_str))
        .output()
    {
        Ok(output) if output.status.success() => String::from_utf8_lossy(&output.stdout)
            .lines()
            .filter_map(|line| {
                let mut parts = line.splitn(5, '\t');
                let sha = parts.next()?.to_owned();
                let short = parts.next()?.to_owned();
                let date = parts.next()?.to_owned();
                let author = parts.next()?.to_owned();
                let subject = parts.next()?.to_owned();
                Some(CommitEntry {
                    sha,
                    label: format!("{short} {subject}"),
                    date,
                    author,
                })
            })
            .collect(),
        _ => Vec::new(),
    }
}
fn load_files(repo: &PathBuf, mode: Mode, sha: Option<&str>) -> Vec<FileEntry> {
    let paths = match mode {
        Mode::Changed => changed_paths(repo),
        Mode::Commit => sha
            .map(|s| {
                git_lines(
                    repo,
                    &["diff-tree", "--no-commit-id", "--name-only", "-r", s],
                )
            })
            .unwrap_or_default(),
        Mode::History => sha
            .map(|s| git_lines(repo, &["show", "--format=", "--name-only", s]))
            .unwrap_or_default(),
        Mode::All => scan_excels(repo),
    };
    let mut paths: Vec<String> = paths.into_iter().filter(|p| !p.is_empty()).collect();
    paths.sort();
    paths.dedup();
    paths
        .into_iter()
        .map(|path| {
            let label = path.replace('\\', "/");
            let full = repo.join(&path);
            let exportable = is_exportable(&label) && full.is_file();
            FileEntry {
                path: full.to_string_lossy().into(),
                label,
                exportable,
                selected: exportable,
            }
        })
        .collect()
}
fn changed_paths(repo: &PathBuf) -> Vec<String> {
    match Command::new("git")
        .current_dir(repo)
        .args(["status", "--porcelain=v1", "--untracked-files=all"])
        .output()
    {
        Ok(o) if o.status.success() => String::from_utf8_lossy(&o.stdout)
            .lines()
            .filter_map(|l| {
                if l.len() <= 3 {
                    None
                } else {
                    let p = l[3..].trim();
                    Some(p.rsplit_once(" -> ").map(|(_, n)| n).unwrap_or(p).into())
                }
            })
            .collect(),
        _ => Vec::new(),
    }
}
fn git_lines(repo: &PathBuf, args: &[&str]) -> Vec<String> {
    match Command::new("git").current_dir(repo).args(args).output() {
        Ok(o) if o.status.success() => String::from_utf8_lossy(&o.stdout)
            .lines()
            .map(str::trim)
            .filter(|l| !l.is_empty())
            .map(str::to_owned)
            .collect(),
        _ => Vec::new(),
    }
}
fn scan_excels(repo: &PathBuf) -> Vec<String> {
    ["Excels/Localizations", "Excels/Tables", "Excels/UIs"]
        .into_iter()
        .flat_map(|r| {
            let root = repo.join(r);
            if root.exists() {
                walk_files(&root, repo)
            } else {
                Vec::new()
            }
        })
        .collect()
}
fn walk_files(root: &std::path::Path, repo: &PathBuf) -> Vec<String> {
    let mut out = Vec::new();
    if let Ok(items) = std::fs::read_dir(root) {
        for item in items.flatten() {
            let p = item.path();
            if p.is_dir() {
                out.extend(walk_files(&p, repo))
            } else if p.extension().is_some_and(|e| {
                e.eq_ignore_ascii_case("xlsx")
                    || e.eq_ignore_ascii_case("xls")
                    || e.eq_ignore_ascii_case("xlsm")
            }) {
                if let Ok(r) = p.strip_prefix(repo) {
                    out.push(r.to_string_lossy().replace('\\', "/"))
                }
            }
        }
    }
    out
}
fn is_exportable(path: &str) -> bool {
    let lower = path.to_ascii_lowercase();
    (lower.ends_with(".xlsx") || lower.ends_with(".xls"))
        && !path.contains('#')
        && !path.contains('~')
}

fn truncate_text(text: &str, max_chars: usize) -> String {
    let chars: Vec<char> = text.chars().collect();
    if chars.len() <= max_chars {
        text.to_owned()
    } else {
        format!(
            "{}…",
            chars[..max_chars.saturating_sub(1)]
                .iter()
                .collect::<String>()
        )
    }
}

fn format_commit_row(commit: &CommitEntry, focused: bool, width: usize) -> String {
    let prefix = if focused { "▶" } else { " " };
    let short = commit.label.split_whitespace().next().unwrap_or("");
    let subject = commit.label.strip_prefix(short).unwrap_or("").trim();
    let subject_width = width.saturating_sub(2 + 8 + 3);
    format!(
        "{prefix} {:<8} · {}",
        truncate_text(short, 8),
        truncate_text(subject, subject_width)
    )
}

fn panel_block(title: String, focused: bool) -> Block<'static> {
    let border = if focused {
        Color::Rgb(249, 226, 175)
    } else {
        Color::Rgb(88, 91, 112)
    };
    Block::default()
        .style(Style::default().bg(YAZI_PANEL))
        .borders(Borders::ALL)
        .border_style(Style::default().fg(border))
        .title(title)
}

fn commit_info_hint(commit: Option<&CommitEntry>) -> String {
    commit
        .map(|c| format!("时间：{}  作者：{}  SHA：{}", c.date, c.author, c.sha))
        .unwrap_or_else(|| "未选择提交".to_owned())
}

fn execute(
    repo: &PathBuf,
    selected: &[String],
    progress: &mut String,
    logs: &mut Vec<String>,
    log_offset: &mut usize,
) -> String {
    let scanner = std::env::var_os("NUMDESTOOLS_SCANNER")
        .map(PathBuf::from)
        .unwrap_or_else(|| {
            PathBuf::from(
                r"C:\Pro\ExcelToolsAlbum\ExcelDna-Pro\NumDesTools\NumDesTools.Scanner\bin\Debug\net9.0-windows\NumDesTools.Scanner.exe",
            )
        });
    if !scanner.is_file() {
        logs.push(format!("[ERROR] 找不到 Scanner：{}", scanner.display()));
        return format!("[ERROR] 找不到 Scanner：{}", scanner.display());
    }
    let list = std::env::temp_dir().join(format!("lazyexport-{}.txt", std::process::id()));
    if let Err(e) = std::fs::write(&list, selected.join("\n")) {
        logs.push(format!("[ERROR] 写入文件清单失败：{e}"));
        return format!("[ERROR] 写文件清单失败：{e}");
    }
    *progress = format!(
        "⟳ 正在导出 1/{}：{}",
        selected.len(),
        selected.first().unwrap_or(&String::new())
    );
    let output = Command::new(scanner)
        .current_dir(repo)
        .args(["--export-lua", "paths", list.to_string_lossy().as_ref()])
        .output();
    let _ = std::fs::remove_file(&list);
    *progress = "".into();
    match output {
        Ok(o) if o.status.success() => {
            let text = String::from_utf8_lossy(&o.stdout).trim().to_owned();
            logs.extend(text.lines().map(str::to_owned));
            if text.contains("没有需要导出") {
                logs.push("没有需要导出的 Excel 文件".into());
            }
            *log_offset = logs.len().saturating_sub(8);
            text
        }
        Ok(o) => {
            let stdout = String::from_utf8_lossy(&o.stdout).trim().to_owned();
            let stderr = String::from_utf8_lossy(&o.stderr).trim().to_owned();
            logs.push(format!("[ERROR] Scanner 退出码：{}", o.status));
            logs.extend(stdout.lines().map(str::to_owned));
            logs.extend(stderr.lines().map(str::to_owned));
            if stdout.is_empty() && stderr.is_empty() {
                logs.push("[ERROR] Scanner 未输出任何错误详情".into());
            }
            *log_offset = logs.len().saturating_sub(8);
            format!(
                "[ERROR] Scanner 退出失败：{}",
                if !stderr.is_empty() {
                    stderr
                } else if !stdout.is_empty() {
                    stdout
                } else {
                    "无错误详情".to_owned()
                }
            )
        }
        Err(e) => {
            logs.push(format!("[ERROR] 启动 Scanner 失败：{e}"));
            format!("[ERROR] 启动 Scanner 失败：{e}")
        }
    }
}

fn draw(
    frame: &mut ratatui::Frame,
    repo: &PathBuf,
    mode_index: usize,
    panel: Panel,
    commits: &[CommitEntry],
    submenu_index: usize,
    files: &[FileEntry],
    file_index: usize,
    status: &str,
    progress: &str,
    logs: &[String],
    log_offset: usize,
) {
    let size = frame.size();
    let areas = Layout::default()
        .direction(Direction::Vertical)
        .constraints([
            Constraint::Length(3),
            Constraint::Min(8),
            Constraint::Length(3),
            Constraint::Length(8),
        ])
        .split(size);
    frame.render_widget(Block::default().style(Style::default().bg(YAZI_BG)), size);
    frame.render_widget(
        Paragraph::new("NumDesTools 合法导表").block(
            Block::default()
                .style(Style::default().bg(YAZI_PANEL))
                .borders(Borders::ALL)
                .title(" lazyexport-tui "),
        ),
        areas[0],
    );
    let has_submenu = !commits.is_empty();
    let _ = PANEL_COUNT;
    let _active_panel = rotate_panel_content(panel, has_submenu);
    let widths = [
        Constraint::Percentage(28),
        Constraint::Percentage(32),
        Constraint::Percentage(40),
    ];
    let columns = Layout::default()
        .direction(Direction::Horizontal)
        .constraints(widths)
        .split(areas[1]);
    let modes: Vec<ListItem<'static>> = Mode::ALL
        .iter()
        .enumerate()
        .map(|(i, m)| {
            ListItem::new(Span::styled(
                format!(
                    "{} {}",
                    if i == mode_index && panel == Panel::Modes {
                        "▶"
                    } else {
                        "  "
                    },
                    m.label()
                ),
                if i == mode_index && panel == Panel::Modes {
                    Style::default()
                        .fg(Color::Yellow)
                        .add_modifier(Modifier::BOLD)
                } else {
                    Style::default()
                },
            ))
        })
        .collect();
    let mut state = ListState::default();
    if panel == Panel::Modes {
        state.select(Some(mode_index));
    }
    frame.render_stateful_widget(
        List::new(modes)
            .block(panel_block(
                "模式 · ↑↓ · →进入".to_owned(),
                panel == Panel::Modes,
            ))
            .highlight_style(Style::default().fg(YAZI_TEXT).bg(YAZI_ACTIVE)),
        columns[0],
        &mut state,
    );
    if has_submenu {
        let items: Vec<ListItem<'static>> = commits
            .iter()
            .enumerate()
            .map(|(i, c)| {
                ListItem::new(Span::styled(
                    format_commit_row(
                        c,
                        i == submenu_index && panel == Panel::Submenu,
                        columns[1].width as usize,
                    ),
                    if i == submenu_index && panel == Panel::Submenu {
                        Style::default().fg(YAZI_TEXT).bg(YAZI_ACTIVE)
                    } else {
                        Style::default().fg(YAZI_TEXT)
                    },
                ))
            })
            .collect();
        let mut st = ListState::default();
        if panel == Panel::Submenu {
            st.select(Some(submenu_index));
        }
        frame.render_stateful_widget(
            List::new(items)
                .block(panel_block(
                    "子菜单 · ↑↓ · →进入 · ←返回".to_owned(),
                    panel == Panel::Submenu,
                ))
                .highlight_style(Style::default().fg(YAZI_TEXT).bg(YAZI_ACTIVE)),
            columns[1],
            &mut st,
        );
    } else {
        frame.render_widget(
            Paragraph::new("当前模式没有子菜单\n← 返回模式 · → 进入文件")
                .style(Style::default().fg(YAZI_MUTED))
                .block(Block::default().borders(Borders::ALL).title("子菜单")),
            columns[1],
        );
    }
    let file_layout = Layout::default()
        .direction(Direction::Vertical)
        .constraints([Constraint::Length(3), Constraint::Min(3)])
        .split(columns[2]);
    frame.render_widget(
        Paragraph::new(commit_info_hint(commits.get(submenu_index)))
            .style(Style::default().fg(YAZI_MUTED))
            .block(panel_block("提交提示".to_owned(), false)),
        file_layout[0],
    );
    let files_area = file_layout[1];
    let items: Vec<ListItem<'static>> = files
        .iter()
        .enumerate()
        .map(|(i, f)| {
            let mark = if !f.exportable {
                "[-]"
            } else if f.selected {
                "[x]"
            } else {
                "[ ]"
            };
            let style = if !f.exportable {
                Style::default().fg(YAZI_MUTED)
            } else if i == file_index && panel == Panel::Files {
                Style::default().fg(YAZI_TEXT).bg(YAZI_ACTIVE)
            } else {
                Style::default().fg(YAZI_TEXT)
            };
            ListItem::new(Span::styled(format!("{} {}", mark, f.label), style))
        })
        .collect();
    let mut fs = ListState::default();
    if panel == Panel::Files && !files.is_empty() {
        fs.select(Some(file_index))
    };
    frame.render_stateful_widget(
        List::new(items)
            .block(panel_block(
                format!("文件 · {} 项 · Space勾选 · Enter导出", files.len()),
                panel == Panel::Files,
            ))
            .highlight_style(Style::default().fg(YAZI_TEXT).bg(YAZI_ACTIVE)),
        files_area,
        &mut fs,
    );
    frame.render_widget(
        Paragraph::new(format!(
            "仓库：{}\n{}\n{}",
            repo.display(),
            status,
            progress
        )),
        areas[2],
    );
    let visible_logs = logs
        .iter()
        .skip(log_offset)
        .take(8)
        .cloned()
        .collect::<Vec<_>>()
        .join("\n");
    frame.render_widget(
        Paragraph::new(visible_logs).block(panel_block(
            format!(
                "日志 panel · {}-{} / {} · {}",
                log_offset + 1,
                (log_offset + 8).min(logs.len()),
                logs.len(),
                if panel == Panel::Logs {
                    "日志区 · Tab聚焦 · ↑↓ PgUp/PgDn滚动"
                } else {
                    "Tab聚焦"
                }
            ),
            panel == Panel::Logs,
        )),
        areas[3],
    );
    if files.is_empty() {
        let area = centered(size, 60, 5);
        frame.render_widget(Clear, area);
        frame.render_widget(
            Paragraph::new("当前模式没有找到文件。\n请用 ↑↓ 切换模式，← 返回上一级，Esc 退出")
                .block(Block::default().borders(Borders::ALL).title("提示")),
            area,
        )
    }
}
fn centered(size: Rect, width: u16, height: u16) -> Rect {
    Rect {
        x: size.x + size.width.saturating_sub(width.min(size.width)) / 2,
        y: size.y + size.height.saturating_sub(height.min(size.height)) / 2,
        width: width.min(size.width),
        height: height.min(size.height),
    }
}
