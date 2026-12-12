use crate::app::{apply_action_with_clipboard, App, Mode};

pub fn handle_event<C: Clipboard>(
    app: &mut App,
    event: event::Event,
    geometry: GridGeometry,
    clipboard: &mut C,
) -> Result<(), crate::app::AppError> {
    if let Some(action) = map_event(event, app.mode, geometry) {
        apply_action_with_clipboard(app, action, clipboard)?;
    }
    Ok(())
}
use crate::blame::{BlameJob, BlameUpdate};
use crate::clipboard::{Clipboard, SystemClipboard};
use crate::file_picker::scan_xlsx_files;
use crate::input::{map_event, GridGeometry};
use crate::io::{load_workbook, probe_workbook, XlsxError};
use crate::loader::{LoadUpdate, SheetLoader};
use crossterm::cursor;
use crossterm::event::{
    self, DisableBracketedPaste, DisableMouseCapture, EnableBracketedPaste, EnableMouseCapture,
};
use crossterm::terminal::{
    disable_raw_mode, enable_raw_mode, EnterAlternateScreen, LeaveAlternateScreen,
};
use crossterm::ExecutableCommand;
use ratatui::backend::CrosstermBackend;
use ratatui::{Frame, Terminal};
use std::io::{self, Write};
use std::path::{Path, PathBuf};
use std::time::Duration;
use thiserror::Error;

pub mod view;

#[derive(Debug, Error)]
pub enum TuiError {
    #[error("IO 错误：{0}")]
    Io(#[from] io::Error),
    #[error("xlsx 错误：{0}")]
    Xlsx(#[from] XlsxError),
    #[error("应用错误：{0}")]
    App(#[from] crate::app::AppError),
}

struct TerminalGuard;

impl TerminalGuard {
    fn enter() -> Result<Self, TuiError> {
        enable_raw_mode()?;
        let mut stdout = io::stdout();
        stdout.execute(EnterAlternateScreen)?;
        stdout.execute(EnableMouseCapture)?;
        stdout.execute(EnableBracketedPaste)?;
        stdout.execute(cursor::Hide)?;
        Ok(Self)
    }
}

impl Drop for TerminalGuard {
    fn drop(&mut self) {
        let _ = disable_raw_mode();
        let mut stdout = io::stdout();
        let _ = stdout.execute(DisableBracketedPaste);
        let _ = stdout.execute(DisableMouseCapture);
        let _ = stdout.execute(cursor::Show);
        let _ = stdout.execute(LeaveAlternateScreen);
    }
}

pub fn run(path: &Path, app: &mut App) -> Result<(), TuiError> {
    let mut workbook_path = path.to_path_buf();
    let _guard = TerminalGuard::enter()?;
    let backend = CrosstermBackend::new(io::stdout());
    let mut terminal = Terminal::new(backend)?;
    terminal.clear()?;

    // 懒加载：后台线程按批送入行数据；Esc 可取消。
    let mut loader: Option<SheetLoader> = None;
    // 「谁的锅」追溯（git 历史遍历，放到 UI 线程外）
    let mut blame_job: Option<BlameJob> = None;
    // 光标行预热：结果只进缓存
    let mut prefetch_job: Option<BlameJob> = None;
    let mut autostart_suppressed: Option<usize> = None;
    let started = std::time::Instant::now();
    let mut traced_first_draw = false;
    let mut traced_first_rows = false;

    loop {
        app.tick();
        let first_rows_before = app.sheet_loaded_rows(app.sheet_index).unwrap_or(0);
        pump_loader(&mut loader, app);
        pump_blame(&mut blame_job, app);
        pump_prefetch(&mut prefetch_job, app);

        let mut grid = None;
        terminal.draw(|frame| {
            grid = Some(view::draw(frame, app));
        })?;
        if !traced_first_draw {
            traced_first_draw = true;
            trace(&format!("first_draw_ms={}", started.elapsed().as_millis()));
        }
        if !traced_first_rows {
            let loaded = app.sheet_loaded_rows(app.sheet_index).unwrap_or(0);
            if loaded > first_rows_before || loaded > 0 {
                traced_first_rows = true;
                trace(&format!(
                    "first_rows_ms={} rows={loaded}",
                    started.elapsed().as_millis()
                ));
            }
        }
        let Some(geometry) = grid else {
            continue;
        };
        app.set_viewport(geometry.visible_rows, geometry.visible_cols);

        if app.quit_requested {
            break;
        }
        if event::poll(Duration::from_millis(80))? {
            let evt = event::read()?;
            // 加载中按 Esc：取消加载（保留已读到的行），不退出程序。
            if loader.is_some() && is_escape(&evt) {
                if let Some(active) = loader.as_ref() {
                    active.cancel();
                }
                autostart_suppressed = Some(app.sheet_index);
                loader = None;
                app.status = String::from("已取消加载（保留已读到的行）");
                continue;
            }
            let mut clipboard = SystemClipboard;
            if let Err(e) = handle_event(app, evt, geometry, &mut clipboard) {
                app.status = format!("错误：{e}");
            }
            if app.take_open_picker_request() {
                begin_open_picker(&workbook_path, app);
            }
            if app.save_requested {
                try_save(&workbook_path, app)?;
            }
            if let Some(open_path) = app.take_open_request() {
                try_open(&open_path, &mut workbook_path, app)?;
                loader = None;
                autostart_suppressed = None;
            }
            if app.sheet_index != current_loaded_sheet(&loader, app) {
                // 切表时重新评估是否需要加载
                autostart_suppressed = None;
            }
        }

        if loader.is_none() && autostart_suppressed != Some(app.sheet_index) {
            start_sheet_load(&workbook_path, app, &mut loader);
        }

        // 延迟的 --find（T4.2）：等当前表的后台加载结束后再搜，避免懒加载表搜到 0 条
        let rows_ready = loader
            .as_ref()
            .map(|loader| loader.is_done())
            .unwrap_or(true);
        app.run_pending_find(rows_ready);
    }
    Ok(())
}

fn is_escape(event: &event::Event) -> bool {
    matches!(
        event,
        event::Event::Key(key)
            if key.kind != crossterm::event::KeyEventKind::Release
                && key.code == crossterm::event::KeyCode::Esc
    )
}

/// 可选性能追踪：仅当设置 LAZYXLSX_TRACE 时启用。
/// - `LAZYXLSX_TRACE=1`：写入 `%LOCALAPPDATA%\lazyxlsx\trace.log`
/// - `LAZYXLSX_TRACE=<path>`：写入指定文件
///
/// 用途：TUI 走备用屏，终端输出无法直接测量首屏耗时；这套里程碑给出可量化指标。
pub fn trace(message: &str) {
    let Some(value) = std::env::var_os("LAZYXLSX_TRACE") else {
        return;
    };
    let value = value.to_string_lossy().to_string();
    let path = if value == "1" {
        let base = std::env::var_os("LOCALAPPDATA")
            .map(std::path::PathBuf::from)
            .map(|dir| dir.join("lazyxlsx"))
            .unwrap_or_else(|| std::path::PathBuf::from("."));
        let _ = std::fs::create_dir_all(&base);
        base.join("trace.log")
    } else {
        std::path::PathBuf::from(value)
    };
    if let Ok(mut file) = std::fs::OpenOptions::new()
        .create(true)
        .append(true)
        .open(&path)
    {
        let _ = writeln!(file, "{message}");
    }
}

fn current_loaded_sheet(loader: &Option<SheetLoader>, app: &App) -> usize {
    loader
        .as_ref()
        .map(|active| active.sheet_index())
        .unwrap_or(app.sheet_index)
}

/// 取出后台加载结果：已到达的行追加进模型，完成后清理加载态。
fn pump_loader(loader: &mut Option<SheetLoader>, app: &mut App) {
    let Some(active) = loader.as_mut() else {
        return;
    };
    let sheet_index = active.sheet_index();
    let mut finished = false;
    let mut failed: Option<String> = None;
    for update in active.poll() {
        match update {
            LoadUpdate::Rows {
                sheet_index,
                rows,
                done,
                ..
            } => {
                if !rows.is_empty() {
                    app.apply_loaded_rows(sheet_index, rows);
                }
                if done {
                    finished = true;
                }
            }
            LoadUpdate::Failed { message, .. } => {
                failed = Some(message);
                finished = true;
            }
            LoadUpdate::Formulas { sheet_index, cells } => {
                app.apply_formula_cells(sheet_index, cells);
            }
            LoadUpdate::Displays {
                sheet_index,
                entries,
            } => {
                app.apply_display_overrides(sheet_index, entries);
            }
        }
    }

    if let Some(message) = failed {
        app.status = format!("加载失败：{message}");
        *loader = None;
        return;
    }

    if finished {
        let total = app.sheet_rows(sheet_index).unwrap_or(0);
        trace(&format!("loaded_done_rows={total}"));
        app.status = format!("已加载 {total} 行");
        *loader = None;
        return;
    }

    let loaded = app.sheet_loaded_rows(sheet_index).unwrap_or(0);
    let total = app.sheet_rows(sheet_index).unwrap_or(0);
    let name = app
        .workbook
        .sheet(sheet_index)
        .map(|sheet| sheet.name.clone())
        .unwrap_or_default();
    app.status = format!("正在加载 {name}：{loaded}/{total} 行 — Esc 取消");
}

/// 「谁的锅」：有请求就起后台线程；后台完成就回填面板。
fn pump_blame(job: &mut Option<BlameJob>, app: &mut App) {
    if let Some(request) = app.take_blame_request() {
        *job = Some(BlameJob::spawn(
            request.path,
            request.sheet,
            request.row,
            request.col,
            None,
            crate::blame::DEFAULT_DEPTH,
            None,
        ));
        return;
    }
    // 面板关掉后不再等结果
    if app.blame_panel.is_none() && !matches!(app.mode, Mode::Blame) {
        *job = None;
        return;
    }
    let Some(active) = job.as_mut() else {
        return;
    };
    match active.poll() {
        Some(BlameUpdate::Partial(report)) => app.apply_blame_partial(report),
        Some(BlameUpdate::Done(result)) => {
            app.apply_blame(result);
            *job = None;
        }
        None => {}
    }
}

/// 光标行预热：把光标停稳那一行的 lua 索引先算进缓存（按 B 时秒开）。
fn pump_prefetch(job: &mut Option<BlameJob>, app: &mut App) {
    if let Some(active) = job.as_mut() {
        // 结果只用于填缓存，取走即可
        let _ = active.poll();
        if active.is_done() {
            *job = None;
        }
        return; // 同时只跑一个，避免和 B 抢 git
    }
    if let Some(request) = app.poll_prefetch() {
        *job = Some(BlameJob::spawn_lua_only(
            request.path,
            request.sheet,
            request.row,
            request.col,
            None,
        ));
    }
}

/// 当前 sheet 尚未加载完时启动后台流式加载。
fn start_sheet_load(path: &Path, app: &mut App, loader: &mut Option<SheetLoader>) {
    if loader.is_some() {
        return;
    }
    let Some(sheet) = app.workbook.sheet(app.sheet_index) else {
        return;
    };
    let needs_load = sheet.loaded_rows() == 0 || sheet.loaded_rows() < sheet.rows;
    if !needs_load {
        return;
    }
    let sheet_name = sheet.name.clone();
    let sheet_index = app.sheet_index;
    // 行宽上限：优先用 dimension 列宽；缺失时给安全上限，避免远列格式残留撑爆内存。
    let max_cols = Some(if sheet.cols > 0 { sheet.cols } else { 1024 });
    *loader = Some(SheetLoader::spawn(
        path.to_path_buf(),
        sheet_index,
        sheet_name,
        max_cols,
    ));
}

fn begin_open_picker(current_path: &Path, app: &mut App) {
    if !current_path.exists() {
        app.mode = Mode::OpenPath;
        app.status = String::from("打开文件路径：");
        return;
    }

    let Some(root) = current_path.parent() else {
        app.status = String::from("打开失败：当前工作簿没有父目录");
        return;
    };

    match scan_xlsx_files(root) {
        Ok(candidates) => app.begin_open_picker(root, candidates),
        Err(err) => {
            app.mode = Mode::Normal;
            app.status = format!("打开失败：{err}");
        }
    }
}

pub fn draw(frame: &mut Frame<'_>, app: &App) -> GridGeometry {
    view::draw(frame, app)
}

fn try_save(path: &Path, app: &mut App) -> Result<(), TuiError> {
    let mode = app.requested_save_mode();
    match crate::save::save_with_mode(path, &app.workbook, &app.changes, mode) {
        Ok(outcome) => {
            // `Shift+U` 在 lazygit 中打开的是 git 缓存临时副本。保存历史版本时，
            // 结果必须回到仓库里的原 XLSX 目录，而不是留在 LocalAppData 缓存目录。
            let output = if !outcome.in_place {
                if let Some(origin) = app.git_origin() {
                    let target =
                        crate::save::timestamped_target(origin, std::time::SystemTime::now());
                    std::fs::copy(&outcome.path, &target)?;
                    let _ = std::fs::remove_file(&outcome.path);
                    crate::save::SaveOutcome {
                        path: target,
                        ..outcome
                    }
                } else {
                    outcome
                }
            } else {
                outcome
            };
            app.clear_save_request();
            app.clear_dirty_and_changes();
            if output.no_changes {
                app.status = String::from("没有改动，未写盘");
            } else if output.in_place {
                app.status = format!("已原地覆盖保存 {}", output.file_name());
            } else {
                // 安全另存：原文件不动，切到新副本继续看（要覆盖源文件得用 :w!）
                app.status = format!(
                    "已另存为 {}（原文件未改动）· 原地覆盖用 :w!",
                    output.file_name()
                );
                if !app.quit_after_save {
                    app.open_requested = Some(output.path.clone());
                }
            }
            if app.quit_after_save {
                app.quit_requested = true;
            }
        }
        Err(err) => {
            app.clear_save_request();
            app.status = format!("保存失败：{err}");
            app.mode = Mode::Normal;
            app.quit_after_save = false;
            app.clear_open_after_save();
        }
    }
    if let Some(path_to_open) = app.take_open_after_save() {
        app.open_requested = Some(path_to_open);
    }
    Ok(())
}

fn try_open(open_path: &Path, current_path: &mut PathBuf, app: &mut App) -> Result<(), TuiError> {
    // 先用探针拿到行列维度并立即渲染，再由主循环启动后台流式加载；
    // 探针失败时退回整表加载（保证兼容性）。
    match probe_workbook(open_path) {
        Ok(probe) => {
            let workbook = probe.to_lazy_model();
            app.replace_workbook_at(workbook, open_path)?;
            *current_path = open_path.to_path_buf();
            app.status = format!("已打开 {}（加载中…）", open_path.display());
            return Ok(());
        }
        Err(probe_err) => match load_workbook(open_path) {
            Ok(workbook) => {
                app.replace_workbook_at(workbook, open_path)?;
                *current_path = open_path.to_path_buf();
                app.status = format!("已打开 {}", open_path.display());
            }
            Err(err) => {
                app.mode = Mode::Normal;
                app.status = format!("打开失败：{err}（探针：{probe_err}）");
            }
        },
    }
    Ok(())
}
