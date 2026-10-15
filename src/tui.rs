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
use crate::clipboard::{Clipboard, SystemClipboard};
use crate::file_picker::scan_xlsx_files;
use crate::input::{map_event, GridGeometry};
use crate::io::{load_workbook, save_workbook, XlsxError};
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
use std::io;
use std::path::{Path, PathBuf};
use std::time::Duration;
use thiserror::Error;

pub mod view;

#[derive(Debug, Error)]
pub enum TuiError {
    #[error("io error: {0}")]
    Io(#[from] io::Error),
    #[error("xlsx error: {0}")]
    Xlsx(#[from] XlsxError),
    #[error("app error: {0}")]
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

    loop {
        app.tick();
        let mut grid = None;
        terminal.draw(|frame| {
            grid = Some(view::draw(frame, app));
        })?;
        let Some(geometry) = grid else {
            continue;
        };
        app.set_viewport(geometry.visible_rows, geometry.visible_cols);

        if app.quit_requested {
            break;
        }
        if event::poll(Duration::from_millis(80))? {
            let evt = event::read()?;
            let mut clipboard = SystemClipboard;
            if let Err(e) = handle_event(app, evt, geometry, &mut clipboard) {
                app.status = format!("Error: {e}");
            }
            if app.take_open_picker_request() {
                begin_open_picker(&workbook_path, app);
            }
            if app.save_requested {
                try_save(&workbook_path, app)?;
            }
            if let Some(open_path) = app.take_open_request() {
                try_open(&open_path, &mut workbook_path, app)?;
            }
        }
    }
    Ok(())
}

fn begin_open_picker(current_path: &Path, app: &mut App) {
    if !current_path.exists() {
        app.mode = Mode::OpenPath;
        app.status = String::from("Open file path:");
        return;
    }

    let Some(root) = current_path.parent() else {
        app.status = String::from("Open failed: current workbook has no parent directory");
        return;
    };

    match scan_xlsx_files(root) {
        Ok(candidates) => app.begin_open_picker(root, candidates),
        Err(err) => {
            app.mode = Mode::Normal;
            app.status = format!("Open failed: {err}");
        }
    }
}

pub fn draw(frame: &mut Frame<'_>, app: &App) -> GridGeometry {
    view::draw(frame, app)
}

fn try_save(path: &Path, app: &mut App) -> Result<(), TuiError> {
    match save_workbook(path, &app.workbook, &app.changes) {
        Ok(()) => {
            app.clear_save_request();
            app.clear_dirty_and_changes();
            app.status = String::from("Saved");
            if app.quit_after_save {
                app.quit_requested = true;
            }
        }
        Err(err) => {
            app.clear_save_request();
            app.status = format!("Save failed: {err}");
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
    match load_workbook(open_path) {
        Ok(workbook) => {
            app.replace_workbook_at(workbook, open_path)?;
            *current_path = open_path.to_path_buf();
            app.status = format!("Opened {}", open_path.display());
        }
        Err(err) => {
            app.mode = Mode::Normal;
            app.status = format!("Open failed: {err}");
        }
    }
    Ok(())
}