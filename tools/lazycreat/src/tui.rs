use crate::terminal::{install_panic_hook, TerminalGuard, Tui};
use crossterm::event::{self, Event, KeyCode, KeyEvent, KeyEventKind, KeyModifiers};
use lazycreat_tui::contract::{AssetKind, FormData, GenerateRequest};
use ratatui::{
    backend::CrosstermBackend,
    layout::{Constraint, Direction, Layout, Rect},
    style::{Color, Modifier, Style},
    text::{Line, Span},
    widgets::{Block, Borders, Clear, List, ListItem, ListState, Paragraph, Tabs},
};
use serde_json::to_string_pretty;
use std::{
    env, fs, io,
    path::{Path, PathBuf},
    process::Command,
};

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Stage {
    Form,
    Confirm,
    Status,
    Quit,
}

pub fn run(output_dir: PathBuf) -> io::Result<()> {
    install_panic_hook();
    let mut guard = TerminalGuard::enter()?;
    let mut terminal = ratatui::Terminal::new(CrosstermBackend::new(io::stdout()))?;
    let result = run_core(&mut terminal, output_dir);
    guard.restore(&mut terminal)?;
    result
}

fn run_core(terminal: &mut Tui, output_dir: PathBuf) -> io::Result<()> {
    let mut form = FormData {
        kind: AssetKind::Image,
        prompt: String::new(),
        attachments: vec![String::new()],
        model: String::new(),
        parameters: String::new(),
        count: 1,
        output_dir: output_dir.display().to_string(),
    };
    let mut stage = Stage::Form;
    let mut field = 0usize;
    let mut status = "Ready. No generation submitted.".to_owned();
    loop {
        terminal.draw(|frame| draw(frame, &form, stage, field, &status))?;
        if matches!(stage, Stage::Quit) {
            return Ok(());
        }
        let Event::Key(key) = event::read()? else {
            continue;
        };
        if key.kind != KeyEventKind::Press {
            continue;
        }
        if matches!(stage, Stage::Form) && is_quit(&key) {
            stage = Stage::Quit;
            continue;
        }
        match stage {
            Stage::Form => handle_form_key(&mut form, &mut field, &mut stage, &mut status, key),
            Stage::Confirm => handle_confirm_key(&form, &mut stage, &mut status, key)?,
            Stage::Status => {
                if matches!(key.code, KeyCode::Enter | KeyCode::Esc) {
                    stage = Stage::Form;
                }
            }
            Stage::Quit => {}
        }
    }
}

fn handle_form_key(
    form: &mut FormData,
    field: &mut usize,
    stage: &mut Stage,
    status: &mut String,
    key: KeyEvent,
) {
    match key.code {
        KeyCode::Tab | KeyCode::Down => *field = (*field + 1) % field_count(form),
        KeyCode::BackTab | KeyCode::Up => {
            *field = (*field + field_count(form) - 1) % field_count(form)
        }
        KeyCode::Enter if *field == 0 => form.kind = next_kind(form.kind),
        KeyCode::Enter if *field == 7 => *stage = Stage::Confirm,
        KeyCode::Char('d') if key.modifiers.is_empty() => *status = doctor_status(),
        KeyCode::Char('r') if key.modifiers.is_empty() => *stage = Stage::Confirm,
        KeyCode::Char('a') if *field == 2 => form.attachments.push(String::new()),
        KeyCode::Backspace => {
            active_text(form, *field).pop();
        }
        KeyCode::Char(c) if !key.modifiers.contains(KeyModifiers::CONTROL) => {
            active_text(form, *field).push(c)
        }
        _ => {}
    }
}

fn handle_confirm_key(
    form: &FormData,
    stage: &mut Stage,
    status: &mut String,
    key: KeyEvent,
) -> io::Result<()> {
    match key.code {
        KeyCode::Char('y') | KeyCode::Char('Y') => {
            let request = GenerateRequest::from_form(form);
            let request_path = write_request(&request)?;
            *status = invoke_backend(&request_path);
            *stage = Stage::Status;
        }
        KeyCode::Esc | KeyCode::Char('n') | KeyCode::Char('N') => *stage = Stage::Form,
        _ => {}
    }
    Ok(())
}

fn draw(frame: &mut ratatui::Frame, form: &FormData, stage: Stage, field: usize, status: &str) {
    let size = frame.size();
    let areas = Layout::default()
        .direction(Direction::Vertical)
        .constraints([
            Constraint::Length(3),
            Constraint::Min(12),
            Constraint::Length(2),
        ])
        .split(size);
    frame.render_widget(
        Tabs::new(vec!["Generate", "Doctor/Status"])
            .select(0)
            .block(Block::default().borders(Borders::ALL).title(" lazycreat ")),
        areas[0],
    );
    let rows = [
        "Kind",
        "Prompt",
        "Attachments",
        "Model",
        "Parameters",
        "Count",
        "Output dir",
        "Generate",
    ];
    let items = rows
        .iter()
        .enumerate()
        .map(|(index, label)| {
            ListItem::new(Line::from(vec![
                Span::styled(format!("{label:<14}"), Style::default().fg(Color::Cyan)),
                Span::raw(value_for(form, index)),
            ]))
        })
        .collect::<Vec<_>>();
    let mut list_state = ListState::default();
    list_state.select(Some(field.min(rows.len() - 1)));
    frame.render_stateful_widget(
        List::new(items)
            .block(
                Block::default()
                    .borders(Borders::ALL)
                    .title(" Form (Tab/Up/Down)"),
            )
            .highlight_style(
                Style::default()
                    .bg(Color::Blue)
                    .add_modifier(Modifier::BOLD),
            ),
        areas[1],
        &mut list_state,
    );
    frame.render_widget(
        Paragraph::new(format!(
            "{status}  |  r/Enter confirm  d doctor  q/Esc quit"
        )),
        areas[2],
    );
    if matches!(stage, Stage::Confirm) {
        draw_confirm(frame, size);
    }
}

fn draw_confirm(frame: &mut ratatui::Frame, size: Rect) {
    let area = centered(size, 50, 7);
    frame.render_widget(Clear, area);
    frame.render_widget(
        Paragraph::new("Submit this request to the Python backend?\n\nY = submit   N/Esc = cancel")
            .block(
                Block::default()
                    .borders(Borders::ALL)
                    .title(" Explicit confirmation "),
            ),
        area,
    );
}

fn field_count(form: &FormData) -> usize {
    let _ = form;
    8
}

fn active_text(form: &mut FormData, field: usize) -> &mut String {
    match field {
        1 => &mut form.prompt,
        2 => form.attachments.last_mut().unwrap_or(&mut form.prompt),
        3 => &mut form.model,
        4 => &mut form.parameters,
        6 => &mut form.output_dir,
        _ => &mut form.prompt,
    }
}

fn value_for(form: &FormData, index: usize) -> String {
    match index {
        0 => form.kind.label().to_owned(),
        1 => form.prompt.clone(),
        2 => form.attachments.join(" | "),
        3 => form.model.clone(),
        4 => form.parameters.clone(),
        5 => form.count.to_string(),
        6 => form.output_dir.clone(),
        _ => "Press Enter or r".to_owned(),
    }
}

fn next_kind(kind: AssetKind) -> AssetKind {
    let index = AssetKind::ALL
        .iter()
        .position(|candidate| *candidate == kind)
        .unwrap_or(0);
    AssetKind::ALL[(index + 1) % AssetKind::ALL.len()]
}

fn is_quit(key: &KeyEvent) -> bool {
    matches!(key.code, KeyCode::Esc | KeyCode::Char('q'))
        || key.modifiers.contains(KeyModifiers::CONTROL) && key.code == KeyCode::Char('c')
}

fn centered(size: Rect, width: u16, height: u16) -> Rect {
    Rect {
        x: size.x + size.width.saturating_sub(width.min(size.width)) / 2,
        y: size.y + size.height.saturating_sub(height.min(size.height)) / 2,
        width: width.min(size.width),
        height: height.min(size.height),
    }
}

fn write_request(request: &GenerateRequest) -> io::Result<PathBuf> {
    let dir = PathBuf::from(&request.output_dir).join("requests");
    fs::create_dir_all(&dir)?;
    let path = dir.join(format!("request-{}.json", std::process::id()));
    fs::write(&path, to_string_pretty(request).map_err(io::Error::other)?)?;
    Ok(path)
}

fn invoke_backend(request: &Path) -> String {
    let command = env::var("LAZYCREAT_BACKEND_COMMAND").unwrap_or_else(|_| {
        format!(
            "uv run --project {} python -m lazycreat.backend",
            env!("CARGO_MANIFEST_DIR")
        )
    });
    let mut parts = command.split_whitespace();
    let Some(program) = parts.next() else {
        return "Backend command is empty".to_owned();
    };
    match Command::new(program)
        .args(parts)
        .arg("--request")
        .arg(request)
        .status()
    {
        Ok(exit) if exit.success() => format!("Backend completed: {}", request.display()),
        Ok(exit) => format!("Backend failed with {exit}"),
        Err(error) => format!("Backend launch failed: {error}"),
    }
}

fn doctor_status() -> String {
    match Command::new("uv")
        .args(["run", "lazycreat", "doctor"])
        .status()
    {
        Ok(exit) if exit.success() => "Doctor: connected".to_owned(),
        Ok(exit) => format!("Doctor failed: {exit}"),
        Err(error) => format!("Doctor launch failed: {error}"),
    }
}
