//! 渲染：左侧来源 / 中间歌曲 / 底部播放条 + 状态行。

use crate::app::{App, Focus};
use crate::backend::fmt_time;
use ratatui::layout::{Constraint, Direction, Layout, Rect};
use ratatui::style::{Color, Modifier, Style};
use ratatui::text::{Line, Span};
use ratatui::widgets::{Block, Borders, Clear, Gauge, List, ListItem, Paragraph, Wrap};
use ratatui::Frame;

const ACCENT: Color = Color::Rgb(120, 200, 160);
const DIM: Color = Color::Rgb(130, 130, 140);

pub fn draw(f: &mut Frame, app: &mut App) {
    let area = f.area();
    let chunks = Layout::default()
        .direction(Direction::Vertical)
        .constraints([
            Constraint::Min(3),
            Constraint::Length(4),
            Constraint::Length(1),
        ])
        .split(area);

    let body = Layout::default()
        .direction(Direction::Horizontal)
        .constraints([Constraint::Length(20), Constraint::Min(20)])
        .split(chunks[0]);

    draw_sources(f, app, body[0]);
    draw_songs(f, app, body[1]);
    draw_player(f, app, chunks[1]);
    draw_status(f, app, chunks[2]);

    if app.help {
        draw_help(f, area);
    }
}

fn draw_sources(f: &mut Frame, app: &mut App, area: Rect) {
    let items: Vec<ListItem> = app
        .sources
        .iter()
        .map(|s| ListItem::new(Line::from(s.name.clone())))
        .collect();
    let focused = app.focus == Focus::Sources;
    let list = List::new(items)
        .block(
            Block::default()
                .borders(Borders::ALL)
                .title(" 来源 ")
                .border_style(Style::default().fg(if focused { ACCENT } else { DIM })),
        )
        .highlight_style(
            Style::default()
                .fg(Color::Black)
                .bg(ACCENT)
                .add_modifier(Modifier::BOLD),
        )
        .highlight_symbol("▶ ");
    f.render_stateful_widget(list, area, &mut app.src_state);
}

fn draw_songs(f: &mut Frame, app: &mut App, area: Rect) {
    let playing_mid = app.now.as_ref().map(|s| s.mid.clone()).unwrap_or_default();
    let items: Vec<ListItem> = app
        .songs
        .iter()
        .map(|s| {
            let mark = if s.mid == playing_mid && !playing_mid.is_empty() {
                "♪ "
            } else {
                "  "
            };
            ListItem::new(Line::from(vec![
                Span::styled(mark, Style::default().fg(ACCENT)),
                Span::raw(s.name.clone()),
                Span::styled(format!(" — {}", s.singer), Style::default().fg(DIM)),
            ]))
        })
        .collect();
    let focused = app.focus == Focus::Songs;
    let title = format!(" {} ({}) ", app.cur_source_name(), app.songs.len());
    let list = List::new(items)
        .block(
            Block::default()
                .borders(Borders::ALL)
                .title(title)
                .border_style(Style::default().fg(if focused { ACCENT } else { DIM })),
        )
        .highlight_style(
            Style::default()
                .fg(Color::Black)
                .bg(ACCENT)
                .add_modifier(Modifier::BOLD),
        )
        .highlight_symbol("▶ ");
    f.render_stateful_widget(list, area, &mut app.song_state);
}

fn draw_player(f: &mut Frame, app: &App, area: Rect) {
    let outer = Block::default().borders(Borders::ALL).title(" 播放 ");
    let inner = outer.inner(area);
    f.render_widget(outer, area);

    let rows = Layout::default()
        .direction(Direction::Vertical)
        .constraints([
            Constraint::Length(1),
            Constraint::Length(1),
            Constraint::Length(1),
        ])
        .split(inner);

    let (title, sub) = match &app.now {
        Some(s) => (
            format!("{} — {}", s.name, s.singer),
            format!(
                "{} {}  {}/{}",
                if app.paused { "⏸" } else { "▶" },
                if app.quality.is_empty() {
                    "".to_string()
                } else {
                    format!("[{}]", app.quality)
                },
                fmt_time(app.pos),
                fmt_time(app.dur)
            ),
        ),
        None => ("（未播放：在歌曲上按 Enter）".to_string(), String::new()),
    };
    f.render_widget(
        Paragraph::new(Line::from(vec![
            Span::styled(title, Style::default().fg(ACCENT)),
            Span::styled(format!("   {sub}"), Style::default().fg(DIM)),
        ])),
        rows[0],
    );
    f.render_widget(
        Gauge::default()
            .ratio(app.progress())
            .label("")
            .gauge_style(Style::default().fg(ACCENT)),
        rows[1],
    );
    let lyric = app.current_lyric().unwrap_or_default();
    f.render_widget(
        Paragraph::new(Line::from(Span::styled(
            lyric,
            Style::default().fg(Color::Rgb(200, 200, 120)),
        ))),
        rows[2],
    );
}

fn draw_status(f: &mut Frame, app: &App, area: Rect) {
    let text = if let Some(input) = &app.input {
        format!("搜索: {input}_   (Enter 执行 · Esc 取消)")
    } else {
        format!(
            "{}   │ ↑↓ 选择 · Enter 播放 · Space 暂停 · s 停止 · Tab 切面板 · / 搜索 · L 登录 · r 刷新 · ? 帮助 · q 退出",
            app.status
        )
    };
    let style = if app.input.is_some() {
        Style::default()
            .fg(Color::Black)
            .bg(Color::Rgb(200, 200, 120))
    } else if app.logged_in {
        Style::default().fg(DIM)
    } else {
        Style::default().fg(Color::Rgb(220, 160, 90))
    };
    f.render_widget(Paragraph::new(Line::from(Span::styled(text, style))), area);
}

fn draw_help(f: &mut Frame, area: Rect) {
    let w = 62.min(area.width.saturating_sub(4));
    let h = 12.min(area.height.saturating_sub(4));
    let rect = Rect {
        x: area.x + (area.width.saturating_sub(w)) / 2,
        y: area.y + (area.height.saturating_sub(h)) / 2,
        width: w,
        height: h,
    };
    f.render_widget(Clear, rect);
    let lines = vec![
        Line::from("lazymusic —— 终端里的 QQ 音乐播放器（流式，不落盘）"),
        Line::from(""),
        Line::from("↑↓ / jk    选择（当前面板）"),
        Line::from("→ / Tab    切换 来源 ↔ 歌曲"),
        Line::from("Enter      播放选中歌曲"),
        Line::from("Space      暂停 / 继续"),
        Line::from("s          停止"),
        Line::from("/          搜索（Enter 执行，Esc 取消）"),
        Line::from("L          扫码登录（二维码存在本机用户目录）"),
        Line::from("r          重新拉取当前来源"),
        Line::from("?          本帮助    q 退出"),
    ];
    let p = Paragraph::new(lines)
        .block(
            Block::default()
                .borders(Borders::ALL)
                .title(" 帮助 ")
                .border_style(Style::default().fg(ACCENT)),
        )
        .wrap(Wrap { trim: true });
    f.render_widget(p, rect);
}
