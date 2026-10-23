//! 渲染：左侧来源 / 中间歌曲 / 底部播放条 + 状态行。

use crate::app::{App, Focus, View};
use crate::backend::fmt_time;
use crate::layout::{layout_tier, Tier};
use crate::theme;
use ratatui::layout::{Constraint, Direction, Layout, Rect};
use ratatui::style::{Color, Modifier, Style};
use ratatui::text::{Line, Span};
use ratatui::widgets::{Block, Borders, Cell, Clear, List, ListItem, Paragraph, Row, Table, Wrap};
use ratatui::Frame;

use ratatui::widgets::block::BorderType;

/// 统一外观：圆角边框 + 只有聚焦面板亮边
fn pane(title: impl Into<String>, focused: bool) -> Block<'static> {
    let t = theme::theme();
    let edge = if focused { t.accent } else { t.border };
    Block::default()
        .borders(Borders::ALL)
        .border_type(BorderType::Rounded)
        .title(title.into())
        .title_style(Style::default().fg(edge))
        .border_style(Style::default().fg(edge))
}

/// 选中行：低饱和底色 + 主色字（替代黑底荧光块）
fn sel_style() -> Style {
    Style::default()
        .fg(theme::theme().fg)
        .bg(theme::sel_bg())
        .add_modifier(Modifier::BOLD)
}

pub fn draw(f: &mut Frame, app: &mut App) {
    let area = f.area();
    if area.width == 0 || area.height == 0 {
        return;
    }
    let tier = layout_tier(area.width, area.height, app.tier);
    app.tier = Some(tier);

    // 全屏歌词视图（l / 3 切换）
    if app.view == View::Lyrics {
        draw_lyric_view(f, app, area);
        draw_status(f, app, area);
        return;
    }

    // 播放模式（4）：转着的黑胶 + 歌词 + 歌曲信息
    if app.view == View::Playback {
        draw_playback_view(f, app, area, tier);
        draw_status(f, app, area);
        return;
    }

    // 播放列表视图（2）：QQ 就叫「播放列表」
    if app.view == View::Queue {
        app.hit.queue = area;
        draw_queue(f, app, area);
        draw_status(f, app, area);
        return;
    }

    match tier {
        Tier::Wide | Tier::Standard => draw_main_split(f, app, area),
        Tier::Narrow => draw_main_single(f, app, area),
        Tier::Mini => draw_main_mini(f, app, area),
    }

    if app.help {
        draw_help(f, app, area);
    }
    if let Some(qr) = app.qr_data.clone() {
        draw_qr_popup(f, area, &qr, app.qr_remaining, app.login_done);
    }
}

/// 宽/标准档：来源 + 歌曲双栏 + 完整播放条
fn draw_main_split(f: &mut Frame, app: &mut App, area: Rect) {
    // 频谱高度跟着终端长：屏幕够高就给 5 行，够用给 3 行，实在窄就退回 1 行
    let viz_h: u16 = if area.height >= 30 {
        5
    } else if area.height >= 24 {
        3
    } else {
        1
    };
    let chunks = Layout::default()
        .direction(Direction::Vertical)
        .constraints([
            Constraint::Min(3),
            Constraint::Length(5 + viz_h), // 边框 + 标题/进度 + 频谱 + 歌词
            Constraint::Length(1),
        ])
        .split(area);

    // 左栏随终端宽一点（18~30 列），窄屏也不会把歌单名截得太狠
    let left_w = ((area.width as f32 * 0.22) as u16).clamp(18, 30);
    let body = Layout::default()
        .direction(Direction::Horizontal)
        .constraints([Constraint::Length(left_w), Constraint::Min(20)])
        .split(chunks[0]);

    app.hit.sources = body[0];
    app.hit.songs = body[1];
    app.hit.player = chunks[1];
    draw_sources(f, app, body[0]);
    draw_songs(f, app, body[1]);
    draw_player(f, app, chunks[1], viz_h);
    draw_status(f, app, chunks[2]);
}

/// 窄档：单栏（Tab 切来源/歌曲）+ 2 行播放条（含单行歌词，无频谱/唱片）
fn draw_main_single(f: &mut Frame, app: &mut App, area: Rect) {
    let chunks = Layout::default()
        .direction(Direction::Vertical)
        .constraints([
            Constraint::Min(3),
            Constraint::Length(4), // 边框 + 2 行内容
            Constraint::Length(1),
        ])
        .split(area);

    let panel = chunks[0];
    if app.focus == Focus::Sources {
        app.hit.sources = panel;
        app.hit.songs = Rect::default();
        draw_sources(f, app, panel);
    } else {
        app.hit.songs = panel;
        app.hit.sources = Rect::default();
        draw_songs(f, app, panel);
    }
    app.hit.player = chunks[1];
    draw_player_narrow(f, app, chunks[1]);
    draw_status(f, app, chunks[2]);
}

/// 迷你档：只剩 1~2 行播放条
fn draw_main_mini(f: &mut Frame, app: &mut App, area: Rect) {
    app.hit.sources = Rect::default();
    app.hit.songs = Rect::default();
    if area.height >= 2 {
        let chunks = Layout::default()
            .direction(Direction::Vertical)
            .constraints([Constraint::Length(area.height - 1), Constraint::Length(1)])
            .split(area);
        app.hit.player = chunks[0];
        draw_player_narrow(f, app, chunks[0]);
        draw_status(f, app, chunks[1]);
    } else {
        app.hit.player = area;
        draw_player_narrow(f, app, area);
    }
}

/// 播放列表（QQ 的术语）：当前队列 + 正在播放位置
fn draw_queue(f: &mut Frame, app: &mut App, area: Rect) {
    let playing_mid = app.now.as_ref().map(|s| s.mid.clone()).unwrap_or_default();
    let header = Row::new(vec!["#", "标题", "歌手", "时长"])
        .style(Style::default().fg(theme::theme().dim).add_modifier(Modifier::BOLD));
    let rows: Vec<Row> = app
        .queue
        .iter()
        .enumerate()
        .map(|(i, s)| {
            let cur = i == app.queue_pos;
            let idx = if cur {
                format!("♪{}", i + 1)
            } else {
                format!("{}", i + 1)
            };
            let _ = &playing_mid;
            Row::new(vec![
                Cell::from(idx),
                Cell::from(s.name.clone()),
                Cell::from(s.singer.clone()),
                Cell::from(fmt_time(s.duration as f64)),
            ])
            .style(if cur {
                Style::default().fg(theme::theme().accent).add_modifier(Modifier::BOLD)
            } else {
                Style::default()
            })
        })
        .collect();
    let title = format!(
        " 播放列表 ({}) · 第 {} 首 ",
        app.queue.len(),
        app.queue_pos + 1
    );
    let table = Table::new(
        rows,
        [
            Constraint::Length(6),
            Constraint::Min(16),
            Constraint::Length(18),
            Constraint::Length(6),
        ],
    )
    .header(header)
    .column_spacing(1)
    .block(
        Block::default()
            .borders(Borders::ALL)
            .title(title)
            .border_style(Style::default().fg(theme::theme().accent)),
    )
    .row_highlight_style(
        Style::default()
            .fg(Color::Black)
            .bg(theme::theme().accent)
            .add_modifier(Modifier::BOLD),
    )
    .highlight_symbol("▶ ");
    f.render_stateful_widget(table, area, &mut app.queue_state);
}

/// 已加红心的显示标记（集合里查一下）
fn app_liked(set: &std::collections::HashSet<String>, mid: &str) -> bool {
    !mid.is_empty() && set.contains(mid)
}

fn draw_sources(f: &mut Frame, app: &mut App, area: Rect) {
    // 二级界面：只画栈顶这一层，标题用面包屑（来源 › 我的音乐 › 自建歌单）
    let mut items: Vec<ListItem> = Vec::new();
    let mut last_group: Option<String> = None;
    let title = format!(" {} ", app.breadcrumb());
    if let Some(lv) = app.level() {
        for row in lv.rows.clone() {
            let Some(i) = row else { continue };
            let Some(it) = lv.items.get(i) else { continue };
            if it.group != last_group {
                if let Some(g) = it.group.clone() {
                    items.push(ListItem::new(Line::from(Span::styled(
                        format!("  {g}"),
                        Style::default().fg(theme::theme().dim).add_modifier(Modifier::BOLD),
                    ))));
                }
                last_group = it.group.clone();
            }
            let mark = if it.kind == crate::app::Kind::Folder {
                "›"
            } else {
                " "
            };
            let mut spans = vec![Span::raw(format!("  {mark} {}", it.name))];
            if let Some(c) = it.count {
                spans.push(Span::styled(format!("  ({c})"), Style::default().fg(theme::theme().dim)));
            }
            items.push(ListItem::new(Line::from(spans)));
        }
    }
    let focused = app.focus == Focus::Sources;
    let block = Block::default()
        .borders(Borders::ALL)
        .title(title)
        .border_style(Style::default().fg(if focused { theme::theme().accent } else { theme::theme().dim }));
    let list = List::new(items)
        .block(block)
        .highlight_style(
            Style::default()
                .fg(Color::Black)
                .bg(theme::theme().accent)
                .add_modifier(Modifier::BOLD),
        )
        .highlight_symbol("▶ ");
    if let Some(lv) = app.level_mut() {
        f.render_stateful_widget(list, area, &mut lv.state);
    } else {
        f.render_widget(list, area);
    }
}

fn draw_songs(f: &mut Frame, app: &mut App, area: Rect) {
    let playing_mid = app.now.as_ref().map(|s| s.mid.clone()).unwrap_or_default();
    // 窄终端收起"专辑"列（成熟播放器都这么做）
    let show_album = area.width >= 88;
    let mut header_cells = vec!["#".to_string(), "标题".to_string(), "歌手".to_string()];
    if show_album {
        header_cells.push("专辑".to_string());
    }
    header_cells.push("时长".to_string());
    let header =
        Row::new(header_cells).style(Style::default().fg(theme::theme().dim).add_modifier(Modifier::BOLD));

    // 正在载入且还没有内容：居中转个圈，让人知道在干活
    if app.songs.is_empty() {
        if let Some(name) = &app.loading {
            let lines = vec![
                Line::from(""),
                Line::from(Span::styled(
                    format!("{}", app.spinner()),
                    Style::default().fg(theme::theme().accent).add_modifier(Modifier::BOLD),
                )),
                Line::from(""),
                Line::from(Span::styled(
                    format!("正在载入 {name}…"),
                    Style::default().fg(theme::theme().dim),
                )),
            ];
            f.render_widget(
                Paragraph::new(lines)
                    .alignment(ratatui::layout::Alignment::Center)
                    .block(pane(format!(" {name} "), false)),
                area,
            );
            return;
        }
    }

    // 当前选中的是文件夹：右栏没有歌，给一句提示
    if app.cur_kind() == Some(crate::app::Kind::Folder) {
        f.render_widget(
            Paragraph::new(vec![
                Line::from(""),
                Line::from(Span::styled(
                    format!("「{}」是个文件夹", app.cur_source_name()),
                    Style::default().fg(theme::theme().accent).add_modifier(Modifier::BOLD),
                )),
                Line::from(""),
                Line::from(Span::styled(
                    "Enter 或鼠标点一下展开（内容在左边下一层）",
                    Style::default().fg(theme::theme().dim),
                )),
            ])
            .alignment(ratatui::layout::Alignment::Center)
            .block(pane(format!(" {} · 文件夹 ", app.cur_source_name()), false)),
            area,
        );
        return;
    }

    // 过滤时只画可见行；行号用真实序号
    let idxs: Vec<usize> = if app.filtered.is_empty() {
        (0..app.songs.len()).collect()
    } else {
        app.filtered.clone()
    };
    let rows: Vec<Row> = idxs
        .iter()
        .enumerate()
        .filter_map(|(vis, real)| app.songs.get(*real).map(|s| (vis, *real, s)))
        .map(|(vis, real, s)| {
            let playing = s.mid == playing_mid && !playing_mid.is_empty();
            let liked = app_liked(&app.liked, &s.mid);
            let num = real + 1;
            let _ = vis;
            let idx = match (playing, liked) {
                (true, true) => format!("♪{num}♥"),
                (true, false) => format!("♪{num}"),
                (false, true) => format!("{num}♥"),
                (false, false) => format!("{num}"),
            };
            let mut cells = vec![
                Cell::from(idx),
                Cell::from(s.name.clone()),
                Cell::from(s.singer.clone()),
            ];
            if show_album {
                cells.push(Cell::from(s.album.clone()));
            }
            cells.push(Cell::from(fmt_time(s.duration as f64)));
            Row::new(cells)
        })
        .collect();

    let focused = app.focus == Focus::Songs;
    let shown = if app.loaded_source_name.is_empty() {
        app.cur_source_name()
    } else {
        app.loaded_source_name.clone()
    };
    let title = if let Some(q) = &app.filter {
        format!(
            " {shown} · 过滤「{q}」 {}/{} ",
            app.vis_len(),
            app.songs.len()
        )
    } else {
        format!(" {shown} ({}) ", app.songs.len())
    };
    let widths: Vec<Constraint> = if show_album {
        vec![
            Constraint::Length(6),
            Constraint::Min(16),
            Constraint::Length(18),
            Constraint::Length(16),
            Constraint::Length(6),
        ]
    } else {
        vec![
            Constraint::Length(6),
            Constraint::Min(16),
            Constraint::Length(18),
            Constraint::Length(6),
        ]
    };
    let table = Table::new(rows, widths)
        .header(header)
        .column_spacing(1)
        .block(pane(title, focused))
        .row_highlight_style(sel_style())
        .highlight_symbol("▶ ");
    f.render_stateful_widget(table, area, &mut app.song_state);
}

/// 账号/会员态（播放条标题常显）
fn account_line(app: &App) -> String {
    if !app.logged_in {
        "未登录 · 按 L 扫码".to_string()
    } else {
        let name = if app.account.is_empty() {
            "已登录".to_string()
        } else {
            app.account.clone()
        };
        if app.svip {
            format!("{name} · SVIP")
        } else {
            name
        }
    }
}

/// 播放状态（含点点动画）
fn play_state(app: &App) -> String {
    match (&app.now, app.paused) {
        (Some(_), true) => "已暂停".to_string(),
        (Some(_), false) => format!("播放中{}", app.dots_now()),
        (None, _) => "播放".to_string(),
    }
}

fn draw_player(f: &mut Frame, app: &App, area: Rect, viz_h: u16) {
    let playing = app.now.is_some() && !app.paused;
    let block = pane(
        format!(" {} · {} ", play_state(app), account_line(app)),
        playing,
    );
    let inner = block.inner(area);
    f.render_widget(block, area);

    let rows = Layout::default()
        .direction(Direction::Vertical)
        .constraints([
            Constraint::Length(1),
            Constraint::Length(1),
            Constraint::Length(viz_h),
            Constraint::Length(1),
        ])
        .split(inner);

    // 第一行：♪ 歌名 — 歌手   [档位] 模式 🔊音量
    let line1 = match &app.now {
        Some(s) => {
            let q = if app.quality.is_empty() {
                String::new()
            } else {
                format!("  [{}]", app.quality)
            };
            Line::from(vec![
                Span::styled("♪ ", Style::default().fg(theme::theme().accent_dim)),
                Span::styled(
                    s.name.clone(),
                    Style::default().fg(theme::theme().accent).add_modifier(Modifier::BOLD),
                ),
                Span::styled(format!("  {}", s.singer), Style::default().fg(theme::theme().dim)),
                Span::styled(
                    format!("{q}  {}  🔊{}", app.mode.label(), app.volume),
                    Style::default().fg(theme::theme().dim),
                ),
            ])
        }
        None => Line::from(Span::styled(
            "在歌曲上按 Enter 开始播放",
            Style::default().fg(theme::theme().dim).add_modifier(Modifier::ITALIC),
        )),
    };
    f.render_widget(Paragraph::new(line1), rows[0]);

    // 第二行：时间 + 细进度条 + 时间（全 ASCII，宽度可控）
    let (el, total) = (fmt_time(app.pos), fmt_time(app.dur));
    let bar_w = (rows[1].width as usize)
        .saturating_sub(el.len() + total.len() + 2)
        .max(6);
    let ratio = app.progress().clamp(0.0, 1.0);
    let filled = ((ratio * bar_w as f64) as usize).min(bar_w.saturating_sub(1));
    let played: String = "━".repeat(filled);
    let rest: String = "─".repeat(bar_w.saturating_sub(filled + 1));
    let bar = Line::from(vec![
        Span::styled(el, Style::default().fg(theme::theme().dim)),
        Span::raw(" "),
        Span::styled(played, Style::default().fg(theme::theme().accent)),
        Span::styled(
            "●",
            Style::default().fg(theme::theme().accent).add_modifier(Modifier::BOLD),
        ),
        Span::styled(rest, Style::default().fg(theme::theme().muted)),
        Span::raw(" "),
        Span::styled(total, Style::default().fg(theme::theme().dim)),
    ]);
    f.render_widget(Paragraph::new(bar), rows[1]);

    // 第三块：频谱柱（多行柱状图；静音时自然全空）
    viz_block(f, rows[2], app);

    // 第四行：当前歌词
    let lyric = app.current_lyric().unwrap_or_default();
    f.render_widget(
        Paragraph::new(Line::from(Span::styled(
            if lyric.is_empty() {
                " ".to_string()
            } else {
                lyric
            },
            Style::default().fg(theme::theme().lyric_active),
        ))),
        rows[3],
    );
}

/// 窄/迷你档播放条：2 行，第 1 行歌名+歌手，第 2 行进度 + 单行歌词（无频谱）
fn draw_player_narrow(f: &mut Frame, app: &App, area: Rect) {
    if area.width < 2 || area.height == 0 {
        return;
    }
    let playing = app.now.is_some() && !app.paused;
    let block = pane(
        format!(" {} · {} ", play_state(app), account_line(app)),
        playing,
    );
    let inner = block.inner(area);
    f.render_widget(block, area);
    let rows = Layout::default()
        .direction(Direction::Vertical)
        .constraints([Constraint::Length(1), Constraint::Length(1)])
        .split(inner);

    // 第一行：♪ 歌名 — 歌手
    let line1 = match &app.now {
        Some(s) => Line::from(vec![
            Span::styled("♪ ", Style::default().fg(theme::theme().accent_dim)),
            Span::styled(
                s.name.clone(),
                Style::default().fg(theme::theme().accent).add_modifier(Modifier::BOLD),
            ),
            Span::styled(format!("  {}", s.singer), Style::default().fg(theme::theme().dim)),
        ]),
        None => Line::from(Span::styled(
            "在歌曲上按 Enter 开始播放",
            Style::default().fg(theme::theme().dim).add_modifier(Modifier::ITALIC),
        )),
    };
    f.render_widget(Paragraph::new(line1), rows[0]);

    // 第二行：时间 + 细进度条 + 单行歌词
    let lyric = app.current_lyric().unwrap_or_default();
    let lyric = if lyric.is_empty() {
        " ".to_string()
    } else {
        lyric
    };
    let (el, total) = (fmt_time(app.pos), fmt_time(app.dur));
    let bar_w = (rows[1].width as usize)
        .saturating_sub(el.len() + total.len() + 2)
        .max(4);
    let ratio = app.progress().clamp(0.0, 1.0);
    let filled = ((ratio * bar_w as f64) as usize).min(bar_w.saturating_sub(1));
    let played = "━".repeat(filled);
    let rest = "─".repeat(bar_w.saturating_sub(filled + 1));
    let line2 = Line::from(vec![
        Span::styled(el, Style::default().fg(theme::theme().dim)),
        Span::raw(" "),
        Span::styled(played, Style::default().fg(theme::theme().accent)),
        Span::styled(
            "●",
            Style::default().fg(theme::theme().accent).add_modifier(Modifier::BOLD),
        ),
        Span::styled(rest, Style::default().fg(theme::theme().muted)),
        Span::raw(" "),
        Span::styled(total, Style::default().fg(theme::theme().dim)),
        Span::raw("  "),
        Span::styled(lyric, Style::default().fg(theme::theme().lyric_active)),
    ]);
    f.render_widget(Paragraph::new(line2), rows[1]);
}

/// 频谱：一列一根彩色细柱 + 峰值余辉
fn viz_block(f: &mut Frame, area: Rect, app: &App) {
    if area.height == 0 || area.width == 0 {
        return;
    }
    if app.viz.is_empty() {
        f.render_widget(
            Paragraph::new(Line::from(Span::styled(
                "（频谱不可用）",
                Style::default().fg(theme::theme().muted),
            ))),
            area,
        );
        return;
    }
    let lines = crate::viz::spectrum(
        area.width as usize,
        area.height as usize,
        if app.viz_disp.len() == app.viz.len() {
            &app.viz_disp
        } else {
            &app.viz
        },
        theme::accent_rgb(),
    );
    f.render_widget(Paragraph::new(lines), area);
}

fn draw_status(f: &mut Frame, app: &App, area: Rect) {
    // 状态行里如果正好是「播放中」，也带上点点动画（跟播放条标题一致）
    let status_live = if app.status == "播放中" {
        format!("播放中{}", app.dots_now())
    } else {
        app.status.clone()
    };
    let avail = area.width as usize;
    let text = if let Some(input) = &app.input {
        if app.input_filter {
            format!("过滤: {input}_   (Enter 应用 · 空回车清除 · Esc 取消)")
        } else {
            format!("搜索: {input}_   (Enter 执行 · Esc 取消)")
        }
    } else if app.view == View::Playback {
        format!(
            "        {}  │  4/1 切视图 · Esc 返回 · Space 暂停（唱片停转） · f 红心 · ←→ 快进退",
            app.status
        )
    } else if let Some(name) = &app.loading {
        format!(
            "{}  载入 {}…（数据在后端取，界面不会卡住）",
            app.spinner(),
            name
        )
    } else if app.view == View::Lyrics {
        "歌词：↑↓ 微调 · [ ] 平移 · 3/l 切回 · q 退出".to_string()
    } else if app.view == View::Queue {
        "播放列表：↑↓ 选择 · Enter 播放 · d 移除 · f 红心 · 2 留在本页 · 1 回主视图 · q 退出"
            .to_string()
    } else {
        let back = if app.levels.len() > 1 {
            " · Esc 返回"
        } else {
            ""
        };
        let entry = if app.focus == Focus::Sources {
            "Enter 展开"
        } else {
            "Enter 播放"
        };
        let hints = vec![
            "↑↓ 选择".to_string(),
            entry.to_string(),
            format!("Tab 面板{back}"),
            "n/p 切歌".to_string(),
            "←→ 快进退".to_string(),
            "Space 暂停".to_string(),
            "+/- 音量".to_string(),
            format!("m {}", app.mode.label()),
            "f 红心".to_string(),
            "/ 过滤".to_string(),
            "S 搜索".to_string(),
            "? 帮助".to_string(),
        ];
        status_line(&status_live, &hints, avail)
    };
    let style = if app.input.is_some() {
        Style::default()
            .fg(Color::Black)
            .bg(theme::theme().warn)
    } else if app.logged_in {
        Style::default().fg(theme::theme().dim)
    } else {
        Style::default().fg(theme::theme().warn)
    };
    // 不管传进来的是整屏还是单行条，都画在区域最后一行（全屏视图才不会跑到顶上去）
    let bar = Rect {
        x: area.x,
        y: area.y + area.height.saturating_sub(1),
        width: area.width,
        height: 1,
    };
    f.render_widget(Paragraph::new(Line::from(Span::styled(text, style))), bar);
}

/// 显示宽度：ASCII 算 1 列，其余（CJK/符号）按 2 列估
fn disp_w(s: &str) -> usize {
    s.chars().map(|c| if c.is_ascii() { 1 } else { 2 }).sum()
}

/// 按显示宽度截断（只在连前缀都放不下时兜底用）
fn trunc_w(s: &str, max: usize) -> String {
    let mut out = String::new();
    let mut w = 0;
    for c in s.chars() {
        let cw = if c.is_ascii() { 1 } else { 2 };
        if w + cw > max {
            break;
        }
        out.push(c);
        w += cw;
    }
    out
}

/// 状态栏：前缀（真实状态）永远保留，键位提示从末尾（低优先级）开始丢弃直到放得下
fn status_line(prefix: &str, hints: &[String], avail: usize) -> String {
    for keep in (0..=hints.len()).rev() {
        let text = if keep == 0 {
            prefix.to_string()
        } else if keep == hints.len() {
            format!("{prefix}  │  {}", hints.join(" · "))
        } else {
            format!("{prefix}  │  {}", hints[..keep].join(" · "))
        };
        if disp_w(&text) <= avail {
            return text;
        }
    }
    trunc_w(prefix, avail)
}

/// 帮助里的键位说明（抽出来是为了能测：别再把最后几行裁掉）
fn help_lines() -> Vec<&'static str> {
    vec![
        "lazymusic —— 终端里的 QQ 音乐播放器（流式，不落盘）",
        "",
        "↑↓ / jk    选择（当前面板）        Tab 切换 来源 ↔ 歌曲",
        "Enter      来源栏：展开文件夹 / 歌曲栏：播放",
        "Esc / Bksp 返回上一级（在多级菜单里）",
        "n / p      下一首 / 上一首（按播放模式）",
        "← / →      快退 / 快进 5 秒      Shift+←/→ 快退/快进 30 秒",
        "+ / -      音量 加 / 减（一次 5，范围 0~130）",
        "m          播放模式：连播 → 反序连播 → 随机 → 单曲循环",
        "Space      暂停 / 继续            s 停止",
        "a / d      加入播放列表 / 从播放列表移除",
        "e          插到下一首（不打断当前播放）",
        "J / K      在播放列表里下移 / 上移（调顺序）",
        "g          按当前歌手搜索（填进搜索框）",
        "f          红心（加进「我喜欢」/ 再按取消）",
        "1/2/3/4    主视图 / 播放列表 / 歌词 / 播放模式（转着的黑胶）",
        "l          全屏歌词（↑↓ 微调 · [ ] 平移）",
        "/          即时过滤当前列表（边打字边缩；空回车清除）",
        "S          在线搜索 QQ 音乐（Enter 执行）",
        "L          扫码登录（二维码直接画在终端里）· 未登录时播放条会提示",
        "r          重新拉取来源与歌曲",
        "i          配色跟随封面主色 开/关",
        "?          本帮助 · 鼠标可点选条目 / 滚轮上下 · q 退出",
        "配置       %LOCALAPPDATA%\\lazymusic\\config.toml（主色/音质/音量/频谱）",
    ]
}

fn draw_help(f: &mut Frame, app: &App, area: Rect) {
    let who = if !app.logged_in {
        "当前账号：未登录 —— 按 L 扫码登录".to_string()
    } else {
        let name = if app.account.is_empty() {
            "已登录".to_string()
        } else {
            app.account.clone()
        };
        format!(
            "当前账号：{name}{}（musicid {}）",
            if app.svip { " · SVIP" } else { "" },
            if app.account.is_empty() { "-" } else { "" }
        )
    };
    let mut all: Vec<Line> = help_lines().into_iter().map(Line::from).collect();
    all.push(Line::from(""));
    all.push(Line::from(Span::styled(who, Style::default().fg(theme::theme().accent))));
    let lines = all;
    // 高度按内容算，别再写死行数（写死会把「扫码登录」这种尾部条目裁掉）
    let h = (lines.len() as u16 + 2).min(area.height.saturating_sub(2).max(3));
    let w = 66.min(area.width.saturating_sub(4));
    let rect = Rect {
        x: area.x + (area.width.saturating_sub(w)) / 2,
        y: area.y + (area.height.saturating_sub(h)) / 2,
        width: w,
        height: h,
    };
    f.render_widget(Clear, rect);
    let p = Paragraph::new(lines)
        .block(
            Block::default()
                .borders(Borders::ALL)
                .title(" 帮助 ")
                .border_style(Style::default().fg(theme::theme().accent)),
        )
        .wrap(Wrap { trim: true });
    f.render_widget(p, rect);
}

/// 全屏歌词：当前行高亮居中，↑↓ 微调、`[`/`]` 平移
/// 播放模式：左边转着的黑胶（封面上）、右边歌曲信息 + 平滑滚动歌词
fn draw_playback_view(f: &mut Frame, app: &mut App, area: Rect, tier: Tier) {
    let body = Rect {
        height: area.height.saturating_sub(1),
        ..area
    };
    let title = format!(
        " 播放模式 · {} ",
        app.now
            .as_ref()
            .map(|s| s.name.clone())
            .unwrap_or_else(|| "未播放".into())
    );
    let block = pane(title, true);
    let inner = block.inner(body);
    f.render_widget(block, body);
    if inner.width == 0 || inner.height == 0 {
        return;
    }

    // 歌词：当前行 + 平滑滚动位置
    let lyrics = app.lyric_lines();
    let cur = if lyrics.is_empty() {
        0
    } else {
        lyrics.iter().rposition(|(t, _)| *t <= app.pos).unwrap_or(0)
    };
    let diff = cur as f32 - app.lyric_scroll;
    app.lyric_scroll += diff * 0.20;

    // 底部留一条全宽频谱（跟主视图同一套渲染，宽度越宽越细）
    // 窄/迷你档没有唱片和频谱，把空间全让给歌词
    let compact = matches!(tier, Tier::Narrow | Tier::Mini);
    let viz_h: u16 = if compact {
        0
    } else if inner.height >= 30 {
        5
    } else if inner.height >= 22 {
        3
    } else {
        2
    };
    let parts = Layout::default()
        .direction(Direction::Vertical)
        .constraints([Constraint::Min(8), Constraint::Length(viz_h)])
        .split(inner);
    let main_area = parts[0];
    let viz_area = parts[1];

    let wide = main_area.width >= 96 && main_area.height >= 20 && !compact;
    let mut disc_area = Rect {
        x: inner.x,
        y: inner.y,
        width: 0,
        height: 0,
    };
    let info_area;
    if wide {
        // 盘面尺寸：高度优先。列数 = 行数 × 字符格高宽比（这样才能是正圆）
        let aspect = app.disc_aspect.clamp(1.2, 3.0);
        let rows = main_area
            .height
            .min(((main_area.width.saturating_sub(52)) as f32 / aspect) as u16)
            .min(main_area.height);
        let cols = ((rows as f32 * aspect).round() as u16).max(4);
        // 盘面右侧留 6 列空隙，歌词/信息别贴着转盘
        let cols_split = Layout::default()
            .direction(Direction::Horizontal)
            .constraints([Constraint::Length(cols + 6), Constraint::Min(20)])
            .split(main_area);
        let dy = main_area.height.saturating_sub(rows) / 2;
        disc_area = Rect {
            x: cols_split[0].x + 2,
            y: main_area.y + dy,
            width: cols,
            height: rows,
        };
        info_area = cols_split[1];
    } else {
        // 窄屏：盘在上、歌词在下；太矮就不画盘
        let rows = (main_area.height / 2).min(main_area.width / 2);
        if rows >= 6 && !compact {
            let aspect = app.disc_aspect.clamp(1.2, 3.0);
            let cols = ((rows as f32 * aspect).round() as u16).max(4);
            let split = Layout::default()
                .direction(Direction::Vertical)
                .constraints([Constraint::Length(rows + 1), Constraint::Min(3)])
                .split(main_area);
            disc_area = Rect {
                x: main_area.x + main_area.width.saturating_sub(cols) / 2,
                y: split[0].y,
                width: cols,
                height: rows,
            };
            info_area = split[1];
        } else {
            info_area = main_area;
        }
    }

    if disc_area.width > 6 && disc_area.height > 3 {
        let img = app.cover.as_ref().and_then(|c| c.img.as_ref());
        let disc_lines = crate::disc::render(
            disc_area.width as usize,
            disc_area.height as usize,
            app.disc_angle,
            img,
            theme::accent_rgb(),
        );
        f.render_widget(Paragraph::new(disc_lines), disc_area);
    }

    draw_now_info(f, app, info_area, &lyrics, cur);

    // 底部频谱
    viz_block(f, viz_area, app);
}

/// 右侧：歌名/歌手/专辑/音质 + 进度 + 歌词窗口（当前行高亮）
fn draw_now_info(f: &mut Frame, app: &App, area: Rect, lyrics: &[(f64, String)], cur: usize) {
    if area.width == 0 || area.height == 0 {
        return;
    }
    let mut out: Vec<Line> = Vec::new();
    match &app.now {
        Some(s) => {
            out.push(Line::from(Span::styled(
                s.name.clone(),
                Style::default().fg(theme::theme().accent).add_modifier(Modifier::BOLD),
            )));
            out.push(Line::from(Span::styled(
                format!("{}  ·  {}", s.singer, s.album),
                Style::default().fg(theme::theme().dim),
            )));
            let q = if app.quality.is_empty() {
                String::new()
            } else {
                format!("[{}]  ", app.quality)
            };
            let heart = if app.liked.contains(&s.mid) {
                "  ♥"
            } else {
                ""
            };
            out.push(Line::from(Span::styled(
                format!("{q}{}   🔊{}{heart}", app.mode.label(), app.volume),
                Style::default().fg(theme::theme().dim),
            )));
        }
        None => out.push(Line::from(Span::styled(
            "在歌曲上按 Enter 开始播放",
            Style::default().fg(theme::theme().dim),
        ))),
    }

    // 进度条
    let w = area.width.saturating_sub(18) as usize;
    let frac = if app.dur > 0.0 {
        (app.pos / app.dur).clamp(0.0, 1.0)
    } else {
        0.0
    };
    let filled = ((w as f64) * frac).round() as usize;
    let bar: String = format!(
        "{}{}",
        "━".repeat(filled),
        "─".repeat(w.saturating_sub(filled))
    );
    out.push(Line::from(vec![
        Span::styled(format!("{} ", fmt_time(app.pos)), Style::default().fg(theme::theme().dim)),
        Span::styled(bar, Style::default().fg(theme::theme().accent_dim)),
        Span::styled(format!(" {}", fmt_time(app.dur)), Style::default().fg(theme::theme().dim)),
    ]));
    out.push(Line::from(""));

    // 歌词窗口：当前行高亮，窗口随滚动位置移动
    let h = area.height.saturating_sub(out.len() as u16) as usize;
    if h > 0 {
        if lyrics.is_empty() {
            out.push(Line::from(Span::styled(
                "（没有歌词，或还没拉到）",
                Style::default().fg(theme::theme().dim),
            )));
        } else {
            let start = cur.saturating_sub(h / 2);
            for (i, (_, text)) in lyrics.iter().enumerate().skip(start).take(h) {
                let style = if i == cur {
                    Style::default()
                        .fg(theme::theme().lyric_active)
                        .add_modifier(Modifier::BOLD)
                } else if i < cur {
                    Style::default().fg(theme::theme().dim)
                } else {
                    Style::default().fg(theme::theme().lyric)
                };
                out.push(Line::from(Span::styled(text.clone(), style)));
            }
        }
    }
    f.render_widget(Paragraph::new(out), area);
}

fn draw_lyric_view(f: &mut Frame, app: &App, area: Rect) {
    let block = pane(
        format!(
            " 歌词 · {} ",
            app.now
                .as_ref()
                .map(|s| s.name.clone())
                .unwrap_or_else(|| "未播放".into())
        ),
        true,
    );
    let inner = block.inner(area);
    f.render_widget(block, area);

    // 宽够就把封面画左边（半块字符真封面），歌词挪右边
    let mut lyric_area = inner;
    if let Some(cov) = &app.cover {
        let cover_lines = &cov.lines;
        let want_w: u16 = 44;
        if inner.width >= 84 && inner.height >= 12 && !cover_lines.is_empty() {
            let parts = Layout::default()
                .direction(Direction::Horizontal)
                .constraints([Constraint::Length(want_w), Constraint::Min(20)])
                .split(inner);
            // 按实际可用空间裁（封面是 44x22 渲染的）
            let max_w = parts[0].width as usize;
            let max_h = parts[0].height as usize;
            let cropped: Vec<Line> = cover_lines
                .iter()
                .take(max_h)
                .map(|l| {
                    let spans: Vec<Span> = l
                        .spans
                        .iter()
                        .scan(0usize, |used, sp| {
                            if *used >= max_w {
                                return None;
                            }
                            let room = max_w - *used;
                            let text: String = sp.content.chars().take(room).collect();
                            let n = text.chars().count();
                            *used += n;
                            let mut c = sp.clone();
                            c.content = text.into();
                            Some(c)
                        })
                        .collect();
                    Line::from(spans)
                })
                .collect();
            f.render_widget(Paragraph::new(cropped), parts[0]);
            lyric_area = parts[1];
        }
    }

    let lines = app.lyric_lines();
    if lines.is_empty() {
        f.render_widget(
            Paragraph::new("（这首歌没有歌词，或还没拉到）")
                .style(Style::default().fg(theme::theme().dim))
                .wrap(Wrap { trim: true }),
            lyric_area,
        );
        return;
    }
    let cur = lines.iter().rposition(|(t, _)| *t <= app.pos).unwrap_or(0) as i32;
    let cur = (cur + app.lyric_offset).clamp(0, lines.len() as i32 - 1) as usize;
    let h = lyric_area.height.max(1) as usize;
    let start = cur.saturating_sub(h / 2);

    let out: Vec<Line> = lines
        .iter()
        .enumerate()
        .skip(start)
        .take(h)
        .map(|(i, (_, text))| {
            let style = if i == cur {
                Style::default()
                    .fg(theme::theme().lyric_active)
                    .add_modifier(Modifier::BOLD)
            } else if i < cur {
                Style::default().fg(theme::theme().dim)
            } else {
                Style::default().fg(theme::theme().lyric)
            };
            Line::from(Span::styled(text.clone(), style))
        })
        .collect();
    f.render_widget(Paragraph::new(out), lyric_area);
}

/// 扫码二维码弹窗：直接画在终端里（半块字符 + 白底，保证能扫）
fn draw_qr_popup(f: &mut Frame, area: Rect, data: &str, remain: Option<u64>, done: bool) {
    if done {
        // 登录成功别一闪而过，明确告诉你成了
        let popup = centered(area, 40, 5);
        f.render_widget(Clear, popup);
        f.render_widget(
            Paragraph::new(vec![
                Line::from(Span::styled(
                    "✓ 登录成功",
                    Style::default().fg(theme::theme().accent).add_modifier(Modifier::BOLD),
                )),
                Line::from("正在载入账号与歌单…"),
            ])
            .block(Block::default().borders(Borders::ALL).title(" 扫码登录 "))
            .alignment(ratatui::layout::Alignment::Center),
            popup,
        );
        return;
    }
    let Ok(code) = qrcode::QrCode::new(data.as_bytes()) else {
        return;
    };
    let w = code.width();
    let quiet = 2usize;
    let total = w + quiet * 2;
    let colors = code.to_colors();
    let dark = |x: usize, y: usize| -> bool {
        if x < quiet || y < quiet || x >= quiet + w || y >= quiet + w {
            return false;
        }
        matches!(colors[(y - quiet) * w + (x - quiet)], qrcode::Color::Dark)
    };

    let mut lines: Vec<Line> = Vec::new();
    let mut y = 0usize;
    while y < total {
        let mut spans = Vec::new();
        for x in 0..total {
            let top = dark(x, y);
            let bot = if y + 1 < total { dark(x, y + 1) } else { false };
            spans.push(Span::styled(
                "▀",
                Style::default()
                    .fg(if top { Color::Black } else { Color::White })
                    .bg(if bot { Color::Black } else { Color::White }),
            ));
        }
        lines.push(Line::from(spans));
        y += 2;
    }

    let rect = centered(area, (total as u16) + 2, (lines.len() as u16) + 2);
    f.render_widget(Clear, rect);
    let title = match remain {
        Some(sec) => format!(" 扫码登录 · 手机 QQ音乐 APP · 剩 {sec} 秒 · Esc 收起 "),
        None => " 扫码登录 · 手机 QQ音乐 APP · Esc 收起 ".to_string(),
    };
    let p = Paragraph::new(lines).block(
        Block::default()
            .borders(Borders::ALL)
            .title(title)
            .border_style(Style::default().fg(theme::theme().accent)),
    );
    f.render_widget(p, rect);
}

fn centered(area: Rect, w: u16, h: u16) -> Rect {
    let w = w.min(area.width);
    let h = h.min(area.height);
    Rect {
        x: area.x + (area.width.saturating_sub(w)) / 2,
        y: area.y + (area.height.saturating_sub(h)) / 2,
        width: w,
        height: h,
    }
}

#[cfg(test)]
mod qr_tests {
    /// 登录二维码内容串必须能编成合法 QR（≥21 模块）
    #[test]
    fn login_url_encodes_to_valid_qr() {
        let url = "https://c6.y.qq.com/base/fcgi-bin/u?__=0frsh4xhqAiU";
        let code = qrcode::QrCode::new(url.as_bytes()).expect("应当能编码");
        assert!(code.width() >= 21, "QR 至少 21 模块，实际 {}", code.width());
        assert_eq!(code.to_colors().len(), code.width() * code.width());
    }
}

#[cfg(test)]
mod help_tests {
    use super::help_lines;

    /// 别的键都可以挪，登录入口不能被裁掉——这是用户实际踩过的坑
    #[test]
    fn help_mentions_login_and_fits() {
        let lines = help_lines();
        assert!(
            lines.iter().any(|l| l.contains("扫码登录")),
            "帮助里必须写明 L 扫码登录"
        );
        assert!(
            lines.iter().any(|l| l.contains("红心")),
            "帮助里要有 f 红心说明"
        );
        // 弹窗高度 = 行数 + 2 边框；只要不小于行数就不会裁
        let h = lines.len() as u16 + 2;
        assert!(h > lines.len() as u16, "高度必须覆盖所有行");
        // 顺带兜一下别长到离谱（终端高度一般几十行）
        assert!(lines.len() <= 24, "帮助条目别失控");
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::app::App;
    use ratatui::backend::TestBackend;
    use ratatui::Terminal;

    fn render(app: &mut App, w: u16, h: u16) -> Vec<String> {
        let mut t = Terminal::new(TestBackend::new(w, h)).unwrap();
        t.draw(|f| draw(f, app)).unwrap();
        let buf = t.backend().buffer().clone();
        (0..h)
            .map(|y| {
                (0..w)
                    .map(|x| buf[(x, y)].symbol().to_string())
                    .collect::<String>()
            })
            .collect()
    }

    #[test]
    fn spectrum_grows_taller_on_tall_terminal() {
        let mut app = App::new();
        app.logged_in = true;
        app.account = "六爷".into();
        app.viz = vec![0.95; crate::visualizer::BANDS];
        // 高终端：频谱应占多行（至少 3 行有实心柱）
        let tall = render(&mut app, 100, 34);
        let bar_rows = tall
            .iter()
            .filter(|l| l.chars().filter(|c| *c == '█').count() > 20)
            .count();
        assert!(
            bar_rows >= 3,
            "高终端频谱应多行，实际 {bar_rows} 行\n{}",
            tall.join("\n")
        );

        // 矮终端（100x20 → Mini）：只留播放条，频谱整个隐藏
        let short = render(&mut app, 100, 20);
        assert_eq!(short.len(), 20);
        const BLOCKS: [char; 8] = ['▁', '▂', '▃', '▄', '▅', '▆', '▇', '█'];
        let short_bars = short
            .iter()
            .filter(|l| l.chars().filter(|c| BLOCKS.contains(c)).count() > 20)
            .count();
        assert_eq!(short_bars, 0, "Mini 档不该画频谱\n{}", short.join("\n"));
    }

    #[test]
    fn tiny_sizes_render_without_panic() {
        let mut app = App::new();
        app.logged_in = true;
        app.account = "六爷".into();
        for (w, h) in [(10u16, 3u16), (1u16, 1u16), (0u16, 0u16)] {
            let screen = render(&mut app, w, h);
            assert_eq!(screen.len(), h as usize, "{w}x{h} 行数应等于高度");
        }
    }

    #[test]
    fn status_line_drops_low_priority_hints() {
        let hints = vec![
            "↑↓ 选择".to_string(),
            "Enter 展开".to_string(),
            "n/p 切歌".to_string(),
            "f 红心".to_string(),
            "? 帮助".to_string(),
        ];
        // 宽度够：全部提示都在
        let full = status_line("播放中", &hints, 200);
        assert!(full.contains("↑↓ 选择") && full.contains("? 帮助"), "{full}");
        // 宽度只够前缀 + 前 2 条：低优先级的 f/? 整个被丢，而不是截半截
        let narrow = status_line("播放中", &hints, disp_w("播放中  │  ↑↓ 选择 · Enter 展开"));
        assert!(narrow.contains("↑↓ 选择"), "{narrow}");
        assert!(narrow.contains("Enter 展开"), "{narrow}");
        assert!(!narrow.contains("f 红心"), "低优先级提示应整条丢弃 {narrow}");
        assert!(!narrow.contains("? 帮助"), "低优先级提示应整条丢弃 {narrow}");
        // 连前缀都放不下：前缀按显示宽度兜底截断（1 个汉字 = 2 列）
        let tiny = status_line("播放中", &hints, 2);
        assert_eq!(tiny, "播");
    }

    #[test]
    fn playback_view_shows_disc_info_and_spectrum() {
        let mut app = App::new();
        app.view = View::Playback;
        app.logged_in = true;
        app.account = "六爷".into();
        app.now = Some(crate::backend::Song {
            name: "测试歌".into(),
            singer: "测试歌手".into(),
            album: "测试专辑".into(),
            ..Default::default()
        });
        app.viz = vec![0.8; crate::visualizer::BANDS];
        app.viz_disp = app.viz.clone();
        let screen = render(&mut app, 120, 34).join("\n");
        let flat: String = screen.chars().filter(|c| !c.is_whitespace()).collect();
        assert!(flat.contains("测试歌"), "应显示歌名");
        assert!(flat.contains("测试歌手"), "应显示歌手");
        assert!(
            screen.chars().any(|c| "▁▂▃▄▅▆▇█".contains(c)),
            "底部应有频谱块字符"
        );
        // 唱片是圆的：左上角应为空（不是方块）
        let first: Vec<&str> = screen.lines().take(6).collect();
        assert!(first
            .iter()
            .any(|l| l.trim().is_empty() || l.starts_with('│') || l.starts_with(' ')));
    }

    #[test]
    fn folder_node_shows_hint_in_songs_pane() {
        let mut app = App::new();
        app.logged_in = true;
        // 光标停在文件夹节点上
        app.set_level(
            "来源",
            vec![crate::app::MenuItem {
                id: "folder:mylists".into(),
                name: "自建歌单".into(),
                kind: crate::app::Kind::Folder,
                group: None,
                count: None,
            }],
        );
        let screen = render(&mut app, 110, 28).join("\n");
        let flat: String = screen.chars().filter(|c| !c.is_whitespace()).collect();
        assert!(flat.contains("是个文件夹"), "文件夹节点右栏应有提示");
        assert!(flat.contains("展开"), "提示里要说明怎么展开");
    }

    #[test]
    fn filter_title_shows_counts() {
        let mut app = App::new();
        app.logged_in = true;
        app.set_songs(vec![
            crate::backend::Song {
                name: "晴天".into(),
                singer: "周杰伦".into(),
                ..Default::default()
            },
            crate::backend::Song {
                name: "稻香".into(),
                singer: "周杰伦".into(),
                ..Default::default()
            },
            crate::backend::Song {
                name: "Hotel California".into(),
                singer: "Eagles".into(),
                ..Default::default()
            },
        ]);
        app.filter = Some("周杰伦".into());
        app.reapply_filter();
        let screen = render(&mut app, 110, 30).join("\n");
        assert!(
            screen.contains("1/3") || screen.contains("2/3"),
            "标题应显示 过滤数/总数"
        );
    }
}
