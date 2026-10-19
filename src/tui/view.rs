use crate::app::{column_label, one_line, App, BlamePart, BlameScope, BlameState, Mode};
use crate::input::GridGeometry;
use ratatui::layout::{Constraint, Direction, Layout, Rect};
use ratatui::style::{Color, Modifier, Style};
use ratatui::text::{Line, Span};
use ratatui::widgets::{Block, Borders, Cell, Clear, Paragraph, Row, Table, Tabs, Wrap};
use ratatui::Frame;

use unicode_width::UnicodeWidthStr;

/// 搜索命中单元格的底色（与光标/spotlight 高亮区分）。
const SEARCH_HIT_BG: Color = Color::Rgb(90, 80, 0);

const ROW_HEADER_WIDTH: u16 = 6;
const MIN_COL_WIDTH: u16 = 4;
const MAX_COL_WIDTH: u16 = 24;

pub fn draw(frame: &mut Frame<'_>, app: &App) -> GridGeometry {
    let status_height = if app.mode == Mode::Insert { 3u16 } else { 1u16 };
    let areas = Layout::default()
        .direction(Direction::Vertical)
        .constraints([
            Constraint::Length(1),
            Constraint::Length(1),
            Constraint::Min(8),
            Constraint::Length(status_height),
            Constraint::Length(1),
        ])
        .split(frame.size());

    draw_title(frame, areas[0], app);
    draw_tabs(frame, areas[1], app);
    let geometry = draw_grid(frame, areas[2], app);
    draw_status(frame, areas[3], app);
    draw_help(frame, areas[4], app);

    if app.mode == Mode::Help {
        draw_help_overlay(frame, frame.size());
    }
    if app.mode == Mode::QuitConfirm {
        draw_quit_overlay(frame, frame.size(), app);
    }
    if app.mode == Mode::OpenPath {
        draw_open_path_overlay(frame, frame.size(), &app.open_path_buffer);
    }
    if app.mode == Mode::Address {
        draw_address_overlay(frame, frame.size(), &app.address_buffer);
    }
    let mut geometry = geometry;
    if app.mode == Mode::OpenPicker {
        let picker = draw_open_picker_overlay(frame, frame.size(), app);
        geometry.picker_active = true;
        geometry.picker_x = picker.x;
        geometry.picker_y = picker.y;
        geometry.picker_width = picker.width;
        geometry.picker_height = picker.height;
        geometry.picker_list_y = picker.list_y;
        geometry.picker_visible_rows = picker.visible_rows;
        geometry.picker_items_len = picker.items_len;
        geometry.picker_window_start = picker.window_start;
        geometry.picker_selected = picker.selected;
    }
    if app.mode == Mode::OpenConfirm {
        draw_open_confirm_overlay(frame, frame.size(), app);
    }
    if app.mode == Mode::Sheets {
        draw_sheet_picker_overlay(frame, frame.size(), app);
    }
    if app.mode == Mode::Health {
        draw_health_overlay(frame, frame.size(), app);
    }
    if app.mode == Mode::Blame {
        draw_blame_overlay(frame, frame.size(), &geometry, app);
    }
    geometry
}

/// 表体检结果面板（T3.6）：j/k 选择、Enter 跳转、y 复制、Esc 关闭。
fn draw_health_overlay(frame: &mut Frame<'_>, area: Rect, app: &App) {
    mask_backdrop(frame, area);
    let lines = app.health_lines();
    let window = lines
        .len()
        .min(area.height.saturating_sub(6) as usize)
        .max(1);
    let start = app.health_selected.saturating_sub(window.saturating_sub(1));
    let mut text = Vec::with_capacity(window + 2);
    for (offset, line) in lines.iter().skip(start).take(window).enumerate() {
        let index = start + offset;
        let marker = if index == app.health_selected {
            "▸ "
        } else {
            "  "
        };
        let style = if index == app.health_selected {
            Style::default().fg(Color::Black).bg(Color::Cyan)
        } else if line.contains("[错误]") {
            Style::default().fg(Color::LightRed)
        } else if line.contains("[警告]") {
            Style::default().fg(Color::Yellow)
        } else {
            Style::default().fg(Color::White)
        };
        text.push(Line::from(format!("{marker}{line}")).style(style));
    }
    text.push(Line::from(String::new()));
    text.push(Line::from(
        "Enter: 跳到该位置 | j/k: 选择 | y: 复制报告 | Esc: 关闭",
    ));
    let title = app
        .health_report
        .as_ref()
        .map(|report| {
            format!(
                "表体检 {}/{} — {}",
                app.health_selected + 1,
                report.issues.len().max(1),
                report.summary()
            )
        })
        .unwrap_or_else(|| String::from("表体检"));
    let popup = centered_rect(88, 70, area);
    let block = Paragraph::new(text)
        .block(Block::default().borders(Borders::ALL).title(title))
        .style(Style::default().fg(Color::White).bg(Color::Black));
    frame.render_widget(block, popup);
}

/// 光标所在格的屏幕矩形（看不见时返回 None）。
fn cursor_cell_rect(geometry: &GridGeometry, app: &App) -> Option<Rect> {
    let visual_row = if app.cursor.row < geometry.frozen_rows {
        app.cursor.row
    } else {
        let vr = app
            .cursor
            .row
            .wrapping_sub(geometry.row_offset)
            .wrapping_add(geometry.frozen_rows);
        if vr >= geometry.visible_rows {
            return None;
        }
        vr
    };
    let visual_col = if app.cursor.col < geometry.frozen_cols {
        app.cursor.col
    } else {
        let vc = app
            .cursor
            .col
            .wrapping_sub(geometry.col_offset)
            .wrapping_add(geometry.frozen_cols);
        if vc >= geometry.visible_cols {
            return None;
        }
        vc
    };
    let index = visual_col.min(255);
    let x = geometry
        .x
        .saturating_add(1)
        .saturating_add(geometry.row_header_width)
        .saturating_add(geometry.col_widths[..index].iter().sum::<u16>());
    let y = geometry
        .y
        .saturating_add(2)
        .saturating_add(visual_row as u16);
    Some(Rect {
        x,
        y,
        width: geometry.col_widths[index].max(1),
        height: geometry.row_height.max(1),
    })
}

/// 把气泡摆在光标格旁边：优先右侧，放不下改左侧、上移，最后夹进可见区域。
/// 气泡里最多列几行（其余靠 `j/k` 滚动）：约屏幕 2/5，3~12 行。
fn bubble_list_cap(area: Rect) -> usize {
    ((area.height as usize) * 2 / 5).clamp(3, 12)
}

fn bubble_rect(area: Rect, anchor: Option<Rect>, width: u16, height: u16) -> Rect {
    let width = width.min(area.width.saturating_sub(2)).max(24);
    let height = height.min(area.height.saturating_sub(1)).max(3);
    let Some(anchor) = anchor else {
        // 光标不在可见区（例如切表瞬间）：贴右下角，仍然不遮中间
        return Rect {
            x: area.right().saturating_sub(width + 1),
            y: area.bottom().saturating_sub(height + 1),
            width,
            height,
        };
    };
    let right_of = anchor.right().saturating_add(1);
    let left_of = anchor.x.saturating_sub(width.saturating_add(1));
    let x = if right_of + width <= area.right() {
        right_of
    } else if left_of >= area.x && anchor.x > area.x {
        left_of
    } else {
        area.right().saturating_sub(width + 1)
    };
    // 垂直：与锚点同高，超出下边界就上移
    let y = if anchor.y + height <= area.bottom() {
        anchor.y
    } else {
        area.bottom().saturating_sub(height + 1)
    };
    Rect {
        x: x.max(area.x),
        y: y.max(area.y),
        width,
        height,
    }
}

/// 「谁的锅」：贴着光标格的**悬浮气泡**（不遮整屏、不给背景加遮罩，表和标签都还看得见）。
/// `j/k` 选择、`Enter` 打开那一版、`a` 切整行/单列、`Esc` 关闭。
fn draw_blame_overlay(frame: &mut Frame<'_>, area: Rect, geometry: &GridGeometry, app: &App) {
    let Some(panel) = app.blame_panel.as_ref() else {
        return;
    };
    let cell_text = format!("{}{}", column_label(panel.cell.col), panel.cell.row + 1);
    // 每行 = (是否选中, 分片列表)；宽度算完后统一按显示宽度截断
    let mut rows: Vec<(bool, Vec<(String, BlamePart)>)> = Vec::new();
    match &panel.state {
        BlameState::Loading => {
            rows.push((
                false,
                vec![
                    (
                        format!("正在追溯 {cell_text} 的 git 历史…"),
                        BlamePart::Field,
                    ),
                    (
                        String::from("（lua 索引优先，通常 1~3 秒）"),
                        BlamePart::Dim,
                    ),
                ],
            ));
        }
        BlameState::Failed(message) => {
            rows.push((
                false,
                vec![
                    (String::from("追溯失败："), BlamePart::Before),
                    (one_line(message), BlamePart::Before),
                ],
            ));
        }
        BlameState::Ready(report) => {
            let mut head = vec![
                (
                    format!("{}（{}）", column_label(panel.cell.col), report.column_name),
                    BlamePart::Field,
                ),
                (String::from(" · "), BlamePart::Dim),
                (
                    format!("{}={}", report.key_column, report.row_key),
                    BlamePart::Author,
                ),
                (String::from(" · 现在 "), BlamePart::Dim),
                (
                    one_line(
                        report
                            .current
                            .as_deref()
                            .filter(|value| !value.is_empty())
                            .unwrap_or("(空)"),
                    ),
                    BlamePart::After,
                ),
            ];
            if !report.branch.is_empty() {
                head.push((String::from(" · "), BlamePart::Dim));
                head.push((format!("@{}", report.branch), BlamePart::Branch));
            }
            rows.push((false, head));

            match panel.scope {
                BlameScope::Column => {
                    if report.changes.is_empty() {
                        rows.push((
                            false,
                            vec![(
                                if report.row_commits > 0 {
                                    format!(
                                        "这列没改过；这一行改过 {} 次 —— 按 a 看整行",
                                        report.row_commits
                                    )
                                } else {
                                    String::from("这一段历史里这格没被改过")
                                },
                                BlamePart::Dim,
                            )],
                        ));
                    }
                    let cap = bubble_list_cap(area);
                    let window = report.changes.len().min(cap).max(1);
                    let selected = panel.selected.min(report.changes.len().saturating_sub(1));
                    let start = selected.saturating_sub(window.saturating_sub(1));
                    for (offset, entry) in
                        report.changes.iter().skip(start).take(window).enumerate()
                    {
                        let index = start + offset;
                        let is_selected = index == selected;
                        let mut parts = vec![
                            (
                                if is_selected {
                                    String::from("▸")
                                } else {
                                    String::from(" ")
                                },
                                BlamePart::Sha,
                            ),
                            (entry.short.clone(), BlamePart::Sha),
                            (String::from(" "), BlamePart::Dim),
                            (
                                entry.date.get(..10).unwrap_or(&entry.date).to_string(),
                                BlamePart::Date,
                            ),
                            (String::from(" "), BlamePart::Dim),
                            (entry.author.clone(), BlamePart::Author),
                        ];
                        if entry.sha == "worktree" {
                            parts.push((String::from("(未提交)"), BlamePart::Count));
                        } else if !entry.branch.is_empty() {
                            parts.push((String::from(" "), BlamePart::Dim));
                            parts.push((format!("@{}", entry.branch), BlamePart::Branch));
                        }
                        parts.push((String::from(" "), BlamePart::Dim));
                        parts.push((
                            one_line(entry.before.as_deref().unwrap_or("(还没这行)")),
                            BlamePart::Before,
                        ));
                        parts.push((String::from(" → "), BlamePart::Arrow));
                        parts.push((
                            one_line(entry.after.as_deref().unwrap_or("(删掉了)")),
                            BlamePart::After,
                        ));
                        rows.push((is_selected, parts));
                    }
                    if let Some(first) = report.changes.get(selected) {
                        rows.push((
                            false,
                            vec![(format!("  {}", one_line(&first.subject)), BlamePart::Dim)],
                        ));
                    }
                }
                BlameScope::Row => {
                    if report.row_view.is_empty() {
                        rows.push((
                            false,
                            vec![(
                                String::from("整行视角需要导出产物（lua）索引"),
                                BlamePart::Dim,
                            )],
                        ));
                    } else {
                        let lines = app.blame_row_lines();
                        let cap = bubble_list_cap(area);
                        let first = lines
                            .iter()
                            .position(|(group, _)| *group == panel.row_selected)
                            .unwrap_or(0);
                        let window = lines.len().min(cap).max(1);
                        let start = first.min(lines.len().saturating_sub(1));
                        for (group, parts) in lines.iter().skip(start).take(window) {
                            rows.push((*group == panel.row_selected, parts.clone()));
                        }
                    }
                }
            }
        }
    }
    // 底行：来源/分支 + 操作提示
    let footer = match &panel.state {
        BlameState::Ready(report) => {
            let tail = if report.partial {
                " · 补扫中…"
            } else if report.truncated {
                " · 更早有未扫"
            } else {
                ""
            };
            let branch = if report.branch.is_empty() {
                String::new()
            } else {
                format!(" · 分支 {}", report.branch)
            };
            format!(
                "来源 {}{branch}{tail} · a 整行/单列 · Enter 看那一版 · Esc 关",
                report.source
            )
        }
        _ => String::from("Esc 关闭"),
    };
    rows.push((false, vec![(footer, BlamePart::Dim)]));

    // 宽度：按内容（CJK 按显示宽度）算，封顶半屏且不超过 60 列
    let natural = rows
        .iter()
        .map(|(_, parts)| {
            parts
                .iter()
                .map(|(text, _)| UnicodeWidthStr::width(text.as_str()))
                .sum::<usize>()
        })
        .max()
        .unwrap_or(24);
    let width = (natural as u16 + 4).min(area.width / 2).clamp(24, 60);
    let inner = width.saturating_sub(2) as usize;
    let text: Vec<Line<'_>> = rows
        .into_iter()
        .map(|(selected, parts)| {
            if selected {
                let flat: String = parts.iter().map(|(text, _)| text.as_str()).collect();
                Line::from(truncate_display(&flat, inner))
                    .style(Style::default().fg(Color::Black).bg(Color::Cyan))
            } else {
                Line::from(parts_to_spans(&parts, inner))
            }
        })
        .collect();
    let height = (text.len() as u16 + 2).max(3);
    let popup = bubble_rect(area, cursor_cell_rect(geometry, app), width, height);
    let scope = match panel.scope {
        BlameScope::Column => "单列",
        BlameScope::Row => "整行",
    };
    let title = format!(" 谁的锅 {cell_text} · {scope} ");
    let block = Paragraph::new(text)
        .block(Block::default().borders(Borders::ALL).title(title))
        .style(Style::default().fg(Color::White).bg(Color::Black));
    frame.render_widget(block, popup);
}

/// 分片 → 带色 spans，并整体截断到 `budget` 显示宽度（超长补 …）。
fn parts_to_spans(parts: &[(String, BlamePart)], budget: usize) -> Vec<Span<'static>> {
    let mut out: Vec<Span<'static>> = Vec::new();
    let mut used = 0usize;
    'outer: for (text, part) in parts {
        let style = part_style(*part);
        let mut piece = String::new();
        for ch in text.chars() {
            let char_width = UnicodeWidthStr::width(ch.to_string().as_str());
            if used + char_width > budget.saturating_sub(1) {
                if !piece.is_empty() {
                    out.push(Span::styled(piece, style));
                }
                out.push(Span::styled("…", Style::default().fg(Color::DarkGray)));
                break 'outer;
            }
            piece.push(ch);
            used += char_width;
        }
        out.push(Span::styled(piece, style));
    }
    out
}

/// 分片语义 → 颜色。
fn part_style(part: BlamePart) -> Style {
    match part {
        BlamePart::Sha => Style::default().fg(Color::Yellow),
        BlamePart::Date => Style::default().fg(Color::DarkGray),
        BlamePart::Author => Style::default().fg(Color::White),
        BlamePart::Branch => Style::default().fg(Color::Magenta),
        BlamePart::Field => Style::default().fg(Color::Cyan),
        BlamePart::Before => Style::default().fg(Color::LightRed),
        BlamePart::Arrow => Style::default().fg(Color::DarkGray),
        BlamePart::After => Style::default().fg(Color::LightGreen),
        BlamePart::Count => Style::default().fg(Color::LightYellow),
        BlamePart::Dim => Style::default().fg(Color::Gray),
    }
}

/// 按显示宽度截断（CJK 宽字符算两格），超长补 `…`。
fn truncate_display(text: &str, limit: usize) -> String {
    if UnicodeWidthStr::width(text) <= limit {
        return text.to_string();
    }
    let mut out = String::new();
    let mut width = 0usize;
    for ch in text.chars() {
        let char_width = UnicodeWidthStr::width(ch.to_string().as_str());
        if width + char_width > limit.saturating_sub(1) {
            break;
        }
        out.push(ch);
        width += char_width;
    }
    out.push('…');
    out
}

/// 模式标签（中文，标题栏显示）
fn mode_label(mode: Mode) -> &'static str {
    match mode {
        Mode::Normal => "普通",
        Mode::Insert => "编辑",
        Mode::Search => "搜索",
        Mode::Filter => "筛选",
        Mode::Command => "命令",
        Mode::Sheets => "工作表",
        Mode::Help => "帮助",
        Mode::QuitConfirm => "退出确认",
        Mode::OpenPath => "打开文件",
        Mode::Address => "跳转",
        Mode::OpenPicker => "选择工作簿",
        Mode::OpenConfirm => "打开确认",
        Mode::Health => "表体检",
        Mode::Blame => "谁的锅",
    }
}

fn draw_title(frame: &mut Frame<'_>, area: Rect, app: &App) {
    let mode = mode_label(app.mode);
    let dirty = if app.dirty { " · 未保存" } else { "" };
    let title = Paragraph::new(format!("lazyxlsx · {mode}{dirty}"));
    frame.render_widget(title, area);
}

fn draw_tabs(frame: &mut Frame<'_>, area: Rect, app: &App) {
    let titles = app
        .workbook
        .sheets
        .iter()
        .map(|sheet| Line::from(sheet.name.clone()))
        .collect::<Vec<_>>();
    let tabs = Tabs::new(titles)
        .select(app.sheet_index)
        .style(Style::default().fg(Color::Gray))
        .highlight_style(
            Style::default()
                .fg(Color::Cyan)
                .add_modifier(Modifier::BOLD),
        );
    frame.render_widget(tabs, area);
}

fn draw_grid(frame: &mut Frame<'_>, area: Rect, app: &App) -> GridGeometry {
    let sheet = &app.workbook.sheets[app.sheet_index];
    let widths = effective_widths(app);
    let available_width = area.width.saturating_sub(ROW_HEADER_WIDTH + 2);
    let visible_col_count = app.visible_col_count();
    let visible_width_at = |seq: usize| -> u16 {
        let data_col = app.data_col_at(seq).unwrap_or(seq);
        widths.get(data_col).copied().unwrap_or(MIN_COL_WIDTH)
    };
    // 宽度预算：冻结列**一定**显示，滚动区从 col_scroll 起按列宽往后吃。
    // （旧写法只从 col_offset 数到序列末尾，滚到最后一列时反而只画得出冻结列。）
    let pinned_cols = app.frozen_cols.min(visible_col_count);
    let col_scroll_probe = app
        .col_offset
        .max(pinned_cols)
        .min(visible_col_count.saturating_sub(1).max(pinned_cols));
    let mut used_width: u16 = (0..pinned_cols).map(&visible_width_at).sum();
    let mut scrolling_cols = 0usize;
    for seq in col_scroll_probe..visible_col_count {
        let width = visible_width_at(seq);
        if pinned_cols + scrolling_cols > 0 && used_width.saturating_add(width) > available_width {
            break;
        }
        used_width = used_width.saturating_add(width);
        scrolling_cols += 1;
    }
    let visible_cols = (pinned_cols + scrolling_cols).max(1);
    let visible_rows = area.height.saturating_sub(3).max(1) as usize;
    let frozen_rows = app.effective_frozen_rows_for(visible_rows);
    let frozen_cols = app.effective_frozen_cols_for(visible_cols);
    // 冻结行列钉在序列开头：存档的 topLeftCell 可能落在冻结区内（offset < frozen），
    // 直接用会把冻结区最后一列/行渲染两遍 —— 这里夹紧到 >= frozen。
    let col_scroll = app.col_offset.max(frozen_cols);
    let row_scroll = app.row_offset.max(frozen_rows);

    // 可视列序号 -> 数据列（含冻结列与滚动偏移）
    let data_col_for = |visual: usize| -> usize {
        let seq = if visual < frozen_cols {
            visual
        } else {
            col_scroll + visual - frozen_cols
        };
        app.data_col_at(seq).unwrap_or(seq)
    };

    let mut constraints = Vec::with_capacity(visible_cols + 1);
    constraints.push(Constraint::Length(ROW_HEADER_WIDTH));
    for index in 0..visible_cols {
        let actual_col = data_col_for(index);
        let width = widths.get(actual_col).copied().unwrap_or(MIN_COL_WIDTH);
        constraints.push(Constraint::Length(width));
    }

    // 行号列左边角：横向滚出过列时给个左箭头线索（表头会从冻结列直接跳到中间列，
    // 不提示就像「少列」）；这块格子只放 "#"，有富余宽度，不挤列标。
    let row_header_label = if col_scroll > frozen_cols { "#<-" } else { "#" };
    let mut header = vec![Cell::from(row_header_label)];
    for i in 0..visible_cols {
        let actual_col = data_col_for(i);
        let style = if app.spotlight_enabled && app.cursor.col == actual_col {
            Style::default()
                .fg(Color::Yellow)
                .add_modifier(Modifier::BOLD)
        } else {
            Style::default()
        };
        header.push(Cell::from(col_name(actual_col)).style(style));
    }

    let mut rows = Vec::with_capacity(visible_rows);
    for visual_row in 0..visible_rows {
        // 视图态变换（排序/筛选）后，视口按「可视行」映射；越界行渲染为空行，
        // 不能回落到原始数据行，否则筛选后会出现重复行。
        let (actual_row, in_view) = if visual_row < frozen_rows {
            (visual_row, true)
        } else {
            let visual = row_scroll + visual_row - frozen_rows;
            (app.data_row_at(visual), visual < app.visible_row_count())
        };
        if !in_view {
            let mut cells = vec![Cell::from(String::new())];
            for _ in 0..visible_cols {
                cells.push(Cell::from(String::new()));
            }
            rows.push(Row::new(cells));
            continue;
        }
        let row_header = Cell::from((actual_row + 1).to_string());
        let row_spotlight = app.spotlight_enabled && app.cursor.row == actual_row;
        let row_header = row_header.style(if row_spotlight {
            Style::default()
                .fg(Color::Yellow)
                .add_modifier(Modifier::BOLD)
        } else if actual_row < frozen_rows {
            Style::default()
                .fg(Color::Gray)
                .add_modifier(Modifier::BOLD)
        } else {
            Style::default()
        });
        let mut cells = vec![row_header];
        for col_idx in 0..visible_cols {
            let actual_col = data_col_for(col_idx);
            let raw = sheet
                .cells
                .get(actual_row)
                .and_then(|row| row.get(actual_col))
                .map(String::as_str)
                .unwrap_or("");
            // 显示文本：日期/百分比按 numFmt 呈现（只影响显示，数据不变）
            let text = app.display_text(actual_row, actual_col, raw);
            let width = widths.get(actual_col).copied().unwrap_or(MIN_COL_WIDTH);
            let clipped = clip_display(&text, width.saturating_sub(1) as usize);
            let is_cursor = app.cursor.row == actual_row && app.cursor.col == actual_col;
            let is_jump_overlay = app.jump_animation.is_some_and(|animation| {
                animation.to.row == actual_row && animation.to.col == actual_col
            });
            let is_trail = app
                .movement_trail
                .is_some_and(|trail| trail.cell.row == actual_row && trail.cell.col == actual_col);
            let style = cell_style_with_flags(
                app,
                actual_row,
                actual_col,
                frozen_rows,
                is_cursor,
                is_jump_overlay,
                is_trail,
            );
            // 已提交搜索的命中单元格加底色（光标高亮优先）
            let style = if !is_cursor && app.cell_highlighted(&text) {
                style.bg(SEARCH_HIT_BG)
            } else {
                style
            };
            // 公式单元格：斜体 + 青色前景，不改文本也不改宽度
            let style = if app.is_formula_cell(actual_row, actual_col) {
                style.fg(Color::LightCyan).add_modifier(Modifier::ITALIC)
            } else {
                style
            };
            cells.push(Cell::from(clipped).style(style));
        }
        rows.push(Row::new(cells));
    }

    let table = Table::new(rows, constraints)
        .header(Row::new(header).style(Style::default().add_modifier(Modifier::BOLD)))
        .block(Block::default().borders(Borders::ALL));
    frame.render_widget(table, area);

    let mut col_widths = [MIN_COL_WIDTH; 256];
    let mut col_ids = [0usize; 256];
    for visual in 0..visible_cols.min(256) {
        let data_col = data_col_for(visual);
        col_ids[visual] = data_col;
        col_widths[visual] = widths.get(data_col).copied().unwrap_or(MIN_COL_WIDTH);
    }
    // 未渲染到的列无需映射：col_at 只按可视序号查询已渲染的列
    GridGeometry {
        x: area.x,
        y: area.y,
        row_header_width: ROW_HEADER_WIDTH,
        col_width: visible_width_at(app.col_offset),
        col_widths,
        col_ids,
        row_height: 1,
        visible_rows,
        visible_cols,
        frozen_rows,
        row_offset: app.row_offset,
        col_offset: app.col_offset,
        frozen_cols,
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

pub fn cell_style(app: &App, actual_row: usize, actual_col: usize, frozen_rows: usize) -> Style {
    let is_cursor = app.cursor.row == actual_row && app.cursor.col == actual_col;
    let is_jump_overlay = app
        .jump_animation
        .is_some_and(|animation| animation.to.row == actual_row && animation.to.col == actual_col);
    let is_trail = app
        .movement_trail
        .is_some_and(|trail| trail.cell.row == actual_row && trail.cell.col == actual_col);
    cell_style_with_flags(
        app,
        actual_row,
        actual_col,
        frozen_rows,
        is_cursor,
        is_jump_overlay,
        is_trail,
    )
}

fn cell_style_with_flags(
    app: &App,
    actual_row: usize,
    actual_col: usize,
    frozen_rows: usize,
    is_cursor: bool,
    is_jump_overlay: bool,
    is_trail: bool,
) -> Style {
    let is_changed = app.changes.iter().find(|change| {
        change.sheet_index == app.sheet_index
            && change.address.row == actual_row
            && change.address.col == actual_col
    });
    if is_cursor {
        return if is_jump_overlay {
            Style::default()
                .fg(Color::Black)
                .bg(Color::LightGreen)
                .add_modifier(Modifier::BOLD)
        } else {
            Style::default().fg(Color::Black).bg(Color::Cyan)
        };
    }
    if is_trail {
        let trail_color = match app.movement_trail.map_or(0, |trail| trail.ticks_remaining) {
            3 => Color::Cyan,
            2 => Color::Blue,
            _ => Color::DarkGray,
        };
        return Style::default().fg(Color::Gray).bg(trail_color);
    }
    if let Some(change) = is_changed {
        let marker = if change.value.is_empty() {
            Color::LightGreen
        } else {
            Color::LightYellow
        };
        return Style::default().fg(Color::Black).bg(marker);
    }
    if app.spotlight_enabled && (app.cursor.row == actual_row || app.cursor.col == actual_col) {
        return Style::default().fg(Color::Gray).bg(Color::Rgb(28, 38, 56));
    }
    if actual_row < frozen_rows {
        return Style::default().fg(Color::Gray);
    }
    Style::default()
}

/// 渲染「现值」行（带唯一光标） with exactly one caret marker at `edit_caret`.
/// The caret (`▏`) is inserted before the character at the edit position, or at the end
/// if `edit_caret` is past the last character. Hidden when `caret_visible` is false (blink off).
fn render_current_edit_spans(
    segments: &[DiffSegment],
    edit_caret: usize,
    caret_visible: bool,
) -> Vec<Span<'_>> {
    let mut current_index = 0usize;
    let mut spans: Vec<Span> = Vec::new();
    for segment in segments {
        if segment.kind == DiffKind::Before {
            continue;
        }
        for character in segment.text.chars() {
            if current_index == edit_caret && caret_visible {
                spans.push(Span::styled("▏", Style::default().fg(Color::LightCyan)));
            }
            let color = if segment.kind == DiffKind::Current {
                Color::Green
            } else {
                Color::Gray
            };
            spans.push(Span::styled(
                character.to_string(),
                Style::default().fg(color),
            ));
            current_index += 1;
        }
    }
    // Post-loop: add caret only when at end of text (not already inserted during the loop)
    if current_index == edit_caret && caret_visible {
        spans.push(Span::styled("▏", Style::default().fg(Color::LightCyan)));
    }
    spans
}

fn draw_status(frame: &mut Frame<'_>, area: Rect, app: &App) {
    if app.mode == Mode::Insert {
        let mut lines = vec![Line::from(app.status.clone())];
        let diff = app
            .edit_comparison()
            .map(|(before, current)| diff_segments(before, current));
        if let Some(ref segments) = diff {
            let before_spans: Vec<Span> = std::iter::once(Span::styled(
                "原值：",
                Style::default()
                    .fg(Color::White)
                    .add_modifier(Modifier::BOLD),
            ))
            .chain(segments.iter().filter_map(|segment| match segment.kind {
                DiffKind::Current => None,
                _ => {
                    let style = if segment.kind == DiffKind::Before {
                        Style::default()
                            .fg(Color::Red)
                            .add_modifier(Modifier::CROSSED_OUT)
                    } else {
                        Style::default().fg(Color::Gray)
                    };
                    Some(Span::styled(segment.text.clone(), style))
                }
            }))
            .collect();
            lines.push(Line::from(before_spans));

            let mut current_spans: Vec<Span> = vec![Span::styled(
                "现值：",
                Style::default()
                    .fg(Color::White)
                    .add_modifier(Modifier::BOLD),
            )];
            current_spans.extend(render_current_edit_spans(
                segments,
                app.edit_caret,
                app.caret_visible,
            ));
            lines.push(Line::from(current_spans));
        }
        frame.render_widget(Paragraph::new(lines), area);
        return;
    }
    let edit = if app.mode == Mode::OpenPath {
        format!(" ｜ 路径：{}", app.open_path_buffer)
    } else if app.mode == Mode::Address {
        format!(" ｜ 地址：{}", app.address_buffer)
    } else if app.mode == Mode::OpenPicker {
        format!(" ｜ 关键词：{}", app.open_picker_query)
    } else if app.mode == Mode::Search {
        let caret = if app.caret_visible { "▏" } else { "" };
        format!(" ｜ 关键词：{}{}", app.search_buffer, caret)
    } else if app.mode == Mode::Filter {
        let caret = if app.caret_visible { "▏" } else { "" };
        format!(" ｜ 筛选：{}{}", app.filter_buffer, caret)
    } else if app.mode == Mode::Command {
        let caret = if app.caret_visible { "▏" } else { "" };
        format!(" | :{}{}", app.command_buffer, caret)
    } else {
        String::new()
    };
    // 当前单元格地址（列号 + 行号）：Excel 用户靠它确认「我在第几列」
    let address = format!(
        "{}{}",
        crate::app::column_label(app.cursor.col),
        app.cursor.row + 1
    );
    let mut spans = vec![
        Span::styled(
            format!("{address} "),
            Style::default()
                .fg(Color::White)
                .add_modifier(Modifier::BOLD),
        ),
        Span::styled(app.view_badge(), Style::default()),
    ];
    if let Some(note) = app.col_scroll_note() {
        // 横向滚动同样没有别的视觉线索：不提示就像「少列」
        spans.push(Span::styled(
            format!("{note} "),
            Style::default()
                .fg(Color::Yellow)
                .add_modifier(Modifier::BOLD),
        ));
    }
    if let Some(note) = app.hidden_cols_note() {
        // 列隐藏是「看不见的状态」：常驻黄色提示，否则用户会以为表少了列
        spans.push(Span::styled(
            format!("{note} "),
            Style::default()
                .fg(Color::Yellow)
                .add_modifier(Modifier::BOLD),
        ));
    }
    spans.push(Span::styled(app.status.clone(), Style::default()));
    spans.push(Span::styled(edit, Style::default()));
    frame.render_widget(Paragraph::new(Line::from(spans)), area);
}

fn draw_help(frame: &mut Frame<'_>, area: Rect, app: &App) {
    let mode_tip: String = match app.mode {
        Mode::Normal => {
            // 底部只放「状态 + 高频键」，完整键位在 `?` 面板（keymap.rs 单一真源）
            let hints = crate::keymap::hot_hints(6).join("  ·  ");
            format!("{hints}  ·  ? 全部快捷键")
        }
        Mode::Insert => String::from("←/→ 移光标 | Backspace/Delete 删字 | Enter 提交 | Esc 取消"),
        Mode::Search => String::from("输入关键词 | Enter 循环命中 | Tab 范围(本表/全部) | n/N 循环 | Esc 退出"),
        Mode::Filter => String::from("输入正则（不区分大小写）| Enter 应用 | Backspace 删除 | Esc 取消"),
        Mode::Command => String::from(
            "命令：:w 另存 :w! 覆盖 :wq :q | :sort [列] [asc|desc] | :filter <正则> | :clear | :freeze <n> | :goto A1 | :export | :filldown N | :hide/:show/:colmove | :sheets | :header | :check | :git <版本> | :help",
        ),
        Mode::Sheets => String::from("↑/↓ 或 j/k 选择 | Enter 切换 | Home/End 首尾 | Esc 取消"),
        Mode::Health => String::from("j/k 选择 | Enter 跳到该位置 | y 复制报告 | Esc 关闭"),
        Mode::Blame => String::from("j/k 选择 | Enter 打开这一版 | a 整行/单列 | Esc 关闭"),
        Mode::Help => String::from("Esc 或 ? 关闭帮助"),
        Mode::QuitConfirm => String::from("s 另存并退出 | S 覆盖并退出 | y 放弃 | n 取消"),
        Mode::OpenPath => String::from("输入路径 | Enter 打开 | Esc 取消"),
        Mode::Address => String::from("输入 A1 地址 | Enter 跳转 | Esc 取消"),
        Mode::OpenPicker => String::from("输入关键词过滤 | ↑/↓ 选择 | Enter 打开 | Esc 取消"),
        Mode::OpenConfirm => String::from("s 另存并打开 | y 放弃改动并打开 | n 取消"),
    };
    let help = Paragraph::new(mode_tip).style(Style::default().fg(Color::DarkGray));
    frame.render_widget(help, area);
}

/// 模态弹窗的背景遮罩：先把整屏擦干净再刷暗，然后才叠弹窗。
/// 否则表格会从弹窗四周「透出来」——用户反馈「退出确认框没遮挡后面的表格」。
/// 注意：单个 `Block` 只改样式不清字符，必须先用 `Clear` 把字符擦掉。
fn mask_backdrop(frame: &mut Frame<'_>, area: Rect) {
    frame.render_widget(Clear, area);
    frame.render_widget(
        Block::default().style(Style::default().bg(Color::Black)),
        area,
    );
}

fn draw_help_overlay(frame: &mut Frame<'_>, area: Rect) {
    mask_backdrop(frame, area);
    let popup = centered_rect(96, 96, area);
    let frame_block = Block::default()
        .borders(Borders::ALL)
        .title("快捷键与功能总览")
        .style(Style::default().fg(Color::White).bg(Color::Black));
    let inner_area = frame_block.inner(popup);
    frame.render_widget(frame_block, popup);

    let entries = crate::keymap::help_lines();
    let hint = Line::from(Span::styled(
        "? 或 Esc 关闭　·　键位真源：src/keymap.rs",
        Style::default().fg(Color::DarkGray),
    ));
    let single_width = inner_area.width as usize;
    let available = inner_area.height as usize;

    if entries.len() <= available {
        // 一屏放得下：单栏
        let mut lines = to_help_lines(&entries, single_width);
        lines.push(hint);
        render_help_column(frame, lines, inner_area);
        return;
    }

    // 放不下：分两栏。每栏的条目数就是可用行数（每条都被截断成一行，
    // 保证「一条一行」→ 分栏数可精确计算，不会因为换行把尾巴挤掉）。
    let columns = Layout::default()
        .direction(Direction::Horizontal)
        .constraints([Constraint::Percentage(50), Constraint::Percentage(50)])
        .split(inner_area);
    let column_width = columns[0].width.saturating_sub(1) as usize;

    let per_column = available.min(entries.len());
    let (left_entries, right_entries) = entries.split_at(per_column);
    let left = to_help_lines(left_entries, column_width);

    let right_shown = right_entries.len().min(available.saturating_sub(1));
    let mut right = to_help_lines(&right_entries[..right_shown], column_width);
    if right_shown < right_entries.len() {
        right.push(Line::from(Span::styled(
            format!(
                "…（还有 {} 项，拉高终端可看全）",
                right_entries.len() - right_shown
            ),
            Style::default().fg(Color::Yellow),
        )));
    } else {
        right.push(hint);
    }

    render_help_column(frame, left, columns[0]);
    render_help_column(frame, right, columns[1]);
}

/// 把 `keymap::help_lines()` 的条目转成带样式的行；每条按 `width` 截断成一行。
fn to_help_lines(entries: &[(bool, String)], width: usize) -> Vec<Line<'static>> {
    entries
        .iter()
        .map(|(is_title, text)| {
            if *is_title {
                Line::from(Span::styled(
                    fit_to_width(text, width),
                    Style::default()
                        .fg(Color::Cyan)
                        .add_modifier(Modifier::BOLD),
                ))
            } else {
                Line::from(fit_to_width(text, width))
            }
        })
        .collect()
}

/// 按显示宽度截断（CJK 算两格），超出加 `…`。
fn fit_to_width(text: &str, width: usize) -> String {
    if width == 0 {
        return String::new();
    }
    if UnicodeWidthStr::width(text) <= width {
        return text.to_string();
    }
    let mut used = 0usize;
    let mut out = String::new();
    for character in text.chars() {
        let character_width = UnicodeWidthStr::width(character.to_string().as_str());
        if used + character_width > width.saturating_sub(1) {
            break;
        }
        used += character_width;
        out.push(character);
    }
    out.push('…');
    out
}

fn render_help_column(frame: &mut Frame<'_>, lines: Vec<Line<'static>>, rect: Rect) {
    if rect.width == 0 || rect.height == 0 {
        return;
    }
    frame.render_widget(
        Paragraph::new(lines)
            .style(Style::default().fg(Color::White).bg(Color::Black))
            .wrap(Wrap { trim: false }),
        rect,
    );
}

fn draw_quit_overlay(frame: &mut Frame<'_>, area: Rect, app: &App) {
    mask_backdrop(frame, area);
    let popup = centered_rect(72, 40, area);
    let text = confirm_dialog_lines(Mode::QuitConfirm, app, "有未保存的改动");
    let block = Paragraph::new(text)
        .block(Block::default().borders(Borders::ALL).title("退出确认"))
        .style(Style::default().fg(Color::White).bg(Color::Black));
    frame.render_widget(block, popup);
}

/// 确认弹窗的正文：标题 + 选项列表（高亮 `▸`）+ 操作提示。
/// 选项来自 `app::confirm_options`，与键盘的 ↑↓/Enter 共用同一份表。
fn confirm_dialog_lines<'a>(mode: Mode, app: &App, title: &'a str) -> Vec<Line<'a>> {
    let mut lines = vec![Line::from(Span::styled(
        title,
        Style::default().add_modifier(Modifier::BOLD),
    ))];
    for (index, (_, label)) in crate::app::confirm_options(mode).iter().enumerate() {
        let selected = index == app.confirm_selected;
        let marker = if selected { "▸ " } else { "  " };
        let style = if selected {
            Style::default()
                .fg(Color::Black)
                .bg(Color::Cyan)
                .add_modifier(Modifier::BOLD)
        } else {
            Style::default()
        };
        lines.push(Line::from(Span::styled(format!("{marker}{label}"), style)));
    }
    lines.push(Line::from(Span::styled(
        "↑/↓ 或 j/k 选择 · Enter 确认 · Esc 取消（字母键同样可用）",
        Style::default().fg(Color::DarkGray),
    )));
    lines
}

fn draw_open_path_overlay(frame: &mut Frame<'_>, area: Rect, current_path: &str) {
    mask_backdrop(frame, area);
    let popup = centered_rect(76, 22, area);
    let text = vec![
        Line::from("输入工作簿路径"),
        Line::from(current_path.to_string()),
        Line::from("Enter 打开 | Esc 取消"),
    ];
    let block = Paragraph::new(text)
        .block(Block::default().borders(Borders::ALL).title("打开文件"))
        .style(Style::default().fg(Color::White).bg(Color::Black));
    frame.render_widget(block, popup);
}

fn draw_sheet_picker_overlay(frame: &mut Frame<'_>, area: Rect, app: &App) {
    let lines = app.sheet_list_lines();
    let window = lines
        .len()
        .min(area.height.saturating_sub(6) as usize)
        .max(1);
    let start = app
        .sheet_picker_selected
        .saturating_sub(window.saturating_sub(1));
    let mut text = Vec::with_capacity(window + 1);
    for (offset, line) in lines.iter().skip(start).take(window).enumerate() {
        let index = start + offset;
        let marker = if index == app.sheet_picker_selected {
            "▸ "
        } else {
            "  "
        };
        let style = if index == app.sheet_picker_selected {
            Style::default().fg(Color::Black).bg(Color::Cyan)
        } else if index == app.sheet_index {
            Style::default().fg(Color::Yellow)
        } else {
            Style::default().fg(Color::White)
        };
        text.push(Line::from(format!("{marker}{line}")).style(style));
    }
    text.push(Line::from("Enter: 切换 | Esc: 取消 | ↑/↓ 或 j/k 选择"));
    let popup = centered_rect(60, 60, area);
    let block = Paragraph::new(text)
        .block(Block::default().borders(Borders::ALL).title(format!(
            "工作表 {}/{}",
            app.sheet_picker_selected + 1,
            lines.len()
        )))
        .style(Style::default().fg(Color::White).bg(Color::Black));
    frame.render_widget(block, popup);
}

fn draw_address_overlay(frame: &mut Frame<'_>, area: Rect, address: &str) {
    mask_backdrop(frame, area);
    let popup = centered_rect(54, 18, area);
    let text = vec![
        Line::from("输入单元格地址（如 C5）"),
        Line::from(address.to_string()),
        Line::from("Enter 跳转 | Esc 取消"),
    ];
    let block = Paragraph::new(text)
        .block(Block::default().borders(Borders::ALL).title("跳转地址"))
        .style(Style::default().fg(Color::White).bg(Color::Black));
    frame.render_widget(block, popup);
}

fn draw_open_confirm_overlay(frame: &mut Frame<'_>, area: Rect, app: &App) {
    mask_backdrop(frame, area);
    let popup = centered_rect(72, 32, area);
    let text = confirm_dialog_lines(Mode::OpenConfirm, app, "有未保存的改动");
    let block = Paragraph::new(text)
        .block(Block::default().borders(Borders::ALL).title("打开确认"))
        .style(Style::default().fg(Color::White).bg(Color::Black));
    frame.render_widget(block, popup);
}

struct PickerOverlayGeometry {
    x: u16,
    y: u16,
    width: u16,
    height: u16,
    list_y: u16,
    visible_rows: usize,
    items_len: usize,
    window_start: usize,
    selected: usize,
}

fn draw_open_picker_overlay(frame: &mut Frame<'_>, area: Rect, app: &App) -> PickerOverlayGeometry {
    let popup = centered_rect(84, 72, area);
    let filtered = app.filtered_candidates();
    let items_len = filtered.len();
    let selected = if items_len == 0 {
        0
    } else {
        app.open_picker_selected.min(items_len - 1)
    };
    let visible_rows = popup.height.saturating_sub(5).max(1) as usize;
    let mut window_start = selected.saturating_sub(visible_rows / 2);
    if window_start + visible_rows > items_len {
        window_start = items_len.saturating_sub(visible_rows);
    }
    let window_end = (window_start + visible_rows).min(items_len);

    let mut lines = Vec::with_capacity(3 + visible_rows);
    lines.push(Line::from("查找工作簿"));
    lines.push(Line::from(format!("关键词：{}", app.open_picker_query)));
    lines.push(Line::from("Enter 打开 | Esc 取消 | 滚轮滚动"));
    if items_len == 0 {
        lines.push(Line::from("（没有匹配的 .xlsx 文件）"));
    } else {
        for (idx, item) in filtered[window_start..window_end].iter().enumerate() {
            let absolute_index = window_start + idx;
            let marker = if absolute_index == selected { ">" } else { " " };
            let rel = item.relative_path.to_string_lossy();
            let text = clip_display(&rel, popup.width.saturating_sub(4) as usize);
            lines.push(Line::from(format!("{marker} {text}")));
        }
    }

    let block = Paragraph::new(lines)
        .block(Block::default().borders(Borders::ALL).title("选择工作簿"))
        .style(Style::default().fg(Color::White).bg(Color::Black));
    frame.render_widget(block, popup);

    PickerOverlayGeometry {
        x: popup.x,
        y: popup.y,
        width: popup.width,
        height: popup.height,
        list_y: popup.y + 4,
        visible_rows,
        items_len,
        window_start,
        selected,
    }
}

fn centered_rect(percent_x: u16, percent_y: u16, area: Rect) -> Rect {
    let vertical = Layout::default()
        .direction(Direction::Vertical)
        .constraints([
            Constraint::Percentage((100 - percent_y) / 2),
            Constraint::Percentage(percent_y),
            Constraint::Percentage((100 - percent_y) / 2),
        ])
        .split(area);
    Layout::default()
        .direction(Direction::Horizontal)
        .constraints([
            Constraint::Percentage((100 - percent_x) / 2),
            Constraint::Percentage(percent_x),
            Constraint::Percentage((100 - percent_x) / 2),
        ])
        .split(vertical[1])[1]
}

fn clip_display(value: &str, max_width: usize) -> String {
    if UnicodeWidthStr::width(value) <= max_width {
        return value.to_string();
    }
    let mut out = String::new();
    let mut width = 0usize;
    for ch in value.chars() {
        let w = unicode_width::UnicodeWidthChar::width(ch).unwrap_or(0);
        if width + w + 1 > max_width {
            break;
        }
        out.push(ch);
        width += w;
    }
    out.push('…');
    out
}

/// 生效列宽：内容自适应 + 手动覆盖（T2.6）。
pub fn effective_widths(app: &App) -> Vec<u16> {
    let sheet = &app.workbook.sheets[app.sheet_index];
    let mut widths = column_widths(sheet);
    // 显示覆盖（日期/百分比）可能比原始值宽，列宽按显示文本重算
    if app.display_override_count() > 0 {
        widths = column_widths_with_display(app);
    }
    for ((sheet_index, col), width) in &app.col_width_overrides {
        if *sheet_index != app.sheet_index {
            continue;
        }
        if let Some(slot) = widths.get_mut(*col) {
            *slot = *width;
        }
    }
    widths
}

/// 与 `column_widths` 相同，但单元格内容按 numFmt 显示文本计算宽度。
pub fn column_widths_with_display(app: &App) -> Vec<u16> {
    let sheet = &app.workbook.sheets[app.sheet_index];
    (0..sheet.cols.max(1))
        .map(|col| {
            let header_width = UnicodeWidthStr::width(col_name(col).as_str());
            let content_width = sheet
                .cells
                .iter()
                .enumerate()
                .filter_map(|(row, line)| line.get(col).map(|raw| (row, raw)))
                .map(|(row, raw)| UnicodeWidthStr::width(app.display_text(row, col, raw).as_str()))
                .max()
                .unwrap_or(0);
            header_width
                .max(content_width)
                .saturating_add(1)
                .clamp(MIN_COL_WIDTH as usize, MAX_COL_WIDTH as usize) as u16
        })
        .collect()
}

pub fn column_widths(sheet: &crate::model::SheetModel) -> Vec<u16> {
    (0..sheet.cols.max(1))
        .map(|col| {
            let header_width = UnicodeWidthStr::width(col_name(col).as_str());
            let content_width = sheet
                .cells
                .iter()
                .filter_map(|row| row.get(col))
                .map(|value| UnicodeWidthStr::width(value.as_str()))
                .max()
                .unwrap_or(0);
            header_width
                .max(content_width)
                .saturating_add(1)
                .clamp(MIN_COL_WIDTH as usize, MAX_COL_WIDTH as usize) as u16
        })
        .collect()
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum DiffKind {
    Before,
    Current,
    Unchanged,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct DiffSegment {
    pub kind: DiffKind,
    pub text: String,
}

pub fn diff_segments(before: &str, current: &str) -> Vec<DiffSegment> {
    let before_chars = before.chars().collect::<Vec<_>>();
    let current_chars = current.chars().collect::<Vec<_>>();
    let prefix = before_chars
        .iter()
        .zip(&current_chars)
        .take_while(|(left, right)| left == right)
        .count();
    let suffix = before_chars[prefix..]
        .iter()
        .rev()
        .zip(current_chars[prefix..].iter().rev())
        .take_while(|(left, right)| left == right)
        .count();
    let before_end = before_chars.len().saturating_sub(suffix);
    let current_end = current_chars.len().saturating_sub(suffix);
    let mut segments = Vec::new();
    push_diff_segment(&mut segments, DiffKind::Unchanged, &before_chars[..prefix]);
    push_diff_segment(
        &mut segments,
        DiffKind::Before,
        &before_chars[prefix..before_end],
    );
    push_diff_segment(
        &mut segments,
        DiffKind::Current,
        &current_chars[prefix..current_end],
    );
    push_diff_segment(
        &mut segments,
        DiffKind::Unchanged,
        &before_chars[before_end..],
    );
    segments
}

fn push_diff_segment(segments: &mut Vec<DiffSegment>, kind: DiffKind, chars: &[char]) {
    if chars.is_empty() {
        return;
    }
    segments.push(DiffSegment {
        kind,
        text: chars.iter().collect(),
    });
}

fn col_name(mut index: usize) -> String {
    let mut out = String::new();
    loop {
        let rem = index % 26;
        out.insert(0, (b'A' + rem as u8) as char);
        if index < 26 {
            break;
        }
        index = (index / 26) - 1;
    }
    out
}

/// Calculate the terminal screen position (col, row) for the Insert-mode caret,
/// or None if the cursor is not in the visible viewport.
///
/// The returned coordinates are 0-based terminal columns/rows suitable for
/// crossterm `cursor::MoveTo`.
pub fn caret_screen_position(geometry: &GridGeometry, app: &App) -> Option<(u16, u16)> {
    if app.mode != Mode::Insert {
        return None;
    }

    // Visual row of the cursor cell
    let visual_row = if app.cursor.row < geometry.frozen_rows {
        app.cursor.row
    } else {
        let vr = app
            .cursor
            .row
            .wrapping_sub(geometry.row_offset)
            .wrapping_add(geometry.frozen_rows);
        if vr >= geometry.visible_rows {
            return None;
        }
        vr
    };

    // Visual column of the cursor cell
    let visual_col = if app.cursor.col < geometry.frozen_cols {
        app.cursor.col
    } else {
        let vc = app
            .cursor
            .col
            .wrapping_sub(geometry.col_offset)
            .wrapping_add(geometry.frozen_cols);
        if vc >= geometry.visible_cols {
            return None;
        }
        vc
    };

    let vi = visual_col.min(255);

    // Screen Y: grid top + 1 (top border) + 1 (column header row) + visual row
    let screen_y = geometry.y + 1 + 1 + visual_row as u16;

    // Screen X: grid left + 1 (left border) + row header + sum of column widths before visual column
    let mut screen_x = geometry.x + 1 + geometry.row_header_width;
    for i in 0..vi {
        screen_x = screen_x.saturating_add(geometry.col_widths[i]);
    }

    // Add Unicode display width of text before the caret position
    let text_before: String = app.edit_buffer.chars().take(app.edit_caret).collect();
    let text_before_width = UnicodeWidthStr::width(text_before.as_str());
    let col_width = geometry.col_widths[vi] as usize;
    let caret_offset = text_before_width.min(col_width.saturating_sub(1));
    screen_x = screen_x.saturating_add(caret_offset as u16);

    // Clamp to the right edge of the cell
    let cell_right = geometry
        .x
        .saturating_add(1)
        .saturating_add(geometry.row_header_width)
        .saturating_add(geometry.col_widths[..=vi].iter().sum::<u16>())
        .saturating_sub(1);
    screen_x = screen_x.min(cell_right);

    Some((screen_x, screen_y))
}

#[cfg(test)]
mod tests {
    use super::caret_screen_position;
    use super::column_widths;
    use super::render_current_edit_spans;
    use super::DiffKind;
    use super::DiffSegment;
    use super::GridGeometry;
    use crate::app::{App, Mode};
    use crate::model::{CellAddress, SheetModel, WorkbookModel};

    fn test_app() -> App {
        App::new(WorkbookModel {
            sheets: vec![SheetModel {
                name: "Sheet1".into(),
                rows: 50,
                cols: 10,
                cells: vec![vec![String::new(); 10]; 50],
                active_cell: None,
                top_left_cell: None,
            }],
            active_sheet_index: 0,
        })
        .expect("test app")
    }

    fn test_geometry() -> GridGeometry {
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

    #[test]
    fn column_widths_use_unicode_display_width_and_cap_at_24() {
        let sheet = SheetModel {
            name: String::from("Sheet1"),
            rows: 2,
            cols: 3,
            cells: vec![
                vec![String::from("A"), String::from("中文"), "x".repeat(40)],
                vec![String::new(), String::new(), String::new()],
            ],
            active_cell: None,
            top_left_cell: None,
        };
        let widths = column_widths(&sheet);
        assert_eq!(widths[0], 4);
        assert_eq!(widths[1], 5);
        assert_eq!(widths[2], 24);
    }

    #[test]
    fn caret_screen_returns_none_in_normal_mode() {
        let mut app = test_app();
        app.mode = Mode::Normal;
        let geometry = test_geometry();
        assert_eq!(caret_screen_position(&geometry, &app), None);
    }

    #[test]
    fn caret_screen_frozen_zone_row_0_col_0() {
        let mut app = test_app();
        app.mode = Mode::Insert;
        app.cursor = CellAddress { row: 0, col: 0 };
        app.edit_buffer = String::from("hello");
        app.edit_caret = 0;
        let geometry = test_geometry();
        let (x, y) = caret_screen_position(&geometry, &app).expect("position");
        // grid.x + 1 (border) + row_header_width (6) + col_widths[0] offset (0) + caret_offset (0)
        assert_eq!(x, 1 + 6);
        // grid.y + 1 (border) + 1 (header) + visual_row (0)
        assert_eq!(y, 1 + 1);
    }

    #[test]
    fn caret_screen_frozen_zone_caret_after_text() {
        let mut app = test_app();
        app.mode = Mode::Insert;
        app.cursor = CellAddress { row: 1, col: 0 };
        app.edit_buffer = String::from("ab");
        app.edit_caret = 2;
        let geometry = test_geometry();
        let (x, y) = caret_screen_position(&geometry, &app).expect("position");
        // offset by 2 for "ab" display width
        assert_eq!(x, 1 + 6 + 2);
        assert_eq!(y, 1 + 1 + 1);
    }

    #[test]
    fn caret_screen_data_zone_maps_through_row_offset() {
        let mut app = test_app();
        app.mode = Mode::Insert;
        app.cursor = CellAddress { row: 6, col: 0 };
        app.edit_buffer = String::from("xyz");
        app.edit_caret = 1;
        let geometry = GridGeometry {
            row_offset: 4,
            ..test_geometry()
        };
        // visual_row = 6 - 4 + 4 = 6
        let (x, y) = caret_screen_position(&geometry, &app).expect("position");
        assert_eq!(x, 1 + 6 + 1);
        assert_eq!(y, 1 + 1 + 6);
    }

    #[test]
    fn caret_screen_data_zone_col_offset_shifts_x() {
        let mut app = test_app();
        app.mode = Mode::Insert;
        app.cursor = CellAddress { row: 4, col: 5 };
        app.edit_buffer = String::from("hi");
        app.edit_caret = 2;
        let geometry = GridGeometry {
            col_offset: 3,
            ..test_geometry()
        };
        // visual_col = 5 - 3 + 2 = 4 (frozen_cols=2)
        // visual_row = 4 - 0 + 4 = 8 (frozen_rows=4, row_offset=0)
        // x = 1 + 6 + sum(col_widths[0..4]) + 2
        let expected_x = 1 + 6 + 10 * 4 + 2;
        let (x, y) = caret_screen_position(&geometry, &app).expect("position");
        assert_eq!(x, expected_x);
        assert_eq!(y, 1 + 1 + 8);
    }

    #[test]
    fn caret_screen_returns_none_when_cursor_not_visible() {
        let mut app = test_app();
        app.mode = Mode::Insert;
        app.cursor = CellAddress { row: 99, col: 0 };
        let geometry = test_geometry();
        assert_eq!(caret_screen_position(&geometry, &app), None);
    }

    #[test]
    fn caret_screen_caret_offset_clamped_to_cell_width() {
        let mut app = test_app();
        app.mode = Mode::Insert;
        app.cursor = CellAddress { row: 0, col: 0 };
        // 50 chars of text, but col_width is 10 → caret_offset should be clamped to 9
        app.edit_buffer = "x".repeat(50);
        app.edit_caret = 40;
        let geometry = test_geometry();
        let (x, _) = caret_screen_position(&geometry, &app).expect("position");
        // cell right edge: 1 + 6 + 10 = 17, minus 1 = 16
        // x should be clamped to 16
        assert_eq!(x, 16, "caret offset should be clamped to cell right edge");
    }

    #[test]
    fn caret_screen_unicode_text_width() {
        let mut app = test_app();
        app.mode = Mode::Insert;
        app.cursor = CellAddress { row: 0, col: 0 };
        // Each CJK char is width 2 → "中文" = 4
        app.edit_buffer = String::from("中文");
        app.edit_caret = 2; // after both chars
        let geometry = test_geometry();
        let (x, _) = caret_screen_position(&geometry, &app).expect("position");
        // x = 1 + 6 + 0 + 4 (unicode width of "中文")
        assert_eq!(x, 11);
    }

    #[test]
    fn render_current_edit_spans_exactly_one_caret_in_middle() {
        let segments = vec![DiffSegment {
            kind: DiffKind::Unchanged,
            text: "abc".into(),
        }];
        let spans = render_current_edit_spans(&segments, 1, true);
        let caret_count = spans.iter().filter(|s| s.content.as_ref() == "▏").count();
        assert_eq!(caret_count, 1, "caret at position 1 should appear once");
    }

    #[test]
    fn render_current_edit_spans_exactly_one_caret_at_start() {
        let segments = vec![DiffSegment {
            kind: DiffKind::Unchanged,
            text: "abc".into(),
        }];
        let spans = render_current_edit_spans(&segments, 0, true);
        let caret_count = spans.iter().filter(|s| s.content.as_ref() == "▏").count();
        assert_eq!(caret_count, 1, "caret at position 0 should appear once");
    }

    #[test]
    fn render_current_edit_spans_exactly_one_caret_at_end() {
        let segments = vec![DiffSegment {
            kind: DiffKind::Unchanged,
            text: "abc".into(),
        }];
        let spans = render_current_edit_spans(&segments, 3, true);
        let caret_count = spans.iter().filter(|s| s.content.as_ref() == "▏").count();
        assert_eq!(caret_count, 1, "caret at end should appear once");
    }

    #[test]
    fn render_current_edit_spans_no_caret_when_blink_off() {
        let segments = vec![DiffSegment {
            kind: DiffKind::Unchanged,
            text: "abc".into(),
        }];
        let spans = render_current_edit_spans(&segments, 1, false);
        let caret_count = spans.iter().filter(|s| s.content.as_ref() == "▏").count();
        assert_eq!(caret_count, 0, "no caret when blink off");
    }

    #[test]
    fn render_current_edit_spans_caret_in_empty_text() {
        let segments = vec![DiffSegment {
            kind: DiffKind::Unchanged,
            text: String::new(),
        }];
        let spans = render_current_edit_spans(&segments, 0, true);
        let caret_count = spans.iter().filter(|s| s.content.as_ref() == "▏").count();
        assert_eq!(caret_count, 1, "caret in empty text at position 0");
    }

    #[test]
    fn render_current_edit_spans_with_before_segments_skipped() {
        let segments = vec![
            DiffSegment {
                kind: DiffKind::Before,
                text: "old".into(),
            },
            DiffSegment {
                kind: DiffKind::Current,
                text: "new".into(),
            },
        ];
        let spans = render_current_edit_spans(&segments, 2, true);
        let caret_count = spans.iter().filter(|s| s.content.as_ref() == "▏").count();
        assert_eq!(
            caret_count, 1,
            "caret at position 2 ignoring Before segments"
        );
    }
}
