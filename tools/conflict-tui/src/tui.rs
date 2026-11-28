//! ratatui 全屏 TUI：整表集中显示所有未选格，↑↓←→ 光标，o/t 选格，O/T 整行，Enter 确认，q 放弃。

use crate::model::{
    CellConflictDto, ConflictChoice, FileDiffDto, RowDiffType, SelectionDto, SelectionResultDto,
    SheetChangeKind, SheetDecision, SheetSelectionDto,
};
use crossterm::{
    event::{
        self, DisableMouseCapture, EnableMouseCapture, Event, KeyCode, KeyEventKind, MouseButton,
        MouseEventKind,
    },
    execute,
    terminal::{disable_raw_mode, enable_raw_mode, EnterAlternateScreen, LeaveAlternateScreen},
};
use ratatui::{
    backend::CrosstermBackend,
    layout::{Constraint, Direction, Layout},
    style::{Color, Modifier, Style},
    text::{Line, Span},
    widgets::{Block, Borders, Cell, Paragraph, Row, Table, TableState},
    Terminal,
};
use similar::{ChangeTag, TextDiff};
use std::io;

/// 字符级 diff 段：(文本, kind) kind 0=相同 1=仅我方 2=仅对方。
fn char_diff(a: &str, b: &str) -> Vec<(String, u8)> {
    let diff = TextDiff::from_chars(a, b);
    let mut segs: Vec<(String, u8)> = Vec::new();
    for change in diff.iter_all_changes() {
        let kind = match change.tag() {
            ChangeTag::Equal => 0u8,
            ChangeTag::Delete => 1u8,
            ChangeTag::Insert => 2u8,
        };
        match segs.last_mut() {
            Some((text, k)) if *k == kind => text.push_str(change.value()),
            _ => segs.push((change.value().to_string(), kind)),
        }
    }
    segs
}

/// 围绕第一处差异截断并高亮：本方视角只显示自己独有的段，diff 段着色（我方红底/对方绿底）。
fn diff_snippet_spans(segs: &[(String, u8)], ours_view: bool, max: usize) -> Vec<Span<'static>> {
    let base_color = if ours_view {
        Color::Blue
    } else {
        Color::Yellow
    };
    let diff_style = if ours_view {
        Style::default().fg(Color::White).bg(Color::Red)
    } else {
        Style::default().fg(Color::Black).bg(Color::Green)
    };

    let first_diff = segs.iter().position(|(_, k)| *k != 0);
    let Some(first_diff) = first_diff else {
        let full: String = segs.iter().map(|(t, _)| t.as_str()).collect();
        return vec![Span::styled(
            truncate(&full, max),
            Style::default().fg(base_color),
        )];
    };

    let pre: String = segs[..first_diff].iter().map(|(t, _)| t.as_str()).collect();
    let mut end_diff = first_diff;
    while end_diff < segs.len() && segs[end_diff].1 != 0 {
        end_diff += 1;
    }
    let want_kind = if ours_view { 1u8 } else { 2u8 };
    let diff_str: String = segs[first_diff..end_diff]
        .iter()
        .filter(|(_, k)| *k == want_kind)
        .map(|(t, _)| t.as_str())
        .collect();
    let post: String = segs[end_diff..]
        .iter()
        .take_while(|(_, k)| *k == 0)
        .map(|(t, _)| t.as_str())
        .collect();

    let ctx = (max / 3).max(4);
    let pre_show = if pre.chars().count() > ctx {
        format!("…{}", tail_chars(&pre, ctx))
    } else {
        pre
    };
    let post_show = if post.chars().count() > ctx {
        format!("{}…", &post.chars().take(ctx).collect::<String>())
    } else {
        post
    };

    let mut spans = vec![Span::styled(pre_show, Style::default().fg(base_color))];
    if !diff_str.is_empty() {
        spans.push(Span::styled(truncate(&diff_str, max / 2), diff_style));
    }
    spans.push(Span::styled(post_show, Style::default().fg(base_color)));
    spans
}

/// 详情面板用：完整（不截断）diff 行，本方独有段着色，对方独有段不显示（各自到边界，对齐 common 段）。
fn diff_line_full(segs: &[(String, u8)], ours_view: bool) -> Vec<Span<'static>> {
    let base_color = if ours_view {
        Color::Blue
    } else {
        Color::Yellow
    };
    let diff_style = if ours_view {
        Style::default().fg(Color::White).bg(Color::Red)
    } else {
        Style::default().fg(Color::Black).bg(Color::Green)
    };
    let want_kind = if ours_view { 1u8 } else { 2u8 };
    segs.iter()
        .filter(|(_, k)| *k == 0 || *k == want_kind)
        .map(|(t, k)| {
            let style = if *k == 0 {
                Style::default().fg(base_color)
            } else {
                diff_style
            };
            Span::styled(t.clone(), style)
        })
        .collect()
}

fn tail_chars(s: &str, n: usize) -> String {
    let chars: Vec<char> = s.chars().collect();
    let start = chars.len().saturating_sub(n);
    chars[start..].iter().collect()
}

/// 拍平所有未选格成一维列表（行=冲突格，列=我方/对方值）。
struct ConflictEntry {
    sheet_name: String,
    row_key: String,
    col_name: Option<String>, // None = 整行（OnlyOurs/OnlyTheirs）
    ours_display: String,
    theirs_display: String,
    remark: String,
    diff_segs: Vec<(String, u8)>,
    cell: CellConflictDto, // 借用原数据，选择时改这里
}

fn can_confirm_cells(cells: &[bool]) -> bool {
    cells.iter().all(|selected| *selected)
}

fn parse_sheet_choice(input: &str, kind: SheetChangeKind) -> Option<SheetDecision> {
    match input.trim() {
        "o" if !matches!(
            kind,
            SheetChangeKind::RemovedByOurs | SheetChangeKind::AddedByTheirs
        ) =>
        {
            Some(SheetDecision::KeepOurs)
        }
        "t" if !matches!(
            kind,
            SheetChangeKind::RemovedByTheirs | SheetChangeKind::AddedByOurs
        ) =>
        {
            Some(SheetDecision::KeepTheirs)
        }
        "d" => Some(SheetDecision::Delete),
        _ => None,
    }
}

fn resolve_sheet_changes(diff: &FileDiffDto) -> io::Result<Option<Vec<SheetSelectionDto>>> {
    resolve_sheet_changes_from(diff, &mut io::stdin().lock())
}

fn resolve_sheet_changes_from<R: io::BufRead>(
    diff: &FileDiffDto,
    input: &mut R,
) -> io::Result<Option<Vec<SheetSelectionDto>>> {
    let mut selections = Vec::new();
    for sheet in &diff.sheet_changes {
        if sheet.decision != SheetDecision::Unresolved {
            continue;
        }
        loop {
            println!(
                "\n⚠ Sheet「{}」：{}。未确认不得写回。",
                sheet.sheet_name, sheet.reason
            );
            println!("o=保留我的整表  t=保留他的整表  d=删除整表  q=放弃（不可用选项不会生效）");
            let mut line = String::new();
            if input.read_line(&mut line)? == 0 || line.trim() == "q" {
                return Ok(None);
            }
            if let Some(decision) = parse_sheet_choice(&line, sheet.kind) {
                selections.push(SheetSelectionDto {
                    sheet_name: sheet.sheet_name.clone(),
                    decision,
                });
                break;
            }
            println!("无效选择：这一侧没有该 Sheet，请明确选择可用版本。");
        }
    }
    Ok(Some(selections))
}

pub fn run_interactive(diff: &FileDiffDto) -> io::Result<Option<SelectionResultDto>> {
    let Some(sheet_selections) = resolve_sheet_changes(diff)? else {
        return Ok(None);
    };
    if flatten_unresolved(diff).is_empty() {
        return Ok(Some(SelectionResultDto {
            confirmed: true,
            selections: vec![],
            sheet_selections,
        }));
    }
    enable_raw_mode()?;
    let mut stdout = io::stdout();
    execute!(stdout, EnterAlternateScreen, EnableMouseCapture)?;
    let backend = CrosstermBackend::new(stdout);
    let mut terminal = Terminal::new(backend)?;

    let result = run_core(&mut terminal, diff);

    disable_raw_mode()?;
    execute!(
        terminal.backend_mut(),
        DisableMouseCapture,
        LeaveAlternateScreen
    )?;
    terminal.show_cursor()?;
    Ok(result?.map(|mut selected| {
        selected.sheet_selections = sheet_selections;
        selected
    }))
}

fn run_core(
    terminal: &mut Terminal<CrosstermBackend<io::Stdout>>,
    diff: &FileDiffDto,
) -> io::Result<Option<SelectionResultDto>> {
    // 拍平所有未自动判定的冲突格
    let mut entries = flatten_unresolved(diff);
    if entries.is_empty() {
        return Ok(Some(SelectionResultDto {
            confirmed: true,
            selections: vec![],
            sheet_selections: vec![],
        }));
    }

    let mut cursor_row = 0usize;
    let mut cursor_col = 0usize; // 0=我方值列, 1=对方值列
    let mut quit = false;
    let mut confirmed = false;
    let mut table_area = ratatui::layout::Rect::default(); // 记录整表渲染区域，鼠标点击换算行/列列用
    let ours_label = diff
        .ours_label
        .clone()
        .unwrap_or_else(|| "(未知)".to_string());
    let theirs_label = diff
        .theirs_label
        .clone()
        .unwrap_or_else(|| "(未知)".to_string());
    // 除我方/对方两个百分比列外，其余固定列 + 6 条分隔线 + 2 边框的宽度总和，算动态截断长度要减掉这些
    const FIXED_COLS_WIDTH: u16 = 3 + 10 + 22 + 12 + 14 + 6 + 2;

    while !quit && !confirmed {
        terminal.draw(|f| {
            let size = f.size();
            let mut state = TableState::default();
            state.select(Some(cursor_row));

            // 我方/对方列实际渲染宽度是 Percentage(30)，截断长度必须按这个算，不能瞎猜常量——
            // 窄了会把长 value 砍得看不出原意，宽了会把短 value 也硬套一个夸张的截断长度
            let val_max = ((size.width.saturating_sub(FIXED_COLS_WIDTH) as usize) * 30 / 100).max(15);

            let sep = |_i: usize| Cell::from("│").style(Style::default().fg(Color::DarkGray));

            let rows: Vec<Row> = entries
                .iter()
                .enumerate()
                .map(|(i, e)| {
                    let is_cursor = i == cursor_row;
                    let choice_str = if !e.cell.is_explicit {
                        "⚠待选"
                    } else if e.cell.choice == ConflictChoice::Ours {
                        "我方"
                    } else {
                        "对方"
                    };
                    // 底色只用来标字符级 diff，选中状态别再抢那个颜色——用纯文字 + 有色对勾区分选了哪边
                    let mut ours_spans = if e.cell.is_explicit && e.cell.choice == ConflictChoice::Ours {
                        vec![
                            Span::styled(truncate(&e.ours_display, val_max), Style::default().fg(Color::Blue)),
                            Span::styled(" ✓", Style::default().fg(Color::Blue).add_modifier(Modifier::BOLD)),
                        ]
                    } else {
                        diff_snippet_spans(&e.diff_segs, true, val_max)
                    };
                    let mut theirs_spans = if e.cell.is_explicit && e.cell.choice == ConflictChoice::Theirs {
                        vec![
                            Span::styled(truncate(&e.theirs_display, val_max), Style::default().fg(Color::Yellow)),
                            Span::styled(" ✓", Style::default().fg(Color::Yellow).add_modifier(Modifier::BOLD)),
                        ]
                    } else {
                        diff_snippet_spans(&e.diff_segs, false, val_max)
                    };
                    // 列光标：跟行光标同款三角箭头，纯靠背景色反差看不清——箭头形状比颜色更抢眼。
                    // 固定占位（永远插一个字符，箭头或空格）而不是有条件插入，否则选中/未选中时内容会被推来推去。
                    let col_cursor_style = Style::default().fg(Color::Green).add_modifier(Modifier::BOLD);
                    ours_spans.insert(0, Span::styled(if is_cursor && cursor_col == 0 { "▶" } else { " " }, col_cursor_style));
                    theirs_spans.insert(0, Span::styled(if is_cursor && cursor_col == 1 { "▶" } else { " " }, col_cursor_style));
                    let ours_cell = Cell::from(Line::from(ours_spans));
                    let theirs_cell = Cell::from(Line::from(theirs_spans));
                    let remark_short = truncate(&e.remark, 22);
                    let idx_style = if is_cursor {
                        Style::default().fg(Color::Green).add_modifier(Modifier::BOLD)
                    } else {
                        Style::default()
                    };
                    Row::new(vec![
                        Cell::from(format!("{}", i + 1)).style(idx_style),
                        sep(i),
                        Cell::from(e.row_key.clone()),
                        sep(i),
                        Cell::from(remark_short),
                        sep(i),
                        Cell::from(e.col_name.clone().unwrap_or_else(|| "(整行)".to_string())),
                        sep(i),
                        ours_cell,
                        sep(i),
                        theirs_cell,
                        sep(i),
                        Cell::from(choice_str),
                    ])
                })
                .collect();

            let table = Table::new(
                rows,
                [
                    Constraint::Length(3),
                    Constraint::Length(1),
                    Constraint::Length(10),
                    Constraint::Length(1),
                    Constraint::Length(22),
                    Constraint::Length(1),
                    Constraint::Length(12),
                    Constraint::Length(1),
                    Constraint::Percentage(30),
                    Constraint::Length(1),
                    Constraint::Percentage(30),
                    Constraint::Length(1),
                    Constraint::Length(14),
                ],
            )
            .column_spacing(0)
            .block(
                Block::default()
                    .borders(Borders::ALL)
                    .title(format!(" {}/{} 个冲突格待选 ", entries.iter().filter(|e| !e.cell.is_explicit).count(), entries.len()))
                    .border_style(Style::default().fg(Color::Gray)),
            )
            .highlight_style(Style::default().add_modifier(Modifier::BOLD))
            .highlight_symbol("▶");

            // 参考 WPF 版 ExcelConflictWindow 的动态行高思路：详情面板只在真被截断时才展开占地方，
            // 没截断（表里已经显示得下完整值）就收起来，把空间还给表格——不是无脑常驻一块
            let cur = &entries[cursor_row];
            let truncated = cur.ours_display.chars().count() > val_max
                || cur.theirs_display.chars().count() > val_max;
            let detail_height = if truncated { 4 } else { 0 };

            let areas = Layout::default()
                .direction(Direction::Vertical)
                .constraints([
                    Constraint::Min(3),
                    Constraint::Length(detail_height),
                    Constraint::Length(1),
                    Constraint::Length(1),
                ])
                .split(size);
            table_area = areas[0]; // 鼠标点击换算行/列要用表格实际区域，不是整帧 size
            f.render_stateful_widget(table, areas[0], &mut state);

            if truncated {
            let mut ours_line = vec![Span::styled(
                "我方 ",
                Style::default().fg(Color::Blue).add_modifier(Modifier::BOLD),
            )];
            ours_line.extend(diff_line_full(&cur.diff_segs, true));
            let mut theirs_line = vec![Span::styled(
                "对方 ",
                Style::default().fg(Color::Yellow).add_modifier(Modifier::BOLD),
            )];
            theirs_line.extend(diff_line_full(&cur.diff_segs, false));
            let detail = Paragraph::new(vec![
                Line::from(vec![
                    Span::styled("当前 ", Style::default().add_modifier(Modifier::BOLD)),
                    Span::styled(cur.col_name.clone().unwrap_or_else(|| "(整行)".to_string()), Style::default().fg(Color::Green)),
                    Span::raw(format!("  {}", cur.remark)),
                ]),
                Line::from(ours_line),
                Line::from(theirs_line),
            ])
            .block(Block::default().borders(Borders::TOP).border_style(Style::default().fg(Color::DarkGray)));
            f.render_widget(detail, areas[1]);
            }

            let legend = Paragraph::new(Line::from(vec![
                Span::styled("我方(OURS)", Style::default().fg(Color::Blue)),
                Span::raw(format!(" = {}    ", ours_label)),
                Span::styled("对方(THEIRS)", Style::default().fg(Color::Yellow)),
                Span::raw(format!(" = {}", theirs_label)),
            ]));
            f.render_widget(legend, areas[2]);

            let footer = Paragraph::new("↑↓←→移动光标  s选当前列版本  O全选我方  T全选对方  鼠标点左/右半屏=选我方/对方  全部已选后Enter确认  q放弃")
                .style(Style::default().fg(Color::DarkGray));
            f.render_widget(footer, areas[3]);
        })?;

        match event::read()? {
            Event::Mouse(m) if m.kind == MouseEventKind::Down(MouseButton::Left) => {
                // 表格无表头，顶部边框占 1 行，数据行从 table_area.y+1 开始；点左半屏=我方，右半屏=对方
                let row_idx = m.row.saturating_sub(table_area.y + 1) as usize;
                if row_idx < entries.len() {
                    cursor_row = row_idx;
                    cursor_col = if m.column < table_area.x + table_area.width / 2 {
                        0
                    } else {
                        1
                    };
                    entries[cursor_row].cell.choice = if cursor_col == 0 {
                        ConflictChoice::Ours
                    } else {
                        ConflictChoice::Theirs
                    };
                    entries[cursor_row].cell.is_explicit = true;
                }
            }
            Event::Key(key) => {
                if key.kind != KeyEventKind::Press {
                    continue;
                }
                match key.code {
                    KeyCode::Up => cursor_row = (cursor_row + entries.len() - 1) % entries.len(),
                    KeyCode::Down => cursor_row = (cursor_row + 1) % entries.len(),
                    KeyCode::Left => cursor_col = (cursor_col + 1) % 2,
                    KeyCode::Right => cursor_col = (cursor_col + 1) % 2,
                    KeyCode::Enter => {
                        if can_confirm_cells(
                            &entries
                                .iter()
                                .map(|e| e.cell.is_explicit)
                                .collect::<Vec<_>>(),
                        ) {
                            confirmed = true;
                        }
                    }
                    KeyCode::Char('s') => {
                        let want = if cursor_col == 0 {
                            ConflictChoice::Ours
                        } else {
                            ConflictChoice::Theirs
                        };
                        let cell = &mut entries[cursor_row].cell;
                        if cell.is_explicit && cell.choice == want {
                            // 再按一次同一列 = 取消选择，不自动跳下一行（撤销后应该停在原地看结果）
                            cell.is_explicit = false;
                        } else {
                            cell.choice = want;
                            cell.is_explicit = true;
                            if cursor_row < entries.len() - 1 {
                                cursor_row += 1;
                            }
                        }
                    }
                    KeyCode::Char('O') => {
                        for e in &mut entries {
                            e.cell.choice = ConflictChoice::Ours;
                            e.cell.is_explicit = true;
                        }
                    }
                    KeyCode::Char('T') => {
                        for e in &mut entries {
                            e.cell.choice = ConflictChoice::Theirs;
                            e.cell.is_explicit = true;
                        }
                    }
                    KeyCode::Char('q') => quit = true,
                    _ => {}
                }
            }
            _ => {}
        }
    }

    if quit {
        return Ok(None);
    }

    // 生成 selections（只传变化量）
    let selections: Vec<SelectionDto> = entries
        .into_iter()
        .map(|e| SelectionDto {
            sheet_name: e.sheet_name,
            row_key: e.row_key,
            col_name: e.col_name,
            choice: e.cell.choice,
        })
        .collect();
    Ok(Some(SelectionResultDto {
        confirmed: true,
        selections,
        sheet_selections: vec![],
    }))
}

fn flatten_unresolved(diff: &FileDiffDto) -> Vec<ConflictEntry> {
    let mut entries = Vec::new();
    for sheet in &diff.sheets {
        for row in &sheet.rows {
            if matches!(row.diff_type, RowDiffType::OnlyOurs | RowDiffType::OnlyTheirs) {
                if !row.row_choice_explicit {
                    let display = |values: &Option<std::collections::HashMap<String, Option<String>>>| {
                        match values {
                            None => "(删除)".to_string(),
                            Some(values) => row.all_columns.iter().map(|name| {
                                format!("{}={}", name, values.get(name).and_then(|v| v.as_deref()).unwrap_or(""))
                            }).collect::<Vec<_>>().join("  "),
                        }
                    };
                    let ours_display = display(&row.ours_full_row);
                    let theirs_display = display(&row.theirs_full_row);
                    entries.push(ConflictEntry {
                        sheet_name: sheet.sheet_name.clone(),
                        row_key: row.row_key.clone(),
                        col_name: None,
                        diff_segs: char_diff(&ours_display, &theirs_display),
                        ours_display,
                        theirs_display,
                        remark: "删除与修改冲突，需选边".to_string(),
                        cell: CellConflictDto {
                            col_name: String::new(),
                            ours_value: None,
                            theirs_value: None,
                            choice: row.row_choice,
                            is_explicit: false,
                            is_revert_suspect: false,
                            base_value: None,
                        },
                    });
                }
                continue;
            }
            if row.diff_type != RowDiffType::Modified {
                continue;
            }
            for cell in &row.cells {
                if cell.is_explicit {
                    continue; // 已三方预选
                }
                let remark = row
                    .ours_full_row
                    .as_ref()
                    .or(row.theirs_full_row.as_ref())
                    .and_then(|r| {
                        r.iter()
                            .find(|(k, _)| k.starts_with('#'))
                            .and_then(|(_, v)| v.clone())
                    })
                    .unwrap_or_default();
                let ours_display = cell
                    .ours_value
                    .clone()
                    .unwrap_or_else(|| "(空)".to_string());
                let theirs_display = cell
                    .theirs_value
                    .clone()
                    .unwrap_or_else(|| "(空)".to_string());
                let diff_segs = char_diff(&ours_display, &theirs_display);
                let remark = if cell.is_revert_suspect {
                    format!(
                        "⚠合入侧曾改离 base={} 后返回；参考{}（须明确选） {}",
                        cell.base_value.as_deref().unwrap_or("(空)"),
                        if cell.choice == ConflictChoice::Ours {
                            "我方"
                        } else {
                            "对方"
                        },
                        remark
                    )
                } else {
                    remark
                };
                entries.push(ConflictEntry {
                    sheet_name: sheet.sheet_name.clone(),
                    row_key: row.row_key.clone(),
                    col_name: Some(cell.col_name.clone()),
                    ours_display,
                    theirs_display,
                    remark,
                    diff_segs,
                    cell: cell.clone(),
                });
            }
        }
    }
    entries
}

/// 按字符数（不是字节数）截断——中文一个字符 3 字节，按字节切会切在字符中间导致 panic。
fn truncate(s: &str, max: usize) -> String {
    if s.chars().count() <= max {
        s.to_string()
    } else {
        format!("{}…", s.chars().take(max).collect::<String>())
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn unresolved_delete_modify_row_is_presented_for_explicit_selection() {
        let json = r##"{
            "oursPath":"ours.xlsx","theirsPath":"theirs.xlsx",
            "sheets":[{"sheetName":"Sheet1","allColumns":["id","value"],"typeRow":{},"labelRow":{},
            "rows":[{"sheetName":"Sheet1","rowKey":"1","diffType":"OnlyOurs",
            "origin":"DeletedByTheirs","oursRowIndex":0,"theirsRowIndex":-1,
            "allColumns":["id","value"],"oursFullRow":{"id":"1","value":"modified"},
            "theirsFullRow":null,"cells":[],"rowChoice":"Theirs","rowChoiceExplicit":false,
            "aiSuggestion":""}]}]
        }"##;
        let diff: FileDiffDto = serde_json::from_str(json).unwrap();
        let entries = flatten_unresolved(&diff);
        assert_eq!(entries.len(), 1);
        assert_eq!(entries[0].col_name, None);
        assert!(!entries[0].cell.is_explicit);
        assert!(entries[0].ours_display.contains("modified"));
        assert!(entries[0].theirs_display.contains("删除"));
    }

    #[test]
    fn can_select_sheet_in_headless_input_flow() {
        use std::io::Cursor;
        let dto: FileDiffDto = serde_json::from_str(
            r#"{
            "oursPath":"ours.xlsx","theirsPath":"theirs.xlsx","sheets":[],
            "sheetChanges":[{"sheetName":"Data","kind":"RemovedByOurs",
                "decision":"Unresolved","reason":"删除对修改"}]
        }"#,
        )
        .unwrap();
        let choices = resolve_sheet_changes_from(&dto, &mut Cursor::new(b"t\n".as_slice()))
            .unwrap()
            .unwrap();
        assert_eq!(choices.len(), 1);
        assert_eq!(choices[0].decision, SheetDecision::KeepTheirs);
        assert!(
            resolve_sheet_changes_from(&dto, &mut Cursor::new(b"q\n".as_slice()))
                .unwrap()
                .is_none()
        );
    }

    #[test]
    fn enter_requires_every_cell_selected() {
        assert!(!can_confirm_cells(&[true, false]));
        assert!(can_confirm_cells(&[true, true]));
    }

    #[test]
    fn invalid_sheet_side_cannot_be_selected() {
        assert_eq!(
            parse_sheet_choice("o", SheetChangeKind::RemovedByOurs),
            None
        );
        assert_eq!(
            parse_sheet_choice("t", SheetChangeKind::RemovedByTheirs),
            None
        );
        assert_eq!(
            parse_sheet_choice("t", SheetChangeKind::RemovedByOurs),
            Some(SheetDecision::KeepTheirs)
        );
        assert_eq!(
            parse_sheet_choice("d", SheetChangeKind::BothAddedDifferently),
            Some(SheetDecision::Delete)
        );
    }
}
