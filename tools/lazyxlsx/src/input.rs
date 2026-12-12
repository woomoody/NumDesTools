use crate::app::{AppAction, Mode};
use crate::model::CellAddress;
use crossterm::event::{
    Event, KeyCode, KeyEvent, KeyEventKind, KeyModifiers, MouseButton, MouseEvent, MouseEventKind,
};

#[derive(Debug, Clone, Copy)]
pub struct GridGeometry {
    pub x: u16,
    pub y: u16,
    pub row_header_width: u16,
    pub col_width: u16,
    pub col_widths: [u16; 256],
    /// 可见列序列 -> 数据列（列隐藏/重排后的映射）
    pub col_ids: [usize; 256],
    pub row_height: u16,
    pub visible_rows: usize,
    pub visible_cols: usize,
    pub frozen_rows: usize,
    pub frozen_cols: usize,
    pub row_offset: usize,
    pub col_offset: usize,
    pub picker_active: bool,
    pub picker_x: u16,
    pub picker_y: u16,
    pub picker_width: u16,
    pub picker_height: u16,
    pub picker_list_y: u16,
    pub picker_visible_rows: usize,
    pub picker_items_len: usize,
    pub picker_window_start: usize,
    pub picker_selected: usize,
}

impl GridGeometry {
    /// 可视列序号 -> 实际数据列（考虑列隐藏/重排）。
    pub fn col_at(&self, visual: usize) -> usize {
        // 与渲染同一套映射：偏移不得小于冻结列数（否则命中与画面错位）
        let scroll = self.col_offset.max(self.frozen_cols);
        let seq = if visual < self.frozen_cols {
            visual
        } else {
            scroll + visual - self.frozen_cols
        };
        self.col_ids.get(seq).copied().unwrap_or(seq)
    }
}

pub fn map_event(event: Event, mode: Mode, grid: GridGeometry) -> Option<AppAction> {
    match event {
        Event::Key(key) => map_key(key, mode),
        Event::Mouse(mouse) => map_mouse(mouse, mode, grid),
        Event::Paste(text) => map_paste(text, mode),
        _ => None,
    }
}

fn map_paste(text: String, mode: Mode) -> Option<AppAction> {
    match mode {
        Mode::Normal => Some(AppAction::Paste { text }),
        Mode::Insert => Some(AppAction::EditInsertText(text)),
        Mode::Entry => None,
        _ => None,
    }
}

fn map_key(key: KeyEvent, mode: Mode) -> Option<AppAction> {
    if key.kind != KeyEventKind::Press {
        return None;
    }
    if key.modifiers.contains(KeyModifiers::CONTROL) {
        return match key.code {
            // Ctrl+Shift+S 是显式的“另存为”快捷键；当前安全策略与 Ctrl+S 相同，
            // 都写入同目录时间戳副本，不覆盖源文件。
            KeyCode::Char('S') => Some(AppAction::SaveAs),
            KeyCode::Char('s') if key.modifiers.contains(KeyModifiers::SHIFT) => {
                Some(AppAction::SaveAs)
            }
            // Ctrl+S 只保存已有改动；主动另存严格使用 Ctrl+Shift+S。
            KeyCode::Char('s') => Some(AppAction::Save),
            KeyCode::F(4) => Some(AppAction::SaveAs),
            KeyCode::Left if mode == Mode::Insert => Some(AppAction::EditWordLeft),
            KeyCode::Right if mode == Mode::Insert => Some(AppAction::EditWordRight),
            KeyCode::Char('u') if mode == Mode::Insert => Some(AppAction::EditKillToStart),
            KeyCode::Char('o') if mode == Mode::Normal => Some(AppAction::BeginOpenPicker),
            KeyCode::Char('d') if mode == Mode::Normal => {
                Some(AppAction::FullPage { row_delta: 1 })
            }
            KeyCode::Char('u') if mode == Mode::Normal => {
                Some(AppAction::FullPage { row_delta: -1 })
            }
            KeyCode::Char('f') if mode == Mode::Normal => Some(AppAction::SearchBegin),
            KeyCode::Char('g') if mode == Mode::Normal => Some(AppAction::BeginAddress),
            KeyCode::Home if mode == Mode::Normal => Some(AppAction::FirstCell),
            KeyCode::End if mode == Mode::Normal => Some(AppAction::LastCell),
            KeyCode::Left if mode == Mode::Normal => {
                Some(AppAction::JumpNonEmpty { forward: false })
            }
            KeyCode::Right if mode == Mode::Normal => {
                Some(AppAction::JumpNonEmpty { forward: true })
            }
            KeyCode::Char('z') if mode == Mode::Normal => Some(AppAction::Undo),
            KeyCode::Char('y') if mode == Mode::Normal => Some(AppAction::Redo),
            KeyCode::Char('c') if mode == Mode::Normal => Some(AppAction::CopyCell),
            KeyCode::Char('e') if mode == Mode::Normal => Some(AppAction::ExportView),
            KeyCode::Char('v') if mode == Mode::Normal => Some(AppAction::PasteCell),
            _ => None,
        };
    }
    match mode {
        Mode::Normal => match key.code {
            KeyCode::Up => Some(AppAction::Move {
                row_delta: -1,
                col_delta: 0,
            }),
            KeyCode::Down => Some(AppAction::Move {
                row_delta: 1,
                col_delta: 0,
            }),
            KeyCode::Left => Some(AppAction::Move {
                row_delta: 0,
                col_delta: -1,
            }),
            KeyCode::Right => Some(AppAction::Move {
                row_delta: 0,
                col_delta: 1,
            }),
            KeyCode::PageUp => Some(AppAction::Page { row_delta: -1 }),
            KeyCode::PageDown => Some(AppAction::Page { row_delta: 1 }),
            KeyCode::Home => Some(AppAction::RowStart),
            KeyCode::End => Some(AppAction::RowEnd),
            KeyCode::Tab => Some(AppAction::SheetNext),
            KeyCode::BackTab => Some(AppAction::SheetPrevious),
            KeyCode::Enter | KeyCode::F(2) => Some(AppAction::BeginEdit),
            KeyCode::Char('i') => Some(AppAction::BeginEntry),
            KeyCode::Esc | KeyCode::Char('q') => Some(AppAction::Quit),
            KeyCode::Char('?') => Some(AppAction::ToggleHelp),
            KeyCode::F(6) => Some(AppAction::ToggleSpotlight),
            KeyCode::F(7) => Some(AppAction::ToggleFreeze),
            KeyCode::F(8) => Some(AppAction::ClearFreeze),
            // VisiData 风格：`[` 升序 / `]` 降序 / `|` 筛选 / `\` 清除排序与筛选（均为视图态，不改数据）
            KeyCode::Char('[') => Some(AppAction::SortColumn { ascending: true }),
            KeyCode::Char(']') => Some(AppAction::SortColumn { ascending: false }),
            KeyCode::Char('|') => Some(AppAction::FilterBegin),
            KeyCode::Char('/') => Some(AppAction::SearchBegin),
            KeyCode::Char('n') if mode == Mode::Normal => Some(AppAction::SearchNext),
            KeyCode::Char('N') if mode == Mode::Normal => Some(AppAction::SearchPrev),
            KeyCode::Char('\\') => Some(AppAction::ClearView),
            // T2.6 列宽：+/- 调整当前列，0 恢复自适应
            KeyCode::Char('+') | KeyCode::Char('=') => {
                Some(AppAction::AdjustColumnWidth { delta: 2 })
            }
            KeyCode::Char('-') | KeyCode::Char('_') => {
                Some(AppAction::AdjustColumnWidth { delta: -2 })
            }
            KeyCode::Char('0') => Some(AppAction::ResetColumnWidth),
            KeyCode::Char(':') => Some(AppAction::CommandBegin),
            KeyCode::F(9) => Some(AppAction::ApplyHeaderFreeze),
            KeyCode::Char('F') => Some(AppAction::GroupCurrentColumn),
            // T3.6 表体检
            KeyCode::Char('C') => Some(AppAction::RunHealthCheck),
            KeyCode::Char('B') => Some(AppAction::StartBlame),
            // T3.3 列隐藏 / 重排（视图态）
            KeyCode::Char('h') => Some(AppAction::HideColumn),
            KeyCode::Char('U') => Some(AppAction::ShowColumns),
            KeyCode::Char('<') => Some(AppAction::MoveColumn { delta: -1 }),
            KeyCode::Char('>') => Some(AppAction::MoveColumn { delta: 1 }),
            KeyCode::F(10) => Some(AppAction::BeginSheetPicker),
            KeyCode::Char('G') => Some(AppAction::LastRow),
            KeyCode::Char('g') => Some(AppAction::FirstRow),
            _ => None,
        },
        Mode::Entry => match key.code {
            KeyCode::Up => Some(AppAction::Move {
                row_delta: -1,
                col_delta: 0,
            }),
            KeyCode::Down => Some(AppAction::Move {
                row_delta: 1,
                col_delta: 0,
            }),
            KeyCode::Left | KeyCode::BackTab => Some(AppAction::Move {
                row_delta: 0,
                col_delta: -1,
            }),
            KeyCode::Right | KeyCode::Tab => Some(AppAction::Move {
                row_delta: 0,
                col_delta: 1,
            }),
            KeyCode::Enter | KeyCode::F(2) => Some(AppAction::BeginEdit),
            KeyCode::Delete => Some(AppAction::EntryClear),
            KeyCode::Esc => Some(AppAction::ExitEntry),
            KeyCode::F(4) => Some(AppAction::SaveAs),
            KeyCode::Char(c) => Some(AppAction::EntryChar(c)),
            _ => None,
        },
        Mode::Insert => match key.code {
            KeyCode::Esc => Some(AppAction::CancelEdit),
            KeyCode::Enter => Some(AppAction::CommitEdit),
            KeyCode::Tab => Some(AppAction::CommitEditMove {
                row_delta: 0,
                col_delta: 1,
            }),
            KeyCode::BackTab => Some(AppAction::CommitEditMove {
                row_delta: 0,
                col_delta: -1,
            }),
            KeyCode::Left => Some(AppAction::EditLeft),
            KeyCode::Right => Some(AppAction::EditRight),
            KeyCode::Home => Some(AppAction::EditHome),
            KeyCode::End => Some(AppAction::EditEnd),
            KeyCode::Backspace => Some(AppAction::Backspace),
            KeyCode::Delete => Some(AppAction::Delete),
            KeyCode::Char(c) => Some(AppAction::EditChar(c)),
            _ => None,
        },
        Mode::Help => match key.code {
            KeyCode::Esc | KeyCode::Char('?') => Some(AppAction::ToggleHelp),
            _ => None,
        },
        Mode::Health => match key.code {
            KeyCode::Esc | KeyCode::Char('q') | KeyCode::Char('C') => Some(AppAction::HealthClose),
            KeyCode::Enter => Some(AppAction::HealthJump),
            KeyCode::Char('y') => Some(AppAction::HealthCopy),
            KeyCode::Down | KeyCode::Char('j') => Some(AppAction::HealthMove(1)),
            KeyCode::Up | KeyCode::Char('k') => Some(AppAction::HealthMove(-1)),
            KeyCode::PageDown => Some(AppAction::HealthMove(10)),
            KeyCode::PageUp => Some(AppAction::HealthMove(-10)),
            KeyCode::Home => Some(AppAction::HealthMove(isize::MIN / 2)),
            KeyCode::End => Some(AppAction::HealthMove(isize::MAX / 2)),
            _ => None,
        },
        Mode::Blame => match key.code {
            KeyCode::Esc | KeyCode::Char('q') | KeyCode::Char('B') => Some(AppAction::BlameClose),
            KeyCode::Char('a') => Some(AppAction::BlameToggleScope),
            KeyCode::Left | KeyCode::Char('h') => Some(AppAction::BlameScrollH(-8)),
            KeyCode::Right | KeyCode::Char('l') => Some(AppAction::BlameScrollH(8)),
            KeyCode::Enter => Some(AppAction::BlameOpenVersion),
            KeyCode::Down | KeyCode::Char('j') => Some(AppAction::BlameMove(1)),
            KeyCode::Up | KeyCode::Char('k') => Some(AppAction::BlameMove(-1)),
            KeyCode::PageDown => Some(AppAction::BlameMove(10)),
            KeyCode::PageUp => Some(AppAction::BlameMove(-10)),
            KeyCode::Home => Some(AppAction::BlameMove(isize::MIN / 2)),
            KeyCode::End => Some(AppAction::BlameMove(isize::MAX / 2)),
            _ => None,
        },
        Mode::QuitConfirm => match key.code {
            // 方向键 + Enter（与 lazygit 一致的可用性）；字母键继续可用
            KeyCode::Up | KeyCode::Char('k') => Some(AppAction::ConfirmMove { delta: -1 }),
            KeyCode::Down | KeyCode::Char('j') => Some(AppAction::ConfirmMove { delta: 1 }),
            KeyCode::Enter => Some(AppAction::ConfirmActivate),
            KeyCode::Char('1') | KeyCode::Char('s') => Some(AppAction::ConfirmQuitSave),
            KeyCode::Char('2') | KeyCode::Char('S') => Some(AppAction::ConfirmQuitSaveInPlace),
            KeyCode::Char('3') | KeyCode::Char('y') => Some(AppAction::ConfirmQuit(true)),
            KeyCode::Char('4') | KeyCode::Char('n') | KeyCode::Esc => {
                Some(AppAction::ConfirmQuit(false))
            }
            _ => None,
        },
        Mode::OpenPath => match key.code {
            KeyCode::Esc => Some(AppAction::OpenPathCancel),
            KeyCode::Enter => Some(AppAction::OpenPathSubmit),
            KeyCode::Backspace => Some(AppAction::OpenPathBackspace),
            KeyCode::Char(c) => Some(AppAction::OpenPathChar(c)),
            _ => None,
        },
        Mode::Search => match key.code {
            KeyCode::Esc => Some(AppAction::SearchCancel),
            KeyCode::Enter => Some(AppAction::SearchSubmit),
            KeyCode::Backspace => Some(AppAction::SearchBackspace),
            KeyCode::Tab => Some(AppAction::ToggleSearchAllSheets),
            KeyCode::Char(c) => Some(AppAction::SearchChar(c)),
            _ => None,
        },
        Mode::Filter => match key.code {
            KeyCode::Esc => Some(AppAction::FilterCancel),
            KeyCode::Enter => Some(AppAction::FilterSubmit),
            KeyCode::Backspace => Some(AppAction::FilterBackspace),
            KeyCode::Char(c) => Some(AppAction::FilterChar(c)),
            _ => None,
        },
        Mode::Command => match key.code {
            KeyCode::Esc => Some(AppAction::CommandCancel),
            KeyCode::Enter => Some(AppAction::CommandSubmit),
            KeyCode::Backspace => Some(AppAction::CommandBackspace),
            KeyCode::Char(c) => Some(AppAction::CommandChar(c)),
            _ => None,
        },
        Mode::Sheets => match key.code {
            KeyCode::Esc => Some(AppAction::SheetPickerCancel),
            KeyCode::Enter => Some(AppAction::SheetPickerSubmit),
            KeyCode::Up | KeyCode::Char('k') => Some(AppAction::SheetPickerMove(-1)),
            KeyCode::Down | KeyCode::Char('j') => Some(AppAction::SheetPickerMove(1)),
            KeyCode::Home => Some(AppAction::SheetPickerMove(isize::MIN)),
            KeyCode::End => Some(AppAction::SheetPickerMove(isize::MAX)),
            _ => None,
        },
        Mode::Address => match key.code {
            KeyCode::Esc => Some(AppAction::AddressCancel),
            KeyCode::Enter => Some(AppAction::AddressSubmit),
            KeyCode::Backspace => Some(AppAction::AddressBackspace),
            KeyCode::Char(c) => Some(AppAction::AddressChar(c)),
            _ => None,
        },
        Mode::OpenPicker => match key.code {
            KeyCode::Esc => Some(AppAction::PickerCancel),
            KeyCode::Enter => Some(AppAction::PickerSubmit),
            KeyCode::Backspace => Some(AppAction::PickerBackspace),
            KeyCode::Up => Some(AppAction::PickerMove(-1)),
            KeyCode::Down => Some(AppAction::PickerMove(1)),
            KeyCode::Char(c) => Some(AppAction::PickerChar(c)),
            _ => None,
        },
        Mode::OpenConfirm => match key.code {
            KeyCode::Up | KeyCode::Char('k') => Some(AppAction::ConfirmMove { delta: -1 }),
            KeyCode::Down | KeyCode::Char('j') => Some(AppAction::ConfirmMove { delta: 1 }),
            KeyCode::Enter => Some(AppAction::ConfirmActivate),
            KeyCode::Char('1') | KeyCode::Char('s') => Some(AppAction::ConfirmOpenSave),
            KeyCode::Char('2') | KeyCode::Char('y') => Some(AppAction::ConfirmOpen(true)),
            KeyCode::Char('3') | KeyCode::Char('n') | KeyCode::Esc => {
                Some(AppAction::ConfirmOpen(false))
            }
            _ => None,
        },
    }
}

fn map_mouse(mouse: MouseEvent, mode: Mode, grid: GridGeometry) -> Option<AppAction> {
    if mode == Mode::OpenPicker {
        if let Some(action) = map_picker_mouse(mouse, grid) {
            return Some(action);
        }
    }
    match mouse.kind {
        MouseEventKind::ScrollDown => Some(AppAction::Page { row_delta: 1 }),
        MouseEventKind::ScrollUp => Some(AppAction::Page { row_delta: -1 }),
        MouseEventKind::Down(MouseButton::Left) => {
            // 点在列标题的右边界 -> 开始拖拽列宽；否则按普通点击处理
            match column_edge_at(&grid, mouse.column, mouse.row) {
                Some(col) => Some(AppAction::BeginColumnDrag {
                    col,
                    x: mouse.column,
                }),
                None => map_click(mouse.column, mouse.row, grid),
            }
        }
        MouseEventKind::Drag(MouseButton::Left) => {
            Some(AppAction::ColumnDragTo { x: mouse.column })
        }
        MouseEventKind::Up(MouseButton::Left) => Some(AppAction::EndColumnDrag),
        _ => None,
    }
}

/// 表头行上是否点在某一列的右边界（用于拖拽列宽）；返回该列的实际列号。
fn column_edge_at(grid: &GridGeometry, x: u16, y: u16) -> Option<usize> {
    if grid.picker_active {
        return None;
    }
    // 网格顶部边框占 1 行，其下是列标题行
    if y != grid.y.saturating_add(1) {
        return None;
    }
    let mut cursor_x = grid
        .x
        .saturating_add(1)
        .saturating_add(grid.row_header_width);
    for visual in 0..grid.visible_cols {
        let width = grid.col_widths.get(visual).copied().unwrap_or(4);
        if x >= cursor_x && x < cursor_x.saturating_add(width) {
            let actual = grid.col_at(visual);
            // 仅当落在该列最右侧 1 格内才算边界
            return if x == cursor_x.saturating_add(width).saturating_sub(1) {
                Some(actual)
            } else {
                None
            };
        }
        cursor_x = cursor_x.saturating_add(width);
    }
    None
}

fn map_picker_mouse(mouse: MouseEvent, grid: GridGeometry) -> Option<AppAction> {
    if !grid.picker_active {
        return None;
    }

    let in_popup = mouse.column >= grid.picker_x
        && mouse.column < grid.picker_x + grid.picker_width
        && mouse.row >= grid.picker_y
        && mouse.row < grid.picker_y + grid.picker_height;
    if !in_popup {
        return None;
    }

    match mouse.kind {
        MouseEventKind::ScrollDown => Some(AppAction::PickerMove(1)),
        MouseEventKind::ScrollUp => Some(AppAction::PickerMove(-1)),
        MouseEventKind::Down(MouseButton::Left) => {
            let start_y = grid.picker_list_y;
            let end_y = start_y + grid.picker_visible_rows as u16;
            if mouse.row < start_y || mouse.row >= end_y {
                return None;
            }
            let row = (mouse.row - start_y) as usize;
            let index = grid.picker_window_start + row;
            if index >= grid.picker_items_len {
                return None;
            }
            Some(AppAction::PickerMove(
                index as isize - grid.picker_selected as isize,
            ))
        }
        _ => None,
    }
}

fn map_click(col: u16, row: u16, grid: GridGeometry) -> Option<AppAction> {
    if row < grid.y + 1 || col < grid.x + grid.row_header_width {
        return None;
    }
    let visual_row = ((row - (grid.y + 1)) / grid.row_height) as usize;
    let relative = col - (grid.x + grid.row_header_width);
    let mut offset = 0u16;
    let mut col_index = 0usize;
    for width in grid.col_widths.iter().copied().take(grid.visible_cols) {
        if relative < offset + width {
            break;
        }
        offset += width;
        col_index += 1;
    }
    if visual_row >= grid.visible_rows || col_index >= grid.visible_cols {
        return None;
    }
    let row_index = if visual_row < grid.frozen_rows {
        visual_row
    } else {
        grid.row_offset + visual_row - grid.frozen_rows
    };
    let col_index = grid.col_at(col_index);
    Some(AppAction::JumpTo(CellAddress {
        row: row_index,
        col: col_index,
    }))
}
