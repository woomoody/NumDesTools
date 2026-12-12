use crate::app::{
    column_index_from_label, column_label, App, AppAction, AppError, ColumnDrag, Mode,
    SortDirection,
};
use crate::clipboard::{Clipboard, SystemClipboard};
use crate::editor;
use crate::model::{CellAddress, CellChange, CellChangeBatch};
use std::path::PathBuf;

pub fn apply_action(app: &mut App, action: AppAction) -> Result<(), AppError> {
    let mut clipboard = if matches!(&action, AppAction::CopyCell | AppAction::PasteCell) {
        ActionClipboard::System(SystemClipboard)
    } else {
        ActionClipboard::Noop
    };
    apply_action_with_clipboard(app, action, &mut clipboard)
}

pub fn apply_action_with_clipboard<C: Clipboard>(
    app: &mut App,
    action: AppAction,
    clipboard: &mut C,
) -> Result<(), AppError> {
    match action {
        AppAction::Move {
            row_delta,
            col_delta,
        } if app.mode == Mode::Normal => move_cursor(app, row_delta, col_delta)?,
        AppAction::Move {
            row_delta,
            col_delta,
        } if app.mode == Mode::Entry => move_cursor(app, row_delta, col_delta)?,
        AppAction::BeginEntry if app.mode == Mode::Normal => {
            if app.is_temp_sheet() {
                editor::begin_edit(app)?;
            } else {
                app.mode = Mode::Entry;
                app.status = String::from("录入模式：敲字覆盖当前格，Tab/方向键移格，Esc 退出");
            }
        }
        AppAction::ExitEntry if app.mode == Mode::Entry => {
            app.mode = Mode::Normal;
            app.status = String::from("已退出录入模式");
        }
        AppAction::BeginEdit if app.mode == Mode::Entry => {
            editor::begin_edit(app)?;
            app.entry_origin = app.mode == Mode::Insert;
        }
        AppAction::EntryChar(c) if app.mode == Mode::Entry => {
            editor::begin_edit(app)?;
            if app.mode == Mode::Insert {
                app.entry_origin = true;
                app.edit_buffer = c.to_string();
                app.edit_caret = 1;
            }
        }
        AppAction::EntryClear if app.mode == Mode::Entry => {
            editor::begin_edit(app)?;
            if app.mode == Mode::Insert {
                app.edit_buffer.clear();
                app.edit_caret = 0;
                if editor::commit_edit(app)? {
                    app.mode = Mode::Entry;
                } else {
                    app.entry_origin = true;
                }
            }
        }
        AppAction::JumpTo(addr) if app.mode == Mode::Normal => jump_to(app, addr)?,
        AppAction::JumpToAddress(value) if app.mode == Mode::Normal => {
            if let Some(address) = CellAddress::from_a1(value.trim()) {
                jump_to(app, address)?;
            }
        }
        AppAction::Page { row_delta } if app.mode == Mode::Normal => page_move(app, row_delta)?,
        AppAction::HalfPage { row_delta } if app.mode == Mode::Normal => {
            page_move_by(app, row_delta, true)?;
        }
        AppAction::FullPage { row_delta } if app.mode == Mode::Normal => {
            page_move_by(app, row_delta, false)?;
        }
        AppAction::FirstRow if app.mode == Mode::Normal => jump_to_row(app, 0)?,
        AppAction::LastRow if app.mode == Mode::Normal => {
            let (rows, _) = app.current_sheet_rows_cols()?;
            jump_to_row(app, rows - 1)?;
        }
        AppAction::FirstCell if app.mode == Mode::Normal => {
            jump_to_cell(app, CellAddress { row: 0, col: 0 });
            app.status = String::from("已跳到 A1");
        }
        AppAction::LastCell if app.mode == Mode::Normal => match app.last_non_empty_cell() {
            Some(address) => {
                jump_to_cell(app, address);
                app.status = format!("已跳到表尾非空单元格 {}", address.to_a1());
            }
            None => app.status = String::from("当前工作表没有非空单元格"),
        },
        AppAction::RowStart if app.mode == Mode::Normal => {
            let previous = app.cursor;
            app.cursor.col = 0;
            if app.cursor != previous {
                app.start_jump_animation(previous);
            }
            app.set_viewport(app.viewport_rows, app.viewport_cols);
            app.status = String::from("已跳到行首");
        }
        AppAction::RowEnd if app.mode == Mode::Normal => {
            let col = app.row_last_non_empty_col(app.cursor.row);
            let previous = app.cursor;
            app.cursor.col = col;
            if app.cursor != previous {
                app.start_jump_animation(previous);
            }
            app.set_viewport(app.viewport_rows, app.viewport_cols);
            app.status = format!("已跳到本行最后一个非空列 {}", column_label(col));
        }
        AppAction::JumpNonEmpty { forward } if app.mode == Mode::Normal => {
            let row = app.cursor.row;
            match app.next_non_empty_col(row, app.cursor.col, forward) {
                Some(col) => {
                    let previous = app.cursor;
                    app.cursor.col = col;
                    if app.cursor != previous {
                        app.start_jump_animation(previous);
                    }
                    app.set_viewport(app.viewport_rows, app.viewport_cols);
                    app.status = format!("跳到非空单元格 {}", app.cursor.to_a1());
                }
                None => {
                    app.status = String::from(if forward {
                        "本行之后没有非空单元格"
                    } else {
                        "本行之前没有非空单元格"
                    });
                }
            }
        }
        AppAction::AdjustColumnWidth { delta } if app.mode == Mode::Normal => {
            let col = app.cursor.col;
            let width = app.adjust_column_width(col, delta);
            let label = column_label(col);
            app.status = format!("列 {label} 宽度 {width}（按文件记忆）");
            app.set_viewport(app.viewport_rows, app.viewport_cols);
        }
        AppAction::ResetColumnWidth if app.mode == Mode::Normal => {
            let col = app.cursor.col;
            let label = column_label(col);
            app.status = if app.reset_column_width(col) {
                format!("列 {label} 已恢复内容自适应宽度")
            } else {
                format!("列 {label} 本来就是自适应宽度")
            };
            app.set_viewport(app.viewport_rows, app.viewport_cols);
        }
        AppAction::BeginColumnDrag { col, x } if app.mode == Mode::Normal => {
            let start_width = app.effective_column_width(col);
            app.col_drag = Some(ColumnDrag {
                col,
                start_x: x,
                start_width,
            });
            app.status = format!(
                "拖动调整 {} 列宽度（起始 {start_width}；松开保存）",
                column_label(col)
            );
        }
        AppAction::ColumnDragTo { x } if app.mode == Mode::Normal => {
            if let Some(drag) = app.col_drag {
                let delta = x as isize - drag.start_x as isize;
                let target = (drag.start_width as isize + delta).max(0) as u16;
                let width = app.set_column_width(drag.col, target);
                app.set_viewport(app.viewport_rows, app.viewport_cols);
                app.status = format!("{} 列宽度 {width}", column_label(drag.col));
            }
        }
        AppAction::EndColumnDrag if app.mode == Mode::Normal => {
            if app.col_drag.take().is_some() {
                app.status = String::from("列宽已保存（按文件记忆）");
            }
        }
        AppAction::DetectHeader if app.mode == Mode::Normal => {
            let detection = app.detect_header();
            app.header_detection = Some(detection);
            app.status = format!(
                "{}（当前冻结 {} 行；F9 应用检测结果）",
                detection.describe(),
                app.frozen_rows
            );
        }
        AppAction::ApplyHeaderFreeze if app.mode == Mode::Normal => {
            let detection = app.detect_header();
            app.header_detection = Some(detection);
            if detection.rows == 0 {
                app.status = format!("{}，未改动冻结行", detection.describe());
            } else {
                app.freeze_enabled = true;
                app.frozen_rows = detection.rows;
                app.set_viewport(app.viewport_rows, app.viewport_cols);
                app.save_settings();
                app.status = format!("已按检测结果冻结前 {} 行（按文件记忆）", detection.rows);
            }
        }
        AppAction::HideColumn if app.mode == Mode::Normal => match app.hide_current_column() {
            Ok(message) => app.status = message,
            Err(message) => app.status = message,
        },
        AppAction::ShowColumns if app.mode == Mode::Normal => app.status = app.show_all_columns(),
        // T3.6 表体检
        AppAction::RunHealthCheck if app.mode == Mode::Normal => {
            app.run_health_check();
        }
        AppAction::HealthMove(delta) if app.mode == Mode::Health => app.health_move(delta),
        AppAction::HealthJump if app.mode == Mode::Health => {
            if let Some(issue) = app.health_target() {
                let (rows, cols) = app.current_sheet_rows_cols().unwrap_or((1, 1));
                let row = issue
                    .row
                    .unwrap_or(app.cursor.row)
                    .min(rows.saturating_sub(1));
                let col = issue
                    .col
                    .unwrap_or(app.cursor.col)
                    .min(cols.saturating_sub(1));
                app.cursor = CellAddress { row, col };
                app.close_health();
                if app.view_active() && app.row_hidden(row) {
                    app.status = format!("第 {} 行当前被筛选隐藏，已清除筛选以定位", row + 1);
                    app.clear_view();
                } else {
                    app.status = format!("已定位到 {}", app.cursor);
                }
                app.ensure_cursor_visible();
            } else {
                app.close_health();
            }
        }
        AppAction::HealthCopy if app.mode == Mode::Health => {
            if let Some(text) = app.health_copy_text() {
                let bytes = text.len();
                match clipboard.set_text(&text) {
                    Ok(()) => app.status = format!("体检报告已复制到剪贴板（{bytes} 字节）"),
                    Err(err) => app.status = format!("复制失败：{err}"),
                }
            }
            app.close_health();
        }
        AppAction::HealthClose if app.mode == Mode::Health => app.close_health(),
        AppAction::StartBlame if app.mode == Mode::Normal => {
            if let Err(message) = app.start_blame() {
                app.status = message;
            }
        }
        AppAction::BlameMove(delta) if app.mode == Mode::Blame => {
            // 整行视角移动的是「提交」，列视角移动的是「列变更」
            let row_scope = app
                .blame_panel
                .as_ref()
                .map(|panel| panel.scope == crate::app::BlameScope::Row)
                .unwrap_or(false);
            if row_scope {
                app.blame_row_move(delta);
            } else {
                app.blame_move(delta);
            }
        }
        AppAction::BlameScrollH(delta) if app.mode == Mode::Blame => app.blame_scroll_h(delta),
        AppAction::BlameToggleScope if app.mode == Mode::Blame => app.blame_toggle_scope(),
        AppAction::BlameClose if app.mode == Mode::Blame => app.close_blame(),
        AppAction::BlameOpenVersion if app.mode == Mode::Blame => {
            if let Err(message) = app.blame_open_selected() {
                app.status = message;
            }
        }
        AppAction::MoveColumn { delta } if app.mode == Mode::Normal => {
            match app.move_current_column(delta) {
                Ok(message) => app.status = message,
                Err(message) => app.status = message,
            }
        }
        AppAction::BeginSheetPicker if app.mode == Mode::Normal => app.begin_sheet_picker(),
        AppAction::SheetPickerMove(delta) if app.mode == Mode::Sheets => {
            app.move_sheet_picker(delta)
        }
        AppAction::SheetPickerSubmit if app.mode == Mode::Sheets => app.submit_sheet_picker(),
        AppAction::SheetPickerCancel if app.mode == Mode::Sheets => app.cancel_sheet_picker(),
        AppAction::GroupCurrentColumn if app.mode == Mode::Normal => {
            if let Err(err) = app.open_group_view(crate::group::AggKind::Count, None) {
                app.status = format!("分组失败：{err}");
            }
        }
        AppAction::BeginAddress if app.mode == Mode::Normal => {
            app.mode = Mode::Address;
            app.address_buffer.clear();
            app.status = String::from("跳转地址（A1）：");
        }
        AppAction::AddressChar(c) if app.mode == Mode::Address => app.address_buffer.push(c),
        AppAction::AddressBackspace if app.mode == Mode::Address => {
            app.address_buffer.pop();
        }
        AppAction::AddressSubmit if app.mode == Mode::Address => {
            let address = CellAddress::from_a1(app.address_buffer.trim());
            app.mode = Mode::Normal;
            app.address_buffer.clear();
            if let Some(address) = address {
                jump_to(app, address)?;
            } else {
                app.status = String::from("地址不合法（请用 A1 形式）");
            }
        }
        AppAction::AddressCancel if app.mode == Mode::Address => {
            app.address_buffer.clear();
            app.mode = Mode::Normal;
        }
        AppAction::SheetNext if app.mode == Mode::Normal => switch_sheet_next(app)?,
        AppAction::SheetPrevious if app.mode == Mode::Normal => switch_sheet_previous(app)?,
        AppAction::BeginEdit if app.mode == Mode::Normal => editor::begin_edit(app)?,
        AppAction::EditChar(c) if app.mode == Mode::Insert => {
            let mut chars = app.edit_buffer.chars().collect::<Vec<_>>();
            let caret = app.edit_caret.min(chars.len());
            chars.insert(caret, c);
            app.edit_buffer = chars.into_iter().collect();
            app.edit_caret = caret + 1;
        }
        AppAction::EditInsertText(text) if app.mode == Mode::Insert => {
            let mut chars = app.edit_buffer.chars().collect::<Vec<_>>();
            let caret = app.edit_caret.min(chars.len());
            let text_len = text.chars().count();
            for (i, c) in text.chars().enumerate() {
                chars.insert(caret + i, c);
            }
            app.edit_buffer = chars.into_iter().collect();
            app.edit_caret = caret + text_len;
        }
        AppAction::EditLeft if app.mode == Mode::Insert => {
            app.edit_caret = app.edit_caret.saturating_sub(1);
        }
        AppAction::EditRight if app.mode == Mode::Insert => {
            app.edit_caret = (app.edit_caret + 1).min(app.edit_buffer.chars().count());
        }
        AppAction::EditHome if app.mode == Mode::Insert => app.edit_caret = 0,
        AppAction::EditEnd if app.mode == Mode::Insert => {
            app.edit_caret = app.edit_buffer.chars().count();
        }
        AppAction::EditWordLeft if app.mode == Mode::Insert => {
            let chars = app.edit_buffer.chars().collect::<Vec<_>>();
            let mut i = app.edit_caret.min(chars.len());
            while i > 0 && !is_word_char(chars[i - 1]) {
                i -= 1;
            }
            while i > 0 && is_word_char(chars[i - 1]) {
                i -= 1;
            }
            app.edit_caret = i;
        }
        AppAction::EditWordRight if app.mode == Mode::Insert => {
            let chars = app.edit_buffer.chars().collect::<Vec<_>>();
            let mut i = app.edit_caret.min(chars.len());
            while i < chars.len() && !is_word_char(chars[i]) {
                i += 1;
            }
            while i < chars.len() && is_word_char(chars[i]) {
                i += 1;
            }
            app.edit_caret = i;
        }
        AppAction::EditKillToStart if app.mode == Mode::Insert => {
            let caret = app.edit_caret.min(app.edit_buffer.chars().count());
            app.edit_buffer = app.edit_buffer.chars().skip(caret).collect();
            app.edit_caret = 0;
        }
        AppAction::Backspace if app.mode == Mode::Insert => {
            let mut chars = app.edit_buffer.chars().collect::<Vec<_>>();
            let caret = app.edit_caret.min(chars.len());
            if caret > 0 {
                chars.remove(caret - 1);
                app.edit_caret = caret - 1;
                app.edit_buffer = chars.into_iter().collect();
            }
        }
        AppAction::Delete if app.mode == Mode::Insert => {
            let mut chars = app.edit_buffer.chars().collect::<Vec<_>>();
            let caret = app.edit_caret.min(chars.len());
            if caret < chars.len() {
                chars.remove(caret);
                app.edit_buffer = chars.into_iter().collect();
            }
        }
        AppAction::CommitEdit if app.mode == Mode::Insert => {
            // 类型校验不通过时 commit_edit 返回 false：留在编辑态让用户改
            if editor::commit_edit(app)? {
                let entry = std::mem::take(&mut app.entry_origin);
                app.mode = if entry { Mode::Entry } else { Mode::Normal };
                if entry {
                    move_cursor(app, 1, 0)?;
                }
            }
        }
        AppAction::CommitEditMove {
            row_delta,
            col_delta,
        } if app.mode == Mode::Insert => {
            if editor::commit_edit(app)? {
                let entry = std::mem::take(&mut app.entry_origin);
                app.mode = if entry { Mode::Entry } else { Mode::Normal };
                move_cursor(app, row_delta, col_delta)?;
            }
        }
        AppAction::CancelEdit if app.mode == Mode::Insert => {
            editor::cancel_edit(app);
            let entry = std::mem::take(&mut app.entry_origin);
            app.mode = if entry { Mode::Entry } else { Mode::Normal };
        }
        AppAction::Save if matches!(app.mode, Mode::Normal | Mode::Entry | Mode::QuitConfirm) => {
            app.save_requested = true;
            app.save_in_place = false;
            app.save_as_requested = false;
        }
        AppAction::SaveAs if matches!(app.mode, Mode::Normal | Mode::Entry) => {
            app.save_requested = true;
            app.save_in_place = false;
            app.save_as_requested = true;
        }
        AppAction::BeginOpenPicker if app.mode == Mode::Normal => begin_open_picker(app),
        AppAction::PickerChar(c) if app.mode == Mode::OpenPicker => {
            app.open_picker_query.push(c);
            reset_picker_selection(app);
        }
        AppAction::PickerBackspace if app.mode == Mode::OpenPicker => {
            app.open_picker_query.pop();
            reset_picker_selection(app);
        }
        AppAction::PickerMove(delta) if app.mode == Mode::OpenPicker => {
            move_picker_selection(app, delta)
        }
        AppAction::PickerSubmit if app.mode == Mode::OpenPicker => submit_open_picker(app),
        AppAction::PickerCancel if app.mode == Mode::OpenPicker => cancel_open_picker(app),
        AppAction::OpenPath if app.mode == Mode::Normal => begin_open_path(app),
        AppAction::OpenPathChar(c) if app.mode == Mode::OpenPath => app.open_path_buffer.push(c),
        AppAction::OpenPathBackspace if app.mode == Mode::OpenPath => {
            app.open_path_buffer.pop();
        }
        AppAction::OpenPathCancel if app.mode == Mode::OpenPath => cancel_open_path(app),
        AppAction::OpenPathSubmit if app.mode == Mode::OpenPath => submit_open_path(app),
        AppAction::ConfirmOpen(false) if app.mode == Mode::OpenConfirm => cancel_open_confirm(app),
        AppAction::ConfirmOpen(true) if app.mode == Mode::OpenConfirm => confirm_open_discard(app),
        AppAction::ConfirmOpenSave if app.mode == Mode::OpenConfirm => confirm_open_save(app),
        AppAction::Quit if app.mode == Mode::Normal => request_quit(app),
        AppAction::ConfirmQuit(true) if app.mode == Mode::QuitConfirm => {
            app.quit_requested = true;
        }
        AppAction::ConfirmQuit(false) if app.mode == Mode::QuitConfirm => {
            app.mode = Mode::Normal;
            app.status = String::from("已取消退出");
        }
        AppAction::ConfirmQuitSave if app.mode == Mode::QuitConfirm => {
            app.save_requested = true;
            app.save_in_place = false;
            app.quit_after_save = true;
        }
        AppAction::ConfirmMove { delta }
            if app.mode == Mode::QuitConfirm || app.mode == Mode::OpenConfirm =>
        {
            let count = crate::app::confirm_options(app.mode).len();
            if count > 0 {
                let current = app.confirm_selected.min(count - 1) as isize;
                app.confirm_selected = (current + delta).rem_euclid(count as isize) as usize;
            }
        }
        AppAction::ConfirmActivate
            if app.mode == Mode::QuitConfirm || app.mode == Mode::OpenConfirm =>
        {
            if let Some((choice, _)) = crate::app::confirm_options(app.mode)
                .get(app.confirm_selected)
                .copied()
            {
                return apply_action_with_clipboard(
                    app,
                    crate::app::confirm_action(app.mode, choice),
                    clipboard,
                );
            }
        }
        AppAction::ConfirmQuitSaveInPlace if app.mode == Mode::QuitConfirm => {
            app.save_requested = true;
            app.save_in_place = true;
            app.quit_after_save = true;
        }
        AppAction::ToggleHelp if app.mode == Mode::Help => {
            app.mode = Mode::Normal;
        }
        AppAction::ToggleHelp if app.mode == Mode::Normal => {
            app.mode = Mode::Help;
        }
        AppAction::ToggleSpotlight if app.mode == Mode::Normal => {
            app.spotlight_enabled = !app.spotlight_enabled;
            app.status = if app.spotlight_enabled {
                String::from("聚光灯：开")
            } else {
                String::from("聚光灯：关")
            };
            app.save_settings();
        }
        AppAction::ToggleFreeze if app.mode == Mode::Normal => {
            if app.freeze_enabled {
                app.frozen_rows = app.cursor.row + 1;
                app.frozen_cols = app.cursor.col + 1;
            } else {
                app.freeze_enabled = true;
                app.frozen_rows = app.cursor.row + 1;
                app.frozen_cols = app.cursor.col + 1;
            }
            app.set_viewport(app.viewport_rows, app.viewport_cols);
            app.status = format!("已冻结 {} 行 / {} 列", app.frozen_rows, app.frozen_cols);
            app.save_settings();
        }
        AppAction::ClearFreeze if app.mode == Mode::Normal => {
            app.freeze_enabled = false;
            app.frozen_rows = 0;
            app.frozen_cols = 0;
            app.set_viewport(app.viewport_rows, app.viewport_cols);
            app.status = String::from("已清除冻结");
            app.save_settings();
        }
        AppAction::SortColumn { ascending } if app.mode == Mode::Normal => {
            let col = app.cursor.col;
            app.apply_sort(
                col,
                if ascending {
                    SortDirection::Ascending
                } else {
                    SortDirection::Descending
                },
            );
        }
        AppAction::ClearSort if app.mode == Mode::Normal => app.clear_sort(),
        AppAction::ClearView if app.mode == Mode::Normal => app.clear_view(),
        AppAction::FilterBegin if app.mode == Mode::Normal => {
            app.mode = Mode::Filter;
            app.filter_buffer.clear();
            app.caret_visible = true;
            app.status = format!(
                "筛选 {} 列（不区分大小写正则；Enter 应用，Esc 取消）:",
                crate::app::column_label(app.cursor.col)
            );
        }
        AppAction::FilterChar(c) if app.mode == Mode::Filter => {
            app.filter_buffer.push(c);
            app.caret_visible = true;
        }
        AppAction::FilterBackspace if app.mode == Mode::Filter => {
            app.filter_buffer.pop();
            app.caret_visible = true;
        }
        AppAction::FilterSubmit if app.mode == Mode::Filter => {
            let col = app.cursor.col;
            let pattern = app.filter_buffer.clone();
            match app.apply_filter(col, &pattern) {
                Ok(_) => {
                    app.mode = Mode::Normal;
                    if app.view.visible_rows == 0 {
                        app.status = format!("筛选 {col} 列 ~/{pattern}/ → 0 行（无匹配）");
                    }
                }
                Err(err) => app.status = format!("正则无效，请修改: {err}"),
            }
        }
        AppAction::FilterCancel if app.mode == Mode::Filter => {
            app.filter_buffer.clear();
            app.mode = Mode::Normal;
            app.caret_visible = false;
            app.status = String::from("已取消筛选输入");
        }
        AppAction::SearchBegin if app.mode == Mode::Normal => {
            app.mode = Mode::Search;
            app.search_buffer.clear();
            app.search_match_index = None;
            app.caret_visible = true;
            let scope = if app.search_all_sheets {
                "全部工作表"
            } else {
                "当前工作表"
            };
            app.status = format!("搜索（{scope}；Enter 循环命中，Tab 切换范围，Esc 取消）:");
        }
        AppAction::SearchNext if app.mode == Mode::Normal => cycle_search(app, false),
        AppAction::SearchPrev if app.mode == Mode::Normal => cycle_search(app, true),
        AppAction::ToggleSearchAllSheets if app.mode == Mode::Search => {
            app.search_all_sheets = !app.search_all_sheets;
            let scope = if app.search_all_sheets {
                "全部工作表"
            } else {
                "当前工作表"
            };
            let query = app.search_buffer.to_lowercase();
            let hits = if app.search_all_sheets {
                (0..app.workbook.sheets.len())
                    .map(|index| app.matches_in_sheet(index, &query).len())
                    .sum::<usize>()
            } else {
                app.matches_in_sheet(app.sheet_index, &query).len()
            };
            app.status = format!("搜索范围: {scope}（命中 {hits}）");
        }
        AppAction::SearchChar(c) if app.mode == Mode::Search => {
            app.search_buffer.push(c);
            app.caret_visible = true;
            let matches = app.search_matches();
            if matches.is_empty() {
                app.search_match_index = None;
                app.status = String::from("搜索：无命中");
            } else {
                app.search_match_index = Some(0);
                app.status = format!("搜索：{} 处命中", matches.len());
            }
        }
        AppAction::SearchBackspace if app.mode == Mode::Search => {
            app.search_buffer.pop();
            app.caret_visible = true;
            let matches = app.search_matches();
            if app.search_buffer.is_empty() {
                app.search_match_index = None;
                app.status = String::from("搜索（Enter 循环命中，Esc 取消）：");
            } else if matches.is_empty() {
                app.search_match_index = None;
                app.status = String::from("搜索：无命中");
            } else {
                app.search_match_index = Some(0);
                app.status = format!("搜索：{} 处命中", matches.len());
            }
        }
        AppAction::SearchSubmit if app.mode == Mode::Search => {
            // 提交关键字：开启命中高亮与 n/N 循环；有命中则跳转并退出输入态（vim `/` + Enter）
            let query = app.search_buffer.clone();
            app.commit_search(&query);
            if app.search_hit_count == 0 {
                // 无命中：留在输入态便于修改
                app.status = format!("搜索 /{query}/ 无命中（修改后重试，Esc 退出）");
            } else {
                app.mode = Mode::Normal;
                app.caret_visible = false;
                app.search_match_index = None;
                cycle_search(app, false);
            }
        }
        AppAction::SearchCancel if app.mode == Mode::Search => {
            app.search_buffer.clear();
            app.search_match_index = None;
            app.mode = Mode::Normal;
            app.caret_visible = false;
            app.status = String::from("已取消搜索");
        }
        AppAction::Undo if app.mode == Mode::Normal => app.undo()?,
        AppAction::ExportView if app.mode == Mode::Normal => export_current_view(app, clipboard),
        AppAction::CommandBegin if app.mode == Mode::Normal => {
            app.mode = Mode::Command;
            app.command_buffer.clear();
            app.caret_visible = true;
            app.status = String::from("命令（Enter 执行，Esc 取消；:help 查看全部）:");
        }
        AppAction::CommandChar(c) if app.mode == Mode::Command => {
            app.command_buffer.push(c);
            app.caret_visible = true;
        }
        AppAction::CommandBackspace if app.mode == Mode::Command => {
            app.command_buffer.pop();
            app.caret_visible = true;
        }
        AppAction::CommandCancel if app.mode == Mode::Command => {
            app.command_buffer.clear();
            app.mode = Mode::Normal;
            app.caret_visible = false;
            app.status = String::from("已取消命令输入");
        }
        AppAction::CommandSubmit if app.mode == Mode::Command => {
            let line = app.command_buffer.clone();
            app.command_buffer.clear();
            app.mode = Mode::Normal;
            app.caret_visible = false;
            execute_command(app, &line, clipboard)?;
        }
        AppAction::Redo if app.mode == Mode::Normal => app.redo()?,
        AppAction::CopyCell if app.mode == Mode::Normal => {
            let addr = app.cursor;
            let value = app
                .workbook
                .sheet(app.sheet_index)
                .ok_or(AppError::InvalidSheet(app.sheet_index))?
                .get(addr)
                .map_or("", str::as_ref);
            if let Err(e) = clipboard.set_text(value) {
                app.status = format!("复制失败：{e}");
            } else {
                app.status = format!("已复制 {}（{} 字符）", addr.to_a1(), value.len());
            }
        }
        AppAction::PasteCell if app.mode == Mode::Normal => {
            let value = match clipboard.get_text() {
                Ok(value) => value,
                Err(error) => {
                    app.status = format!("Key Ctrl+V：粘贴失败：读取剪贴板出错：{error}");
                    return Ok(());
                }
            };
            if let Err(error) = paste_tsv(app, &value, "Key Ctrl+V") {
                app.status = format!(
                    "Key Ctrl+V：剪贴板 {} 字节 · 粘贴失败：{error}",
                    value.len()
                );
            }
        }
        AppAction::Paste { text } if app.mode == Mode::Normal => {
            if let Err(error) = paste_tsv(app, &text, "Event::Paste") {
                app.status = format!(
                    "Event::Paste：剪贴板 {} 字节 · 粘贴失败：{error}",
                    text.len()
                );
            }
        }
        _ => {}
    }
    Ok(())
}

fn paste_tsv(app: &mut App, text: &str, source: &str) -> Result<(), AppError> {
    let values = crate::clipboard::parse_tsv(text);
    let Some(sheet) = app.workbook.sheet(app.sheet_index) else {
        return Err(AppError::InvalidSheet(app.sheet_index));
    };
    let height = values.len();
    let width = values.iter().map(Vec::len).max().unwrap_or(0);
    if app.cursor.row + height > sheet.rows || app.cursor.col + width > sheet.cols {
        return Err(AppError::PasteOutOfBounds);
    }
    let mut changes = Vec::new();
    for (row_offset, row) in values.iter().enumerate() {
        for (col_offset, value) in row.iter().enumerate() {
            let address = CellAddress {
                row: app.cursor.row + row_offset,
                col: app.cursor.col + col_offset,
            };
            let before = sheet.get(address).map_or_else(String::new, str::to_owned);
            if before != *value {
                changes.push(CellChange {
                    sheet_index: app.sheet_index,
                    address,
                    before,
                    value: value.clone(),
                });
            }
        }
    }
    if changes.is_empty() {
        app.status = format!(
            "{source}：剪贴板 {} 字节 · 区域 {height}x{width} · 无改动",
            text.len()
        );
        return Ok(());
    }
    for change in &changes {
        app.workbook
            .sheet_mut(change.sheet_index)
            .ok_or(AppError::InvalidSheet(change.sheet_index))?
            .set(change.address, change.value.clone());
        app.refresh_change_at(change.sheet_index, change.address);
    }
    app.undo_stack.push(CellChangeBatch {
        changes,
        appended_rows: 0,
    });
    app.redo_stack.clear();
    app.status = format!(
        "{source}：剪贴板 {} 字节 · 区域 {height}x{width} · 已写入 {}",
        text.len(),
        app.cursor.to_a1()
    );
    Ok(())
}

enum ActionClipboard {
    System(SystemClipboard),
    Noop,
}

impl Clipboard for ActionClipboard {
    fn set_text(&mut self, text: &str) -> Result<(), crate::clipboard::ClipboardError> {
        match self {
            Self::System(clipboard) => clipboard.set_text(text),
            Self::Noop => Ok(()),
        }
    }

    fn get_text(&mut self) -> Result<String, crate::clipboard::ClipboardError> {
        match self {
            Self::System(clipboard) => clipboard.get_text(),
            Self::Noop => Ok(String::new()),
        }
    }
}

/// 跳到指定单元格（含视图滚动与跳转动画）。
fn jump_to_cell(app: &mut App, address: CellAddress) {
    let previous = app.cursor;
    app.cursor = address;
    if app.cursor != previous {
        app.start_jump_animation(previous);
    }
    app.set_viewport(app.viewport_rows, app.viewport_cols);
}

/// 导出「当前视图」：含排序/筛选，懒加载表只导已物化行。
fn export_current_view(app: &mut App, clipboard: &mut dyn Clipboard) {
    let Some(source) = app.workbook_path().map(|path| path.to_path_buf()) else {
        app.status = String::from("导出失败：当前工作簿没有已知路径（请先 Ctrl+O 打开文件）");
        return;
    };
    let target = crate::export::default_export_path(&source);
    let (content, rows, cols) = crate::export::view_to_tsv(app);
    match crate::export::write_tsv_file(&content, &target) {
        Ok(bytes) => {
            let scope = if app.view_active() {
                "（含排序/筛选）"
            } else {
                ""
            };
            let clipboard_note = match clipboard.set_text(&content) {
                Ok(()) => "，内容已复制到剪贴板",
                Err(_) => "",
            };
            app.status = format!(
                "已导出{scope} {rows} 行 x {cols} 列（{bytes} 字节）-> {}{clipboard_note}",
                target.display()
            );
        }
        Err(err) => app.status = format!("导出失败: {err}"),
    }
}

/// 执行 `:` 命令（T2.7）。所有命令都复用现有能力，不另起一套实现。
fn execute_command(
    app: &mut App,
    line: &str,
    clipboard: &mut dyn Clipboard,
) -> Result<(), AppError> {
    let trimmed = line.trim();
    if trimmed.is_empty() {
        app.status = String::from("空命令（:help 查看全部）");
        return Ok(());
    }
    let (name, rest) = match trimmed.split_once(char::is_whitespace) {
        Some((name, rest)) => (name, rest.trim()),
        None => (trimmed, ""),
    };
    match name {
        "saveas" => {
            app.save_requested = true;
            app.save_in_place = false;
            app.save_as_requested = true;
            app.status = String::from(":saveas 主动另存为时间戳副本");
        }
        "w" => {
            app.save_requested = true;
            app.save_in_place = false;
            app.status = String::from(":w 时间戳另存（原文件不动；要原地覆盖用 :w!）");
        }
        "w!" => {
            app.save_requested = true;
            app.save_in_place = true;
            app.status = String::from(":w! 原地覆盖保存");
        }
        "wq" => {
            app.save_requested = true;
            app.save_in_place = false;
            app.quit_after_save = true;
            app.status = String::from(":wq 时间戳另存并退出（要原地覆盖用 :wq!）");
        }
        "wq!" => {
            app.save_requested = true;
            app.save_in_place = true;
            app.quit_after_save = true;
            app.status = String::from(":wq! 原地覆盖并退出");
        }
        "q" => request_quit(app),
        "q!" => {
            app.quit_requested = true;
        }
        "freeze" => match rest.parse::<usize>() {
            Ok(requested) => {
                let total = app.sheet_rows(app.sheet_index).unwrap_or(requested);
                let rows = requested.min(total);
                app.freeze_enabled = true;
                app.frozen_rows = rows;
                app.set_viewport(app.viewport_rows, app.viewport_cols);
                app.save_settings();
                app.status = format!("已冻结前 {rows} 行");
            }
            Err(_) => app.status = String::from(":freeze 需要行数，例如 :freeze 2"),
        },
        "sort" => {
            let mut col = app.cursor.col;
            let mut direction = SortDirection::Ascending;
            for token in rest.split_whitespace() {
                if token.eq_ignore_ascii_case("asc") {
                    direction = SortDirection::Ascending;
                } else if token.eq_ignore_ascii_case("desc") {
                    direction = SortDirection::Descending;
                } else if let Some(parsed) = column_index_from_label(token) {
                    col = parsed;
                } else {
                    app.status =
                        format!(":sort 无法识别的参数 {token}（用法 :sort [列] [asc|desc]）");
                    return Ok(());
                }
            }
            let cols = app.current_sheet_rows_cols()?.1;
            if col >= cols {
                app.status = format!(":sort 列 {} 超出范围（共 {cols} 列）", column_label(col));
                return Ok(());
            }
            app.apply_sort(col, direction);
        }
        "filter" => {
            if rest.is_empty() {
                app.status = String::from(":filter 需要正则，例如 :filter ^abc");
                return Ok(());
            }
            let col = app.cursor.col;
            if let Err(err) = app.apply_filter(col, rest) {
                app.status = format!("正则无效: {err}");
            }
        }
        "clear" => app.clear_view(),
        "filldown" => match rest.parse::<usize>() {
            Ok(count) => match app.fill_down(count) {
                Ok(applied) => app.status = format!("已向下填充 {applied} 行"),
                Err(message) => app.status = message,
            },
            Err(_) => app.status = String::from(":filldown 需要行数，例如 :filldown 10"),
        },
        "hide" => match app.hide_current_column() {
            Ok(message) => app.status = message,
            Err(message) => app.status = message,
        },
        "show" => app.status = app.show_all_columns(),
        "colmove" => {
            let mut tokens = rest.split_whitespace();
            let col = match tokens.next() {
                Some(token) => match column_index_from_label(token) {
                    Some(col) => col,
                    None => {
                        app.status = format!("无法识别的列名 {token}（用法 :colmove B -1）");
                        return Ok(());
                    }
                },
                None => {
                    app.status = String::from(":colmove 需要列名与偏移，例如 :colmove B -1");
                    return Ok(());
                }
            };
            let delta = match tokens.next().map(|token| token.parse::<isize>()) {
                Some(Ok(delta)) => delta,
                _ => {
                    app.status = String::from(":colmove 需要偏移，例如 :colmove B -1");
                    return Ok(());
                }
            };
            let previous = app.cursor.col;
            app.cursor.col = col;
            let message = app.move_current_column(delta);
            match message {
                Ok(message) => app.status = message,
                Err(message) => {
                    app.status = message;
                    app.cursor.col = previous;
                }
            }
        }
        "check" => {
            app.run_health_check();
        }
        "git" => {
            // T4.3：在当前文件所在仓库里查某个历史版本，解析成临时副本后打开
            if rest.is_empty() {
                app.status = String::from(":git 需要版本号，例如 :git HEAD 或 :git HEAD~1");
            } else {
                let origin = app
                    .git_origin()
                    .or_else(|| app.workbook_path())
                    .map(std::path::Path::to_path_buf);
                match origin {
                    Some(origin) => match crate::git_version::resolve(&origin, rest) {
                        Ok(version) => {
                            app.set_git_origin(&version.repo_root.join(&version.relative_path));
                            app.status = version.describe();
                            app.open_requested = Some(version.temp_path);
                        }
                        Err(err) => app.status = format!("{err}"),
                    },
                    None => app.status = String::from("还没有打开任何文件，无法查 git 历史"),
                }
            }
        }
        "header" => {
            let detection = app.detect_header();
            app.header_detection = Some(detection);
            if rest.eq_ignore_ascii_case("apply") {
                if detection.rows == 0 {
                    app.status = format!("{}，未改动冻结行", detection.describe());
                } else {
                    app.freeze_enabled = true;
                    app.frozen_rows = detection.rows;
                    app.set_viewport(app.viewport_rows, app.viewport_cols);
                    app.save_settings();
                    app.status =
                        format!("{}，已冻结前 {} 行", detection.describe(), detection.rows);
                }
            } else if rest.is_empty() {
                app.status = format!("{}（:header apply 一键冻结）", detection.describe());
            } else {
                app.status = format!(":header 只支持 apply，或省略参数仅检测（收到 {rest}）");
            }
        }
        "addrow" => add_row(app),
        "group" => {
            let mut tokens = rest.split_whitespace();
            match tokens.next() {
                None => {
                    app.status = String::from(":group count|sum|min|max [值列]，或 :group close")
                }
                Some("close") => {
                    app.status = if app.close_temp_sheet() {
                        String::from("已关闭分组结果表")
                    } else {
                        String::from("当前没有分组结果表")
                    };
                }
                Some(token) => match crate::group::AggKind::parse(token) {
                    None => app.status = format!("未知聚合 {token}（count/sum/min/max）"),
                    Some(agg) => {
                        let value_col = match tokens.next() {
                            Some(col_token) => match column_index_from_label(col_token) {
                                Some(col) => Some(col),
                                None => {
                                    app.status = format!("无法识别的列名 {col_token}");
                                    return Ok(());
                                }
                            },
                            None => None,
                        };
                        if let Err(err) = app.open_group_view(agg, value_col) {
                            app.status = format!("分组失败：{err}");
                        }
                    }
                },
            }
        }
        "sheets" => app.begin_sheet_picker(),
        "sheet" => {
            if rest.eq_ignore_ascii_case("close") {
                match app.close_current_sheet() {
                    Ok(message) => app.status = message,
                    Err(message) => app.status = message,
                }
            } else {
                match app.switch_sheet_by_token(rest) {
                    Ok(message) => app.status = message,
                    Err(message) => app.status = format!("{message}（:sheets 查看列表）"),
                }
            }
        }
        "export" => export_current_view(app, clipboard),
        "goto" => match CellAddress::from_a1(rest) {
            Some(address) => jump_to(app, address)?,
            None => app.status = String::from(":goto 需要 A1 形式地址，例如 :goto C3"),
        },
        "help" => {
            app.mode = Mode::Help;
            app.status = String::from("命令列表见帮助面板");
        }
        other => {
            app.status = format!("未知命令: {other}（:help 查看可用命令）");
        }
    }
    Ok(())
}

/// 在已提交搜索的命中之间循环（vim 的 n / N）；跨表命中会自动切换工作表。
fn cycle_search(app: &mut App, backward: bool) {
    if app.search_query.is_empty() {
        app.status = String::from("没有可循环的搜索（先按 / 或 Ctrl+F）");
        return;
    }
    let hits = app.committed_matches();
    if hits.is_empty() {
        app.status = format!("搜索 /{}/ 无命中", app.search_query);
        return;
    }
    let sheet = app.sheet_index;
    let cursor = app.cursor;
    let index = if backward {
        hits.iter()
            .rposition(|(s, a)| (*s, a.row, a.col) < (sheet, cursor.row, cursor.col))
            .unwrap_or(hits.len() - 1)
    } else {
        hits.iter()
            .position(|(s, a)| (*s, a.row, a.col) > (sheet, cursor.row, cursor.col))
            .unwrap_or(0)
    };
    let (target_sheet, address) = hits[index];
    let prev_sheet = app.sheet_index;
    let prev_cursor = app.cursor;
    app.sheet_index = target_sheet;
    app.cursor = address;
    if clamp_cursor_to_sheet(app).is_err() {
        app.status = String::from("搜索跳转失败");
        return;
    }
    if target_sheet == prev_sheet && prev_cursor != address {
        app.start_jump_animation(prev_cursor);
    }
    app.set_viewport(app.viewport_rows, app.viewport_cols);
    let sheet_note = if target_sheet != prev_sheet {
        format!("（切到第 {} 个工作表）", target_sheet + 1)
    } else {
        String::new()
    };
    app.status = format!(
        "搜索 /{}/ 命中 {}/{} at {}{}",
        app.search_query,
        index + 1,
        hits.len(),
        address.to_a1(),
        sheet_note
    );
}

fn move_cursor(app: &mut App, row_delta: isize, col_delta: isize) -> Result<(), AppError> {
    let (rows, cols) = app.current_sheet_rows_cols()?;
    // 排序/筛选生效时按「可视顺序」上下移动（行号显示的是数据行号，便于回溯）。
    let row = if row_delta != 0 && app.view_active() {
        app.step_visual_row(app.cursor.row, row_delta)
    } else {
        app.cursor
            .row
            .saturating_add_signed(row_delta)
            .min(rows - 1)
    };
    let col = app
        .cursor
        .col
        .saturating_add_signed(col_delta)
        .min(cols - 1)
        // 右移也受「数据右边界 + 10 列」限制（Excel 的 16384 列空区不该能走进去）
        .min(app.col_scroll_limit());
    app.cursor = CellAddress { row, col };
    app.set_viewport(app.viewport_rows, app.viewport_cols);
    Ok(())
}

fn jump_to(app: &mut App, addr: CellAddress) -> Result<(), AppError> {
    let (rows, cols) = app.current_sheet_rows_cols()?;
    let previous = app.cursor;
    app.cursor = CellAddress {
        row: addr.row.min(rows - 1),
        col: addr.col.min(cols - 1),
    };
    if app.cursor != previous {
        app.start_jump_animation(previous);
    }
    app.set_viewport(app.viewport_rows, app.viewport_cols);
    Ok(())
}

fn page_move(app: &mut App, row_delta: isize) -> Result<(), AppError> {
    page_move_by(app, row_delta, false)
}

fn page_move_by(app: &mut App, row_delta: isize, half: bool) -> Result<(), AppError> {
    let (rows, _) = app.current_sheet_rows_cols()?;
    let mut page = if app.frozen_rows > 0 {
        (app.viewport_rows.saturating_sub(app.frozen_rows)).max(1) as isize
    } else {
        app.viewport_rows.max(1) as isize
    };
    if half {
        page = ((page + 1) / 2).max(1);
    }
    let step = row_delta.signum() * if half { (page + 1) / 2 } else { page };
    let previous = app.cursor;
    app.cursor.row = app.cursor.row.saturating_add_signed(step).min(rows - 1);
    if app.cursor != previous {
        app.start_jump_animation(previous);
    }
    app.set_viewport(app.viewport_rows, app.viewport_cols);
    Ok(())
}

fn jump_to_row(app: &mut App, row: usize) -> Result<(), AppError> {
    let previous = app.cursor;
    app.cursor.row = row;
    if app.cursor != previous {
        app.start_jump_animation(previous);
    }
    app.set_viewport(app.viewport_rows, app.viewport_cols);
    Ok(())
}

fn switch_sheet_next(app: &mut App) -> Result<(), AppError> {
    let count = app.workbook.sheets.len();
    if count == 0 {
        return Ok(());
    }
    let next = (app.sheet_index + 1) % count;
    app.goto_sheet(next).map_err(AppError::SheetSwitch)?;
    Ok(())
}

fn switch_sheet_previous(app: &mut App) -> Result<(), AppError> {
    let count = app.workbook.sheets.len();
    if count == 0 {
        return Ok(());
    }
    let previous = if app.sheet_index == 0 {
        count - 1
    } else {
        app.sheet_index - 1
    };
    app.goto_sheet(previous).map_err(AppError::SheetSwitch)?;
    Ok(())
}

/// 把「A1」或「表名!A1」定位成光标位置（Scanner / AI / 脚本用，T4.2）。
///
/// 支持：`C5`、`Sheet1!C5`、`'我的 表'!C5`；表名也可用 1 基序号。越界地址会被夹到表内。
pub fn goto_target(app: &mut App, target: &str) -> Result<String, String> {
    let trimmed = target.trim();
    if trimmed.is_empty() {
        return Err(String::from("--goto 需要 A1 或 表名!A1"));
    }
    let (sheet_ref, cell_ref) = match trimmed.rsplit_once('!') {
        Some((sheet, cell)) => (Some(sheet.trim()), cell.trim()),
        None => (None, trimmed),
    };

    let mut notes: Vec<String> = Vec::new();
    if let Some(sheet_ref) = sheet_ref {
        let sheet_ref = sheet_ref.trim_matches(|c| c == '\'' || c == '"');
        if !sheet_ref.is_empty() {
            notes.push(app.switch_sheet_by_token(sheet_ref)?);
        }
    }

    let address = CellAddress::from_a1(cell_ref)
        .ok_or_else(|| format!("单元格地址不合法：{cell_ref}（要 A1 形式）"))?;
    app.cursor = address;
    clamp_cursor_to_sheet(app).map_err(|err| err.to_string())?;
    app.set_viewport(app.viewport_rows, app.viewport_cols);
    app.ensure_cursor_visible();

    let sheet_name = app
        .workbook
        .sheet(app.sheet_index)
        .map(|sheet| sheet.name.clone())
        .unwrap_or_default();
    let message = match notes.last() {
        Some(note) if !note.is_empty() => {
            format!("{note}，并定位到 {sheet_name}!{}", app.cursor)
        }
        _ => format!("已定位到 {sheet_name}!{}", app.cursor),
    };
    app.status = message.clone();
    Ok(message)
}

/// 用字面文本搜索并跳到第一处命中（Scanner / AI / 脚本用，T4.2）。
pub fn find_literal(app: &mut App, text: &str) -> Result<usize, String> {
    let trimmed = text.trim();
    if trimmed.is_empty() {
        return Err(String::from("--find 的文本不能为空"));
    }
    app.commit_search(trimmed);
    // CLI / 脚本场景下命中可能在任何一张表：默认跨表找（TUI 里 Tab 可切回单表）
    app.search_all_sheets = true;
    let hits = app.committed_matches();
    if hits.is_empty() {
        app.status = format!("未找到「{trimmed}」");
        return Ok(0);
    }
    let (target_sheet, address) = hits[0];
    let switched = target_sheet != app.sheet_index;
    if switched {
        app.goto_sheet(target_sheet)?;
    }
    app.cursor = address;
    if clamp_cursor_to_sheet(app).is_err() {
        return Err(String::from("搜索跳转失败"));
    }
    app.set_viewport(app.viewport_rows, app.viewport_cols);
    app.ensure_cursor_visible();
    let sheet_note = if switched {
        format!("（切到第 {} 个工作表）", target_sheet + 1)
    } else {
        String::new()
    };
    app.status = format!(
        "找到 {} 处「{trimmed}」，已跳到第 1 处{sheet_note}（n/N 循环）",
        hits.len()
    );
    Ok(hits.len())
}

fn clamp_cursor_to_sheet(app: &mut App) -> Result<(), AppError> {
    let (rows, cols) = app.current_sheet_rows_cols()?;
    app.cursor.row = app.cursor.row.min(rows - 1);
    app.cursor.col = app.cursor.col.min(cols - 1);
    app.row_offset = app.row_offset.min(rows.saturating_sub(1));
    app.col_offset = app.col_offset.min(cols.saturating_sub(1));
    app.set_viewport(app.viewport_rows, app.viewport_cols);
    Ok(())
}

fn begin_open_path(app: &mut App) {
    app.mode = Mode::OpenPath;
    app.open_path_buffer.clear();
    app.status = String::from("Open file path:");
}

fn begin_open_picker(app: &mut App) {
    app.open_picker_requested = true;
    app.status = String::from("正在扫描工作簿…");
}

fn cancel_open_picker(app: &mut App) {
    app.mode = Mode::Normal;
    app.open_picker_query.clear();
    app.open_picker_selected = 0;
    app.status = String::from("已取消打开");
}

fn submit_open_picker(app: &mut App) {
    let selected = {
        let filtered = app.filtered_candidates();
        filtered.get(app.open_picker_selected).cloned().cloned()
    };
    let Some(candidate) = selected else {
        app.status = String::from("No workbook matched query");
        return;
    };
    request_open_path(app, candidate.absolute_path);
}

fn request_open_path(app: &mut App, open_path: PathBuf) {
    if app.dirty {
        app.mode = Mode::OpenConfirm;
        app.open_confirm_path = Some(open_path);
        app.confirm_selected = 0;
        app.status = String::from(
            "有未保存改动：1/s 另存为后打开 · 2/y 放弃并打开 · 3/n 返回 · ↑↓/j/k + Enter",
        );
        return;
    }
    app.mode = Mode::Normal;
    app.open_requested = Some(open_path);
    app.status = String::from("正在打开工作簿…");
}

fn move_picker_selection(app: &mut App, delta: isize) {
    let count = app.filtered_candidates().len();
    if count == 0 {
        app.open_picker_selected = 0;
        return;
    }
    let max_index = count - 1;
    app.open_picker_selected = app
        .open_picker_selected
        .saturating_add_signed(delta)
        .min(max_index);
}

fn reset_picker_selection(app: &mut App) {
    app.open_picker_selected = 0;
}

fn cancel_open_path(app: &mut App) {
    app.mode = Mode::Normal;
    app.open_path_buffer.clear();
    app.status = String::from("已取消打开");
}

fn submit_open_path(app: &mut App) {
    let open_path = PathBuf::from(app.open_path_buffer.trim());
    app.open_path_buffer.clear();
    if open_path.as_os_str().is_empty() {
        app.mode = Mode::Normal;
        app.status = String::from("已取消打开");
        return;
    }
    request_open_path(app, open_path);
}

fn cancel_open_confirm(app: &mut App) {
    app.mode = Mode::Normal;
    app.open_confirm_path = None;
    app.status = String::from("已取消打开");
}

fn confirm_open_discard(app: &mut App) {
    app.mode = Mode::Normal;
    app.clear_dirty_and_changes();
    app.open_requested = app.open_confirm_path.take();
    app.status = String::from("正在打开工作簿…");
}

fn confirm_open_save(app: &mut App) {
    app.mode = Mode::Normal;
    app.save_requested = true;
    app.save_in_place = false;
    app.open_after_save = app.open_confirm_path.take();
}

fn request_quit(app: &mut App) {
    if app.dirty {
        app.mode = Mode::QuitConfirm;
        app.confirm_selected = 0;
        app.status = String::from(
            "有未保存改动：1/s 另存并退出 · 2/S 覆盖并退出 · 3/y 放弃 · 4/n 返回 · ↑↓/j/k + Enter",
        );
        return;
    }
    app.quit_requested = true;
}

/// 词字符：字母数字（含中文）与下划线；其余算分隔符
fn is_word_char(c: char) -> bool {
    c.is_alphanumeric() || c == '_'
}

/// `:addrow`：在数据表末尾追加一行，`#` 列自动填 max+1。只做受限版本——
/// 排序/筛选视图、临时表、未加载完的懒加载表、含 Table/筛选/合并等结构的 sheet 一律拒绝。
fn add_row(app: &mut App) {
    if app.is_temp_sheet() {
        app.status = String::from(":addrow 不能用于只读临时表");
        return;
    }
    if app.view_active() {
        app.status = String::from(":addrow 前请先取消排序/筛选（\\ 清除）");
        return;
    }
    let sheet_index = app.sheet_index;
    let Some(sheet) = app.workbook.sheet(sheet_index) else {
        return;
    };
    if sheet.loaded_rows() < sheet.rows {
        app.status = String::from(":addrow 需要整表已加载完成，请等加载结束或用 Excel");
        return;
    }
    let (rows, name) = (sheet.rows, sheet.name.clone());
    if let Some(path) = app.workbook_path() {
        match crate::io::check_append_allowed(path, &name, rows) {
            Ok(None) => {}
            Ok(Some(reason)) => {
                app.status = format!(":addrow 已拒绝：{reason}");
                return;
            }
            Err(err) => {
                app.status = format!(":addrow 无法检查工作表结构：{err}");
                return;
            }
        }
    }
    let new_row = rows;
    let next_id = (crate::blame::ROW_DATA_START..rows)
        .filter_map(|r| {
            sheet
                .get(CellAddress { row: r, col: 0 })
                .and_then(|v| v.trim().parse::<i64>().ok())
        })
        .max()
        .map(|m| m + 1);
    let Some(sheet) = app.workbook.sheet_mut(sheet_index) else {
        return;
    };
    sheet.append_blank_rows(1);
    let mut changes = Vec::new();
    if let Some(id) = next_id {
        let address = CellAddress {
            row: new_row,
            col: 0,
        };
        sheet.set(address, id.to_string());
        changes.push(CellChange {
            sheet_index,
            address,
            before: String::new(),
            value: id.to_string(),
        });
    }
    app.undo_stack.push(CellChangeBatch {
        changes: changes.clone(),
        appended_rows: 1,
    });
    app.redo_stack.clear();
    for change in &changes {
        app.refresh_change_at(change.sheet_index, change.address);
    }
    app.dirty = true;
    app.cursor = CellAddress {
        row: new_row,
        col: usize::from(next_id.is_some()).min(
            app.current_sheet_rows_cols()
                .map_or(0, |(_, c)| c.saturating_sub(1)),
        ),
    };
    app.set_viewport(app.viewport_rows, app.viewport_cols);
    app.status = format!(
        "已追加第 {} 行{}（别的 sheet 里写死的范围引用不会自动扩展）",
        new_row + 1,
        next_id.map_or_else(String::new, |id| format!("，# = {id}"))
    );
}
