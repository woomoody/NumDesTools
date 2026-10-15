use crate::app::{App, AppError};
use crate::model::{CellChange, CellChangeBatch};

pub fn begin_edit(app: &mut App) -> Result<(), AppError> {
    // 视图态排序与编辑语义冲突（编辑按下标定位），进入编辑前先复位排序。
    let had_sort = app.sort_active();
    if had_sort {
        app.clear_sort();
    }
    let sheet = app
        .workbook
        .sheet(app.sheet_index)
        .ok_or(AppError::InvalidSheet(app.sheet_index))?;
    app.edit_buffer = sheet
        .get(app.cursor)
        .map_or_else(String::new, str::to_owned);
    app.edit_caret = app.edit_buffer.chars().count();
    app.caret_visible = true;
    app.mode = crate::app::Mode::Insert;
    app.status = if had_sort {
        format!("Editing {}（已复位排序）", app.cursor)
    } else {
        format!("Editing {}", app.cursor)
    };
    Ok(())
}

pub fn commit_edit(app: &mut App) -> Result<(), AppError> {
    let sheet = app
        .workbook
        .sheet_mut(app.sheet_index)
        .ok_or(AppError::InvalidSheet(app.sheet_index))?;

    let previous = sheet
        .get(app.cursor)
        .map_or_else(String::new, str::to_owned);
    let new_value = app.edit_buffer.clone();
    if previous != new_value {
        sheet.set(app.cursor, new_value.clone());
        let change = CellChange {
            sheet_index: app.sheet_index,
            address: app.cursor,
            before: previous.clone(),
            value: new_value,
        };
        app.undo_stack.push(CellChangeBatch {
            changes: vec![change.clone()],
        });
        app.redo_stack.clear();
        app.refresh_change(app.cursor);
        app.status = format!("Updated {}", app.cursor);
    } else {
        app.status = String::from("No changes");
    }
    app.edit_buffer.clear();
    app.edit_caret = 0;
    Ok(())
}

pub fn cancel_edit(app: &mut App) {
    app.edit_buffer.clear();
    app.edit_caret = 0;
    app.status = String::from("Edit canceled");
}
