use crate::app::{App, AppError};
use crate::model::{CellChange, CellChangeBatch};

pub fn begin_edit(app: &mut App) -> Result<(), AppError> {
    // 分组结果等临时表是只读视图，不允许编辑（避免改动写回源文件）
    if app.is_temp_sheet() {
        app.status =
            String::from("分组结果是只读临时表（Ctrl+E 导出，:group close 关闭后回到数据表）");
        return Ok(());
    }
    // 公式单元格：允许编辑但明确提示会覆盖公式
    let formula_note = app.cursor_is_formula();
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
    app.status = match (had_sort, formula_note) {
        (true, true) => format!(
            "Editing {}（已复位排序；该单元格是公式，保存会覆盖公式）",
            app.cursor
        ),
        (true, false) => format!("Editing {}（已复位排序）", app.cursor),
        (false, true) => format!(
            "Editing {}（公式单元格：保存后公式会被替换为当前值）",
            app.cursor
        ),
        (false, false) => format!("Editing {}", app.cursor),
    };
    Ok(())
}

pub fn commit_edit(app: &mut App) -> Result<bool, AppError> {
    // 类型感知：列有类型提示时先校验输入，不通过就留在编辑态让用户改
    if let Err(reason) = app.validate_value_for_column(app.cursor.col, &app.edit_buffer) {
        app.status = reason;
        return Ok(false);
    }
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
    Ok(true)
}

pub fn cancel_edit(app: &mut App) {
    app.edit_buffer.clear();
    app.edit_caret = 0;
    app.status = String::from("Edit canceled");
}
