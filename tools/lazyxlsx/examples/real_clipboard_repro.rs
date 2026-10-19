use crossterm::event::{Event, KeyCode, KeyEvent, KeyEventKind, KeyEventState, KeyModifiers};
use lazyxlsx::app::{apply_action_with_clipboard, App, Mode};
use lazyxlsx::clipboard::{Clipboard, SystemClipboard};
use lazyxlsx::input::{map_event, GridGeometry};
use lazyxlsx::model::{SheetModel, WorkbookModel};

fn main() -> Result<(), Box<dyn std::error::Error>> {
    let mut app = App::new(WorkbookModel {
        sheets: vec![SheetModel {
            name: String::from("Sheet1"),
            rows: 3,
            cols: 3,
            cells: vec![vec![String::from("before"); 3]; 3],
            active_cell: None,
            top_left_cell: None,
        }],
        active_sheet_index: 0,
    })?;
    let event = Event::Key(KeyEvent {
        code: KeyCode::Char('v'),
        modifiers: KeyModifiers::CONTROL,
        kind: KeyEventKind::Press,
        state: KeyEventState::NONE,
    });
    let action = map_event(event, Mode::Normal, grid());
    println!("EVENT_ACTION={action:?}");

    let mut clipboard = SystemClipboard;
    let raw = clipboard.get_text()?;
    println!(
        "CLIPBOARD_ESC={}",
        raw.replace('\r', "<CR>")
            .replace('\n', "<LF>")
            .replace('\t', "<TAB>")
    );
    println!("CLIPBOARD_BYTES={:?}", raw.as_bytes());
    apply_action_with_clipboard(
        &mut app,
        action.ok_or("Ctrl+V was not mapped")?,
        &mut clipboard,
    )?;
    println!("STATUS={}", app.status);
    println!("CELL_A1={}", app.workbook.sheets[0].cells[0][0]);
    println!("CELL_B1={}", app.workbook.sheets[0].cells[0][1]);
    println!("UNDO_BATCHES={}", app.undo_stack.len());
    Ok(())
}

fn grid() -> GridGeometry {
    GridGeometry {
        x: 0,
        y: 0,
        row_header_width: 6,
        col_width: 10,
        col_widths: [10; 256],
        col_ids: std::array::from_fn(|i| i),
        row_height: 1,
        visible_rows: 3,
        visible_cols: 3,
        frozen_rows: 0,
        frozen_cols: 0,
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
