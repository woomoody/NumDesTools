use lazyxlsx::app::{apply_action_with_clipboard, App, AppAction, Mode};
use lazyxlsx::clipboard::{parse_tsv, Clipboard, ClipboardError};
use lazyxlsx::model::{CellAddress, SheetModel, WorkbookModel};

#[derive(Default)]
struct FakeClipboard {
    value: String,
}

struct FailingClipboard;

impl Clipboard for FailingClipboard {
    fn set_text(&mut self, _text: &str) -> Result<(), ClipboardError> {
        Ok(())
    }

    fn get_text(&mut self) -> Result<String, ClipboardError> {
        Err(ClipboardError::Command(String::from(
            "clipboard unavailable",
        )))
    }
}

impl Clipboard for FakeClipboard {
    fn set_text(&mut self, text: &str) -> Result<(), ClipboardError> {
        self.value = text.to_owned();
        Ok(())
    }

    fn get_text(&mut self) -> Result<String, ClipboardError> {
        Ok(self.value.clone())
    }
}

fn app() -> App {
    App::new(WorkbookModel {
        sheets: vec![SheetModel {
            name: String::from("Sheet1"),
            rows: 3,
            cols: 3,
            cells: vec![
                vec![String::from("before"), String::from("old-b"), String::new()],
                vec![String::from("old-c"), String::from("old-d"), String::new()],
                vec![String::new(), String::new(), String::new()],
            ],
            active_cell: None,
            top_left_cell: None,
        }],
        active_sheet_index: 0,
    })
    .expect("app")
}

#[test]
fn normal_copy_writes_current_cell_as_plain_text() {
    let mut app = app();
    let mut clipboard = FakeClipboard::default();

    apply_action_with_clipboard(&mut app, AppAction::CopyCell, &mut clipboard).expect("copy");

    assert_eq!(clipboard.value, "before");
    assert_eq!(app.mode, Mode::Normal);
}

#[test]
fn normal_copy_shows_address_and_content_length_in_status() {
    let mut app = app();
    let mut clipboard = FakeClipboard::default();

    apply_action_with_clipboard(&mut app, AppAction::CopyCell, &mut clipboard).expect("copy");

    assert_eq!(app.status, "Copied A1 (6 chars)");
    assert_eq!(clipboard.value, "before");
}

#[test]
fn normal_copy_shows_status_for_empty_cell() {
    let mut app = app();
    app.cursor = CellAddress { row: 2, col: 2 };
    let mut clipboard = FakeClipboard::default();

    apply_action_with_clipboard(&mut app, AppAction::CopyCell, &mut clipboard).expect("copy");

    assert_eq!(app.status, "Copied C3 (0 chars)");
    assert_eq!(clipboard.value, "");
}

#[test]
fn normal_paste_commits_one_edit_with_baseline_marker() {
    let mut app = app();
    let mut clipboard = FakeClipboard {
        value: String::from("after"),
    };

    apply_action_with_clipboard(&mut app, AppAction::PasteCell, &mut clipboard).expect("paste");

    assert_eq!(app.mode, Mode::Normal);
    assert_eq!(app.workbook.sheets[0].cells[0][0], "after");
    assert_eq!(app.undo_stack.len(), 1);
    assert_eq!(app.changes[0].before, "before");
    assert_eq!(app.changes[0].value, "after");
}

#[test]
fn tsv_parser_preserves_a_two_by_two_batch_and_empty_cells() {
    assert_eq!(
        parse_tsv("a\t\r\nc\td\r\n"),
        vec![
            vec![String::from("a"), String::new()],
            vec![String::from("c"), String::from("d")],
        ]
    );
}

#[test]
fn tsv_parser_preserves_excel_crlf_empty_fields_and_trailing_tabs() {
    assert_eq!(
        parse_tsv("a\tb\r\nc\td\r\n"),
        vec![
            vec![String::from("a"), String::from("b")],
            vec![String::from("c"), String::from("d")],
        ]
    );
    assert_eq!(
        parse_tsv("a\t\t\r\n\tb\t\r\n"),
        vec![
            vec![String::from("a"), String::new(), String::new()],
            vec![String::new(), String::from("b"), String::new()],
        ]
    );
}

#[test]
fn tsv_parser_keeps_empty_rows_and_rectangularizes_short_rows() {
    assert_eq!(
        parse_tsv("a\tb\r\n\r\nc\r\n"),
        vec![
            vec![String::from("a"), String::from("b")],
            vec![String::new(), String::new()],
            vec![String::from("c"), String::new()],
        ]
    );
}

#[test]
fn normal_paste_updates_rectangular_batch_as_one_undo_unit() {
    let mut app = app();
    let mut clipboard = FakeClipboard {
        value: String::from("A\t\r\nC\tD"),
    };

    apply_action_with_clipboard(&mut app, AppAction::PasteCell, &mut clipboard).expect("paste");

    assert_eq!(app.workbook.sheets[0].cells[0][0], "A");
    assert_eq!(app.workbook.sheets[0].cells[0][1], "");
    assert_eq!(app.workbook.sheets[0].cells[1][0], "C");
    assert_eq!(app.workbook.sheets[0].cells[1][1], "D");
    assert_eq!(app.undo_stack.len(), 1);

    app.undo().expect("undo paste");
    assert_eq!(app.workbook.sheets[0].cells[0][0], "before");
    assert_eq!(app.workbook.sheets[0].cells[0][1], "old-b");
    assert_eq!(app.workbook.sheets[0].cells[1][0], "old-c");
    assert_eq!(app.workbook.sheets[0].cells[1][1], "old-d");

    app.redo().expect("redo paste");
    assert_eq!(app.workbook.sheets[0].cells[0][0], "A");
    assert_eq!(app.workbook.sheets[0].cells[0][1], "");
    assert_eq!(app.workbook.sheets[0].cells[1][0], "C");
    assert_eq!(app.workbook.sheets[0].cells[1][1], "D");
}

#[test]
fn normal_copy_then_excel_crlf_paste_uses_one_atomic_undo_batch() {
    let mut app = app();
    let mut clipboard = FakeClipboard::default();

    apply_action_with_clipboard(&mut app, AppAction::CopyCell, &mut clipboard).expect("copy");
    clipboard.value = String::from("a\tb\r\nc\td\r\n");
    apply_action_with_clipboard(&mut app, AppAction::PasteCell, &mut clipboard).expect("paste");

    assert_eq!(app.workbook.sheets[0].cells[0][0], "a");
    assert_eq!(app.workbook.sheets[0].cells[0][1], "b");
    assert_eq!(app.workbook.sheets[0].cells[1][0], "c");
    assert_eq!(app.workbook.sheets[0].cells[1][1], "d");
    assert_eq!(app.undo_stack.len(), 1);
    assert_eq!(
        app.status,
        "Key Ctrl+V | clipboard 10 bytes | grid 2x2 | Pasted at A1"
    );
}

#[test]
fn normal_paste_rejects_out_of_bounds_without_partial_changes() {
    let mut app = app();
    let mut clipboard = FakeClipboard {
        value: String::from("1\t2\t3\t4"),
    };

    apply_action_with_clipboard(&mut app, AppAction::PasteCell, &mut clipboard)
        .expect("paste failure should become status");

    assert!(app
        .status
        .contains("Paste failed: paste range is out of bounds"));
    assert_eq!(app.workbook.sheets[0].cells[0][0], "before");
    assert!(app.undo_stack.is_empty());
}

#[test]
fn normal_paste_reports_clipboard_failure_without_leaving_normal_mode() {
    let mut app = app();
    let mut clipboard = FailingClipboard;

    apply_action_with_clipboard(&mut app, AppAction::PasteCell, &mut clipboard)
        .expect("paste failure should become status");

    assert_eq!(app.mode, Mode::Normal);
    assert_eq!(
        app.status,
        "Key Ctrl+V | Paste failed: clipboard read error: clipboard command failed: clipboard unavailable"
    );
    assert!(!app.dirty);
}

#[test]
fn normal_paste_shows_dimensions_and_target_address_in_status() {
    let mut app = app();
    let mut clipboard = FakeClipboard {
        value: String::from("A\t\r\nC\tD"),
    };

    apply_action_with_clipboard(&mut app, AppAction::PasteCell, &mut clipboard).expect("paste");

    assert_eq!(
        app.status,
        "Key Ctrl+V | clipboard 7 bytes | grid 2x2 | Pasted at A1"
    );
    assert_eq!(app.workbook.sheets[0].cells[0][0], "A");
    assert_eq!(app.undo_stack.len(), 1);
}

#[test]
fn normal_paste_reports_no_changes_when_data_is_identical() {
    let mut app = app();
    let mut clipboard = FakeClipboard {
        value: String::from("before"),
    };

    apply_action_with_clipboard(&mut app, AppAction::PasteCell, &mut clipboard).expect("paste");

    assert_eq!(
        app.status,
        "Key Ctrl+V | clipboard 6 bytes | grid 1x1 | No changes"
    );
    assert!(app.undo_stack.is_empty());
    assert!(!app.dirty);
}
