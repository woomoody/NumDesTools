use crossterm::event::{Event, KeyCode, KeyEvent, KeyEventKind, KeyModifiers};

#[test]
fn tui_event_boundary_dispatches_ctrl_v_and_bracketed_paste_in_normal_mode() {
    let mut app = sample_app();
    let mut clipboard = FakeClipboard {
        value: String::from("lazyxlsx-cell"),
    };

    tui::handle_event(&mut app, ctrl_v_event(), test_grid(), &mut clipboard).expect("Ctrl+V event");
    assert_eq!(app.workbook.sheets[0].cells[0][0], "lazyxlsx-cell");
    assert!(app
        .status
        .starts_with("Key Ctrl+V：剪贴板 13 字节 · 区域 1x1 · 已写入"));

    app.cursor = CellAddress { row: 1, col: 0 };
    tui::handle_event(
        &mut app,
        Event::Paste(String::from("a\tb\r\nc\td")),
        test_grid(),
        &mut clipboard,
    )
    .expect("bracketed paste event");
    assert_eq!(app.workbook.sheets[0].cells[1][0], "a");
    assert_eq!(app.workbook.sheets[0].cells[1][1], "b");
    assert_eq!(app.workbook.sheets[0].cells[2][0], "c");
    assert_eq!(app.workbook.sheets[0].cells[2][1], "d");
    assert!(app
        .status
        .starts_with("Event::Paste：剪贴板 8 字节 · 区域 2x2 · 已写入"));
}
use lazyxlsx::app::{apply_action, apply_action_with_clipboard, App, AppAction, Mode};
use lazyxlsx::clipboard::{Clipboard, ClipboardError};
use lazyxlsx::file_picker::{scan_xlsx_files, CandidateFile};
use lazyxlsx::input::{map_event, GridGeometry};
use lazyxlsx::model::{CellAddress, CellChange, SheetModel, WorkbookModel};
use lazyxlsx::tui;
use lazyxlsx::tui::view::{cell_style, diff_segments, DiffKind};
use ratatui::backend::TestBackend;
use ratatui::Terminal;
use std::fs;
use std::path::PathBuf;
use tempfile::TempDir;

fn sample_app() -> App {
    let workbook = WorkbookModel {
        sheets: vec![
            SheetModel {
                name: String::from("S1"),
                rows: 3,
                cols: 3,
                cells: vec![
                    vec![String::from("A1"), String::new(), String::new()],
                    vec![String::new(), String::new(), String::new()],
                    vec![String::new(), String::new(), String::new()],
                ],
                active_cell: None,
                top_left_cell: None,
            },
            SheetModel {
                name: String::from("S2"),
                rows: 2,
                cols: 2,
                cells: vec![
                    vec![String::new(), String::new()],
                    vec![String::new(), String::new()],
                ],
                active_cell: None,
                top_left_cell: None,
            },
        ],
        active_sheet_index: 0,
    };
    App::new(workbook).expect("app")
}

#[test]
fn move_bounds_and_sheet_switch() {
    let mut app = sample_app();
    apply_action(
        &mut app,
        AppAction::Move {
            row_delta: -1,
            col_delta: -1,
        },
    )
    .expect("move");
    assert_eq!(app.cursor, CellAddress { row: 0, col: 0 });

    apply_action(
        &mut app,
        AppAction::Move {
            row_delta: 99,
            col_delta: 99,
        },
    )
    .expect("move2");
    assert_eq!(app.cursor, CellAddress { row: 2, col: 2 });

    apply_action(&mut app, AppAction::SheetNext).expect("next");
    assert_eq!(app.sheet_index, 1);
    assert_eq!(app.cursor, CellAddress { row: 1, col: 1 });

    apply_action(&mut app, AppAction::SheetPrevious).expect("prev");
    assert_eq!(app.sheet_index, 0);
}

#[test]
fn large_jumps_use_edges_and_start_animation_only_for_large_moves() {
    let mut app = large_app();
    app.set_viewport(8, 3);

    apply_action(
        &mut app,
        AppAction::Move {
            row_delta: 0,
            col_delta: 1,
        },
    )
    .expect("arrow move");
    assert!(app.jump_animation.is_none());

    apply_action(&mut app, AppAction::LastRow).expect("last row");
    assert_eq!(app.cursor.row, 79);
    assert!(app.jump_animation.is_some());
    assert_cursor_maps_to_rendered_grid(&app);

    for _ in 0..app.jump_animation_duration_ticks() {
        app.tick();
    }
    assert!(app.jump_animation.is_none());

    apply_action(&mut app, AppAction::FirstRow).expect("first row");
    assert_eq!(app.cursor.row, 0);
    assert!(app.jump_animation.is_some());
}

#[test]
fn address_jump_clamps_and_keeps_viewport_valid_with_freeze_on_and_off() {
    let mut app = large_app();
    app.set_viewport(8, 3);

    apply_action(&mut app, AppAction::JumpToAddress(String::from("B62131"))).expect("address jump");
    assert_eq!(app.cursor, CellAddress { row: 79, col: 1 });
    assert_cursor_maps_to_rendered_grid(&app);

    apply_action(&mut app, AppAction::ToggleFreeze).expect("disable freeze");
    apply_action(&mut app, AppAction::JumpToAddress(String::from("A1")))
        .expect("address jump to first cell");
    assert_eq!(app.cursor, CellAddress { row: 0, col: 0 });
    assert_cursor_maps_to_rendered_grid(&app);
}

#[test]
fn non_frozen_move_right_keeps_cursor_in_visible_columns() {
    let mut app = large_app();
    app.freeze_enabled = false;
    app.frozen_rows = 0;
    app.set_viewport(6, 3);

    apply_action(
        &mut app,
        AppAction::Move {
            row_delta: 0,
            col_delta: 7,
        },
    )
    .expect("move right");

    assert_eq!(app.cursor.col, 7);
    assert!(
        app.cursor.col >= app.col_offset && app.cursor.col < app.col_offset + app.viewport_cols,
        "cursor col {} is outside columns {}..{}",
        app.cursor.col,
        app.col_offset,
        app.col_offset + app.viewport_cols
    );
}

#[test]
fn page_move_and_freeze_toggle_keep_cursor_mapped_to_rendered_coordinates() {
    let mut app = large_app();
    app.set_viewport(8, 3);
    assert_cursor_maps_to_rendered_grid(&app);

    apply_action(&mut app, AppAction::Page { row_delta: 1 }).expect("page down");
    assert_cursor_maps_to_rendered_grid(&app);
    apply_action(
        &mut app,
        AppAction::Move {
            row_delta: 2,
            col_delta: 2,
        },
    )
    .expect("move");
    assert_cursor_maps_to_rendered_grid(&app);

    apply_action(&mut app, AppAction::ToggleFreeze).expect("disable freeze");
    assert_cursor_maps_to_rendered_grid(&app);
    apply_action(
        &mut app,
        AppAction::Move {
            row_delta: 0,
            col_delta: 6,
        },
    )
    .expect("move right without freeze");
    assert_cursor_maps_to_rendered_grid(&app);

    apply_action(&mut app, AppAction::ToggleFreeze).expect("enable freeze");
    assert_cursor_maps_to_rendered_grid(&app);
    apply_action(&mut app, AppAction::Page { row_delta: -1 }).expect("page up");
    assert_cursor_maps_to_rendered_grid(&app);
}

#[test]
fn table_geometry_counts_borders_and_header_in_freeze_modes() {
    let mut app = large_app();
    let mut terminal = Terminal::new(TestBackend::new(80, 20)).expect("terminal");

    let mut geometry = None;
    terminal
        .draw(|frame| geometry = Some(tui::draw(frame, &app)))
        .expect("draw frozen grid");
    let geometry = geometry.expect("frozen geometry");
    assert_eq!(geometry.visible_rows, 13);
    assert_eq!(geometry.frozen_rows, 4);
    assert_eq!(app.data_viewport_rows_for(geometry.visible_rows), 9);

    app.freeze_enabled = false;
    app.frozen_rows = 0;
    let mut geometry = None;
    terminal
        .draw(|frame| geometry = Some(tui::draw(frame, &app)))
        .expect("draw unfrozen grid");
    let geometry = geometry.expect("unfrozen geometry");
    assert_eq!(geometry.visible_rows, 13);
    assert_eq!(geometry.frozen_rows, 0);
    assert_eq!(app.data_viewport_rows_for(geometry.visible_rows), 13);
}

#[test]
fn repeated_down_and_page_down_keep_cursor_inside_rendered_body() {
    for freeze_enabled in [true, false] {
        let mut app = large_app();
        app.freeze_enabled = freeze_enabled;
        app.frozen_rows = if freeze_enabled { 4 } else { 0 };
        app.set_viewport(13, 5);

        for _ in 0..100 {
            apply_action(
                &mut app,
                AppAction::Move {
                    row_delta: 1,
                    col_delta: 0,
                },
            )
            .expect("move down");
            assert_cursor_maps_to_body(&app, 13);
        }
        assert_eq!(app.cursor.row, 79);

        for _ in 0..100 {
            apply_action(&mut app, AppAction::Page { row_delta: -1 }).expect("page up");
            assert_cursor_maps_to_body(&app, 13);
        }
        for _ in 0..100 {
            apply_action(&mut app, AppAction::Page { row_delta: 1 }).expect("page down");
            assert_cursor_maps_to_body(&app, 13);
        }
        assert_eq!(app.cursor.row, 79);
    }
}

#[test]
fn ordinary_arrow_moves_do_not_start_animation_or_old_cell_trail() {
    let mut app = large_app();
    assert!(app.movement_trail.is_none());

    apply_action(
        &mut app,
        AppAction::Move {
            row_delta: 0,
            col_delta: 1,
        },
    )
    .expect("move right");
    assert!(app.movement_trail.is_none());
    assert!(app.jump_animation.is_none());

    apply_action(
        &mut app,
        AppAction::Move {
            row_delta: 1,
            col_delta: 0,
        },
    )
    .expect("move down");
    assert!(app.movement_trail.is_none());
    assert!(app.jump_animation.is_none());
}

#[test]
fn spotlight_toggle_updates_state_without_changing_picker_or_save_state() {
    let mut app = sample_app();
    assert!(app.spotlight_enabled);
    apply_action(&mut app, AppAction::ToggleSpotlight).expect("toggle spotlight");
    assert!(!app.spotlight_enabled);
    assert!(!app.save_requested);
    assert_eq!(app.mode, Mode::Normal);
    apply_action(&mut app, AppAction::ToggleSpotlight).expect("toggle spotlight back");
    assert!(app.spotlight_enabled);
}

#[test]
fn workbook_settings_load_and_toggle_are_path_local() {
    let temp = TempDir::new().expect("tempdir");
    let config_path = temp.path().join("settings.json");
    let workbook_a = temp.path().join("a.xlsx");
    let workbook_b = temp.path().join("b.xlsx");
    fs::write(&workbook_a, b"").expect("workbook a");
    fs::write(&workbook_b, b"").expect("workbook b");

    let mut app =
        App::new_with_settings(sample_app().workbook, Some(config_path.clone())).expect("app");
    app.set_workbook_path(&workbook_a);
    apply_action(&mut app, AppAction::ToggleSpotlight).expect("toggle spotlight");
    apply_action(&mut app, AppAction::ClearFreeze).expect("clear freeze");

    let app_b =
        App::new_with_settings(sample_app().workbook, Some(config_path.clone())).expect("app b");
    assert!(app_b.spotlight_enabled);
    assert!(app_b.freeze_enabled);

    let mut app_a =
        App::new_with_settings(sample_app().workbook, Some(config_path)).expect("app a");
    app_a.set_workbook_path(&workbook_a);
    assert!(!app_a.spotlight_enabled);
    assert!(!app_a.freeze_enabled);
    assert_eq!(app_a.frozen_rows, 0);
    assert_eq!(app_a.frozen_cols, 0);
}

#[test]
fn edit_commit_cancel_dirty_and_quit_flow() {
    let mut app = sample_app();
    apply_action(&mut app, AppAction::BeginEdit).expect("begin");
    assert_eq!(app.mode, Mode::Insert);
    apply_action(&mut app, AppAction::Backspace).expect("bs");
    apply_action(&mut app, AppAction::EditChar('X')).expect("type");
    apply_action(&mut app, AppAction::CommitEdit).expect("commit");
    assert_eq!(app.mode, Mode::Normal);
    assert!(app.dirty);
    assert_eq!(app.workbook.sheets[0].cells[0][0], String::from("AX"));

    apply_action(&mut app, AppAction::BeginEdit).expect("begin2");
    apply_action(&mut app, AppAction::EditChar('!')).expect("type2");
    apply_action(&mut app, AppAction::CancelEdit).expect("cancel");
    assert_eq!(app.mode, Mode::Normal);
    assert_eq!(app.workbook.sheets[0].cells[0][0], String::from("AX"));

    apply_action(&mut app, AppAction::Quit).expect("quit");
    assert_eq!(app.mode, Mode::QuitConfirm);
    apply_action(&mut app, AppAction::ConfirmQuit(false)).expect("cancel quit");
    assert_eq!(app.mode, Mode::Normal);
}

#[test]
fn edit_caret_moves_and_inserts_at_character_position() {
    let mut app = sample_app();
    apply_action(&mut app, AppAction::BeginEdit).expect("begin");
    apply_action(&mut app, AppAction::EditLeft).expect("left");
    apply_action(&mut app, AppAction::EditChar('X')).expect("insert");

    assert_eq!(app.edit_buffer, "AX1");
    assert_eq!(app.edit_caret, 2);
}

#[test]
fn edit_backspace_removes_character_before_caret() {
    let mut app = sample_app();
    apply_action(&mut app, AppAction::BeginEdit).expect("begin");
    apply_action(&mut app, AppAction::EditLeft).expect("left");
    apply_action(&mut app, AppAction::Backspace).expect("backspace");

    assert_eq!(app.edit_buffer, "1");
    assert_eq!(app.edit_caret, 0);
}

#[test]
fn edit_delete_removes_character_at_caret() {
    let mut app = sample_app();
    apply_action(&mut app, AppAction::BeginEdit).expect("begin");
    apply_action(&mut app, AppAction::EditLeft).expect("left");
    apply_action(&mut app, AppAction::Delete).expect("delete");

    assert_eq!(app.edit_buffer, "A");
    assert_eq!(app.edit_caret, 1);
}

#[test]
fn edit_history_tracks_before_current_and_clears_marker_on_edit_back() {
    let mut app = sample_app();
    apply_action(&mut app, AppAction::BeginEdit).expect("begin");
    apply_action(&mut app, AppAction::Backspace).expect("backspace");
    apply_action(&mut app, AppAction::EditChar('X')).expect("type");
    assert_eq!(app.edit_comparison(), Some(("A1", "AX")));
    apply_action(&mut app, AppAction::CommitEdit).expect("commit");
    assert_eq!(app.changes.len(), 1);
    apply_action(&mut app, AppAction::BeginEdit).expect("begin edit back");
    app.edit_buffer = String::from("A1");
    apply_action(&mut app, AppAction::CommitEdit).expect("commit edit back");
    assert!(app.changes.is_empty());
}

#[test]
fn edit_status_comparison_is_the_only_edit_line_and_tracks_live_current() {
    let mut app = sample_app();
    apply_action(&mut app, AppAction::BeginEdit).expect("begin edit");
    app.edit_buffer = String::from("A2");

    assert_eq!(app.edit_comparison(), Some(("A1", "A2")));
    assert_eq!(app.edit_status_line(), "原值：A1 ｜ 现值：A2");
}

#[test]
fn edit_comparison_uses_baseline_not_workbook_for_previously_changed_cell() {
    // Regression: editing a cell that was already changed but not saved
    // must show the original baseline as "before", not the current live value.
    let mut app = sample_app();
    // First edit: change A1 from "A1" to "AX"
    apply_action(&mut app, AppAction::BeginEdit).expect("begin first edit");
    app.edit_buffer = String::from("AX");
    apply_action(&mut app, AppAction::CommitEdit).expect("commit first edit");
    assert_eq!(app.workbook.sheets[0].cells[0][0], "AX");
    assert!(app.dirty);

    // Second edit: re-enter edit on same cell without saving
    // Before must still be the baseline "A1", not the workbook "AX"
    apply_action(&mut app, AppAction::BeginEdit).expect("begin second edit");
    assert_eq!(
        app.edit_comparison(),
        Some(("A1", "AX")),
        "before should be baseline A1, not workbook AX"
    );
    assert_eq!(app.edit_status_line(), "原值：A1 ｜ 现值：AX");

    // Typing more updates the Current side, before stays baseline
    app.edit_buffer = String::from("AX!");
    assert_eq!(
        app.edit_comparison(),
        Some(("A1", "AX!")),
        "before stays A1, current updates to AX!"
    );

    // Cancel: no model changes, no history
    apply_action(&mut app, AppAction::CancelEdit).expect("cancel second edit");
    assert_eq!(app.workbook.sheets[0].cells[0][0], "AX");
    assert_eq!(
        app.undo_stack.len(),
        1,
        "only the first edit is in undo history"
    );
}

#[test]
fn edit_diff_segments_highlight_changed_characters() {
    let segments = diff_segments("alpha", "alps");
    assert_eq!(segments[0].kind, DiffKind::Unchanged);
    assert_eq!(segments[0].text, "alp");
    assert_eq!(segments[1].kind, DiffKind::Before);
    assert_eq!(segments[1].text, "ha");
    assert_eq!(segments[2].kind, DiffKind::Current);
    assert_eq!(segments[2].text, "s");
}

#[test]
fn current_line_styles_unchanged_and_added_characters_as_a_pair() {
    let mut app = sample_app();
    app.mode = Mode::Insert;
    app.edit_buffer = String::from("A2");
    app.edit_caret = 2;
    app.status = String::from("Editing A1");

    let mut terminal = Terminal::new(TestBackend::new(80, 20)).expect("terminal");
    terminal
        .draw(|frame| {
            tui::draw(frame, &app);
        })
        .expect("draw");
    let buffer = terminal.backend().buffer();
    let screen = (0..buffer.area().height)
        .map(|y| {
            (0..buffer.area().width)
                .map(|x| buffer.get(x, y).symbol())
                .collect::<String>()
        })
        .collect::<Vec<_>>();
    let current_y = (0..buffer.area().height)
        .find(|&y| screen[y as usize].contains('现'))
        .unwrap_or_else(|| panic!("没找到「现值」行，实际画面:\n{}", screen.join("\n")));
    let current_x = (0..buffer.area().width)
        .find(|&x| buffer.get(x, current_y).symbol() == "现")
        .expect("现值 标签起点");
    assert_eq!(
        buffer.get(current_x + 6, current_y).fg,
        ratatui::style::Color::Gray
    );
    assert_eq!(
        buffer.get(current_x + 7, current_y).fg,
        ratatui::style::Color::Green
    );
}

#[test]
fn multi_edit_undo_redo_and_new_edit_invalidate_redo() {
    let mut app = sample_app();
    for value in ['X', 'Y'] {
        apply_action(&mut app, AppAction::BeginEdit).expect("begin");
        app.edit_buffer = value.to_string();
        apply_action(&mut app, AppAction::CommitEdit).expect("commit");
    }
    apply_action(&mut app, AppAction::Undo).expect("undo y");
    assert_eq!(app.workbook.sheets[0].cells[0][0], "X");
    apply_action(&mut app, AppAction::Undo).expect("undo x");
    assert_eq!(app.workbook.sheets[0].cells[0][0], "A1");
    apply_action(&mut app, AppAction::Redo).expect("redo x");
    assert_eq!(app.workbook.sheets[0].cells[0][0], "X");
    apply_action(&mut app, AppAction::BeginEdit).expect("begin new edit");
    app.edit_buffer = String::from("Z");
    apply_action(&mut app, AppAction::CommitEdit).expect("commit new edit");
    assert!(app.redo_stack.is_empty());
}

#[test]
fn clear_dirty_and_changes_resets_save_baseline_and_history() {
    let mut app = sample_app();
    apply_action(&mut app, AppAction::BeginEdit).expect("begin");
    app.edit_buffer = String::from("saved");
    apply_action(&mut app, AppAction::CommitEdit).expect("commit");
    app.clear_dirty_and_changes();
    assert!(!app.dirty);
    assert!(app.changes.is_empty());
    assert!(app.undo_stack.is_empty());
    assert!(app.redo_stack.is_empty());
}

#[test]
fn full_page_navigation_uses_all_data_rows_and_keeps_cursor_stable() {
    let mut app = large_app();
    app.set_viewport(8, 3);
    let selected = app.cursor;

    apply_action(&mut app, AppAction::FullPage { row_delta: 1 }).expect("full page down");
    assert_eq!(app.cursor.col, selected.col);
    assert_eq!(app.cursor.row, 4);

    apply_action(&mut app, AppAction::FullPage { row_delta: -1 }).expect("full page up");
    assert_eq!(app.cursor, selected);
}

#[test]
fn open_picker_filter_and_selection_submit_without_dirty_requests_open() {
    let mut app = sample_app();
    app.begin_open_picker(
        &PathBuf::from(r"C:\root"),
        vec![
            picker_candidate("a/report.xlsx"),
            picker_candidate("b/sales_2026.xlsx"),
        ],
    );

    assert_eq!(app.mode, Mode::OpenPicker);
    apply_action(&mut app, AppAction::PickerChar('s')).expect("query s");
    apply_action(&mut app, AppAction::PickerChar('2')).expect("query 2");
    apply_action(&mut app, AppAction::PickerChar('6')).expect("query 6");

    let filtered = app.filtered_candidates();
    assert_eq!(filtered.len(), 1);
    assert_eq!(
        filtered[0].relative_path,
        PathBuf::from("b").join("sales_2026.xlsx")
    );

    apply_action(&mut app, AppAction::PickerMove(1)).expect("move down clamped");
    assert_eq!(app.open_picker_selected, 0);
    apply_action(&mut app, AppAction::PickerSubmit).expect("submit picker");

    assert_eq!(app.mode, Mode::Normal);
    let request = app.take_open_request().expect("open request path");
    assert_eq!(
        request,
        PathBuf::from(r"C:\root").join("b").join("sales_2026.xlsx")
    );
}

#[test]
fn open_picker_dirty_flow_supports_cancel_discard_and_save() {
    let mut app = sample_app();
    app.dirty = true;
    app.begin_open_picker(
        &PathBuf::from(r"C:\root"),
        vec![picker_candidate("pick/dirty.xlsx")],
    );

    apply_action(&mut app, AppAction::PickerSubmit).expect("submit picker");
    assert_eq!(app.mode, Mode::OpenConfirm);

    apply_action(&mut app, AppAction::ConfirmOpen(false)).expect("cancel open");
    assert_eq!(app.mode, Mode::Normal);
    assert!(app.take_open_request().is_none());

    app.mode = Mode::OpenPicker;
    apply_action(&mut app, AppAction::PickerSubmit).expect("submit picker second");
    apply_action(&mut app, AppAction::ConfirmOpen(true)).expect("discard then open");
    assert!(!app.dirty);
    let discard_request = app.take_open_request().expect("discard open path");
    assert_eq!(
        discard_request,
        PathBuf::from(r"C:\root").join("pick").join("dirty.xlsx")
    );

    app.dirty = true;
    app.mode = Mode::OpenPicker;
    app.begin_open_picker(
        &PathBuf::from(r"C:\root"),
        vec![picker_candidate("pick/dirty2.xlsx")],
    );
    apply_action(&mut app, AppAction::PickerSubmit).expect("submit picker third");
    apply_action(&mut app, AppAction::ConfirmOpenSave).expect("save then open");
    assert!(app.save_requested);
    assert_eq!(
        app.pending_open_after_save()
            .expect("pending open after save")
            .to_path_buf(),
        PathBuf::from(r"C:\root").join("pick").join("dirty2.xlsx")
    );
}

#[test]
fn begin_open_picker_action_sets_request_flag_and_cancel_clears_mode() {
    let mut app = sample_app();
    apply_action(&mut app, AppAction::BeginOpenPicker).expect("begin open picker");
    assert!(app.take_open_picker_request());
    assert!(!app.take_open_picker_request());

    app.begin_open_picker(&PathBuf::from(r"C:\root"), vec![]);
    apply_action(&mut app, AppAction::PickerCancel).expect("cancel picker");
    assert_eq!(app.mode, Mode::Normal);
}

#[test]
fn no_arg_init_scans_cwd_and_opens_picker() {
    let temp = TempDir::new().expect("tempdir");
    let root = temp.path();

    fs::create_dir_all(root.join("sub")).expect("mkdir sub");
    fs::write(root.join("report.xlsx"), b"test").expect("write xlsx");
    fs::write(root.join("sub").join("deep.xlsx"), b"test").expect("write xlsx");

    let candidates = scan_xlsx_files(root).expect("scan xlsx");
    let mut app = placeholder_app();
    app.begin_open_picker(root, candidates);

    assert_eq!(app.mode, Mode::OpenPicker);
    assert_eq!(app.open_picker_candidates.len(), 2);
    assert_eq!(app.open_picker_root.as_deref(), Some(root));
    assert!(app.status.contains("选择工作簿"));
}

#[test]
fn no_arg_init_empty_cwd_shows_empty_picker() {
    let temp = TempDir::new().expect("tempdir");
    let root = temp.path();

    let candidates = scan_xlsx_files(root).expect("scan xlsx");
    let mut app = placeholder_app();
    app.begin_open_picker(root, candidates);

    assert_eq!(app.mode, Mode::OpenPicker);
    assert!(app.open_picker_candidates.is_empty());
}

fn placeholder_app() -> App {
    App::new(WorkbookModel {
        sheets: vec![SheetModel {
            name: String::from("placeholder"),
            rows: 1,
            cols: 1,
            cells: vec![vec![String::new()]],
            active_cell: None,
            top_left_cell: None,
        }],
        active_sheet_index: 0,
    })
    .expect("app")
}

fn large_app() -> App {
    App::new(WorkbookModel {
        sheets: vec![SheetModel {
            name: String::from("large"),
            rows: 80,
            cols: 40,
            cells: vec![vec![String::new(); 40]; 80],
            active_cell: None,
            top_left_cell: None,
        }],
        active_sheet_index: 0,
    })
    .expect("large app")
}

fn assert_cursor_maps_to_rendered_grid(app: &App) {
    let frozen_rows = app.effective_frozen_rows();
    let data_rows = app.data_viewport_rows();
    let visual_row = if app.cursor.row < frozen_rows {
        app.cursor.row
    } else {
        assert!(app.cursor.row >= app.row_offset);
        app.cursor.row - app.row_offset + frozen_rows
    };
    assert!(visual_row < frozen_rows + data_rows);
    assert!(app.cursor.col >= app.col_offset);
    assert!(app.cursor.col < app.col_offset + app.viewport_cols);
}

fn assert_cursor_maps_to_body(app: &App, rendered_body_rows: usize) {
    let frozen_rows = app.effective_frozen_rows();
    let visual_row = if app.cursor.row < frozen_rows {
        app.cursor.row
    } else {
        assert!(app.cursor.row >= app.row_offset);
        app.cursor.row - app.row_offset + frozen_rows
    };
    assert!(visual_row < rendered_body_rows);
    assert!(app.cursor.col >= app.col_offset);
    assert!(app.cursor.col < app.col_offset + app.viewport_cols);
}

#[test]
fn search_finds_matching_cell_and_jumps_to_it() {
    let mut app = search_app();
    apply_action(&mut app, AppAction::SearchBegin).expect("begin search");
    assert_eq!(app.mode, Mode::Search);
    // Type "target" — matches B2 (row 1, col 1)
    for ch in "target".chars() {
        apply_action(&mut app, AppAction::SearchChar(ch)).expect("search char");
    }
    assert_eq!(app.mode, Mode::Search);
    assert_eq!(app.search_buffer, "target");
    let matches = app.search_matches();
    assert_eq!(matches.len(), 2, "should find 'target' at B2 and D4");
    assert_eq!(
        app.search_match_index,
        Some(0),
        "should start at first match"
    );
    // Enter 提交：跳转到自光标起的首个命中并退出输入态（vim 风格，n/N 立即可用）
    apply_action(&mut app, AppAction::SearchSubmit).expect("search submit");
    assert_eq!(app.mode, Mode::Normal);
    assert_eq!(app.cursor, CellAddress { row: 1, col: 1 });
    assert_eq!(app.search_query, "target");
    assert_eq!(app.search_hit_count, 2);
    // n 前进到第二个命中
    apply_action(&mut app, AppAction::SearchNext).expect("search next");
    assert_eq!(app.cursor, CellAddress { row: 3, col: 3 });
    // n 再前进回绕到第一个命中
    apply_action(&mut app, AppAction::SearchNext).expect("search next wrap");
    assert_eq!(app.cursor, CellAddress { row: 1, col: 1 });
    // N 反向回绕到最后一个命中
    apply_action(&mut app, AppAction::SearchPrev).expect("search prev");
    assert_eq!(app.cursor, CellAddress { row: 3, col: 3 });
}

#[test]
fn search_with_no_match_shows_status() {
    let mut app = search_app();
    apply_action(&mut app, AppAction::SearchBegin).expect("begin search");
    for ch in "zzzzz".chars() {
        apply_action(&mut app, AppAction::SearchChar(ch)).expect("search char");
    }
    assert!(app.search_matches().is_empty());
    assert_eq!(app.search_match_index, None);
    assert!(app.status.contains("无命中"), "status: {}", app.status);
    // Enter with no match does nothing, stays in search mode
    apply_action(&mut app, AppAction::SearchSubmit).expect("submit with no match");
    assert_eq!(app.mode, Mode::Search);
}

#[test]
fn search_esc_cancels_and_returns_to_normal() {
    let mut app = search_app();
    apply_action(&mut app, AppAction::SearchBegin).expect("begin search");
    assert_eq!(app.mode, Mode::Search);
    for ch in "target".chars() {
        apply_action(&mut app, AppAction::SearchChar(ch)).expect("search char");
    }
    apply_action(&mut app, AppAction::SearchCancel).expect("cancel search");
    assert_eq!(app.mode, Mode::Normal);
    assert!(app.search_buffer.is_empty());
}

#[test]
fn search_backspace_rebuilds_results() {
    let mut app = search_app();
    apply_action(&mut app, AppAction::SearchBegin).expect("begin search");
    for ch in "target_".chars() {
        apply_action(&mut app, AppAction::SearchChar(ch)).expect("search char");
    }
    assert_eq!(
        app.search_matches().len(),
        1,
        "only target_value matches target_"
    );
    apply_action(&mut app, AppAction::SearchBackspace).expect("backspace");
    assert_eq!(app.search_buffer, "target");
    assert_eq!(app.search_matches().len(), 2, "both match target");
    apply_action(&mut app, AppAction::SearchBackspace).expect("backspace 2");
    assert_eq!(app.search_buffer, "targe");
    assert_eq!(app.search_matches().len(), 2);
    apply_action(&mut app, AppAction::SearchBackspace).expect("backspace 3");
    assert_eq!(app.search_buffer, "targ");
    assert_eq!(app.search_matches().len(), 2, "both contain targ");
}

#[test]
fn search_caret_starts_visible_and_blinks_in_search_mode() {
    let mut app = search_app();
    apply_action(&mut app, AppAction::SearchBegin).expect("begin search");
    assert!(app.caret_visible);
    for _ in 0..lazyxlsx::app::CARET_BLINK_TICKS {
        app.tick();
    }
    assert!(!app.caret_visible);
}

#[test]
fn search_caret_renders_after_query_and_disappears_when_hidden() {
    let mut app = search_app();
    app.mode = Mode::Search;
    app.search_buffer = String::from("hello");
    app.caret_visible = true;
    let mut terminal = Terminal::new(TestBackend::new(80, 20)).expect("terminal");
    terminal
        .draw(|frame| {
            tui::draw(frame, &app);
        })
        .expect("draw");
    let rendered = format!("{:?}", terminal.backend().buffer());
    assert!(rendered.contains("关键词：hello▏"));

    app.caret_visible = false;
    terminal
        .draw(|frame| {
            tui::draw(frame, &app);
        })
        .expect("draw hidden");
    let rendered = format!("{:?}", terminal.backend().buffer());
    assert!(!rendered.contains("关键词：hello▏"));
}

fn search_app() -> App {
    App::new(WorkbookModel {
        sheets: vec![SheetModel {
            name: String::from("Sheet1"),
            rows: 5,
            cols: 5,
            cells: vec![
                vec![
                    "alpha".into(),
                    "beta".into(),
                    "gamma".into(),
                    "delta".into(),
                    "".into(),
                ],
                vec!["".into(), "target".into(), "".into(), "".into(), "".into()],
                vec![
                    "foo".into(),
                    "bar".into(),
                    "baz".into(),
                    "".into(),
                    "".into(),
                ],
                vec![
                    "".into(),
                    "".into(),
                    "".into(),
                    "target_value".into(),
                    "".into(),
                ],
                vec!["".into(), "".into(), "".into(), "".into(), "".into()],
            ],
            active_cell: None,
            top_left_cell: None,
        }],
        active_sheet_index: 0,
    })
    .expect("search app")
}

#[test]
fn insert_mode_renders_before_and_current_lines_in_status_area() {
    let mut app = sample_app();
    // Enter Insert mode with A1="A1" baseline, edit_buffer="A2"
    app.mode = Mode::Insert;
    app.edit_buffer = String::from("A2");
    app.edit_caret = 2;
    app.status = String::from("Editing A1");

    let mut terminal = Terminal::new(TestBackend::new(80, 20)).expect("terminal");
    terminal
        .draw(|frame| {
            tui::draw(frame, &app);
        })
        .expect("draw");

    let buffer = terminal.backend().buffer();
    let rendered = format!("{buffer:?}");
    assert!(
        rendered.contains("原值："),
        "编辑态必须在状态区渲染「原值」行，实际:\n{rendered}"
    );
    assert!(
        rendered.contains("现值："),
        "编辑态必须在状态区渲染「现值」行，实际:\n{rendered}"
    );
    // Verify the actual values from baseline (A1) and edit_buffer (A2)
    assert!(
        rendered.contains("原值：A1"),
        "原值行应显示 baseline 的 'A1'，实际:\n{rendered}"
    );
    assert!(
        rendered.contains("现值：A2"),
        "现值行应显示 edit_buffer 的 'A2'（不含光标），实际:\n{rendered}"
    );
}

#[test]
fn caret_starts_visible() {
    let app = sample_app();
    assert!(app.caret_visible, "caret should start visible");
}

#[test]
fn caret_blinks_after_moderate_tick_interval_in_insert_mode() {
    let mut app = sample_app();
    app.mode = Mode::Insert;
    assert!(app.caret_visible);
    for _ in 0..(lazyxlsx::app::CARET_BLINK_TICKS - 1) {
        app.tick();
        assert!(app.caret_visible);
    }
    app.tick();
    assert!(!app.caret_visible);
    for _ in 0..lazyxlsx::app::CARET_BLINK_TICKS {
        app.tick();
    }
    assert!(app.caret_visible);
}

#[test]
fn caret_stays_false_in_normal_mode() {
    let mut app = sample_app();
    assert_eq!(app.mode, Mode::Normal);
    // Multiple ticks in Normal mode should keep caret_visible false
    for _ in 0..5 {
        app.tick();
        assert!(
            !app.caret_visible,
            "caret must be false in Normal mode after tick"
        );
    }
}

#[test]
fn caret_goes_false_on_enter_normal_from_insert() {
    let mut app = sample_app();
    app.mode = Mode::Insert;
    app.tick();
    // Now in Insert mode, caret just toggled. Switch to Normal.
    app.mode = Mode::Normal;
    app.tick();
    assert!(
        !app.caret_visible,
        "caret must be false after switching to Normal mode and ticking"
    );
}

#[test]
fn caret_does_not_inject_character_into_rendered_cell_text() {
    let mut app = sample_app();
    app.mode = Mode::Insert;
    app.edit_buffer = String::from("A2");
    app.edit_caret = 1;
    app.status = String::from("Editing A1");
    app.caret_visible = true;

    let mut terminal = Terminal::new(TestBackend::new(80, 20)).expect("terminal");
    terminal
        .draw(|frame| {
            tui::draw(frame, &app);
        })
        .expect("draw");

    let buffer = terminal.backend().buffer();
    let rendered = format!("{buffer:?}");
    // 「现值」行必须原样显示 edit_buffer，不得注入光标字符
    assert!(
        rendered.contains("现值：A▏2"),
        "现值行应在 A 与 2 之间显示软件光标，实际:\n{}",
        rendered
    );
    assert!(rendered.contains("现值：A▏2"));
}

#[test]
fn caret_does_not_render_in_current_line_when_hidden() {
    let mut app = sample_app();
    app.mode = Mode::Insert;
    app.edit_buffer = String::from("A2");
    app.status = String::from("Editing A1");
    app.caret_visible = false;

    let mut terminal = Terminal::new(TestBackend::new(80, 20)).expect("terminal");
    terminal
        .draw(|frame| {
            tui::draw(frame, &app);
        })
        .expect("draw");

    let buffer = terminal.backend().buffer();
    let rendered = format!("{buffer:?}");
    assert!(
        rendered.contains("现值：A2"),
        "编辑态应显示「现值：A2」，实际:\n{rendered}"
    );
    assert!(
        !rendered.contains('▏'),
        "rendered output must not contain caret character ▏, got:\n{}",
        rendered
    );
}

#[test]
fn changed_cell_style_wins_over_spotlight_style() {
    let mut app = sample_app();
    app.changes.push(CellChange {
        sheet_index: 0,
        address: CellAddress { row: 0, col: 1 },
        before: String::from("before"),
        value: String::from("current"),
    });

    let changed = cell_style(&app, 0, 1, app.effective_frozen_rows());
    assert_eq!(changed.fg, Some(ratatui::style::Color::Black));
    assert_eq!(changed.bg, Some(ratatui::style::Color::LightYellow));

    let spotlight_only = cell_style(&app, 0, 2, app.effective_frozen_rows());
    assert_eq!(
        spotlight_only.bg,
        Some(ratatui::style::Color::Rgb(28, 38, 56))
    );
    assert_eq!(spotlight_only.fg, Some(ratatui::style::Color::Gray));
}

#[test]
fn changed_cell_style_remains_visible_when_cursor_moves_away() {
    let mut app = sample_app();
    app.changes.push(CellChange {
        sheet_index: 0,
        address: CellAddress { row: 0, col: 1 },
        before: String::from("before"),
        value: String::from("current"),
    });
    app.cursor = CellAddress { row: 2, col: 2 };

    let changed = cell_style(&app, 0, 1, app.effective_frozen_rows());
    assert_eq!(changed.bg, Some(ratatui::style::Color::LightYellow));
}

fn picker_candidate(relative: &str) -> CandidateFile {
    CandidateFile {
        relative_path: PathBuf::from(relative),
        absolute_path: PathBuf::from(r"C:\root").join(relative),
    }
}

// ── Fake clipboard implementations for integration tests ──

#[derive(Default)]
struct FakeClipboard {
    value: String,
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

struct FailingClipboard;

impl Clipboard for FailingClipboard {
    fn set_text(&mut self, _text: &str) -> Result<(), ClipboardError> {
        Err(ClipboardError::Command(String::from(
            "clipboard unavailable",
        )))
    }

    fn get_text(&mut self) -> Result<String, ClipboardError> {
        Err(ClipboardError::Command(String::from(
            "clipboard unavailable",
        )))
    }
}

#[test]
fn dispatch_copy_then_paste_through_event_path_with_fake_clipboard() {
    // Integration test: simulate the full TUI dispatch path
    // map_event → AppAction → apply_action_with_clipboard.
    let mut app = sample_app();
    let mut clipboard = FakeClipboard::default();

    // Ctrl+C at A1 (value "A1")
    let action = map_event(ctrl_c_event(), Mode::Normal, test_grid());
    assert_eq!(action, Some(AppAction::CopyCell));
    apply_action_with_clipboard(&mut app, action.unwrap(), &mut clipboard).expect("copy");
    assert_eq!(clipboard.value, "A1");
    assert_eq!(app.status, "已复制 A1（2 字符）");
    assert_eq!(app.mode, Mode::Normal);

    // Move to B2
    apply_action(
        &mut app,
        AppAction::Move {
            row_delta: 1,
            col_delta: 1,
        },
    )
    .expect("move");
    assert_eq!(app.cursor, CellAddress { row: 1, col: 1 });

    // Ctrl+V at B2 — paste "A1" from clipboard
    let action = map_event(ctrl_v_event(), Mode::Normal, test_grid());
    assert_eq!(action, Some(AppAction::PasteCell));
    apply_action_with_clipboard(&mut app, action.unwrap(), &mut clipboard).expect("paste");
    assert_eq!(app.workbook.sheets[0].cells[1][1], "A1");
    assert_eq!(
        app.status,
        "Key Ctrl+V：剪贴板 2 字节 · 区域 1x1 · 已写入 B2"
    );
    assert_eq!(app.undo_stack.len(), 1);
}

#[test]
fn dispatch_copy_cell_error_shows_status_and_does_not_escape_loop() {
    // CopyCell with a failing clipboard must set status and return Ok,
    // not propagate the error out of the loop.
    let mut app = sample_app();
    let mut clipboard = FailingClipboard;

    let result = apply_action_with_clipboard(&mut app, AppAction::CopyCell, &mut clipboard);
    assert!(result.is_ok(), "CopyCell must not escape loop: {result:?}");
    assert_eq!(app.mode, Mode::Normal);
    assert!(app.status.contains("复制失败"), "status: {}", app.status);
}

#[test]
fn dispatch_paste_cell_error_shows_status_and_does_not_escape_loop() {
    // PasteCell with a failing clipboard must set status and return Ok.
    let mut app = sample_app();
    let mut clipboard = FailingClipboard;

    let result = apply_action_with_clipboard(&mut app, AppAction::PasteCell, &mut clipboard);
    assert!(result.is_ok(), "PasteCell must not escape loop: {result:?}");
    assert_eq!(app.mode, Mode::Normal);
    assert!(app.status.contains("粘贴失败"), "status: {}", app.status);
}

fn test_grid() -> GridGeometry {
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

fn ctrl_c_event() -> Event {
    Event::Key(KeyEvent {
        code: KeyCode::Char('c'),
        modifiers: KeyModifiers::CONTROL,
        kind: KeyEventKind::Press,
        state: crossterm::event::KeyEventState::NONE,
    })
}

fn ctrl_v_event() -> Event {
    Event::Key(KeyEvent {
        code: KeyCode::Char('v'),
        modifiers: KeyModifiers::CONTROL,
        kind: KeyEventKind::Press,
        state: crossterm::event::KeyEventState::NONE,
    })
}

#[test]
fn map_event_returns_copycell_in_normal_mode() {
    let action = map_event(ctrl_c_event(), Mode::Normal, test_grid());
    assert_eq!(action, Some(AppAction::CopyCell));
}

#[test]
fn map_event_returns_pastecell_in_normal_mode() {
    let action = map_event(ctrl_v_event(), Mode::Normal, test_grid());
    assert_eq!(action, Some(AppAction::PasteCell));
}

#[test]
fn map_event_does_not_return_copycell_in_insert_mode() {
    let action = map_event(ctrl_c_event(), Mode::Insert, test_grid());
    assert_eq!(action, None, "Ctrl+C must be ignored in Insert mode");
}

#[test]
fn map_event_does_not_return_pastecell_in_insert_mode() {
    let action = map_event(ctrl_v_event(), Mode::Insert, test_grid());
    assert_eq!(action, None, "Ctrl+V must be ignored in Insert mode");
}

#[test]
fn map_event_does_not_return_copycell_in_search_mode() {
    let action = map_event(ctrl_c_event(), Mode::Search, test_grid());
    assert_eq!(action, None, "Ctrl+C must be ignored in Search mode");
}

#[test]
fn map_event_does_not_return_pastecell_in_search_mode() {
    let action = map_event(ctrl_v_event(), Mode::Search, test_grid());
    assert_eq!(action, None, "Ctrl+V must be ignored in Search mode");
}

#[test]
fn map_event_does_not_return_copycell_in_picker_mode() {
    let action = map_event(ctrl_c_event(), Mode::OpenPicker, test_grid());
    assert_eq!(action, None, "Ctrl+C must be ignored in OpenPicker mode");
}

#[test]
fn map_event_does_not_return_pastecell_in_picker_mode() {
    let action = map_event(ctrl_v_event(), Mode::OpenPicker, test_grid());
    assert_eq!(action, None, "Ctrl+V must be ignored in OpenPicker mode");
}

#[test]
fn apply_action_dispatches_copycell_through_clipboard_aware_path() {
    // Verifies that the clipboard-aware apply_action dispatches CopyCell
    // without returning an error — clipboard errors are shown in status.
    let mut app = sample_app();
    let result = apply_action(&mut app, AppAction::CopyCell);
    assert!(app.mode == Mode::Normal, "CopyCell must not change mode");
    assert!(
        result.is_ok(),
        "CopyCell must not escape the loop: {result:?}"
    );
    assert!(
        app.status.contains("已复制") || app.status.contains("复制失败"),
        "CopyCell must set status: {}",
        app.status
    );
}

fn screen_lines(terminal: &Terminal<TestBackend>) -> Vec<String> {
    let buffer = terminal.backend().buffer();
    (0..buffer.area().height)
        .map(|y| {
            (0..buffer.area().width)
                .map(|x| buffer.get(x, y).symbol())
                .collect::<String>()
        })
        .collect()
}

// 详情栏：高度够时常驻一行，长内容不被列宽截断；编辑态不重复显示（原值/现值区已有）
#[test]
fn detail_bar_shows_full_text_when_terminal_is_tall_enough() {
    let mut app = large_app();
    let long = "这是一段远远超过列宽的很长很长的中文配置描述";
    app.workbook
        .sheet_mut(0)
        .unwrap()
        .set(CellAddress { row: 6, col: 2 }, long.to_string());
    app.cursor = CellAddress { row: 6, col: 2 };
    let mut terminal = Terminal::new(TestBackend::new(100, 28)).expect("terminal");
    terminal
        .draw(|frame| {
            tui::draw(frame, &app);
        })
        .expect("draw");

    let screen = screen_lines(&terminal);
    // TestBackend 给每个宽字符后面补一个占位空格；内容本身不含空格，去掉再比
    let squeezed: Vec<String> = screen.iter().map(|l| l.replace(' ', "")).collect();
    let target = long.replace(' ', "");
    let detail = squeezed
        .iter()
        .find(|l| l.starts_with("C7"))
        .expect("应有以 C7 开头的详情栏");
    assert!(
        detail.contains(&target),
        "详情栏应完整含长内容:\n{}",
        screen.join("\n")
    );
    // 对照：表格里同一格因列宽被截断，说明详情栏确实提供了更多信息
    let grid = squeezed
        .iter()
        .find(|l| l.starts_with("│7"))
        .expect("第 7 行");
    assert!(!grid.contains(&target), "表格单元格应被列宽截断");
}

#[test]
fn detail_bar_is_hidden_in_short_terminal_to_keep_grid_rows() {
    let app = large_app();
    let mut terminal = Terminal::new(TestBackend::new(80, 20)).expect("terminal");
    let mut geometry = None;
    terminal
        .draw(|frame| geometry = Some(tui::draw(frame, &app)))
        .expect("draw");
    assert_eq!(
        geometry.unwrap().visible_rows,
        13,
        "20 行终端不能被详情栏挤掉表格行"
    );
}

fn editing(text: &str, caret: usize) -> App {
    let mut app = sample_app();
    app.mode = Mode::Insert;
    app.edit_buffer = text.to_string();
    app.edit_caret = caret;
    app
}

#[test]
fn edit_home_end_move_caret_to_buffer_edges() {
    let mut app = editing("中文abc", 2);
    apply_action(&mut app, AppAction::EditHome).expect("home");
    assert_eq!(app.edit_caret, 0);
    apply_action(&mut app, AppAction::EditEnd).expect("end");
    assert_eq!(app.edit_caret, 5);
}

#[test]
fn edit_word_jump_skips_separators_both_ways() {
    let mut app = editing("foo bar_baz  qux", 16);
    apply_action(&mut app, AppAction::EditWordLeft).expect("w-left");
    assert_eq!(app.edit_caret, 13);
    apply_action(&mut app, AppAction::EditWordLeft).expect("w-left");
    assert_eq!(app.edit_caret, 4);
    apply_action(&mut app, AppAction::EditWordRight).expect("w-right");
    assert_eq!(app.edit_caret, 11);
    app.edit_caret = 0;
    apply_action(&mut app, AppAction::EditWordRight).expect("w-right");
    assert_eq!(app.edit_caret, 3);
}

#[test]
fn edit_kill_to_start_keeps_text_after_caret() {
    let mut app = editing("abcdef", 3);
    apply_action(&mut app, AppAction::EditKillToStart).expect("ctrl-u");
    assert_eq!(app.edit_buffer, "def");
    assert_eq!(app.edit_caret, 0);
}

#[test]
fn edit_mode_maps_home_end_ctrl_arrows_and_ctrl_u() {
    let key = |code, modifiers| {
        map_event(
            Event::Key(KeyEvent::new_with_kind(
                code,
                modifiers,
                KeyEventKind::Press,
            )),
            Mode::Insert,
            test_grid(),
        )
    };
    assert!(matches!(
        key(KeyCode::Home, KeyModifiers::NONE),
        Some(AppAction::EditHome)
    ));
    assert!(matches!(
        key(KeyCode::End, KeyModifiers::NONE),
        Some(AppAction::EditEnd)
    ));
    assert!(matches!(
        key(KeyCode::Left, KeyModifiers::CONTROL),
        Some(AppAction::EditWordLeft)
    ));
    assert!(matches!(
        key(KeyCode::Right, KeyModifiers::CONTROL),
        Some(AppAction::EditWordRight)
    ));
    assert!(matches!(
        key(KeyCode::Char('u'), KeyModifiers::CONTROL),
        Some(AppAction::EditKillToStart)
    ));
}

fn key_in(mode: Mode, code: KeyCode) -> Option<AppAction> {
    map_event(
        Event::Key(KeyEvent::new_with_kind(
            code,
            KeyModifiers::NONE,
            KeyEventKind::Press,
        )),
        mode,
        test_grid(),
    )
}

#[test]
fn entry_mode_types_over_cell_and_enter_moves_down() {
    let mut app = sample_app();
    apply_action(&mut app, AppAction::BeginEntry).expect("i");
    assert_eq!(app.mode, Mode::Entry);
    apply_action(&mut app, AppAction::EntryChar('x')).expect("char");
    apply_action(&mut app, AppAction::EditChar('y')).expect("char2");
    apply_action(&mut app, AppAction::CommitEdit).expect("enter");
    assert_eq!(app.workbook.sheets[0].cells[0][0], "xy");
    assert_eq!(
        (app.cursor.row, app.cursor.col, app.mode),
        (1, 0, Mode::Entry)
    );
}

#[test]
fn entry_tab_moves_right_and_esc_cancels_cell_before_exiting() {
    let mut app = sample_app();
    apply_action(&mut app, AppAction::BeginEntry).expect("i");
    apply_action(&mut app, AppAction::EntryChar('q')).expect("char");
    apply_action(
        &mut app,
        AppAction::CommitEditMove {
            row_delta: 0,
            col_delta: 1,
        },
    )
    .expect("tab");
    assert_eq!((app.cursor.row, app.cursor.col), (0, 1));
    apply_action(&mut app, AppAction::EntryChar('z')).expect("char");
    apply_action(&mut app, AppAction::CancelEdit).expect("esc");
    assert_eq!(app.mode, Mode::Entry);
    assert_eq!(app.workbook.sheets[0].cells[0][1], "");
    apply_action(&mut app, AppAction::ExitEntry).expect("esc2");
    assert_eq!(app.mode, Mode::Normal);
}

#[test]
fn entry_clear_empties_cell_and_normal_enter_stays_put() {
    let mut app = sample_app();
    apply_action(&mut app, AppAction::BeginEntry).expect("i");
    apply_action(&mut app, AppAction::EntryClear).expect("del");
    assert_eq!(app.workbook.sheets[0].cells[0][0], "");
    assert_eq!(app.mode, Mode::Entry);
    apply_action(&mut app, AppAction::ExitEntry).expect("exit");
    apply_action(&mut app, AppAction::BeginEdit).expect("edit");
    apply_action(&mut app, AppAction::CommitEdit).expect("commit");
    assert_eq!((app.cursor.row, app.mode), (0, Mode::Normal));
}

#[test]
fn entry_stops_at_last_row_and_keymap_is_isolated() {
    let mut app = sample_app();
    app.cursor = CellAddress { row: 2, col: 0 };
    apply_action(&mut app, AppAction::BeginEntry).expect("i");
    apply_action(&mut app, AppAction::EntryChar('k')).expect("char");
    apply_action(&mut app, AppAction::CommitEdit).expect("enter");
    assert_eq!(app.cursor.row, 2);
    assert!(matches!(
        key_in(Mode::Normal, KeyCode::Char('i')),
        Some(AppAction::BeginEntry)
    ));
    assert!(matches!(
        key_in(Mode::Normal, KeyCode::Esc),
        Some(AppAction::Quit)
    ));
    assert!(matches!(
        key_in(Mode::Entry, KeyCode::Char('q')),
        Some(AppAction::EntryChar('q'))
    ));
    assert!(matches!(
        key_in(Mode::Entry, KeyCode::Esc),
        Some(AppAction::ExitEntry)
    ));
    assert!(matches!(
        key_in(Mode::Insert, KeyCode::BackTab),
        Some(AppAction::CommitEditMove {
            row_delta: 0,
            col_delta: -1
        })
    ));
}
