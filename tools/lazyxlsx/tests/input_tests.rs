use crossterm::event::{
    Event, KeyCode, KeyEvent, KeyModifiers, MouseButton, MouseEvent, MouseEventKind,
};
use lazyxlsx::app::{AppAction, Mode};
use lazyxlsx::input::{map_event, GridGeometry};

fn grid() -> GridGeometry {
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
fn f6_toggles_spotlight_only_in_normal_mode() {
    let event = Event::Key(KeyEvent::new(KeyCode::F(6), KeyModifiers::NONE));
    assert_eq!(
        map_event(event.clone(), Mode::Normal, grid()),
        Some(AppAction::ToggleSpotlight)
    );
    assert_eq!(map_event(event, Mode::OpenPicker, grid()), None);
}

#[test]
fn f7_toggles_freezing_only_in_normal_mode() {
    let event = Event::Key(KeyEvent::new(KeyCode::F(7), KeyModifiers::NONE));
    assert_eq!(
        map_event(event.clone(), Mode::Normal, grid()),
        Some(AppAction::ToggleFreeze)
    );
    assert_eq!(map_event(event, Mode::Help, grid()), None);
}

#[test]
fn f8_clears_freezing_only_in_normal_mode() {
    let event = Event::Key(KeyEvent::new(KeyCode::F(8), KeyModifiers::NONE));
    assert_eq!(
        map_event(event.clone(), Mode::Normal, grid()),
        Some(AppAction::ClearFreeze)
    );
    assert_eq!(map_event(event, Mode::Help, grid()), None);
}

#[test]
fn ctrl_o_maps_to_begin_open_picker_only_in_normal_mode() {
    let event = Event::Key(KeyEvent {
        code: KeyCode::Char('o'),
        modifiers: KeyModifiers::CONTROL,
        ..KeyEvent::new(KeyCode::Char('o'), KeyModifiers::CONTROL)
    });
    let action = map_event(event.clone(), Mode::Normal, grid());
    assert_eq!(action, Some(AppAction::BeginOpenPicker));

    let not_normal = map_event(event, Mode::OpenPicker, grid());
    assert_eq!(not_normal, None);
}

#[test]
fn ctrl_shift_s_maps_to_safe_timestamped_save() {
    let event = Event::Key(KeyEvent::new(
        KeyCode::Char('S'),
        KeyModifiers::CONTROL | KeyModifiers::SHIFT,
    ));
    assert_eq!(
        map_event(event.clone(), Mode::Normal, grid()),
        Some(AppAction::SaveAs)
    );
    assert_eq!(
        map_event(event, Mode::Insert, grid()),
        Some(AppAction::SaveAs),
        "保存快捷键在编辑态也应交给既有安全保存链"
    );
}

#[test]
fn ctrl_z_and_ctrl_y_map_only_in_normal_mode() {
    let undo = Event::Key(KeyEvent::new(KeyCode::Char('z'), KeyModifiers::CONTROL));
    let redo = Event::Key(KeyEvent::new(KeyCode::Char('y'), KeyModifiers::CONTROL));
    assert_eq!(
        map_event(undo.clone(), Mode::Normal, grid()),
        Some(AppAction::Undo)
    );
    assert_eq!(
        map_event(redo.clone(), Mode::Normal, grid()),
        Some(AppAction::Redo)
    );
    assert_eq!(map_event(undo, Mode::Insert, grid()), None);
    assert_eq!(map_event(redo, Mode::Insert, grid()), None);
}

#[test]
fn ctrl_c_and_ctrl_v_map_only_in_normal_mode() {
    let copy = Event::Key(KeyEvent::new(KeyCode::Char('c'), KeyModifiers::CONTROL));
    let paste = Event::Key(KeyEvent::new(KeyCode::Char('v'), KeyModifiers::CONTROL));
    assert_eq!(
        map_event(copy.clone(), Mode::Normal, grid()),
        Some(AppAction::CopyCell)
    );
    assert_eq!(
        map_event(paste.clone(), Mode::Normal, grid()),
        Some(AppAction::PasteCell)
    );
    assert_eq!(map_event(copy, Mode::Insert, grid()), None);
    assert_eq!(map_event(paste, Mode::Insert, grid()), None);
}

#[test]
fn vim_large_distance_keys_map_only_in_normal_mode() {
    let ctrl_d = Event::Key(KeyEvent::new(KeyCode::Char('d'), KeyModifiers::CONTROL));
    assert_eq!(
        map_event(ctrl_d, Mode::Normal, grid()),
        Some(AppAction::FullPage { row_delta: 1 })
    );

    let ctrl_u = Event::Key(KeyEvent::new(KeyCode::Char('u'), KeyModifiers::CONTROL));
    assert_eq!(
        map_event(ctrl_u, Mode::Normal, grid()),
        Some(AppAction::FullPage { row_delta: -1 })
    );

    // Ctrl+F now enters search mode instead of FullPage
    let ctrl_f = Event::Key(KeyEvent::new(KeyCode::Char('f'), KeyModifiers::CONTROL));
    assert_eq!(
        map_event(ctrl_f, Mode::Normal, grid()),
        Some(AppAction::SearchBegin)
    );

    // Ctrl+B is removed — no longer maps to anything
    let ctrl_b = Event::Key(KeyEvent::new(KeyCode::Char('b'), KeyModifiers::CONTROL));
    assert_eq!(map_event(ctrl_b, Mode::Normal, grid()), None);

    assert_eq!(
        map_event(
            Event::Key(KeyEvent::new(KeyCode::Char('g'), KeyModifiers::NONE)),
            Mode::Normal,
            grid()
        ),
        Some(AppAction::FirstRow)
    );
    assert_eq!(
        map_event(
            Event::Key(KeyEvent::new(KeyCode::Char('G'), KeyModifiers::SHIFT)),
            Mode::Normal,
            grid()
        ),
        Some(AppAction::LastRow)
    );
}

#[test]
fn ctrl_f_only_enters_search_in_normal_mode() {
    let ctrl_f = Event::Key(KeyEvent::new(KeyCode::Char('f'), KeyModifiers::CONTROL));
    assert_eq!(
        map_event(ctrl_f.clone(), Mode::Normal, grid()),
        Some(AppAction::SearchBegin)
    );
    // Not in other modes
    assert_eq!(map_event(ctrl_f.clone(), Mode::Insert, grid()), None);
    assert_eq!(map_event(ctrl_f, Mode::Help, grid()), None);
}

#[test]
fn search_mode_maps_typing_enter_esc_and_backspace() {
    let typed = Event::Key(KeyEvent::new(KeyCode::Char('a'), KeyModifiers::NONE));
    assert_eq!(
        map_event(typed, Mode::Search, grid()),
        Some(AppAction::SearchChar('a'))
    );

    let enter = Event::Key(KeyEvent::new(KeyCode::Enter, KeyModifiers::NONE));
    assert_eq!(
        map_event(enter, Mode::Search, grid()),
        Some(AppAction::SearchSubmit)
    );

    let esc = Event::Key(KeyEvent::new(KeyCode::Esc, KeyModifiers::NONE));
    assert_eq!(
        map_event(esc, Mode::Search, grid()),
        Some(AppAction::SearchCancel)
    );

    let backspace = Event::Key(KeyEvent::new(KeyCode::Backspace, KeyModifiers::NONE));
    assert_eq!(
        map_event(backspace, Mode::Search, grid()),
        Some(AppAction::SearchBackspace)
    );
}

#[test]
fn insert_mode_maps_caret_navigation_and_delete() {
    let left = Event::Key(KeyEvent::new(KeyCode::Left, KeyModifiers::NONE));
    let right = Event::Key(KeyEvent::new(KeyCode::Right, KeyModifiers::NONE));
    let delete = Event::Key(KeyEvent::new(KeyCode::Delete, KeyModifiers::NONE));

    assert_eq!(
        map_event(left, Mode::Insert, grid()),
        Some(AppAction::EditLeft)
    );
    assert_eq!(
        map_event(right, Mode::Insert, grid()),
        Some(AppAction::EditRight)
    );
    assert_eq!(
        map_event(delete, Mode::Insert, grid()),
        Some(AppAction::Delete)
    );
}

#[test]
fn open_picker_mode_maps_typing_navigation_submit_and_escape() {
    let typed = Event::Key(KeyEvent {
        code: KeyCode::Char('a'),
        modifiers: KeyModifiers::NONE,
        ..KeyEvent::new(KeyCode::Char('a'), KeyModifiers::NONE)
    });
    assert_eq!(
        map_event(typed, Mode::OpenPicker, grid()),
        Some(AppAction::PickerChar('a'))
    );

    let submit = Event::Key(KeyEvent {
        code: KeyCode::Enter,
        modifiers: KeyModifiers::NONE,
        ..KeyEvent::new(KeyCode::Enter, KeyModifiers::NONE)
    });
    assert_eq!(
        map_event(submit, Mode::OpenPicker, grid()),
        Some(AppAction::PickerSubmit)
    );

    let backspace = Event::Key(KeyEvent {
        code: KeyCode::Backspace,
        modifiers: KeyModifiers::NONE,
        ..KeyEvent::new(KeyCode::Backspace, KeyModifiers::NONE)
    });
    assert_eq!(
        map_event(backspace, Mode::OpenPicker, grid()),
        Some(AppAction::PickerBackspace)
    );

    let up = Event::Key(KeyEvent {
        code: KeyCode::Up,
        modifiers: KeyModifiers::NONE,
        ..KeyEvent::new(KeyCode::Up, KeyModifiers::NONE)
    });
    assert_eq!(
        map_event(up, Mode::OpenPicker, grid()),
        Some(AppAction::PickerMove(-1))
    );

    let down = Event::Key(KeyEvent {
        code: KeyCode::Down,
        modifiers: KeyModifiers::NONE,
        ..KeyEvent::new(KeyCode::Down, KeyModifiers::NONE)
    });
    assert_eq!(
        map_event(down, Mode::OpenPicker, grid()),
        Some(AppAction::PickerMove(1))
    );

    let esc = Event::Key(KeyEvent {
        code: KeyCode::Esc,
        modifiers: KeyModifiers::NONE,
        ..KeyEvent::new(KeyCode::Esc, KeyModifiers::NONE)
    });
    assert_eq!(
        map_event(esc, Mode::OpenPicker, grid()),
        Some(AppAction::PickerCancel)
    );
}

#[test]
fn open_picker_mouse_click_and_wheel_map_inside_popup() {
    let mut g = grid();
    g.picker_active = true;
    g.picker_x = 10;
    g.picker_y = 4;
    g.picker_width = 30;
    g.picker_height = 10;
    g.picker_list_y = 8;
    g.picker_visible_rows = 4;
    g.picker_items_len = 10;
    g.picker_window_start = 2;
    g.picker_selected = 2;

    let wheel_down = Event::Mouse(MouseEvent {
        kind: MouseEventKind::ScrollDown,
        column: 12,
        row: 9,
        modifiers: KeyModifiers::NONE,
    });
    assert_eq!(
        map_event(wheel_down, Mode::OpenPicker, g),
        Some(AppAction::PickerMove(1))
    );

    let click_second_row = Event::Mouse(MouseEvent {
        kind: MouseEventKind::Down(MouseButton::Left),
        column: 12,
        row: 9,
        modifiers: KeyModifiers::NONE,
    });
    assert_eq!(
        map_event(click_second_row, Mode::OpenPicker, g),
        Some(AppAction::PickerMove(1))
    );
}

#[test]
fn click_maps_frozen_rows_and_scrolled_data_rows() {
    let grid = GridGeometry {
        row_offset: 8,
        ..grid()
    };
    let frozen_click = Event::Mouse(MouseEvent {
        kind: MouseEventKind::Down(MouseButton::Left),
        column: 7,
        row: 2,
        modifiers: KeyModifiers::NONE,
    });
    assert_eq!(
        map_event(frozen_click, Mode::Normal, grid),
        Some(AppAction::JumpTo(lazyxlsx::model::CellAddress {
            row: 1,
            col: 0
        }))
    );
    let data_click = Event::Mouse(MouseEvent {
        kind: MouseEventKind::Down(MouseButton::Left),
        column: 7,
        row: 6,
        modifiers: KeyModifiers::NONE,
    });
    assert_eq!(
        map_event(data_click, Mode::Normal, grid),
        Some(AppAction::JumpTo(lazyxlsx::model::CellAddress {
            row: 9,
            col: 0
        }))
    );
}

#[test]
fn paste_event_maps_to_paste_in_normal_mode_and_insert_text_in_insert_mode() {
    let paste = Event::Paste("a\tb\nc\td".to_string());
    assert_eq!(
        map_event(paste.clone(), Mode::Normal, grid()),
        Some(AppAction::Paste {
            text: "a\tb\nc\td".to_string()
        })
    );
    assert_eq!(
        map_event(paste, Mode::Insert, grid()),
        Some(AppAction::EditInsertText("a\tb\nc\td".to_string()))
    );
}

#[test]
fn paste_event_is_ignored_in_search_picker_address_and_other_modes() {
    let paste = Event::Paste("text".to_string());
    assert_eq!(map_event(paste.clone(), Mode::Search, grid()), None);
    assert_eq!(map_event(paste.clone(), Mode::OpenPicker, grid()), None);
    assert_eq!(map_event(paste.clone(), Mode::Address, grid()), None);
    assert_eq!(map_event(paste.clone(), Mode::OpenPath, grid()), None);
    assert_eq!(map_event(paste.clone(), Mode::Help, grid()), None);
    assert_eq!(map_event(paste.clone(), Mode::QuitConfirm, grid()), None);
    assert_eq!(map_event(paste.clone(), Mode::OpenConfirm, grid()), None);
    // Normal mode (not ignored — just for coverage that it's not None)
    assert_eq!(
        map_event(paste, Mode::Normal, grid()),
        Some(AppAction::Paste {
            text: "text".to_string()
        })
    );
}

#[test]
fn paste_event_2x2_tsv_in_normal_mode_pastes_through_atomic_path() {
    use lazyxlsx::app::apply_action;
    use lazyxlsx::model::{SheetModel, WorkbookModel};

    let wb = WorkbookModel {
        sheets: vec![SheetModel {
            name: String::from("Sheet1"),
            rows: 5,
            cols: 5,
            cells: vec![vec![String::new(); 5]; 5],
            active_cell: None,
            top_left_cell: None,
        }],
        active_sheet_index: 0,
    };
    let mut app = lazyxlsx::app::App::new(wb).expect("app");
    let tsv = "a\tb\nc\td";
    apply_action(
        &mut app,
        AppAction::Paste {
            text: tsv.to_string(),
        },
    )
    .expect("paste");
    assert_eq!(app.workbook.sheets[0].cells[0][0], "a");
    assert_eq!(app.workbook.sheets[0].cells[0][1], "b");
    assert_eq!(app.workbook.sheets[0].cells[1][0], "c");
    assert_eq!(app.workbook.sheets[0].cells[1][1], "d");
    assert_eq!(app.undo_stack.len(), 1);
    assert_eq!(
        app.status,
        "Event::Paste：剪贴板 7 字节 · 区域 2x2 · 已写入 A1"
    );
}

#[test]
fn paste_event_in_insert_mode_inserts_text_at_caret() {
    use lazyxlsx::app::apply_action;
    use lazyxlsx::model::{SheetModel, WorkbookModel};

    let wb = WorkbookModel {
        sheets: vec![SheetModel {
            name: String::from("Sheet1"),
            rows: 3,
            cols: 3,
            cells: vec![vec![String::new(); 3]; 3],
            active_cell: None,
            top_left_cell: None,
        }],
        active_sheet_index: 0,
    };
    let mut app = lazyxlsx::app::App::new(wb).expect("app");
    apply_action(&mut app, AppAction::BeginEdit).expect("begin edit");
    // edit_buffer should be empty (cell was empty)
    // Type "Helo"
    for ch in "Helo".chars() {
        apply_action(&mut app, AppAction::EditChar(ch)).expect("char");
    }
    assert_eq!(app.edit_buffer, "Helo");
    assert_eq!(app.edit_caret, 4);
    // Move caret left by 2
    apply_action(&mut app, AppAction::EditLeft).expect("left");
    apply_action(&mut app, AppAction::EditLeft).expect("left");
    assert_eq!(app.edit_caret, 2);
    // Paste "ll" at caret — "He" + "ll" + "lo" = "Helllo"
    apply_action(&mut app, AppAction::EditInsertText("ll".to_string())).expect("insert paste");
    assert_eq!(app.edit_buffer, "Helllo");
    assert_eq!(app.edit_caret, 4);
}
