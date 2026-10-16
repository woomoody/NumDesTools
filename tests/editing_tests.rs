//! 编辑增强（T3.4）测试：类型感知输入 + 区域批量填充。

use lazyxlsx::app::{apply_action_with_clipboard, App, AppAction, Mode, ValueType};
use lazyxlsx::clipboard::{Clipboard, ClipboardError};
use lazyxlsx::model::{CellAddress, SheetModel, WorkbookModel};

#[derive(Default)]
struct TestClipboard {
    text: String,
}

impl Clipboard for TestClipboard {
    fn set_text(&mut self, text: &str) -> Result<(), ClipboardError> {
        self.text = text.to_string();
        Ok(())
    }
    fn get_text(&mut self) -> Result<String, ClipboardError> {
        Ok(self.text.clone())
    }
}

fn sheet(rows: Vec<Vec<&str>>) -> SheetModel {
    let cols = rows.iter().map(|row| row.len()).max().unwrap_or(0);
    let cells = rows
        .iter()
        .map(|row| {
            let mut line: Vec<String> = row.iter().map(|value| String::from(*value)).collect();
            line.resize(cols, String::new());
            line
        })
        .collect::<Vec<_>>();
    let row_count = cells.len();
    SheetModel {
        name: String::from("Sheet1"),
        rows: row_count,
        cols,
        cells,
        active_cell: None,
        top_left_cell: None,
    }
}

/// 带类型行的表（本项目约定：类型行在第 2 行）
fn typed_table() -> SheetModel {
    sheet(vec![
        vec!["#", "物品表", "", ""],
        vec!["#", "id", "weight", "enabled"],
        vec!["#", "int", "float", "bool"],
        vec!["#", "编号", "重量", "开关"],
        vec!["", "1001", "1.5", "true"],
        vec!["", "1002", "2.5", "false"],
        vec!["", "1003", "3.5", "true"],
    ])
}

fn app_of(sheet: SheetModel) -> App {
    let mut app = App::new_with_settings(
        WorkbookModel {
            sheets: vec![sheet],
            active_sheet_index: 0,
        },
        None,
    )
    .expect("app");
    app.set_viewport(10, 5);
    app
}

fn type_into(app: &mut App, clipboard: &mut TestClipboard, cursor: CellAddress, text: &str) {
    app.cursor = cursor;
    apply_action_with_clipboard(app, AppAction::BeginEdit, clipboard).expect("begin");
    app.edit_buffer = String::from(text);
    apply_action_with_clipboard(app, AppAction::CommitEdit, clipboard).expect("commit");
}

#[test]
fn lazy_loaded_rows_show_before_value_when_editing() {
    // 真机反馈：大表（懒加载）里编辑单元格看不到「更改前后」。
    // 根因：loader 只把行补进 workbook，没补进 baseline，edit_comparison 取不到原值。
    let lazy = SheetModel {
        name: String::from("#配置工具表"),
        rows: 65_000, // dimension 报的总行数，实际一行都没加载
        cols: 3,
        cells: Vec::new(),
        active_cell: None,
        top_left_cell: None,
    };
    let mut app = app_of(lazy);
    app.apply_loaded_rows(
        0,
        vec![
            vec![String::from("#"), String::from("id"), String::from("备注")],
            vec![String::new(), String::from("1001"), String::from("原备注")],
        ],
    );

    let cell = CellAddress { row: 1, col: 2 };
    app.cursor = cell;
    let mut clipboard = TestClipboard::default();
    apply_action_with_clipboard(&mut app, AppAction::BeginEdit, &mut clipboard).expect("begin");
    app.edit_buffer = String::from("新备注");

    assert_eq!(
        app.edit_comparison(),
        Some(("原备注", "新备注")),
        "懒加载表也必须能显示改动前后（Before/Current）"
    );
    assert!(
        app.edit_status_line().contains("原备注"),
        "状态行应含原值: {}",
        app.edit_status_line()
    );
}

#[test]
fn lazy_loaded_rows_do_not_count_as_changes() {
    // 同一根因的另一面：baseline 缺行会让「编辑成原值」被误判成改动
    let lazy = SheetModel {
        name: String::from("Sheet1"),
        rows: 1000,
        cols: 2,
        cells: Vec::new(),
        active_cell: None,
        top_left_cell: None,
    };
    let mut app = app_of(lazy);
    app.apply_loaded_rows(0, vec![vec![String::from("a"), String::from("1001")]]);

    let cell = CellAddress { row: 0, col: 1 };
    app.cursor = cell;
    let mut clipboard = TestClipboard::default();
    // 编辑后写回同一个值：不应产生任何 change（CommitEdit 内部会刷新改动记录）
    type_into(&mut app, &mut clipboard, cell, "1001");

    assert!(
        app.changes.is_empty(),
        "值没变就不该记改动，实际: {:?}",
        app.changes
    );
}

#[test]
fn type_hint_reads_type_row() {
    let app = app_of(typed_table());
    assert_eq!(app.column_type_hint(1), Some(ValueType::Int));
    assert_eq!(app.column_type_hint(2), Some(ValueType::Float));
    assert_eq!(app.column_type_hint(3), Some(ValueType::Bool));
    assert_eq!(app.column_type_hint(0), None, "首列是 # 标记，不是类型");
}

#[test]
fn int_column_rejects_non_integer_input() {
    let mut app = app_of(typed_table());
    let mut clipboard = TestClipboard::default();
    let cell = CellAddress { row: 4, col: 1 };

    type_into(&mut app, &mut clipboard, cell, "abc");
    assert_eq!(app.mode, Mode::Insert, "非法输入应留在编辑态");
    assert!(app.status.contains("int"), "状态: {}", app.status);
    assert_eq!(
        app.workbook.sheets[0].get(cell),
        Some("1001"),
        "非法输入不应写入"
    );

    // 改成合法整数后可以提交，并退出编辑态
    app.edit_buffer = String::from("2001");
    apply_action_with_clipboard(&mut app, AppAction::CommitEdit, &mut clipboard).expect("commit");
    assert_eq!(app.mode, Mode::Normal, "合法输入提交后回到 Normal");
    assert_eq!(app.workbook.sheets[0].get(cell), Some("2001"));
}

#[test]
fn int_column_rejects_decimal_and_accepts_negative() {
    let mut app = app_of(typed_table());
    let mut clipboard = TestClipboard::default();
    let cell = CellAddress { row: 4, col: 1 };

    type_into(&mut app, &mut clipboard, cell, "1.5");
    assert!(app.status.contains("int"), "状态: {}", app.status);
    assert_eq!(app.workbook.sheets[0].get(cell), Some("1001"));

    type_into(&mut app, &mut clipboard, cell, "-42");
    assert_eq!(app.workbook.sheets[0].get(cell), Some("-42"));

    // 清空单元格永远允许
    type_into(&mut app, &mut clipboard, cell, "");
    assert_eq!(app.workbook.sheets[0].get(cell), Some(""));
}

#[test]
fn float_and_bool_columns_validate_their_own_way() {
    let mut app = app_of(typed_table());
    let mut clipboard = TestClipboard::default();

    type_into(
        &mut app,
        &mut clipboard,
        CellAddress { row: 4, col: 2 },
        "1.25",
    );
    assert_eq!(
        app.workbook.sheets[0].get(CellAddress { row: 4, col: 2 }),
        Some("1.25")
    );
    type_into(
        &mut app,
        &mut clipboard,
        CellAddress { row: 4, col: 2 },
        "abc",
    );
    assert!(app.status.contains("float"), "状态: {}", app.status);

    type_into(
        &mut app,
        &mut clipboard,
        CellAddress { row: 4, col: 3 },
        "false",
    );
    assert_eq!(
        app.workbook.sheets[0].get(CellAddress { row: 4, col: 3 }),
        Some("false")
    );
    type_into(
        &mut app,
        &mut clipboard,
        CellAddress { row: 4, col: 3 },
        "也许",
    );
    assert!(app.status.contains("bool"), "状态: {}", app.status);
}

#[test]
fn untyped_table_accepts_anything() {
    let mut app = app_of(sheet(vec![vec!["a"], vec!["b"]]));
    let mut clipboard = TestClipboard::default();
    type_into(
        &mut app,
        &mut clipboard,
        CellAddress { row: 0, col: 0 },
        "随便写",
    );
    assert_eq!(
        app.workbook.sheets[0].get(CellAddress { row: 0, col: 0 }),
        Some("随便写")
    );
}

#[test]
fn fill_down_copies_value_and_is_undoable() {
    let mut app = app_of(sheet(vec![
        vec!["x"],
        vec![""],
        vec!["old"],
        vec![""],
        vec!["last"],
    ]));
    app.cursor = CellAddress { row: 0, col: 0 };
    let applied = app.fill_down(3).expect("fill");
    assert_eq!(applied, 3, "第 1..=3 行都被填充（第 2 行本来同值会跳过）");
    let values: Vec<Option<&str>> = (0..5)
        .map(|row| app.workbook.sheets[0].get(CellAddress { row, col: 0 }))
        .collect();
    assert_eq!(
        values,
        vec![Some("x"), Some("x"), Some("x"), Some("x"), Some("last")],
        "只填充指定行数，不动最后一行"
    );
    assert!(
        app.status.contains("已向下填充 3 行"),
        "状态: {}",
        app.status
    );

    // 一次撤销回滚整批
    app.undo().expect("undo");
    let after: Vec<Option<&str>> = (0..5)
        .map(|row| app.workbook.sheets[0].get(CellAddress { row, col: 0 }))
        .collect();
    assert_eq!(
        after,
        vec![Some("x"), Some(""), Some("old"), Some(""), Some("last")],
        "撤销应恢复原值"
    );
}

#[test]
fn fill_down_edge_cases() {
    let mut app = app_of(sheet(vec![vec!["a"], vec!["a"], vec!["a"]]));
    app.cursor = CellAddress { row: 0, col: 0 };
    let err = app.fill_down(5).expect_err("同值应拒绝");
    assert!(err.contains("同一个值"), "{err}");

    app.cursor = CellAddress { row: 2, col: 0 };
    let err = app.fill_down(3).expect_err("最后一行应拒绝");
    assert!(err.contains("最后一行"), "{err}");

    let err = app.fill_down(0).expect_err("0 行应拒绝");
    assert!(err.contains("需要行数"), "{err}");

    // 临时表只读
    app.cursor = CellAddress { row: 0, col: 0 };
    app.open_group_view(lazyxlsx::group::AggKind::Count, None)
        .expect("group");
    let err = app.fill_down(2).expect_err("临时表应拒绝");
    assert!(err.contains("只读"), "{err}");
}

#[test]
fn filldown_command_end_to_end() {
    let mut app = app_of(sheet(vec![vec!["seed"], vec![""], vec![""], vec![""]]));
    let mut clipboard = TestClipboard::default();
    app.cursor = CellAddress { row: 0, col: 0 };

    apply_action_with_clipboard(&mut app, AppAction::CommandBegin, &mut clipboard).expect("begin");
    for c in "filldown 2".chars() {
        apply_action_with_clipboard(&mut app, AppAction::CommandChar(c), &mut clipboard)
            .expect("char");
    }
    apply_action_with_clipboard(&mut app, AppAction::CommandSubmit, &mut clipboard)
        .expect("submit");

    assert_eq!(
        app.workbook.sheets[0].get(CellAddress { row: 1, col: 0 }),
        Some("seed")
    );
    assert_eq!(
        app.workbook.sheets[0].get(CellAddress { row: 2, col: 0 }),
        Some("seed")
    );
    assert_eq!(
        app.workbook.sheets[0].get(CellAddress { row: 3, col: 0 }),
        Some("")
    );
    assert!(
        app.status.contains("已向下填充 2 行"),
        "状态: {}",
        app.status
    );

    // 参数缺失/非法
    apply_action_with_clipboard(&mut app, AppAction::CommandBegin, &mut clipboard).expect("begin");
    for c in "filldown abc".chars() {
        apply_action_with_clipboard(&mut app, AppAction::CommandChar(c), &mut clipboard)
            .expect("char");
    }
    apply_action_with_clipboard(&mut app, AppAction::CommandSubmit, &mut clipboard)
        .expect("submit");
    assert!(app.status.contains("需要行数"), "状态: {}", app.status);
}

#[test]
fn fill_down_then_save_marks_dirty_for_patch() {
    let mut app = app_of(sheet(vec![vec!["seed"], vec![""], vec![""]]));
    app.cursor = CellAddress { row: 0, col: 0 };
    app.fill_down(2).expect("fill");
    // 批量填充应进入变更集，等待 Ctrl+S 走定点补丁写回
    assert!(app.dirty, "有改动后应置 dirty");
    let changes: Vec<_> = app
        .changes
        .iter()
        .filter(|change| change.sheet_index == 0)
        .cloned()
        .collect();
    assert_eq!(changes.len(), 2, "两行改动应进入变更集");
    assert!(changes.iter().all(|change| change.value == "seed"));
}
