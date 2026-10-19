//! 表头行自动检测（T2.8）测试：面向本项目 `# / 类型 / 中文名` 四行表头约定。

use lazyxlsx::app::{apply_action_with_clipboard, App, AppAction};
use lazyxlsx::clipboard::{Clipboard, ClipboardError};
use lazyxlsx::header::{detect_header, row_score, HeaderDetection};
use lazyxlsx::model::{SheetModel, WorkbookModel};

#[derive(Default)]
struct TestClipboard;

impl Clipboard for TestClipboard {
    fn set_text(&mut self, _text: &str) -> Result<(), ClipboardError> {
        Ok(())
    }
    fn get_text(&mut self) -> Result<String, ClipboardError> {
        Ok(String::new())
    }
}

fn sheet(rows: Vec<Vec<&str>>, total_rows: Option<usize>) -> SheetModel {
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
        rows: total_rows.unwrap_or(row_count),
        cols,
        cells,
        active_cell: None,
        top_left_cell: None,
    }
}

/// 复刻 ActivityClientData.xlsx 的真实表头结构（4 行）
fn project_table() -> SheetModel {
    sheet(
        vec![
            vec!["#", "活动客户端表", "", "", "", ""],
            vec!["#", "id", "#备注", "#_is_clone", "#_sub_table_id", "name"],
            vec!["#", "int", "string", "int", "int", "string"],
            vec![
                "#",
                "id",
                "#活动备注",
                "是否需要克隆",
                "分表子表组id",
                "引导活动",
            ],
            vec!["", "1001", "BP-合并竞赛-简单", "", "", ""],
            vec!["", "1002", "BP-家园建造-简单", "", "", ""],
            vec!["", "1003", "BP-宝箱夺宝-简单", "", "", ""],
        ],
        Some(2493),
    )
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
    app.set_viewport(10, 6);
    app
}

#[test]
fn detects_four_row_project_header() {
    let detection = detect_header(&project_table());
    assert_eq!(detection.rows, 4, "应识别出 4 行表头");
    assert!(
        detection.confidence >= 0.6,
        "置信度应足够高，实际 {}",
        detection.confidence
    );
    assert!(detection.describe().contains("4 行表头"));
}

#[test]
fn header_block_stops_at_first_data_row() {
    let row0 = vec![String::from("#"), String::from("物品表")];
    let row1 = vec![String::from("#"), String::from("int")];
    let data = vec![String::from(""), String::from("1001")];
    assert!(row_score(&row0) >= 0.4, "表名行应判为表头");
    assert!(row_score(&row1) >= 0.4, "类型行应判为表头");
    assert!(row_score(&data) < 0.4, "首列为空的数据行不应判为表头");
}

#[test]
fn plain_text_table_without_marker_is_not_a_header() {
    let plain = sheet(
        vec![
            vec!["apple", "red"],
            vec!["banana", "yellow"],
            vec!["cherry", "dark"],
        ],
        Some(100),
    );
    let detection = detect_header(&plain);
    assert_eq!(detection.rows, 0, "无 # 标记也无类型行时不应认表头");
    assert!(
        detection.confidence < 0.3,
        "置信度应很低，实际 {}",
        detection.confidence
    );
}

#[test]
fn numeric_data_table_is_not_a_header() {
    let numbers = sheet(
        vec![
            vec!["1", "2", "3"],
            vec!["4", "5", "6"],
            vec!["7", "8", "9"],
        ],
        Some(500),
    );
    assert_eq!(detect_header(&numbers).rows, 0);
}

#[test]
fn type_row_alone_is_enough_evidence() {
    let table = sheet(
        vec![
            vec!["id", "name", "value"],
            vec!["int", "string", "float"],
            vec!["1", "abc", "1.5"],
            vec!["2", "def", "2.5"],
        ],
        Some(200),
    );
    let detection = detect_header(&table);
    assert_eq!(detection.rows, 2, "类型行是强信号");
    assert!(detection.confidence >= 0.5);
}

#[test]
fn empty_sheet_reports_zero() {
    let empty = sheet(vec![], Some(0));
    let detection = detect_header(&empty);
    assert_eq!(detection.rows, 0);
    assert_eq!(detection.confidence, 0.0);
    assert!(detection.describe().contains("未检测到"));
}

#[test]
fn header_only_sheet_halves_confidence() {
    // 只有表头没有数据行：置信度减半，避免误判为数据表
    let header_only = sheet(vec![vec!["#", "名字"], vec!["#", "string"]], Some(2));
    let detection = detect_header(&header_only);
    assert_eq!(detection.rows, 2);
    assert!(
        detection.confidence <= 0.5,
        "无数据行时置信度应减半，实际 {}",
        detection.confidence
    );
}

#[test]
fn apply_action_freezes_detected_header_rows() {
    let mut app = app_of(project_table());
    app.freeze_enabled = false;
    app.frozen_rows = 0;
    let mut clipboard = TestClipboard;

    apply_action_with_clipboard(&mut app, AppAction::ApplyHeaderFreeze, &mut clipboard)
        .expect("apply header");
    assert!(app.freeze_enabled);
    assert_eq!(app.frozen_rows, 4, "应冻结检测到的 4 行表头");
    assert_eq!(
        app.header_detection,
        Some(HeaderDetection {
            rows: 4,
            confidence: app.header_detection.unwrap().confidence
        })
    );
    assert!(
        app.status.contains("已按检测结果冻结前 4 行"),
        "状态: {}",
        app.status
    );
}

#[test]
fn detect_action_reports_without_touching_freeze() {
    let mut app = app_of(project_table());
    app.frozen_rows = 1;
    let mut clipboard = TestClipboard;
    apply_action_with_clipboard(&mut app, AppAction::DetectHeader, &mut clipboard).expect("detect");
    assert_eq!(app.frozen_rows, 1, "仅检测不应改动冻结行");
    assert!(
        app.status.contains("检测到 4 行表头"),
        "状态: {}",
        app.status
    );
    assert!(app.status.contains("F9"), "应提示一键应用: {}", app.status);

    // 无表头的表：提示未检测到，且不改动冻结
    let mut plain = app_of(sheet(vec![vec!["a", "b"], vec!["c", "d"]], Some(50)));
    plain.frozen_rows = 0;
    apply_action_with_clipboard(&mut plain, AppAction::ApplyHeaderFreeze, &mut clipboard)
        .expect("apply");
    assert_eq!(plain.frozen_rows, 0);
    assert!(plain.status.contains("未检测到"), "状态: {}", plain.status);
}

#[test]
fn header_command_detects_and_applies() {
    fn run_command(app: &mut App, clipboard: &mut TestClipboard, line: &str) {
        apply_action_with_clipboard(app, AppAction::CommandBegin, clipboard).expect("begin");
        for c in line.chars() {
            apply_action_with_clipboard(app, AppAction::CommandChar(c), clipboard).expect("char");
        }
        apply_action_with_clipboard(app, AppAction::CommandSubmit, clipboard).expect("submit");
    }

    let mut app = app_of(project_table());
    app.freeze_enabled = false;
    app.frozen_rows = 0;
    let mut clipboard = TestClipboard;

    run_command(&mut app, &mut clipboard, "header");
    assert_eq!(app.frozen_rows, 0, ":header 只检测");
    assert!(
        app.status.contains("检测到 4 行表头"),
        "状态: {}",
        app.status
    );

    run_command(&mut app, &mut clipboard, "header apply");
    assert_eq!(app.frozen_rows, 4, ":header apply 应冻结 4 行");
    assert!(app.status.contains("已冻结前 4 行"), "状态: {}", app.status);

    run_command(&mut app, &mut clipboard, "header nope");
    assert!(app.status.contains("只支持 apply"), "状态: {}", app.status);
}
