//! numFmt（日期/百分比）显示测试：解析 styles.xml、序列号换算、只影响显示。

use lazyxlsx::app::{App, AppAction, Mode};
use lazyxlsx::clipboard::{Clipboard, ClipboardError};
use lazyxlsx::model::{CellAddress, SheetModel, WorkbookModel};
use lazyxlsx::numfmt::NumberFormats;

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

/// 一份最小 styles.xml：cellXfs 索引 0=General、1=内建百分比(10)、2=自定义日期(164)、3=内建日期(14)
const STYLES: &str = r#"<?xml version="1.0"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<numFmts count="1"><numFmt numFmtId="164" formatCode="yyyy-mm-dd"/></numFmts>
<cellStyleXfs count="1"><xf numFmtId="0"/></cellStyleXfs>
<cellXfs count="4"><xf numFmtId="0"/><xf numFmtId="10"/><xf numFmtId="164"/><xf numFmtId="14"/></cellXfs>
</styleSheet>"#;

fn formats() -> NumberFormats {
    NumberFormats::parse_styles(STYLES.as_bytes())
}

#[test]
fn parses_cell_xfs_and_custom_formats() {
    let formats = formats();
    assert_eq!(formats.code_for(0).as_deref(), Some("General"));
    assert_eq!(formats.code_for(1).as_deref(), Some("0.00%"));
    assert_eq!(formats.code_for(2).as_deref(), Some("yyyy-mm-dd"));
    assert_eq!(formats.code_for(3).as_deref(), Some("m/d/yyyy"));
    assert_eq!(formats.code_for(9), None, "越界索引无格式");
}

#[test]
fn percent_is_scaled_by_100() {
    let formats = formats();
    assert_eq!(formats.display(Some(1), "0.125").as_deref(), Some("12.50%"));
    assert_eq!(formats.display(Some(1), "1").as_deref(), Some("100.00%"));
    assert_eq!(formats.display(Some(1), "-0.5").as_deref(), Some("-50.00%"));
}

#[test]
fn dates_convert_excel_serials() {
    let formats = formats();
    // 自定义 yyyy-mm-dd
    assert_eq!(
        formats.display(Some(2), "44927").as_deref(),
        Some("2023-01-01")
    );
    assert_eq!(
        formats.display(Some(2), "44928").as_deref(),
        Some("2023-01-02")
    );
    assert_eq!(
        formats.display(Some(2), "25569").as_deref(),
        Some("1970-01-01")
    );
    // 内建 m/d/yyyy 也按同一天换算（这里统一输出 YYYY-MM-DD）
    assert_eq!(
        formats.display(Some(3), "44927").as_deref(),
        Some("2023-01-01")
    );
    // 1900-03-01 是序列号 61（60 是虚构的 1900-02-29）
    assert_eq!(
        formats.display(Some(3), "61").as_deref(),
        Some("1900-03-01")
    );
}

#[test]
fn plain_number_formats_are_left_alone() {
    let formats = formats();
    assert_eq!(formats.display(Some(0), "44927"), None, "General 不改写");
    assert_eq!(formats.display(None, "44927"), None, "无样式不改写");
    assert_eq!(formats.display(Some(2), "文本"), None, "非数字不改写");
}

#[test]
fn datetime_format_keeps_time_part() {
    let xml = r#"<styleSheet><cellXfs count="1"><xf numFmtId="22"/></cellXfs></styleSheet>"#;
    let formats = NumberFormats::parse_styles(xml.as_bytes());
    // 22 = m/d/yyyy h:mm，44927.5 = 2023-01-01 12:00
    assert_eq!(
        formats.display(Some(0), "44927.5").as_deref(),
        Some("2023-01-01 12:00:00")
    );
}

#[test]
fn app_display_text_uses_override_but_keeps_raw_data() {
    let mut app = App::new_with_settings(
        WorkbookModel {
            sheets: vec![SheetModel {
                name: String::from("Sheet1"),
                rows: 2,
                cols: 2,
                cells: vec![
                    vec![String::from("44927"), String::from("0.125")],
                    vec![String::from("7"), String::from("x")],
                ],
                active_cell: None,
                top_left_cell: None,
            }],
            active_sheet_index: 0,
        },
        None,
    )
    .expect("app");
    app.set_viewport(10, 4);

    assert_eq!(app.display_text(0, 0, "44927"), "44927", "无覆盖时用原值");
    app.apply_display_overrides(
        0,
        vec![
            ((0, 0), String::from("2023-01-01")),
            ((0, 1), String::from("12.50%")),
        ],
    );
    assert_eq!(app.display_text(0, 0, "44927"), "2023-01-01");
    assert_eq!(app.display_text(0, 1, "0.125"), "12.50%");
    assert_eq!(app.display_text(1, 0, "7"), "7", "未覆盖的单元格保持原值");
    assert_eq!(app.display_override_count(), 2);

    // 数据本体没有被改写，编辑拿到的仍是原始值
    let mut clipboard = TestClipboard::default();
    app.cursor = CellAddress { row: 0, col: 0 };
    lazyxlsx::app::apply_action_with_clipboard(&mut app, AppAction::BeginEdit, &mut clipboard)
        .expect("begin");
    assert_eq!(app.edit_buffer, "44927", "编辑种子必须是原始值");
    assert_eq!(app.mode, Mode::Insert);
    lazyxlsx::app::apply_action_with_clipboard(&mut app, AppAction::CancelEdit, &mut clipboard)
        .expect("cancel");
}

#[test]
fn display_overrides_are_scoped_per_sheet() {
    let mut app = App::new_with_settings(
        WorkbookModel {
            sheets: vec![
                SheetModel {
                    name: String::from("A"),
                    rows: 1,
                    cols: 1,
                    cells: vec![vec![String::from("44927")]],
                    active_cell: None,
                    top_left_cell: None,
                },
                SheetModel {
                    name: String::from("B"),
                    rows: 1,
                    cols: 1,
                    cells: vec![vec![String::from("44927")]],
                    active_cell: None,
                    top_left_cell: None,
                },
            ],
            active_sheet_index: 0,
        },
        None,
    )
    .expect("app");
    app.apply_display_overrides(0, vec![((0, 0), String::from("2023-01-01"))]);
    assert_eq!(app.display_text(0, 0, "44927"), "2023-01-01");
    app.sheet_index = 1;
    assert_eq!(
        app.display_text(0, 0, "44927"),
        "44927",
        "另一张表不应沿用覆盖"
    );
    assert_eq!(app.display_override_count(), 0);
    app.apply_display_overrides(1, vec![((0, 0), String::from("2023-01-02"))]);
    assert_eq!(app.display_text(0, 0, "44927"), "2023-01-02");
}

#[test]
fn rendered_cell_shows_formatted_text_and_export_is_wysiwyg() {
    use ratatui::backend::TestBackend;
    use ratatui::Terminal;

    let mut app = App::new_with_settings(
        WorkbookModel {
            sheets: vec![SheetModel {
                name: String::from("Sheet1"),
                rows: 2,
                cols: 1,
                cells: vec![vec![String::from("44927")], vec![String::from("0.5")]],
                active_cell: None,
                top_left_cell: None,
            }],
            active_sheet_index: 0,
        },
        None,
    )
    .expect("app");
    app.freeze_enabled = false;
    app.frozen_rows = 0;
    app.frozen_cols = 0;
    app.set_viewport(10, 6);
    app.apply_display_overrides(
        0,
        vec![
            ((0, 0), String::from("2023-01-01")),
            ((1, 0), String::from("50.00%")),
        ],
    );

    let mut terminal = Terminal::new(TestBackend::new(40, 12)).expect("terminal");
    terminal
        .draw(|frame| {
            lazyxlsx::tui::draw(frame, &app);
        })
        .expect("draw");
    let mut screen = String::new();
    let buffer = terminal.backend().buffer().clone();
    for y in 0..buffer.area.height {
        for x in 0..buffer.area.width {
            let index = (y * buffer.area.width + x) as usize;
            screen.push_str(buffer.content.get(index).map(|c| c.symbol()).unwrap_or(" "));
        }
        screen.push('\n');
    }
    assert!(
        screen.contains("2023-01-01"),
        "渲染应显示格式化日期:\n{screen}"
    );
    assert!(screen.contains("50.00%"), "渲染应显示百分比:\n{screen}");

    let (tsv, rows, cols) = lazyxlsx::export::view_to_tsv(&app);
    assert_eq!((rows, cols), (2, 1));
    let lines: Vec<&str> = tsv.lines().collect();
    assert_eq!(lines, vec!["2023-01-01", "50.00%"], "导出应为所见即所得");
}
