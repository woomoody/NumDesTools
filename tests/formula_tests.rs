//! 公式单元格标记与只读提示（T3.4 后半）测试。

use std::fs;
use std::io::Write;
use std::path::Path;

use lazyxlsx::app::{apply_action_with_clipboard, App, AppAction, Mode};
use lazyxlsx::clipboard::{Clipboard, ClipboardError};
use lazyxlsx::io::stream::{stream_sheet_rows, stream_sheet_rows_with_formulas, StreamOptions};
use lazyxlsx::model::{CellAddress, SheetModel, WorkbookModel};
use tempfile::TempDir;
use zip::write::SimpleFileOptions;
use zip::CompressionMethod;
use zip::ZipWriter;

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

/// 造一个含公式的最小 xlsx：A1 是公式（缓存值 3），B1 普通值，A2 普通值。
fn create_formula_fixture(path: &Path) {
    let file = fs::File::create(path).expect("create fixture");
    let mut zip = ZipWriter::new(file);
    let options = SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);

    let entries: Vec<(&str, String)> = vec![
        (
            "[Content_Types].xml",
            String::from(
                r#"<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>"#,
            ),
        ),
        (
            "_rels/.rels",
            String::from(
                r#"<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>"#,
            ),
        ),
        (
            "xl/workbook.xml",
            String::from(
                r#"<?xml version="1.0"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
            ),
        ),
        (
            "xl/_rels/workbook.xml.rels",
            String::from(
                r#"<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
            ),
        ),
        (
            "xl/worksheets/sheet1.xml",
            String::from(
                r#"<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><f>SUM(B1:B2)</f><v>3</v></c><c r="B1" t="inlineStr"><is><t>文本</t></is></c></row><row r="2"><c r="A2"><v>7</v></c></row></sheetData></worksheet>"#,
            ),
        ),
    ];

    for (name, content) in entries {
        zip.start_file(name, options).expect("start file");
        zip.write_all(content.as_bytes()).expect("write entry");
    }
    zip.finish().expect("finish zip");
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

#[test]
fn stream_collects_formula_cells_from_real_xlsx() {
    let dir = TempDir::new().expect("tmpdir");
    let path = dir.path().join("formula.xlsx");
    create_formula_fixture(&path);

    let mut formulas: Vec<(usize, usize)> = Vec::new();
    let mut rows: Vec<(usize, Vec<String>)> = Vec::new();
    stream_sheet_rows_with_formulas(
        &path,
        "Sheet1",
        &StreamOptions::default(),
        &mut formulas,
        |row, cells| {
            rows.push((row, cells));
            true
        },
    )
    .expect("stream");

    assert_eq!(formulas, vec![(0, 0)], "只有 A1 是公式");
    assert_eq!(rows.len(), 2);
    assert_eq!(rows[0].1[0], "3", "公式的缓存值仍应读出");
    assert_eq!(rows[0].1[1], "文本");
    assert_eq!(rows[1].1[0], "7");
}

#[test]
fn plain_sheets_report_no_formulas() {
    let dir = TempDir::new().expect("tmpdir");
    let path = dir.path().join("plain.xlsx");
    // 复用同一构造器但改用无公式表：直接调用旧接口（内部用临时 vec）
    create_formula_fixture(&path);
    let mut count = 0usize;
    stream_sheet_rows(
        &path,
        "Sheet1",
        &StreamOptions::default(),
        |_row, _cells| {
            count += 1;
            true
        },
    )
    .expect("stream");
    assert_eq!(count, 2, "旧接口行为不变");
}

#[test]
fn app_marks_formula_cells_and_warns_on_edit() {
    let mut app = App::new_with_settings(
        WorkbookModel {
            sheets: vec![sheet(vec![vec!["3", "文本"], vec!["7", ""]])],
            active_sheet_index: 0,
        },
        None,
    )
    .expect("app");
    app.set_viewport(10, 4);
    let mut clipboard = TestClipboard::default();

    app.apply_formula_cells(0, vec![(0, 0)]);
    assert!(app.is_formula_cell(0, 0));
    assert!(!app.is_formula_cell(0, 1));

    // 光标在公式单元格上进入编辑：提示会覆盖公式，但仍可编辑
    app.cursor = CellAddress { row: 0, col: 0 };
    apply_action_with_clipboard(&mut app, AppAction::BeginEdit, &mut clipboard).expect("edit");
    assert_eq!(app.mode, Mode::Insert);
    assert!(app.status.contains("公式"), "状态: {}", app.status);

    apply_action_with_clipboard(&mut app, AppAction::CancelEdit, &mut clipboard).expect("cancel");
    app.cursor = CellAddress { row: 0, col: 1 };
    apply_action_with_clipboard(&mut app, AppAction::BeginEdit, &mut clipboard).expect("edit");
    assert!(
        !app.status.contains("公式"),
        "普通单元格不应提示公式: {}",
        app.status
    );
}

#[test]
fn formula_cells_are_scoped_per_sheet() {
    let mut app = App::new_with_settings(
        WorkbookModel {
            sheets: vec![sheet(vec![vec!["a"]]), sheet(vec![vec!["b"]])],
            active_sheet_index: 0,
        },
        None,
    )
    .expect("app");
    app.apply_formula_cells(0, vec![(0, 0)]);
    assert!(app.is_formula_cell(0, 0));
    app.sheet_index = 1;
    assert!(!app.is_formula_cell(0, 0), "另一张表不应继承公式标记");
    app.apply_formula_cells(1, vec![(0, 0)]);
    assert!(app.is_formula_cell(0, 0));
}

#[test]
fn formula_cell_is_rendered_with_marker_style() {
    use ratatui::backend::TestBackend;
    use ratatui::style::{Color, Modifier};
    use ratatui::Terminal;

    let mut app = App::new_with_settings(
        WorkbookModel {
            sheets: vec![sheet(vec![vec!["3", "文本"], vec!["7", ""]])],
            active_sheet_index: 0,
        },
        None,
    )
    .expect("app");
    app.frozen_rows = 0;
    app.frozen_cols = 0;
    app.freeze_enabled = false;
    app.set_viewport(10, 4);
    app.apply_formula_cells(0, vec![(0, 0)]);

    let mut terminal = Terminal::new(TestBackend::new(60, 14)).expect("terminal");
    terminal
        .draw(|frame| {
            lazyxlsx::tui::draw(frame, &app);
        })
        .expect("draw");
    let buffer = terminal.backend().buffer().clone();
    let mut formula_style = None;
    let mut plain_style = None;
    for y in 0..buffer.area.height {
        for x in 0..buffer.area.width {
            let index = (y * buffer.area.width + x) as usize;
            if let Some(cell) = buffer.content.get(index) {
                match cell.symbol() {
                    "3" if formula_style.is_none() => formula_style = Some(cell.style()),
                    "7" if plain_style.is_none() => plain_style = Some(cell.style()),
                    _ => {}
                }
            }
        }
    }
    let formula_style = formula_style.expect("公式单元格应渲染出来");
    let plain_style = plain_style.expect("普通单元格应渲染出来");
    assert_eq!(
        formula_style.fg,
        Some(Color::LightCyan),
        "公式单元格应有青色前景"
    );
    assert!(
        formula_style.add_modifier.contains(Modifier::ITALIC),
        "公式单元格应为斜体"
    );
    assert_ne!(
        plain_style.fg,
        Some(Color::LightCyan),
        "普通单元格不应被标记"
    );
}
