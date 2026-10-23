use std::fs;
use std::io::Write;
use std::path::Path;

use lazyxlsx::io::io_xml::{parse_sheet_dimension, parse_sheet_view};
use lazyxlsx::io::stream::{stream_sheet_rows, StreamOptions};
use lazyxlsx::io::{load_sheet_rows, load_workbook, probe_workbook, save_workbook};
use lazyxlsx::model::{CellAddress, CellChange};
use tempfile::TempDir;
use zip::write::SimpleFileOptions;
use zip::CompressionMethod;
use zip::ZipWriter;

#[test]
fn sheet_view_parser_reads_active_and_top_left_cells_with_a1_fallback() {
    let xml = br#"<worksheet><sheetViews><sheetView tabSelected="1"><pane topLeftCell="C5"/><selection activeCell="D7"/></sheetView></sheetViews></worksheet>"#;
    let (active, top_left, selected) = parse_sheet_view(xml).expect("parse sheet view");
    assert_eq!(active.map(|cell| cell.to_a1()), Some(String::from("D7")));
    assert_eq!(top_left.map(|cell| cell.to_a1()), Some(String::from("C5")));
    assert!(selected);

    let (active, top_left, selected) =
        parse_sheet_view(b"<worksheet><sheetData/></worksheet>").expect("parse fallback");
    assert_eq!(active.map(|cell| cell.to_a1()), Some(String::from("A1")));
    assert_eq!(top_left, None);
    assert!(!selected);
}

#[test]
fn load_and_save_patch_only_target_sheet_and_preserve_other_entries() {
    let dir = TempDir::new().expect("tmpdir");
    let file_path = dir.path().join("fixture.xlsx");
    create_fixture_xlsx(&file_path);

    let workbook = load_workbook(&file_path).expect("load workbook");
    assert_eq!(workbook.sheets.len(), 2);
    assert_eq!(workbook.sheets[0].name, String::from("Sheet1"));

    let original = fs::read(&file_path).expect("read original");
    let changes = vec![CellChange {
        sheet_index: 0,
        address: CellAddress { row: 0, col: 0 },
        before: String::new(),
        value: String::from("hello"),
    }];
    save_workbook(&file_path, &workbook, &changes).expect("save workbook");

    let changed = fs::read(&file_path).expect("read changed");
    let orig_entries = read_entries(&original);
    let changed_entries = read_entries(&changed);

    assert_eq!(
        orig_entries
            .iter()
            .map(|(name, _)| name.clone())
            .collect::<Vec<_>>(),
        changed_entries
            .iter()
            .map(|(name, _)| name.clone())
            .collect::<Vec<_>>()
    );

    for (name, data) in &orig_entries {
        if name == "xl/worksheets/sheet1.xml" {
            continue;
        }
        let changed_data = changed_entries
            .iter()
            .find(|(n, _)| n == name)
            .map(|(_, b)| b)
            .expect("entry exists");
        assert_eq!(data, changed_data, "entry should be raw-copied: {name}");
    }

    let sheet1 = changed_entries
        .iter()
        .find(|(name, _)| name == "xl/worksheets/sheet1.xml")
        .map(|(_, bytes)| String::from_utf8_lossy(bytes).to_string())
        .expect("sheet1 exists");
    assert!(sheet1.contains("<c") && sheet1.contains("r=\"A1\""));
    assert!(
        sheet1.contains("s=\"3\""),
        "style attribute must be preserved"
    );
    assert!(
        sheet1.contains("t=\"inlineStr\"") || sheet1.contains("<v>hello</v>"),
        "edited cell should become inlineStr text or numeric v"
    );
    assert!(sheet1.contains("<f>1+1</f>"), "unedited formulas must stay");

    let no_change_path = dir.path().join("nochange.xlsx");
    fs::write(&no_change_path, &original).expect("copy original");
    save_workbook(&no_change_path, &workbook, &[]).expect("save no changes");
    let no_change = fs::read(&no_change_path).expect("read no change");
    assert_eq!(no_change, original, "no changes should not rewrite file");
}

#[test]
fn formula_cell_edit_rejected() {
    let dir = TempDir::new().expect("tmpdir");
    let file_path = dir.path().join("fixture.xlsx");
    create_fixture_xlsx(&file_path);

    let workbook = load_workbook(&file_path).expect("load workbook");
    let changes = vec![CellChange {
        sheet_index: 0,
        address: CellAddress { row: 0, col: 1 }, // B1 has formula
        before: String::new(),
        value: String::from("42"),
    }];
    let result = save_workbook(&file_path, &workbook, &changes);
    let err = result.expect_err("formula cell edit must be rejected");
    assert!(
        err.to_string().contains("B1"),
        "error must mention cell ref B1: {err}"
    );
    assert!(
        err.to_string().contains("formula"),
        "error must mention formula: {err}"
    );
}

#[test]
fn non_formula_cell_edit_allowed() {
    let dir = TempDir::new().expect("tmpdir");
    let file_path = dir.path().join("fixture.xlsx");
    create_fixture_xlsx(&file_path);

    let workbook = load_workbook(&file_path).expect("load workbook");
    let changes = vec![CellChange {
        sheet_index: 0,
        address: CellAddress { row: 0, col: 0 }, // A1 is inlineStr, no formula
        before: String::new(),
        value: String::from("hello"),
    }];
    save_workbook(&file_path, &workbook, &changes).expect("non-formula cell edit must succeed");
    let data = fs::read(&file_path).expect("read back");
    let xml = String::from_utf8_lossy(&data);
    assert!(xml.contains("hello"), "edited value must appear in output");
    assert!(
        xml.contains("<f>1+1</f>"),
        "unedited formula must be preserved"
    );
}

#[test]
fn relative_path_resolution_in_rels() {
    // Test that normalize_target correctly resolves ../ paths from
    // workbook-level rels (e.g. ../docProps/core.xml → docProps/core.xml)
    let dir = TempDir::new().expect("tmpdir");
    let file_path = dir.path().join("relpath.xlsx");
    let file = fs::File::create(&file_path).expect("create");
    let mut writer = ZipWriter::new(file);
    let options = SimpleFileOptions::default().compression_method(CompressionMethod::Stored);

    write_entry(
        &mut writer,
        "[Content_Types].xml",
        options,
        r#"<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
</Types>"#,
    );
    write_entry(
        &mut writer,
        "_rels/.rels",
        options,
        r#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
</Relationships>"#,
    );
    write_entry(
        &mut writer,
        "xl/workbook.xml",
        options,
        r#"<?xml version="1.0" encoding="UTF-8"?>
<workbook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Sheet1" sheetId="1" r:id="rId1"/>
  </sheets>
</workbook>"#,
    );
    write_entry(
        &mut writer,
        "xl/_rels/workbook.xml.rels",
        options,
        r#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>
</Relationships>"#,
    );
    write_entry(
        &mut writer,
        "xl/worksheets/sheet1.xml",
        options,
        r#"<worksheet><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>v</t></is></c></row></sheetData></worksheet>"#,
    );
    write_entry(&mut writer, "xl/theme/theme1.xml", options, "<theme/>");
    write_entry(
        &mut writer,
        "docProps/core.xml",
        options,
        "<coreProperties/>",
    );
    writer.finish().expect("finish zip");

    let workbook = load_workbook(&file_path).expect("load workbook");
    assert_eq!(workbook.sheets.len(), 1);
    assert_eq!(workbook.sheets[0].name, "Sheet1");

    // Edit a cell and save — should succeed with ../ paths resolved correctly
    let changes = vec![CellChange {
        sheet_index: 0,
        address: CellAddress { row: 0, col: 0 },
        before: String::new(),
        value: String::from("edited"),
    }];
    save_workbook(&file_path, &workbook, &changes).expect("save with ../ relpath");
    let data = fs::read(&file_path).expect("read back");
    let xml = String::from_utf8_lossy(&data);
    assert!(xml.contains("edited"), "edited value must appear");
}

#[test]
// 真实 Item.xlsx 是 77426×85：debug 构建下全量 load+save 要吃掉数 GB 内存与数分钟 CPU，
// 曾把整台机器拖到未响应 —— 默认不跑（本工程 `cargo test` 是门禁，不能变成卡机器的东西）。
// 需要时手动跑：`cargo test --release --test io_tests -- --ignored real_item_fixture_optional_smoke`
#[ignore = "重型真实文件 smoke（debug 下会吃满内存/CPU，需手动跑）"]
fn real_item_fixture_optional_smoke() {
    let item = Path::new(r"C:\M1Work\public\Excels\Tables\Item.xlsx");
    if !item.exists() {
        return;
    }
    let dir = TempDir::new().expect("tmpdir");
    let copy_path = dir.path().join("Item.copy.xlsx");
    fs::copy(item, &copy_path).expect("copy item");
    let model = load_workbook(&copy_path).expect("load item");
    let changes = vec![CellChange {
        sheet_index: 0,
        address: CellAddress { row: 0, col: 0 },
        before: String::new(),
        value: String::from("lazyxlsx-test"),
    }];
    save_workbook(&copy_path, &model, &changes).expect("save item");
    let data = fs::read(&copy_path).expect("read item copy");
    let names = read_entries(&data)
        .iter()
        .map(|(n, _)| n.clone())
        .collect::<Vec<_>>();
    assert!(names.contains(&String::from("xl/worksheets/sheet1.xml")));
    assert!(names.contains(&String::from("xl/worksheets/sheet2.xml")));
}

#[test]
fn parse_sheet_dimension_reads_ref_range_and_handles_missing() {
    assert_eq!(
        parse_sheet_dimension(
            br#"<worksheet><dimension ref="A1:AH2493"/><sheetData/></worksheet>"#
        )
        .expect("dimension"),
        Some((2493, 34))
    );
    assert_eq!(
        parse_sheet_dimension(br#"<worksheet><dimension ref="B2"/><sheetData/></worksheet>"#)
            .expect("single cell"),
        Some((2, 2))
    );
    assert_eq!(
        parse_sheet_dimension(b"<worksheet><sheetData/></worksheet>").expect("missing"),
        None
    );
}

#[test]
fn probe_workbook_reports_dimensions_without_materializing_rows() {
    let dir = TempDir::new().expect("tmpdir");
    let path = dir.path().join("dim.xlsx");
    create_dimension_fixture_xlsx(&path);

    let probe = probe_workbook(&path).expect("probe");
    assert_eq!(probe.sheets.len(), 2);
    assert_eq!(probe.sheets[0].name, String::from("Sheet1"));
    assert_eq!((probe.sheets[0].rows, probe.sheets[0].cols), (10, 4));
    assert_eq!((probe.sheets[1].rows, probe.sheets[1].cols), (3, 2));

    let model = probe.to_lazy_model();
    assert_eq!(model.sheets[0].rows, 10);
    assert_eq!(model.sheets[0].loaded_rows(), 0);
    assert_eq!(model.sheets[0].get(CellAddress { row: 0, col: 0 }), None);
    assert!(!model.sheets[0].is_row_loaded(0));
}

#[test]
fn load_sheet_rows_bounded_returns_requested_prefix() {
    let dir = TempDir::new().expect("tmpdir");
    let path = dir.path().join("dim.xlsx");
    create_dimension_fixture_xlsx(&path);

    let full = load_workbook(&path).expect("full load");
    let bounded = load_sheet_rows(&path, "Sheet1", Some(2)).expect("bounded load");
    assert_eq!(bounded.len(), 2);
    assert_eq!(bounded[0][0], full.sheets[0].cells[0][0]);
    assert_eq!(bounded[1][0], full.sheets[0].cells[1][0]);

    let everything = load_sheet_rows(&path, "Sheet1", None).expect("full row load");
    assert_eq!(everything.len(), full.sheets[0].cells.len());
}

#[test]
fn stream_sheet_rows_matches_full_load_and_honors_limits() {
    let dir = TempDir::new().expect("tmpdir");
    let path = dir.path().join("dim.xlsx");
    create_dimension_fixture_xlsx(&path);

    // 流式读取应与整表加载逐格一致（前两行做抽样比对）
    let mut streamed: Vec<(usize, Vec<String>)> = Vec::new();
    let stats = stream_sheet_rows(&path, "Sheet1", &StreamOptions::default(), |row, cells| {
        streamed.push((row, cells));
        true
    })
    .expect("stream");
    assert_eq!(stats.rows_emitted, 10);
    let full = load_workbook(&path).expect("full load");
    for (row, cells) in streamed.iter().take(2) {
        for col in 0..2 {
            assert_eq!(
                cells.get(col).map(String::as_str).unwrap_or(""),
                full.sheets[0].cells[*row][col],
                "row {row} col {col}"
            );
        }
    }

    // max_rows 提前停止
    let bounded = stream_sheet_rows(
        &path,
        "Sheet1",
        &StreamOptions {
            max_rows: Some(2),
            max_cols: None,
        },
        |_, _| true,
    )
    .expect("bounded stream");
    assert_eq!(bounded.rows_emitted, 2);
    assert!(bounded.truncated);

    // 回调返回 false 立即取消
    let mut seen = 0usize;
    let cancelled = stream_sheet_rows(&path, "Sheet1", &StreamOptions::default(), |_, _| {
        seen += 1;
        false
    })
    .expect("cancelled stream");
    assert_eq!(seen, 1);
    assert_eq!(cancelled.rows_emitted, 1);
}

fn create_dimension_fixture_xlsx(path: &Path) {
    let file = fs::File::create(path).expect("create fixture");
    let mut writer = ZipWriter::new(file);
    let options = SimpleFileOptions::default().compression_method(CompressionMethod::Stored);

    let mut sheet1_rows = String::new();
    for row in 1..=10usize {
        sheet1_rows.push_str(&format!(
            "<row r=\"{row}\"><c r=\"A{row}\" t=\"inlineStr\"><is><t>r{row}</t></is></c><c r=\"B{row}\" t=\"inlineStr\"><is><t>c{row}</t></is></c></row>"
        ));
    }
    let sheet1 = format!(
        r#"<?xml version="1.0" encoding="UTF-8"?>
<worksheet>
  <dimension ref="A1:D10"/>
  <sheetViews><sheetView tabSelected="1"><selection activeCell="B2"/></sheetView></sheetViews>
  <sheetData>{sheet1_rows}</sheetData>
</worksheet>"#
    );
    let sheet2 = r#"<?xml version="1.0" encoding="UTF-8"?>
<worksheet>
  <dimension ref="A1:B3"/>
  <sheetData>
    <row r="1"><c r="A1" t="inlineStr"><is><t>s2a</t></is></c></row>
    <row r="2"><c r="A2" t="inlineStr"><is><t>s2b</t></is></c></row>
    <row r="3"><c r="A3" t="inlineStr"><is><t>s2c</t></is></c></row>
  </sheetData>
</worksheet>"#;

    write_entry(
        &mut writer,
        "[Content_Types].xml",
        options,
        r#"<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>"#,
    );
    write_entry(
        &mut writer,
        "_rels/.rels",
        options,
        r#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#,
    );
    write_entry(
        &mut writer,
        "xl/workbook.xml",
        options,
        r#"<?xml version="1.0" encoding="UTF-8"?>
<workbook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Sheet1" sheetId="1" r:id="rId1"/>
    <sheet name="Sheet2" sheetId="2" r:id="rId2"/>
  </sheets>
</workbook>"#,
    );
    write_entry(
        &mut writer,
        "xl/_rels/workbook.xml.rels",
        options,
        r#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
</Relationships>"#,
    );
    write_entry(&mut writer, "xl/worksheets/sheet1.xml", options, &sheet1);
    write_entry(&mut writer, "xl/worksheets/sheet2.xml", options, sheet2);
    writer.finish().expect("finish zip");
}

fn create_fixture_xlsx(path: &Path) {
    create_fixture_with_sheet1(path, None);
}

fn create_fixture_with_sheet1(path: &Path, sheet1: Option<&str>) {
    let file = fs::File::create(path).expect("create fixture");
    let mut writer = ZipWriter::new(file);
    let options = SimpleFileOptions::default().compression_method(CompressionMethod::Stored);

    write_entry(
        &mut writer,
        "[Content_Types].xml",
        options,
        r#"<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>"#,
    );
    write_entry(
        &mut writer,
        "_rels/.rels",
        options,
        r#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#,
    );
    write_entry(
        &mut writer,
        "docProps/custom.xml",
        options,
        "<customProps/>",
    );
    write_entry(&mut writer, "EPPlusLicense.txt", options, "license");
    write_entry(
        &mut writer,
        "xl/workbook.xml",
        options,
        r#"<?xml version="1.0" encoding="UTF-8"?>
<workbook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Sheet1" sheetId="1" r:id="rId1"/>
    <sheet name="Sheet2" sheetId="2" r:id="rId2"/>
  </sheets>
</workbook>"#,
    );
    write_entry(
        &mut writer,
        "xl/_rels/workbook.xml.rels",
        options,
        r#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
</Relationships>"#,
    );
    write_entry(
        &mut writer,
        "xl/worksheets/sheet1.xml",
        options,
        sheet1.unwrap_or(
            r#"<?xml version="1.0" encoding="UTF-8"?>
<worksheet>
  <sheetData>
    <row r="1">
      <c r="A1" s="3" t="inlineStr"><is><t>old</t></is></c>
      <c r="B1" s="9"><f>1+1</f><v>2</v></c>
    </row>
  </sheetData>
</worksheet>"#,
        ),
    );
    write_entry(
        &mut writer,
        "xl/worksheets/sheet2.xml",
        options,
        r#"<?xml version="1.0" encoding="UTF-8"?>
<worksheet>
  <sheetData>
    <row r="1"><c r="A1" t="inlineStr"><is><t>s2</t></is></c></row>
  </sheetData>
</worksheet>"#,
    );
    writer.finish().expect("finish zip");
}

fn write_entry(
    writer: &mut ZipWriter<fs::File>,
    name: &str,
    options: SimpleFileOptions,
    content: &str,
) {
    writer.start_file(name, options).expect("start file");
    writer.write_all(content.as_bytes()).expect("write file");
}

fn read_entries(bytes: &[u8]) -> Vec<(String, Vec<u8>)> {
    let mut archive = zip::ZipArchive::new(std::io::Cursor::new(bytes.to_vec())).expect("zip");
    let mut out = Vec::new();
    for i in 0..archive.len() {
        let mut f = archive.by_index(i).expect("entry");
        let mut data = Vec::new();
        std::io::Read::read_to_end(&mut f, &mut data).expect("read entry");
        out.push((f.name().to_string(), data));
    }
    out
}

fn change_at(a1: &str, value: &str) -> CellChange {
    CellChange {
        sheet_index: 0,
        address: CellAddress::from_a1(a1).expect("a1"),
        before: String::new(),
        value: value.to_string(),
    }
}

fn patched(xml: &str, edits: &[CellChange]) -> String {
    let out = lazyxlsx::io::io_xml::patch_sheet_xml(xml.as_bytes(), edits.iter().collect())
        .expect("patch");
    String::from_utf8(out).expect("utf8")
}

#[test]
fn patch_inserts_missing_cell_in_column_order_inheriting_nothing() {
    let xml = r#"<worksheet><sheetData><row r="1"><c r="A1"><v>1</v></c><c r="C1"><v>3</v></c></row></sheetData></worksheet>"#;
    let out = patched(xml, &[change_at("B1", "x")]);
    let a = out.find(r#"r="A1""#).expect("A1");
    let b = out.find(r#"r="B1""#).expect("B1");
    let c = out.find(r#"r="C1""#).expect("C1");
    assert!(a < b && b < c, "{out}");
    assert!(out.contains(r#"<c r="B1" t="inlineStr"><is><t xml:space="preserve">x</t></is></c>"#));
}

#[test]
fn patch_appends_cell_at_row_end_and_creates_missing_row_in_order() {
    let xml = r#"<worksheet><sheetData><row r="1"><c r="A1"><v>1</v></c></row><row r="3"><c r="A3"><v>3</v></c></row></sheetData></worksheet>"#;
    let out = patched(xml, &[change_at("B1", "7"), change_at("A2", "mid")]);
    assert!(
        out.contains(r#"<c r="A1"><v>1</v></c><c r="B1"><v>7</v></c></row>"#),
        "{out}"
    );
    let r1 = out.find(r#"<row r="1""#).expect("r1");
    let r2 = out.find(r#"<row r="2""#).expect("r2");
    let r3 = out.find(r#"<row r="3""#).expect("r3");
    assert!(r1 < r2 && r2 < r3, "{out}");
}

#[test]
fn patch_handles_self_closing_row_and_empty_sheet_data() {
    let xml = r#"<worksheet><sheetData><row r="1"/></sheetData></worksheet>"#;
    let out = patched(xml, &[change_at("A1", "9")]);
    assert!(
        out.contains(r#"<row r="1"><c r="A1"><v>9</v></c></row>"#),
        "{out}"
    );

    let xml = r#"<worksheet><sheetData/></worksheet>"#;
    let out = patched(xml, &[change_at("A2", "z")]);
    assert!(
        out.contains(r#"<sheetData><row r="2"><c r="A2" t="inlineStr">"#),
        "{out}"
    );
    assert!(out.contains("</sheetData>"), "{out}");
}

#[test]
fn patch_self_closing_cell_does_not_leave_stray_slash() {
    let xml = r#"<worksheet><sheetData><row r="1"><c r="A1" s="2"/></row></sheetData></worksheet>"#;
    let out = patched(xml, &[change_at("A1", "5")]);
    assert!(out.contains(r#"<c r="A1" s="2"><v>5</v></c>"#), "{out}");
}

#[test]
fn patch_new_row_extends_dimension_and_inherits_style_from_row_above() {
    let xml = r#"<worksheet><dimension ref="A1:B2"/><sheetData><row r="1"><c r="A1" s="3"><v>1</v></c><c r="B1" s="4"><v>2</v></c></row><row r="2"><c r="A2" s="3"><v>2</v></c><c r="B2" s="4"><v>3</v></c></row></sheetData></worksheet>"#;
    let out = patched(xml, &[change_at("A3", "3"), change_at("B3", "x")]);
    assert!(out.contains(r#"<dimension ref="A1:B3"/>"#), "{out}");
    assert!(out.contains(r#"<c r="A3" s="3"><v>3</v></c>"#), "{out}");
    assert!(out.contains(r#"<c r="B3" s="4" t="inlineStr">"#), "{out}");
}

#[test]
fn append_guard_rejects_structures_that_would_break_on_new_rows() {
    use lazyxlsx::io::io_xml::append_blocker;
    let ok = r#"<worksheet><dimension ref="A1:B2"/><sheetData/></worksheet>"#;
    assert_eq!(append_blocker(ok.as_bytes(), 2), None);
    for (tag, xml) in [
        (
            "tableParts",
            r#"<worksheet><sheetData/><tableParts count="1"><tablePart r:id="rId1"/></tableParts></worksheet>"#,
        ),
        (
            "autoFilter",
            r#"<worksheet><sheetData/><autoFilter ref="A1:B2"/></worksheet>"#,
        ),
        (
            "dataValidation",
            r#"<worksheet><sheetData/><dataValidations count="1"><dataValidation sqref="A2:A5"/></dataValidations></worksheet>"#,
        ),
        (
            "mergeCell",
            r#"<worksheet><sheetData/><mergeCells count="1"><mergeCell ref="A2:B2"/></mergeCells></worksheet>"#,
        ),
    ] {
        let reason = append_blocker(xml.as_bytes(), 2).unwrap_or_default();
        assert!(reason.contains(tag), "{tag}: {reason}");
    }
    let far = r#"<worksheet><sheetData/><mergeCells count="1"><mergeCell ref="A9:B9"/></mergeCells></worksheet>"#;
    assert_eq!(append_blocker(far.as_bytes(), 2), None);
}

#[test]
fn check_append_allowed_reads_sheet_xml_from_disk() {
    let dir = TempDir::new().expect("tmpdir");
    let file_path = dir.path().join("fixture.xlsx");
    create_fixture_xlsx(&file_path);
    assert_eq!(
        lazyxlsx::io::check_append_allowed(&file_path, "Sheet1", 1).expect("check"),
        None
    );
    assert!(lazyxlsx::io::check_append_allowed(&file_path, "Nope", 1).is_err());
}

#[test]
fn addrow_survives_save_and_reload_with_next_id() {
    use lazyxlsx::app::{apply_action, App, AppAction};
    let dir = TempDir::new().expect("tmpdir");
    let file_path = dir.path().join("table.xlsx");
    let sheet1 = r#"<?xml version="1.0" encoding="UTF-8"?>
<worksheet><dimension ref="A1:B5"/><sheetData>
<row r="1"><c r="A1" t="inlineStr"><is><t>#</t></is></c><c r="B1" t="inlineStr"><is><t>name</t></is></c></row>
<row r="2"><c r="B2" t="inlineStr"><is><t>名</t></is></c></row>
<row r="3"><c r="B3" t="inlineStr"><is><t>string</t></is></c></row>
<row r="4"><c r="A4" s="5"><v>1</v></c><c r="B4" t="inlineStr"><is><t>a</t></is></c></row>
<row r="5"><c r="A5" s="5"><v>2</v></c><c r="B5" t="inlineStr"><is><t>b</t></is></c></row>
</sheetData></worksheet>"#;
    create_fixture_with_sheet1(&file_path, Some(sheet1));

    let workbook = load_workbook(&file_path).expect("load");
    let mut app = App::new_with_settings(workbook, None).expect("app");
    app.set_workbook_path(&file_path);
    apply_action(&mut app, AppAction::CommandBegin).expect("begin");
    for c in "addrow".chars() {
        apply_action(&mut app, AppAction::CommandChar(c)).expect("char");
    }
    apply_action(&mut app, AppAction::CommandSubmit).expect("submit");
    assert!(app.status.contains("已追加第 6 行"), "{}", app.status);

    save_workbook(&file_path, &app.workbook, &app.changes).expect("save");
    let reloaded = load_workbook(&file_path).expect("reload");
    let sheet = &reloaded.sheets[0];
    assert_eq!(sheet.rows, 6);
    assert_eq!(sheet.get(CellAddress { row: 5, col: 0 }), Some("3"));
    let xml = String::from_utf8(
        read_entries(&fs::read(&file_path).expect("bytes"))
            .into_iter()
            .find(|(n, _)| n == "xl/worksheets/sheet1.xml")
            .expect("sheet1")
            .1,
    )
    .expect("utf8");
    assert!(xml.contains(r#"<dimension ref="A1:B6"/>"#), "{xml}");
    assert!(xml.contains(r#"<c r="A6" s="5">"#), "{xml}");
}
