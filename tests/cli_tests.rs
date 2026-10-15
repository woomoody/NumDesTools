use std::fs;
use std::path::Path;

use tempfile::TempDir;
use zip::write::SimpleFileOptions;
use zip::CompressionMethod;
use zip::ZipWriter;

#[test]
fn dump_mode_prints_sheet_preview_and_exits() {
    let dir = TempDir::new().expect("tmp dir");
    let workbook = dir.path().join("dump_fixture.xlsx");
    create_fixture_xlsx(&workbook);

    let exe = std::env::var("CARGO_BIN_EXE_lazyxlsx").expect("lazyxlsx bin path");
    let output = std::process::Command::new(exe)
        .arg("--dump")
        .arg(&workbook)
        .output()
        .expect("run lazyxlsx --dump");

    assert!(
        output.status.success(),
        "stderr={} ",
        String::from_utf8_lossy(&output.stderr)
    );
    let stdout = String::from_utf8_lossy(&output.stdout);
    assert!(stdout.contains("Workbook:"));
    assert!(stdout.contains("Sheet1"));
    assert!(stdout.contains("| A"), "表头应有列字母: {stdout}");
    assert!(stdout.contains("hello"));
    assert!(
        stdout.lines().any(|line| line.starts_with("-----+")),
        "应有分隔线: {stdout}"
    );
    assert!(
        !stdout.contains("\u{1b}["),
        "dump output contains ANSI escape"
    );
}

#[test]
fn dump_mode_accepts_width_argument_and_fits_preview() {
    let dir = TempDir::new().expect("tmp dir");
    let workbook = dir.path().join("dump_width_fixture.xlsx");
    create_fixture_xlsx(&workbook);

    let exe = std::env::var("CARGO_BIN_EXE_lazyxlsx").expect("lazyxlsx bin path");
    let output = std::process::Command::new(exe)
        .arg("--dump")
        .arg("--width")
        .arg("30")
        .arg(&workbook)
        .output()
        .expect("run lazyxlsx --dump --width");

    assert!(output.status.success());
    let stdout = String::from_utf8_lossy(&output.stdout);
    for line in stdout.lines().filter(|line| line.contains('|')) {
        assert!(
            unicode_width::UnicodeWidthStr::width(line) <= 30,
            "行宽超出 --width 预算: {line}"
        );
    }
}

#[test]
fn dump_mode_supports_skip_rows_argument() {
    let dir = TempDir::new().expect("tmp dir");
    let workbook = dir.path().join("dump_skip_fixture.xlsx");
    create_fixture_xlsx(&workbook);

    let exe = std::env::var("CARGO_BIN_EXE_lazyxlsx").expect("lazyxlsx bin path");
    let output = std::process::Command::new(exe)
        .arg("--dump")
        .arg("--skip-rows")
        .arg("1")
        .arg(&workbook)
        .output()
        .expect("run lazyxlsx --dump --skip-rows");

    assert!(output.status.success());
    let stdout = String::from_utf8_lossy(&output.stdout);
    assert!(stdout.contains("(skipped first 1 data row(s))"), "{stdout}");
    assert!(stdout.contains("world"));
    assert!(!stdout.contains("hello"));
}

#[test]
fn dump_mode_returns_nonzero_on_load_error() {
    let exe = std::env::var("CARGO_BIN_EXE_lazyxlsx").expect("lazyxlsx bin path");
    let output = std::process::Command::new(exe)
        .arg("--dump")
        .arg("C:/this/path/does/not/exist.xlsx")
        .output()
        .expect("run lazyxlsx --dump missing file");

    assert!(!output.status.success());
    let stderr = String::from_utf8_lossy(&output.stderr);
    assert!(!stderr.trim().is_empty());
}

fn create_fixture_xlsx(path: &Path) {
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
</Relationships>"#,
    );
    write_entry(
        &mut writer,
        "xl/worksheets/sheet1.xml",
        options,
        r#"<?xml version="1.0" encoding="UTF-8"?>
<worksheet>
  <sheetData>
    <row r="1"><c r="A1" t="inlineStr"><is><t>hello</t></is></c></row>
    <row r="2"><c r="A2" t="inlineStr"><is><t>world</t></is></c></row>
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
    use std::io::Write;
    writer.write_all(content.as_bytes()).expect("write file");
}
