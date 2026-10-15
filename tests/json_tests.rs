//! 无头 JSON CLI（T4.5）测试：信封、三条命令、退出码、stdout/stderr 分离。
//! 契约见 docs/json-schema.md。

use std::fs;
use std::io::Write;
use std::path::{Path, PathBuf};
use std::process::{Command, Output};

use serde_json::Value;
use tempfile::TempDir;
use zip::write::SimpleFileOptions;
use zip::CompressionMethod;
use zip::ZipWriter;

/// 造一个带样式的最小 xlsx：
/// - A 列是 `#` 标记、B 列表头为空（触发 blank_headers）、C 列正常
/// - B4 用 numFmt 10（0.00%），值为 0.5 → 显示 50.00%
fn write_fixture_xlsx(path: &Path) {
    if let Some(parent) = path.parent() {
        fs::create_dir_all(parent).expect("mkdir");
    }
    let file = fs::File::create(path).expect("create fixture");
    let mut writer = ZipWriter::new(file);
    let options = SimpleFileOptions::default().compression_method(CompressionMethod::Stored);

    let entries: Vec<(&str, String)> = vec![
        (
            "[Content_Types].xml",
            String::from(
                r#"<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>"#,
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
                r#"<?xml version="1.0"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/><sheet name="第二表" sheetId="2" r:id="rId2"/></sheets></workbook>"#,
            ),
        ),
        (
            "xl/_rels/workbook.xml.rels",
            String::from(
                r#"<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/></Relationships>"#,
            ),
        ),
        (
            "xl/styles.xml",
            String::from(
                r#"<?xml version="1.0"?><styleSheet><cellXfs count="2"><xf numFmtId="0"/><xf numFmtId="10"/></cellXfs></styleSheet>"#,
            ),
        ),
        (
            "xl/worksheets/sheet1.xml",
            String::from(
                r#"<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="A1:D4"/><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>#</t></is></c><c r="C1" t="inlineStr"><is><t>id</t></is></c></row><row r="2"><c r="A2" t="inlineStr"><is><t>#</t></is></c><c r="B2" t="inlineStr"><is><t>int</t></is></c><c r="C2" t="inlineStr"><is><t>string</t></is></c></row><row r="3"><c r="A3" t="inlineStr"><is><t>#</t></is></c><c r="B3" t="inlineStr"><is><t>权重</t></is></c><c r="C3" t="inlineStr"><is><t>名称</t></is></c></row><row r="4"><c r="A4"><v>1001</v></c><c r="B4" s="1"><v>0.5</v></c><c r="C4" t="inlineStr"><is><t>引导蘑菇</t></is></c><c r="D4" t="inlineStr"><is><t>备注值</t></is></c></row></sheetData></worksheet>"#,
            ),
        ),
        (
            "xl/worksheets/sheet2.xml",
            String::from(
                r#"<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="A1:A1"/><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>only</t></is></c></row></sheetData></worksheet>"#,
            ),
        ),
    ];

    for (name, content) in entries {
        writer.start_file(name, options).expect("start file");
        writer.write_all(content.as_bytes()).expect("write entry");
    }
    writer.finish().expect("finish zip");
}

fn fixture() -> (TempDir, PathBuf) {
    let dir = TempDir::new().expect("tmpdir");
    let path = dir.path().join("book.xlsx");
    write_fixture_xlsx(&path);
    (dir, path)
}

fn bin() -> String {
    std::env::var("CARGO_BIN_EXE_lazyxlsx").expect("bin path")
}

fn run_json(args: &[&str]) -> Output {
    Command::new(bin())
        .arg("--json")
        .args(args)
        .output()
        .expect("run lazyxlsx --json")
}

/// 成功时的 stdout 必须是**一段**合法 JSON，且 stderr 为空（stdout 只放结果）。
fn parse_success(output: &Output) -> Value {
    assert!(
        output.status.success(),
        "expected success, got {:?}; stderr={}",
        output.status.code(),
        String::from_utf8_lossy(&output.stderr)
    );
    assert!(
        output.stderr.is_empty(),
        "成功时 stderr 应为空: {}",
        String::from_utf8_lossy(&output.stderr)
    );
    let stdout = String::from_utf8_lossy(&output.stdout);
    assert!(!stdout.contains('\u{1b}'), "输出不该有 ANSI 转义");
    serde_json::from_str(&stdout).expect("stdout 应是合法 JSON")
}

/// 失败时 stdout 为空、stderr 是信封 JSON，并返回退出码。
fn parse_failure(output: &Output) -> (i32, Value) {
    assert!(
        !output.status.success(),
        "expected failure, but exit code was 0"
    );
    assert!(
        output.stdout.is_empty(),
        "失败时 stdout 应为空: {}",
        String::from_utf8_lossy(&output.stdout)
    );
    let stderr = String::from_utf8_lossy(&output.stderr);
    let value: Value = serde_json::from_str(&stderr).expect("stderr 应是信封 JSON");
    (output.status.code().unwrap_or(-1), value)
}

#[test]
fn inspect_reports_envelope_and_sheets() {
    let (_dir, path) = fixture();
    let output = run_json(&["inspect", path.to_str().unwrap()]);
    let value = parse_success(&output);

    assert_eq!(value["schema_version"], "1.0");
    assert_eq!(value["command"], "inspect");
    assert_eq!(value["error"], Value::Null);
    assert_eq!(value["file"]["format"], "xlsx");
    assert!(value["file"]["bytes"].as_u64().unwrap_or(0) > 0);

    let data = &value["data"];
    assert_eq!(data["sheet_count"], 2);
    assert_eq!(data["active_sheet"], 0);
    assert_eq!(data["sheets"][0]["name"], "Sheet1");
    assert_eq!(data["sheets"][1]["name"], "第二表");
    assert_eq!(data["sheets"][0]["rows"], 4);
    assert_eq!(
        data["sheets"][0]["cols"], 4,
        "维度取声明/实际最大（加了 D 列）"
    );
    // 表头检测只给活动表
    assert!(data["sheets"][0]["header_rows"].is_number());
    assert_eq!(data["sheets"][1]["header_rows"], Value::Null);
}

#[test]
fn read_range_maps_real_row_numbers() {
    let (_dir, path) = fixture();
    let output = run_json(&["read", path.to_str().unwrap(), "--range", "A3:C4"]);
    let value = parse_success(&output);
    let data = &value["data"];

    assert_eq!(data["range"], "A3:C4");
    assert_eq!(data["row_numbers"], serde_json::json!([3, 4]));
    assert_eq!(data["rows"][0][1], "权重");
    assert_eq!(data["rows"][1][0], "1001");
    assert_eq!(data["rows"][1][2], "引导蘑菇");
    assert_eq!(data["truncated"], false);
}

#[test]
fn read_skip_limit_and_sheet_selection() {
    let (_dir, path) = fixture();
    let output = run_json(&[
        "read",
        path.to_str().unwrap(),
        "--sheet",
        "第二表",
        "--limit",
        "5",
    ]);
    let value = parse_success(&output);
    assert_eq!(value["data"]["sheet"]["name"], "第二表");
    assert_eq!(value["data"]["row_numbers"], serde_json::json!([1]));
    assert_eq!(value["data"]["rows"][0][0], "only");

    // 1 基序号也能选表
    let by_index = run_json(&["read", path.to_str().unwrap(), "--sheet", "2"]);
    assert_eq!(parse_success(&by_index)["data"]["sheet"]["index"], 1);
}

#[test]
fn read_exposes_numfmt_display_overrides() {
    let (_dir, path) = fixture();
    let output = run_json(&["read", path.to_str().unwrap(), "--range", "A4:C4"]);
    let value = parse_success(&output);
    let overrides = value["data"]["display_overrides"]
        .as_array()
        .expect("覆盖数组");
    assert_eq!(overrides.len(), 1, "只有 B4 有 numFmt 差异: {overrides:?}");
    assert_eq!(overrides[0][0], 3, "0 基行号");
    assert_eq!(overrides[0][1], 1, "0 基列号");
    assert_eq!(overrides[0][2], "50.00%");
    // 原始值仍是原始值（脚本写回语义一致）
    assert_eq!(value["data"]["rows"][0][1], "0.5");
}

#[test]
fn check_reports_findings_with_exit_code_1() {
    let (_dir, path) = fixture();
    let output = run_json(&["check", path.to_str().unwrap()]);
    assert_eq!(
        output.status.code(),
        Some(1),
        "有 findings 应退出码 1；stdout={}",
        String::from_utf8_lossy(&output.stdout)
    );
    let value: Value =
        serde_json::from_str(&String::from_utf8_lossy(&output.stdout)).expect("stdout JSON");
    let data = &value["data"];
    assert_eq!(data["counts"]["blank_headers"], 1, "D 列表头空但列里有数据");
    assert_eq!(data["header_confident"], true);
    let findings = data["findings"].as_array().expect("findings");
    assert!(!findings.is_empty());
    let blank = findings
        .iter()
        .find(|item| item["kind"] == "blank_headers")
        .expect("blank_headers 条目");
    assert_eq!(blank["severity"], "错误");
    assert_eq!(blank["col"], 3);
    assert_eq!(blank["location"], "D 列");
    assert!(blank["message"].as_str().unwrap_or("").contains("表头"));
    // 提示类不影响 findings
    assert_eq!(data["notices"].as_array().map(Vec::len), Some(0));
}

#[test]
fn errors_go_to_stderr_with_semantic_exit_codes() {
    let (_dir, path) = fixture();

    // 文件不存在 → not_found / 2
    let (code, value) = parse_failure(&run_json(&["read", "C:/definitely/missing.xlsx"]));
    assert_eq!(code, 2);
    assert_eq!(value["error"]["code"], "not_found");
    assert_eq!(value["data"], Value::Null);
    assert_eq!(value["schema_version"], "1.0");

    // sheet 不存在 → sheet_not_found / 2
    let (code, value) = parse_failure(&run_json(&[
        "read",
        path.to_str().unwrap(),
        "--sheet",
        "没有这个表",
    ]));
    assert_eq!(code, 2);
    assert_eq!(value["error"]["code"], "sheet_not_found");
    assert!(
        value["error"]["message"]
            .as_str()
            .unwrap_or("")
            .contains("Sheet1"),
        "错误信息应列出可用表名"
    );

    // 未知命令 → invalid_args / 2
    let (code, value) = parse_failure(&run_json(&["explode", path.to_str().unwrap()]));
    assert_eq!(code, 2);
    assert_eq!(value["error"]["code"], "invalid_args");

    // 区域不合法 → invalid_args / 2
    let (code, value) = parse_failure(&run_json(&[
        "read",
        path.to_str().unwrap(),
        "--range",
        "nonsense",
    ]));
    assert_eq!(code, 2);
    assert_eq!(value["error"]["code"], "invalid_args");

    // 不是工作簿 → invalid_workbook / 2
    let dir = TempDir::new().expect("tmpdir");
    let junk = dir.path().join("junk.xlsx");
    fs::write(&junk, b"not a zip").expect("write junk");
    let (code, value) = parse_failure(&run_json(&["inspect", junk.to_str().unwrap()]));
    assert_eq!(code, 2);
    assert_eq!(value["error"]["code"], "invalid_workbook");
}

#[test]
fn check_on_clean_sheet_exits_zero() {
    let (_dir, path) = fixture();
    // 第二表只有一行数据、无空表头 → 干净
    let output = run_json(&["check", path.to_str().unwrap(), "--sheet", "第二表"]);
    assert_eq!(
        output.status.code(),
        Some(0),
        "干净表应退出码 0；stdout={}",
        String::from_utf8_lossy(&output.stdout)
    );
    let value: Value =
        serde_json::from_str(&String::from_utf8_lossy(&output.stdout)).expect("stdout JSON");
    assert_eq!(value["data"]["findings"].as_array().map(Vec::len), Some(0));
    assert!(value["data"]["summary"]
        .as_str()
        .unwrap_or("")
        .contains("表体检通过"));
    // 表头没检测出来时给的是「提示」而不是 findings，退出码保持 0
    assert_eq!(value["data"]["header_confident"], false);
    assert_eq!(value["data"]["notices"].as_array().map(Vec::len), Some(1));
}

#[test]
fn json_mode_is_documented_in_usage() {
    let output = Command::new(bin())
        .arg("--json")
        .output()
        .expect("run --json without args");
    assert_eq!(output.status.code(), Some(2), "缺参数应退出码 2");
    let stderr = String::from_utf8_lossy(&output.stderr);
    let value: Value = serde_json::from_str(&stderr).expect("stderr 信封");
    assert_eq!(value["error"]["code"], "invalid_args");
    assert!(value["error"]["message"]
        .as_str()
        .unwrap_or("")
        .contains("inspect"));
}
