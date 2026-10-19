//! T4.2：`--goto` / `--find` 定位接口（Scanner / AI / 脚本联动）。

use std::process::Command;

use lazyxlsx::app::{find_literal, goto_target, App};
use lazyxlsx::model::{CellAddress, SheetModel, WorkbookModel};

fn app_of(sheets: Vec<SheetModel>) -> App {
    let mut app = App::new(WorkbookModel {
        sheets,
        active_sheet_index: 0,
    })
    .expect("app");
    app.set_viewport(10, 6);
    app
}

fn sheet(name: &str, rows: Vec<Vec<&str>>) -> SheetModel {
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
        name: String::from(name),
        rows: row_count,
        cols,
        cells,
        active_cell: None,
        top_left_cell: None,
    }
}

fn sample_app() -> App {
    app_of(vec![
        sheet(
            "Sheet1",
            vec![
                vec!["#", "id", "name"],
                vec!["", "1001", "引导蘑菇"],
                vec!["", "1002", "糖果芽"],
            ],
        ),
        sheet(
            "第二表",
            vec![vec!["#", "id"], vec!["", "2001"], vec!["", "糖果芽"]],
        ),
    ])
}

#[test]
fn goto_plain_address_moves_cursor() {
    let mut app = sample_app();
    let message = goto_target(&mut app, "C3").expect("goto");
    assert_eq!(app.cursor, CellAddress { row: 2, col: 2 });
    assert!(message.contains("Sheet1!C3"), "{message}");
    assert!(app.status.contains("已定位"), "{}", app.status);
    assert_eq!(app.sheet_index, 0);
}

#[test]
fn goto_with_sheet_name_switches_sheet() {
    let mut app = sample_app();
    let message = goto_target(&mut app, "第二表!B2").expect("goto");
    assert_eq!(app.sheet_index, 1);
    assert_eq!(app.cursor, CellAddress { row: 1, col: 1 });
    assert!(message.contains("第二表!B2"), "{message}");

    // 1 基序号也行
    let message = goto_target(&mut app, "1!A1").expect("goto by index");
    assert_eq!(app.sheet_index, 0);
    assert!(message.contains("Sheet1!A1"), "{message}");
}

#[test]
fn goto_accepts_quoted_sheet_names_and_clamps_out_of_range() {
    let mut app = app_of(vec![sheet("我的 表", vec![vec!["a", "b"], vec!["c", "d"]])]);
    let message = goto_target(&mut app, "'我的 表'!B2").expect("goto quoted");
    assert!(message.contains("我的 表!B2"), "{message}");

    // 越界地址被夹到表内，而不是报错或 panic
    let message = goto_target(&mut app, "ZZZ9999").expect("goto clamped");
    assert!(message.contains("我的 表!"), "{message}");
    let (rows, cols) = app.current_sheet_rows_cols().expect("dims");
    assert!(app.cursor.row < rows && app.cursor.col < cols);
}

#[test]
fn goto_reports_clear_errors() {
    let mut app = sample_app();
    let err = goto_target(&mut app, "").expect_err("空目标");
    assert!(err.contains("--goto"), "{err}");

    let err = goto_target(&mut app, "not-an-address").expect_err("非法地址");
    assert!(err.contains("不合法"), "{err}");

    let err = goto_target(&mut app, "没有这张表!A1").expect_err("表不存在");
    assert!(err.contains("没有匹配"), "{err}");
}

#[test]
fn find_literal_jumps_to_first_hit_and_counts() {
    let mut app = sample_app();
    let hits = find_literal(&mut app, "糖果芽").expect("find");
    assert_eq!(hits, 2, "Sheet1 与第二表各一处");
    assert_eq!(app.sheet_index, 0, "先落在当前表的命中");
    assert_eq!(app.cursor, CellAddress { row: 2, col: 2 });
    assert!(app.status.contains("找到 2 处"), "{}", app.status);
    assert!(app.search_query.contains("糖果芽"), "高亮关键字应保留");
}

#[test]
fn find_literal_switches_sheet_when_only_hit_is_elsewhere() {
    let mut app = sample_app();
    let hits = find_literal(&mut app, "2001").expect("find");
    assert_eq!(hits, 1);
    assert_eq!(app.sheet_index, 1, "唯一命中在第二张表 → 应切表");
    assert_eq!(app.cursor, CellAddress { row: 1, col: 1 });
    assert!(app.status.contains("切到第 2 个工作表"), "{}", app.status);
}

#[test]
fn find_literal_handles_missing_text_and_empty_input() {
    let mut app = sample_app();
    let hits = find_literal(&mut app, "不存在的词").expect("find");
    assert_eq!(hits, 0);
    assert!(app.status.contains("未找到"), "{}", app.status);

    let err = find_literal(&mut app, "   ").expect_err("空文本");
    assert!(err.contains("不能为空"), "{err}");
}

#[test]
fn find_literal_is_literal_not_regex() {
    let mut app = app_of(vec![sheet(
        "Sheet1",
        vec![vec!["a+b(c)"], vec!["a+b"], vec!["plain"]],
    )]);
    let hits = find_literal(&mut app, "a+b(c)").expect("find literal");
    assert_eq!(hits, 1, "正则元字符应按字面匹配: {hits}");
    assert_eq!(app.cursor, CellAddress { row: 0, col: 0 });
}

#[test]
fn pending_find_waits_for_rows_then_locates() {
    let mut app = sample_app();
    app.pending_find = Some(String::from("糖果芽"));

    // 行还没加载完：不执行，保留 pending
    assert!(!app.run_pending_find(false));
    assert!(app.pending_find.is_some());

    // 加载完成：执行搜索并跳到第一处命中
    assert!(app.run_pending_find(true));
    assert!(app.pending_find.is_none(), "执行后应清空 pending");
    assert!(app.search_query.contains("糖果芽"));
    assert_eq!(app.cursor, CellAddress { row: 2, col: 2 });
    assert!(app.status.contains("找到 2 处"), "{}", app.status);

    // 没有 pending 时是空操作
    assert!(!app.run_pending_find(true));
}

#[test]
fn pending_find_reports_when_nothing_found() {
    let mut app = sample_app();
    app.pending_find = Some(String::from("查无此词"));
    assert!(app.run_pending_find(true));
    assert!(app.status.contains("未找到"), "{}", app.status);
    assert!(
        app.status.contains("已加载"),
        "应说明只搜了已加载的表: {}",
        app.status
    );
}

#[test]
fn cli_rejects_bad_goto_before_entering_tui() {
    let exe = std::env::var("CARGO_BIN_EXE_lazyxlsx").expect("bin path");
    let fixture = std::env::temp_dir().join("lazyxlsx-locate-fixture.xlsx");
    if !fixture.exists() {
        // 借测试目录里已有的 fixture 生成逻辑不可用时，写一个最小 xlsx
        lazyxlsx_fixture::write(&fixture);
    }

    // 地址不合法 → 退出码 2，stderr 有人话说明（不会进 TUI）
    let output = Command::new(&exe)
        .arg(&fixture)
        .arg("--goto")
        .arg("nonsense")
        .output()
        .expect("run with bad goto");
    assert_eq!(output.status.code(), Some(2), "坏地址应退出码 2");
    let stderr = String::from_utf8_lossy(&output.stderr);
    assert!(stderr.contains("不合法"), "{stderr}");

    // 缺少取值 → 退出码 2
    let output = Command::new(&exe)
        .arg(&fixture)
        .arg("--goto")
        .output()
        .expect("run with missing value");
    assert_eq!(output.status.code(), Some(2));
    assert!(String::from_utf8_lossy(&output.stderr).contains("取值"));

    let _ = std::fs::remove_file(&fixture);
}

/// 最小 xlsx 写入器（只在需要时生成 fixture）。
mod lazyxlsx_fixture {
    use std::io::Write;
    use std::path::Path;

    pub fn write(path: &Path) {
        let file = std::fs::File::create(path).expect("create fixture");
        let mut writer = zip::ZipWriter::new(file);
        let options = zip::write::SimpleFileOptions::default()
            .compression_method(zip::CompressionMethod::Stored);
        let entries: Vec<(&str, &str)> = vec![
            (
                "[Content_Types].xml",
                r#"<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>"#,
            ),
            (
                "_rels/.rels",
                r#"<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>"#,
            ),
            (
                "xl/workbook.xml",
                r#"<?xml version="1.0"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
            ),
            (
                "xl/_rels/workbook.xml.rels",
                r#"<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
            ),
            (
                "xl/worksheets/sheet1.xml",
                r#"<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="A1:C3"/><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>#</t></is></c><c r="B1" t="inlineStr"><is><t>id</t></is></c></row><row r="2"><c r="A2" t="inlineStr"><is><t>1</t></is></c><c r="B2" t="inlineStr"><is><t>糖果芽</t></is></c></row></sheetData></worksheet>"#,
            ),
        ];
        for (name, content) in entries {
            writer.start_file(name, options).expect("start file");
            writer.write_all(content.as_bytes()).expect("write entry");
        }
        writer.finish().expect("finish zip");
    }
}
