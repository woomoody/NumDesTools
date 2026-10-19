//! 「谁的锅」（blame）集成测试：临时 git 仓里造 xlsx，跨提交追溯某格的值变化链。
//!
//! 覆盖：跨提交变更链 / 未提交的工作区改动 / 插入行后仍按行键跟踪 / 表头行拒绝。

use std::fs;
use std::path::{Path, PathBuf};
use std::process::Command;

use lazyxlsx::blame::{blame, BlameError};
use tempfile::TempDir;
use zip::write::SimpleFileOptions;
use zip::{CompressionMethod, ZipWriter};

fn write_entry(
    writer: &mut ZipWriter<fs::File>,
    name: &str,
    options: SimpleFileOptions,
    content: &str,
) {
    use std::io::Write;
    writer.start_file(name, options).expect("start file");
    writer.write_all(content.as_bytes()).expect("write file");
}

/// 造一个单表 xlsx，`sheet_data` 直接塞进 `<sheetData>`。
fn write_book(path: &Path, sheet_data: &str) {
    let file = fs::File::create(path).expect("create");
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
        &format!("<worksheet><sheetData>{sheet_data}</sheetData></worksheet>"),
    );
    writer.finish().expect("finish zip");
}

fn cell(ref_: &str, value: &str) -> String {
    format!(r#"<c r="{ref_}" t="inlineStr"><is><t>{value}</t></is></c>"#)
}

/// 数据表：row2 = 字段名（id / #备注 / name），row3、row4 = 数据行。
fn book_xml(row3_name: &str, extra_row: Option<(&str, &str, &str)>) -> String {
    let mut xml = String::new();
    xml.push_str(&format!(r#"<row r="1">{}</row>"#, cell("A1", "#")));
    xml.push_str(&format!(
        r#"<row r="2">{}{}{}</row>"#,
        cell("A2", "id"),
        cell("B2", "#备注"),
        cell("C2", "name")
    ));
    let mut row_index = 3;
    if let Some((id, note, name)) = extra_row {
        xml.push_str(&format!(
            r#"<row r="{row_index}">{}{}{}</row>"#,
            cell(&format!("A{row_index}"), id),
            cell(&format!("B{row_index}"), note),
            cell(&format!("C{row_index}"), name)
        ));
        row_index += 1;
    }
    xml.push_str(&format!(
        r#"<row r="{row_index}">{}{}{}</row>"#,
        cell(&format!("A{row_index}"), "1001"),
        cell(&format!("B{row_index}"), "备注A"),
        cell(&format!("C{row_index}"), row3_name)
    ));
    xml.push_str(&format!(
        r#"<row r="{}">{}{}{}</row>"#,
        row_index + 1,
        cell(&format!("A{}", row_index + 1), "1002"),
        cell(&format!("B{}", row_index + 1), "备注B"),
        cell(&format!("C{}", row_index + 1), "x")
    ));
    xml
}

fn git(dir: &Path, args: &[&str]) {
    let status = Command::new("git")
        .arg("-C")
        .arg(dir)
        .args(args)
        .env("GIT_AUTHOR_NAME", "tester")
        .env("GIT_AUTHOR_EMAIL", "tester@example.com")
        .env("GIT_COMMITTER_NAME", "tester")
        .env("GIT_COMMITTER_EMAIL", "tester@example.com")
        .output()
        .expect("run git");
    assert!(
        status.status.success(),
        "git {args:?} 失败：{}",
        String::from_utf8_lossy(&status.stderr)
    );
}

struct Fixture {
    _dir: TempDir,
    book: PathBuf,
    cache: PathBuf,
}

impl Fixture {
    fn new() -> Self {
        let dir = TempDir::new().expect("tmpdir");
        git(dir.path(), &["init", "-q"]);
        let book = dir.path().join("Table.xlsx");
        let cache = dir.path().join("cache");
        write_book(&book, &book_xml("旧", None));
        git(dir.path(), &["add", "."]);
        git(dir.path(), &["commit", "-q", "-m", "初始"]);
        Self {
            _dir: dir,
            book,
            cache,
        }
    }

    fn blame_c3(&self, row: usize) -> Result<lazyxlsx::blame::BlameReport, BlameError> {
        blame(&self.book, "Sheet1", row, 3, None, 50, Some(&self.cache))
    }
}

#[test]
fn tracks_value_change_across_commits() {
    let f = Fixture::new();
    // 第二个提交：把 1001 那行的 name 从「旧」改成「新」
    write_book(&f.book, &book_xml("新", None));
    git(f._dir.path(), &["add", "."]);
    git(f._dir.path(), &["commit", "-q", "-m", "改名字"]);

    let report = f.blame_c3(3).expect("blame");
    assert_eq!(report.column_name, "name");
    assert_eq!(report.key_column, "id");
    assert_eq!(report.row_key, "1001");
    assert_eq!(report.current.as_deref(), Some("新"));
    assert!(!report.worktree_dirty);
    assert_eq!(
        report.changes.len(),
        1,
        "只应有一条值变更：{:#?}",
        report.changes
    );
    let entry = &report.changes[0];
    assert_eq!(entry.before.as_deref(), Some("旧"));
    assert_eq!(entry.after.as_deref(), Some("新"));
    assert_eq!(entry.subject, "改名字");
    assert_eq!(entry.author, "tester");
    assert_eq!(entry.short.len(), 8);
    assert!(report.commits_scanned >= 1);
    assert!(!report.truncated);
}

#[test]
fn uncommitted_worktree_change_is_flagged_as_worktree() {
    let f = Fixture::new();
    write_book(&f.book, &book_xml("新", None));
    git(f._dir.path(), &["add", "."]);
    git(f._dir.path(), &["commit", "-q", "-m", "改名字"]);
    // 再改一次但不提交
    write_book(&f.book, &book_xml("还没提交", None));

    let report = f.blame_c3(3).expect("blame");
    assert!(report.worktree_dirty, "工作区与 HEAD 不同，应标记");
    assert_eq!(report.changes[0].sha, "worktree");
    assert_eq!(report.changes[0].before.as_deref(), Some("新"));
    assert_eq!(report.changes[0].after.as_deref(), Some("还没提交"));
    assert_eq!(report.changes[1].before.as_deref(), Some("旧"));
    assert_eq!(report.changes[1].after.as_deref(), Some("新"));
}

#[test]
fn row_key_tracking_survives_inserted_rows() {
    let f = Fixture::new();
    // 在数据前面插一行 → 1001 那行从第 3 行变成第 4 行，同时改值
    write_book(
        &f.book,
        &book_xml("新", Some(("1000", "备注0", "插进来的行"))),
    );
    git(f._dir.path(), &["add", "."]);
    git(f._dir.path(), &["commit", "-q", "-m", "插行并改名"]);

    let report = f.blame_c3(4).expect("blame");
    assert_eq!(report.row_key, "1001", "应仍按行键找到 1001");
    assert_eq!(report.current.as_deref(), Some("新"));
    assert_eq!(report.changes.len(), 1, "应只有 1001 的这一次变更");
    assert_eq!(report.changes[0].before.as_deref(), Some("旧"));
    assert_eq!(report.changes[0].after.as_deref(), Some("新"));
}

#[test]
fn header_and_hash_columns_are_rejected() {
    let f = Fixture::new();
    // 第 2 行是字段名行 → 拒绝
    let err = f.blame_c3(2).expect_err("第 2 行应被拒");
    assert!(matches!(err, BlameError::HeaderRow(2)), "实际：{err}");

    // B 列字段名以 # 开头 → 拒绝
    let err = blame(&f.book, "Sheet1", 3, 2, None, 50, Some(&f.cache)).expect_err("# 列应被拒");
    assert!(
        matches!(err, BlameError::NoColumnName { .. }),
        "实际：{err}"
    );
}

#[test]
fn depth_one_still_reports_the_latest_change() {
    let f = Fixture::new();
    write_book(&f.book, &book_xml("新", None));
    git(f._dir.path(), &["add", "."]);
    git(f._dir.path(), &["commit", "-q", "-m", "改名字"]);

    // depth=1：窗口里只有一个提交，靠内部多取的「参照版本」判断
    let report = blame(&f.book, "Sheet1", 3, 3, None, 1, Some(&f.cache)).expect("blame");
    assert_eq!(report.changes.len(), 1, "depth=1 也要能报出最新那次改动");
    assert_eq!(report.changes[0].subject, "改名字");
    assert_eq!(report.changes[0].before.as_deref(), Some("旧"));
    assert_eq!(report.changes[0].after.as_deref(), Some("新"));
    assert!(!report.truncated, "只有两个提交，不该标截断");
}

#[test]
fn added_row_reports_none_before() {
    let f = Fixture::new();
    // 在 1001 之前插一行新数据 1000（那一行在旧版本里根本不存在）
    write_book(&f.book, &book_xml("旧", Some(("1000", "备注0", "新行"))));
    git(f._dir.path(), &["add", "."]);
    git(f._dir.path(), &["commit", "-q", "-m", "加了一行"]);

    let report = blame(&f.book, "Sheet1", 3, 3, None, 1, Some(&f.cache)).expect("blame");
    assert_eq!(report.row_key, "1000");
    assert_eq!(report.changes.len(), 1);
    assert_eq!(
        report.changes[0].before, None,
        "旧版本没有这行 → before 应为 null"
    );
    assert_eq!(report.changes[0].after.as_deref(), Some("新行"));
    assert_eq!(report.changes[0].subject, "加了一行");
}
