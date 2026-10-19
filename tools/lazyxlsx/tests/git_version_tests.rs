//! Git 版本查看（T4.3）测试：从提交里取文件、版本选择、错误路径、CLI 与 `:git` 命令。

use std::fs;
use std::io::Write;
use std::path::{Path, PathBuf};
use std::process::Command;

use lazyxlsx::app::{apply_action_with_clipboard, App, AppAction};
use lazyxlsx::clipboard::{Clipboard, ClipboardError};
use lazyxlsx::git_version::{parse_spec, resolve_with_cache, GitError};
use tempfile::TempDir;
use zip::write::SimpleFileOptions;
use zip::CompressionMethod;
use zip::ZipWriter;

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

fn git_available() -> bool {
    Command::new("git")
        .arg("--version")
        .output()
        .map(|output| output.status.success())
        .unwrap_or(false)
}

fn git(dir: &Path, args: &[&str]) {
    let output = Command::new("git")
        .args(args)
        .current_dir(dir)
        .output()
        .expect("run git");
    assert!(
        output.status.success(),
        "git {args:?} failed: {}",
        String::from_utf8_lossy(&output.stderr)
    );
}

fn init_repo(dir: &Path) {
    git(dir, &["init", "--quiet"]);
    git(dir, &["config", "user.email", "test@example.com"]);
    git(dir, &["config", "user.name", "test"]);
    git(dir, &["config", "commit.gpgsign", "false"]);
}

fn commit_all(dir: &Path, message: &str) {
    git(dir, &["add", "-A"]);
    git(dir, &["commit", "--quiet", "-m", message]);
}

/// 写一个只含一个文本单元格的最小 xlsx（内容 = value）。
fn write_fixture_xlsx(path: &Path, value: &str) {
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
            format!(
                r#"<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>{value}</t></is></c></row><row r="2"><c r="A2" t="inlineStr"><is><t>{value}-2</t></is></c></row></sheetData></worksheet>"#
            ),
        ),
    ];
    for (name, content) in entries {
        writer.start_file(name, options).expect("start file");
        writer.write_all(content.as_bytes()).expect("write entry");
    }
    writer.finish().expect("finish zip");
}

/// 造一个仓库：v1 提交 → v2 提交 → 工作区改成 v3（未提交）。
/// 同时把缓存目录指到测试自己的目录（不污染 `%LOCALAPPDATA%\lazyxlsx\git`）。
fn repo_with_versions() -> Option<(TempDir, PathBuf, PathBuf)> {
    if !git_available() {
        return None;
    }
    let dir = TempDir::new().expect("tmpdir");
    let cache = dir.path().join("git-cache");
    let root = dir.path().to_path_buf();
    init_repo(&root);
    let file = root.join("Excels").join("book.xlsx");
    write_fixture_xlsx(&file, "v1");
    commit_all(&root, "v1");
    write_fixture_xlsx(&file, "v2");
    commit_all(&root, "v2");
    write_fixture_xlsx(&file, "v3-working-copy");
    Some((dir, file, cache))
}

/// 走测试自己的缓存目录解析版本。
fn resolve_cached(
    path: &Path,
    spec: &str,
    cache: &Path,
) -> Result<lazyxlsx::git_version::GitVersion, GitError> {
    resolve_with_cache(path, spec, Some(cache))
}

fn temp_bytes(version: &lazyxlsx::git_version::GitVersion) -> String {
    String::from_utf8_lossy(&fs::read(&version.temp_path).expect("read temp")).to_string()
}

#[test]
fn verbatim_windows_prefix_path_still_resolves() {
    // 有些调用方（如 git-history 的 canonicalize 结果）会传 Windows verbatim 路径
    // `\\?\C:\...`：lazyxlsx 必须能剥掉前缀照常解析，否则「文件不在仓库工作区内」。
    let Some((dir, file, cache)) = repo_with_versions() else {
        return;
    };
    let verbatim = PathBuf::from(format!(r"\\?\{}", file.display()));

    let version = resolve_cached(&verbatim, "HEAD", &cache).expect("verbatim 路径也应能解析");

    let bytes = temp_bytes(&version);
    assert!(bytes.contains("v2"), "取到的应是 HEAD(v2) 的内容");
    assert!(
        !version.relative_path.contains("?"),
        "相对路径里不该残留 verbatim 前缀：{}",
        version.relative_path
    );
    drop(dir);
}

#[test]
fn parse_spec_only_accepts_at_prefixed_arguments() {
    assert_eq!(parse_spec("@HEAD"), Some("HEAD"));
    assert_eq!(parse_spec("@HEAD~2"), Some("HEAD~2"));
    assert_eq!(parse_spec("@abc1234"), Some("abc1234"));
    assert_eq!(parse_spec("HEAD"), None);
    assert_eq!(parse_spec("@"), None);
    assert_eq!(parse_spec("book@2.xlsx"), None, "文件名里的 @ 不算版本");
}

#[test]
fn resolves_committed_version_not_working_copy() {
    let Some((_dir, file, cache)) = repo_with_versions() else {
        return;
    };
    let head = resolve_cached(&file, "HEAD", &cache).expect("resolve HEAD");
    assert!(temp_bytes(&head).contains("v2"), "HEAD 应是已提交的 v2");
    assert!(
        !temp_bytes(&head).contains("v3"),
        "不应读到未提交的工作区内容"
    );
    assert!(head.relative_path.ends_with("book.xlsx"));
    assert_eq!(head.short_commit().len(), 7);
    assert!(head.describe().contains("git 版本"));

    let previous = resolve_cached(&file, "HEAD~1", &cache).expect("resolve HEAD~1");
    assert!(temp_bytes(&previous).contains("v1"), "HEAD~1 应是 v1");
    assert_ne!(head.commit, previous.commit);

    // 用完整提交号也能取
    let by_sha = resolve_cached(&file, &previous.commit, &cache).expect("resolve by sha");
    assert_eq!(by_sha.commit, previous.commit);
}

#[test]
fn temp_copy_name_marks_commit_and_original_stem() {
    let Some((_dir, file, cache)) = repo_with_versions() else {
        return;
    };
    let version = resolve_cached(&file, "HEAD", &cache).expect("resolve");
    let name = version
        .temp_path
        .file_name()
        .and_then(|name| name.to_str())
        .expect("temp name");
    assert!(name.starts_with("book@"), "临时文件名应带原表名: {name}");
    assert!(
        name.contains(version.short_commit()),
        "应带短提交号: {name}"
    );
    assert!(name.ends_with(".xlsx"), "{name}");
    assert!(
        version.temp_path.starts_with(&cache),
        "临时副本应放在缓存目录里: {:?}",
        version.temp_path
    );
}

#[test]
fn unknown_revision_and_non_repo_report_clear_errors() {
    let Some((_dir, file, cache)) = repo_with_versions() else {
        return;
    };
    let err = resolve_cached(&file, "no-such-revision", &cache).expect_err("应报错");
    assert!(
        matches!(err, GitError::RevisionNotFound(_)),
        "错误的版本应给 RevisionNotFound: {err}"
    );
    assert!(err.to_string().contains("找不到版本"), "{err}");

    let outside = TempDir::new().expect("tmpdir");
    let loose = outside.path().join("loose.xlsx");
    write_fixture_xlsx(&loose, "x");
    let err = resolve_cached(&loose, "HEAD", &cache).expect_err("非仓库应报错");
    assert!(matches!(err, GitError::NotARepo(_)), "{err}");
}

#[test]
fn missing_file_in_revision_reports_path_error() {
    let Some((dir, file, cache)) = repo_with_versions() else {
        return;
    };
    let root = dir.path();
    let added = root.join("Excels").join("late.xlsx");
    write_fixture_xlsx(&added, "late");
    // 还没提交：HEAD 里当然没有这个文件
    let err = resolve_cached(&added, "HEAD", &cache).expect_err("应报错");
    assert!(matches!(err, GitError::PathNotInRevision { .. }), "{err}");
    assert!(err.to_string().contains("没有这个文件"), "{err}");
    let _ = file;
}

#[test]
fn cli_dump_reads_the_requested_revision() {
    let Some((dir, file, _cache)) = repo_with_versions() else {
        return;
    };
    let exe = std::env::var("CARGO_BIN_EXE_lazyxlsx").expect("bin path");

    // 工作区当前内容
    let working = Command::new(&exe)
        .arg("--dump")
        .arg(&file)
        .output()
        .expect("dump working copy");
    assert!(working.status.success());
    let working_out = String::from_utf8_lossy(&working.stdout);
    assert!(working_out.contains("v3-working-copy"), "{working_out}");

    // HEAD（已提交版本）
    let head = Command::new(&exe)
        .arg("--dump")
        .arg(&file)
        .arg("@HEAD")
        .current_dir(dir.path())
        .output()
        .expect("dump HEAD");
    assert!(
        head.status.success(),
        "stderr={}",
        String::from_utf8_lossy(&head.stderr)
    );
    let head_out = String::from_utf8_lossy(&head.stdout);
    assert!(head_out.contains("v2"), "应显示 HEAD 版本: {head_out}");
    assert!(!head_out.contains("v3-working-copy"), "{head_out}");

    // HEAD~1
    let older = Command::new(&exe)
        .arg("--dump")
        .arg("--width")
        .arg("60")
        .arg(&file)
        .arg("@HEAD~1")
        .output()
        .expect("dump HEAD~1");
    assert!(older.status.success());
    let older_out = String::from_utf8_lossy(&older.stdout);
    assert!(older_out.contains("v1"), "{older_out}");
}

#[test]
fn cli_reports_error_for_unknown_revision() {
    let Some((_dir, file, _cache)) = repo_with_versions() else {
        return;
    };
    let exe = std::env::var("CARGO_BIN_EXE_lazyxlsx").expect("bin path");
    let output = Command::new(&exe)
        .arg("--dump")
        .arg(&file)
        .arg("@nope")
        .output()
        .expect("dump bad revision");
    assert!(!output.status.success(), "未知版本应非零退出");
    let stderr = String::from_utf8_lossy(&output.stderr);
    assert!(stderr.contains("找不到版本"), "{stderr}");
}

#[test]
fn git_command_opens_requested_revision() {
    let Some((dir, file, cache)) = repo_with_versions() else {
        return;
    };
    // `:git` 走 App 内部默认缓存位置，这里把缓存指到测试目录，避免污染用户缓存
    std::env::set_var("LAZYXLSX_GIT_CACHE", &cache);
    let mut app = App::new(lazyxlsx::model::WorkbookModel {
        sheets: vec![lazyxlsx::model::SheetModel {
            name: String::from("Sheet1"),
            rows: 1,
            cols: 1,
            cells: vec![vec![String::from("placeholder")]],
            active_cell: None,
            top_left_cell: None,
        }],
        active_sheet_index: 0,
    })
    .expect("app");
    app.set_workbook_path(&file);

    let mut clipboard = TestClipboard;
    app.mode = lazyxlsx::app::Mode::Command;
    app.command_buffer = String::from("git HEAD~1");
    apply_action_with_clipboard(&mut app, AppAction::CommandSubmit, &mut clipboard)
        .expect("submit :git");

    let requested = app.open_requested.clone().expect("应请求打开临时副本");
    let bytes = String::from_utf8_lossy(&fs::read(&requested).expect("read temp")).to_string();
    assert!(bytes.contains("v1"), "HEAD~1 应是 v1");
    assert!(app.status.contains("git 版本"), "状态: {}", app.status);
    assert_eq!(
        app.git_origin().map(|path| path.to_path_buf()),
        Some(dir.path().join("Excels").join("book.xlsx")),
        ":git 应记住原文件用于后续查历史"
    );

    // 无参数给出用法提示，不改动打开请求
    let mut app2 = App::new(lazyxlsx::model::WorkbookModel {
        sheets: vec![lazyxlsx::model::SheetModel {
            name: String::from("Sheet1"),
            rows: 1,
            cols: 1,
            cells: vec![vec![String::from("placeholder")]],
            active_cell: None,
            top_left_cell: None,
        }],
        active_sheet_index: 0,
    })
    .expect("app");
    app2.mode = lazyxlsx::app::Mode::Command;
    app2.command_buffer = String::from("git");
    apply_action_with_clipboard(&mut app2, AppAction::CommandSubmit, &mut clipboard)
        .expect("submit :git bare");
    assert!(app2.status.contains("需要版本号"), "状态: {}", app2.status);
    assert!(app2.open_requested.is_none());
}
