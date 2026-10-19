//! 「谁的锅」（blame）集成测试：临时 git 仓里造 xlsx，跨提交追溯某格的值变化链。
//!
//! 覆盖：跨提交变更链 / 未提交的工作区改动 / 插入行后仍按行键跟踪 / 表头行拒绝。

use std::fs;
use std::path::{Path, PathBuf};
use std::process::Command;

use lazyxlsx::app::{App, BlameState, Mode};
use lazyxlsx::blame::{blame, BlameError};
use lazyxlsx::model::{CellAddress, SheetModel, WorkbookModel};
use ratatui::backend::TestBackend;
use ratatui::Terminal;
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

// ---------------- 「谁的锅」面板（TUI，B 键） ----------------

/// 用 fixture 的真文件路径 + 内存模型造一个 App（模型内容与 xlsx 对齐）。
fn panel_app(book: &Path) -> App {
    let sheet = SheetModel {
        name: String::from("Sheet1"),
        rows: 4,
        cols: 3,
        cells: vec![
            vec![String::from("#"), String::new(), String::new()],
            vec![
                String::from("id"),
                String::from("#备注"),
                String::from("name"),
            ],
            vec![
                String::from("1001"),
                String::from("备注A"),
                String::from("旧"),
            ],
            vec![
                String::from("1002"),
                String::from("备注B"),
                String::from("x"),
            ],
        ],
        active_cell: None,
        top_left_cell: None,
    };
    let mut app = App::new_with_settings(
        WorkbookModel {
            sheets: vec![sheet],
            active_sheet_index: 0,
        },
        None,
    )
    .expect("app");
    app.set_viewport(20, 6);
    app.set_workbook_path(book);
    app
}

fn render(app: &App) -> String {
    let mut terminal = Terminal::new(TestBackend::new(120, 26)).expect("terminal");
    terminal
        .draw(|frame| {
            lazyxlsx::tui::draw(frame, app);
        })
        .expect("draw");
    let buffer = terminal.backend().buffer().clone();
    let mut screen = String::new();
    for y in 0..buffer.area.height {
        for x in 0..buffer.area.width {
            let index = (y * buffer.area.width + x) as usize;
            screen.push_str(
                buffer
                    .content
                    .get(index)
                    .map(|cell| cell.symbol())
                    .unwrap_or(" "),
            );
        }
        screen.push('\n');
    }
    screen
}

/// 渲染结果去掉所有空白再比：CJK 每字一格且带空格，直接 contains 会失配。
fn compact(screen: &str) -> String {
    screen.chars().filter(|c| !c.is_whitespace()).collect()
}

fn commit_change(f: &Fixture, name: &str, message: &str) {
    write_book(&f.book, &book_xml(name, None));
    git(f._dir.path(), &["add", "."]);
    git(f._dir.path(), &["commit", "-q", "-m", message]);
}

#[test]
fn panel_starts_loading_then_shows_report() {
    let f = Fixture::new();
    commit_change(&f, "新", "改名字");

    let mut app = panel_app(&f.book);
    app.cursor = CellAddress { row: 2, col: 2 }; // C3
    app.start_blame().expect("应能打开面板");
    assert_eq!(app.mode, Mode::Blame);
    assert!(
        matches!(
            app.blame_panel.as_ref().map(|panel| &panel.state),
            Some(BlameState::Loading)
        ),
        "面板应先进入 Loading"
    );
    assert!(
        app.take_blame_request().is_some(),
        "应把后台请求交给 TUI 层"
    );
    assert!(app.status.contains("正在追溯"));

    // 后台结果回填（测试直接注入，不开线程）
    let report = blame(&f.book, "Sheet1", 3, 3, None, 50, Some(&f.cache)).expect("blame");
    app.apply_blame(Ok(report));
    assert!(matches!(
        app.blame_panel.as_ref().map(|panel| &panel.state),
        Some(BlameState::Ready(_))
    ));
    assert_eq!(app.blame_len(), 1);
    assert_eq!(
        app.blame_selected().map(|e| e.subject.as_str()),
        Some("改名字")
    );
    assert!(app.status.contains("1 条变更"));
    app.blame_move(5); // 只有一条，夹住
    assert_eq!(app.blame_panel.as_ref().unwrap().selected, 0);

    app.close_blame();
    assert_eq!(app.mode, Mode::Normal);
    assert!(app.blame_panel.is_none());
}

#[test]
fn panel_rejects_header_rows() {
    let f = Fixture::new();
    let mut app = panel_app(&f.book);
    app.cursor = CellAddress { row: 0, col: 0 };
    let err = app.start_blame().expect_err("表头行应被拒");
    assert!(err.contains("第 3 行起"), "提示要说清从第几行起：{err}");
    assert!(app.blame_panel.is_none());
    assert_eq!(app.mode, Mode::Normal);

    // 第 2 行（字段名行）同样拒绝
    app.cursor = CellAddress { row: 1, col: 2 };
    assert!(app.start_blame().is_err());
}

#[test]
fn panel_shows_failure_for_hash_column() {
    let f = Fixture::new();
    let mut app = panel_app(&f.book);
    app.cursor = CellAddress { row: 2, col: 1 }; // B3：B 列字段名是 #备注
    app.start_blame().expect("面板应打开（列规则校验在追溯里）");
    let err = blame(&f.book, "Sheet1", 3, 2, None, 50, Some(&f.cache))
        .expect_err("# 列应被拒")
        .to_string();
    app.apply_blame(Err(err));
    assert!(app.status.contains("追溯失败"), "{}", app.status);
    match app.blame_panel.as_ref().map(|panel| &panel.state) {
        Some(BlameState::Failed(message)) => assert!(message.contains("字段名"), "{message}"),
        other => panic!("应是 Failed，实际 {other:?}"),
    }
    // 失败面板渲染出原因，而不是空白
    let screen = compact(&render(&app));
    assert!(screen.contains("追溯失败"), "面板应显示失败原因");
}

#[test]
fn panel_enter_opens_the_selected_version() {
    let f = Fixture::new();
    commit_change(&f, "新", "改名字");
    // 让 resolve() 也把 blob 落到临时缓存，别写用户真实目录
    std::env::set_var("LAZYXLSX_GIT_CACHE", f.cache.as_os_str());

    let mut app = panel_app(&f.book);
    app.cursor = CellAddress { row: 2, col: 2 };
    app.start_blame().expect("start");
    let report = blame(&f.book, "Sheet1", 3, 3, None, 50, Some(&f.cache)).expect("blame");
    let sha = report.changes[0].sha.clone();
    app.apply_blame(Ok(report));

    app.blame_open_selected().expect("Enter 应打开那一版");
    assert_eq!(app.mode, Mode::Normal, "打开后应关面板回到普通模式");
    let requested = app.take_open_request().expect("应请求打开版本副本");
    assert!(
        requested.exists(),
        "版本副本应已落盘：{}",
        requested.display()
    );
    // 缓存副本按 git_version 的命名规则带 7 位短 sha
    assert!(
        requested_file_name(&requested).contains(&sha[..7]),
        "副本名应带版本号：{}",
        requested.display()
    );
    // git_origin 指回原文件 → 在版本视图上继续 B 还能追溯
    let origin = app.git_origin().expect("应记下原文件");
    assert_eq!(
        origin.file_name().and_then(|n| n.to_str()),
        Some("Table.xlsx"),
        "原文件应是 Table.xlsx"
    );
    assert!(origin.exists());

    // 工作区未提交那条没有版本可打开
    app.start_blame().expect("再开一次");
    apply_worktree_entry(&mut app, &f);
    let err = app
        .blame_open_selected()
        .expect_err("worktree 条目不该能打开");
    assert!(err.contains("还没提交"), "{err}");
}

/// 直接注入一条「工作区未提交」的结果，省得再造一次真改动。
fn apply_worktree_entry(app: &mut App, f: &Fixture) {
    let mut report = blame(&f.book, "Sheet1", 3, 3, None, 50, Some(&f.cache)).expect("blame");
    report.changes.insert(
        0,
        lazyxlsx::blame::BlameEntry {
            sha: String::from("worktree"),
            short: String::from("worktree"),
            author: String::new(),
            date: String::from("（未提交）"),
            subject: String::from("工作区改动"),
            branch: String::from("master"),
            before: Some(String::from("新")),
            after: Some(String::from("还没提交")),
            source: String::from("worktree"),
        },
    );
    app.apply_blame(Ok(report));
}

fn requested_file_name(path: &Path) -> String {
    path.file_name()
        .and_then(|name| name.to_str())
        .unwrap_or_default()
        .to_string()
}

#[test]
fn panel_renders_change_lines_like_lazygit() {
    let f = Fixture::new();
    commit_change(&f, "新", "改名字");
    let mut app = panel_app(&f.book);
    app.cursor = CellAddress { row: 2, col: 2 };
    app.start_blame().expect("start");
    let report = blame(&f.book, "Sheet1", 3, 3, None, 50, Some(&f.cache)).expect("blame");
    app.apply_blame(Ok(report));

    let screen = compact(&render(&app));
    assert!(screen.contains("谁的锅"), "标题要有：{screen}");
    assert!(screen.contains("C3"), "标题要带地址");
    assert!(screen.contains("name"), "要显示列名");
    assert!(screen.contains("id=1001"), "要显示行键：{screen}");
    assert!(screen.contains("旧→新"), "要显示旧值→新值：{screen}");
    assert!(screen.contains("tester"), "要显示作者");
    assert!(screen.contains("改名字"), "要显示提交标题");
    assert!(screen.contains("Enter看那一版"), "要有操作提示：{screen}");
    // 悬浮气泡：不遮整屏 —— 工作表标签和表格数据都还得看得见
    assert!(
        screen.contains("Sheet1"),
        "气泡不该遮住工作表标签：{screen}"
    );
    assert!(
        screen.contains("1002") && screen.contains("备注B"),
        "气泡不该遮住表格内容（第 4 行）：{screen}"
    );
    assert!(
        screen.contains("谁的锅"),
        "气泡标题应有「谁的锅」：{screen}"
    );
}

// ---------------- lua 快路径（导出产物索引） ----------------

/// 造一个含 Unity 工程 + xlsx 的临时仓：`<tmp>/Code/Assets/LuaScripts/Tables/T.lua.txt`
/// ↔ `<tmp>/Public/Excels/Tables/Table.xlsx`（与真实布局同构，靠兄弟目录发现 Unity 根）。
struct LuaFixture {
    _dir: TempDir,
    book: PathBuf,
    lua: PathBuf,
    cache: PathBuf,
    root: PathBuf,
}

impl LuaFixture {
    fn new() -> Self {
        let dir = TempDir::new().expect("tmpdir");
        let root = dir.path().to_path_buf();
        git(&root, &["init", "-q"]);
        let tables = root
            .join("Code")
            .join("Assets")
            .join("LuaScripts")
            .join("Tables");
        std::fs::create_dir_all(&tables).expect("lua dirs");
        std::fs::create_dir_all(root.join("Code").join("ProjectSettings")).expect("unity marker");
        let book_dir = root.join("Public").join("Excels").join("Tables");
        std::fs::create_dir_all(&book_dir).expect("book dir");
        let lua = tables.join("Table.lua.txt");
        let book = book_dir.join("Table.xlsx");
        let cache = root.join("cache");
        write_book(&book, &book_xml("v1", None));
        std::fs::write(&lua, lua_body("1001", "v1")).expect("write lua");
        git(&root, &["add", "."]);
        git(&root, &["commit", "-q", "-m", "初始"]);
        Self {
            _dir: dir,
            book,
            lua,
            cache,
            root,
        }
    }

    fn commit(&self, value: &str, message: &str) {
        std::fs::write(&self.lua, lua_body("1001", value)).expect("write lua");
        write_book(&self.book, &book_xml(value, None));
        git(&self.root, &["add", "."]);
        git(&self.root, &["commit", "-q", "-m", message]);
    }
}

/// 单行内联形态的导出 lua（对齐 ExcelExporter 的产物）。
fn lua_body(row_key: &str, name: &str) -> String {
    format!(
        "-- 测试表\nlocal t = {{\n\t[{row_key}] = {{ id = {row_key}, name = \"{name}\" }},\n}}\nreturn t\n"
    )
}

#[test]
fn lua_index_drives_the_chain_and_is_marked_as_source() {
    let f = LuaFixture::new();
    f.commit("v2", "改名字");

    let report = blame(&f.book, "Sheet1", 3, 3, None, 2, Some(&f.cache)).expect("blame");
    assert!(
        report.source.contains("lua"),
        "应走 lua 索引，实际 source={:?}（note={:?}）",
        report.source,
        report.lua_note
    );
    assert!(
        report.lua_note.is_none(),
        "不该有回退原因：{:?}",
        report.lua_note
    );
    assert!(
        report.row_commits >= 2,
        "行级提交数应 ≥2，实际 {}",
        report.row_commits
    );
    assert!(!report.worktree_dirty, "工作区干净时不该有「未提交」条目");
    // lua 侧值是导出字面量：字符串带引号
    let changes: Vec<_> = report
        .changes
        .iter()
        .filter(|entry| entry.source == "lua")
        .collect();
    assert!(
        !changes.is_empty(),
        "应至少有一条 lua 变更：{:#?}",
        report.changes
    );
    assert!(
        changes
            .iter()
            .any(|entry| entry.after.as_deref() == Some("\"v2\"")),
        "应能看到 lua 字面量 v2：{:?}",
        changes
    );
}

#[test]
fn lua_query_is_cached_per_repo_head() {
    let f = LuaFixture::new();
    f.commit("v2", "改名字");
    let first =
        lazyxlsx::blame_lua::query_cached(&f.book, "Sheet1", "1001", "name", Some(&f.cache))
            .expect("lua 查询");
    assert!(!first.cached, "第一次应真算");
    let second =
        lazyxlsx::blame_lua::query_cached(&f.book, "Sheet1", "1001", "name", Some(&f.cache))
            .expect("lua 查询（缓存）");
    assert!(second.cached, "第二次应命中缓存");
    assert_eq!(first.events, second.events);
    assert_eq!(
        first.newest_commit_date.as_deref().map(str::len),
        second.newest_commit_date.as_deref().map(str::len)
    );
}

#[test]
fn lua_failure_falls_back_to_xlsx_with_a_reason() {
    // 没有 Unity 工程 → lua 不可用，但 xlsx 路径仍然给出链
    let f = Fixture::new();
    write_book(&f.book, &book_xml("新", None));
    git(f._dir.path(), &["add", "."]);
    git(f._dir.path(), &["commit", "-q", "-m", "改名字"]);

    let report = blame(&f.book, "Sheet1", 3, 3, None, 5, Some(&f.cache)).expect("blame");
    assert_eq!(report.source, "xlsx");
    assert!(report.lua_note.is_some(), "应说明为什么没用 lua");
    assert_eq!(report.changes.len(), 1);
    assert_eq!(report.changes[0].source, "xlsx");
}

#[test]
fn row_view_lists_every_changed_field() {
    let f = LuaFixture::new();
    // 第二个提交：改 name，同时新增 kind 字段（整行视角两条都要看得到）
    std::fs::write(
        &f.lua,
        "-- 测试表\nlocal t = {\n\t[1001] = { id = 1001, name = \"v2\", kind = \"new\" },\n}\nreturn t\n",
    )
    .expect("write lua");
    write_book(&f.book, &book_xml("v2", None));
    git(&f.root, &["add", "."]);
    git(&f.root, &["commit", "-q", "-m", "改名并加字段"]);

    let report = blame(&f.book, "Sheet1", 3, 3, None, 2, Some(&f.cache)).expect("blame");
    assert!(
        !report.row_view.is_empty(),
        "整行视角应有内容：{:#?}",
        report.changes
    );
    let newest = &report.row_view[0];
    let names: Vec<&str> = newest.fields.iter().map(|c| c.field.as_str()).collect();
    assert!(names.contains(&"name"), "应看到 name：{names:?}");
    assert!(names.contains(&"kind"), "应看到新增的 kind：{names:?}");
    let name_change = newest
        .fields
        .iter()
        .find(|c| c.field == "name")
        .expect("name 变更");
    assert_eq!(name_change.before.as_deref(), Some("\"v1\""));
    assert_eq!(name_change.after.as_deref(), Some("\"v2\""));
    let kind_change = newest
        .fields
        .iter()
        .find(|c| c.field == "kind")
        .expect("kind 新增");
    assert_eq!(kind_change.before, None, "新增字段没有旧值");
}

#[test]
fn panel_row_scope_renders_fields_and_toggles_back() {
    let f = LuaFixture::new();
    f.commit("v2", "改名字");
    let mut app = panel_app(&f.book);
    app.cursor = CellAddress { row: 2, col: 2 };
    // 面板用真实 lua 结果（fixture 的 xlsx 与 lua 同内容）
    app.start_blame().expect("start");
    let report = blame(&f.book, "Sheet1", 3, 3, None, 2, Some(&f.cache)).expect("blame");
    app.apply_blame(Ok(report));
    assert!(app.blame_len() >= 1);
    // 建行 + 改名 = 2 条提交
    assert_eq!(app.blame_row_len(), 2, "整行视角应有建行+改名两条提交");

    app.blame_toggle_scope();
    let screen = compact(&render(&app));
    assert!(screen.contains("整行"), "标题应标整行：{screen}");
    assert!(screen.contains("name"), "应列出字段名：{screen}");
    assert!(
        screen.contains("v1") && screen.contains("v2"),
        "应列出旧值→新值：{screen}"
    );
    assert!(screen.contains("a整行/单列"), "底部要有切换提示：{screen}");

    // 整行视角下移动/打开不 panic，且能切回来
    app.blame_row_move(5);
    app.blame_toggle_scope();
    let back = compact(&render(&app));
    assert!(back.contains("单列"), "应切回单列");
}

#[test]
fn prefetch_waits_for_idle_and_asks_once_per_row() {
    use std::time::{Duration, Instant};
    let f = Fixture::new();
    let mut app = panel_app(&f.book);
    app.set_prefetch_idle(Duration::from_millis(100));
    let t0 = Instant::now();
    app.cursor = CellAddress { row: 2, col: 2 };

    assert!(app.poll_prefetch_at(t0).is_none(), "刚移动不该预热");
    assert!(
        app.poll_prefetch_at(t0 + Duration::from_millis(50))
            .is_none(),
        "没到 idle 时长"
    );
    let request = app
        .poll_prefetch_at(t0 + Duration::from_millis(200))
        .expect("光标停稳后应给一次请求");
    assert_eq!(request.sheet, "Sheet1");
    assert_eq!(request.row, 3, "1 基行号");
    assert_eq!(request.col, 3);
    assert!(
        app.poll_prefetch_at(t0 + Duration::from_millis(400))
            .is_none(),
        "同一行只预热一次"
    );

    // 换一行 → 重新计时
    app.cursor = CellAddress { row: 3, col: 2 };
    assert!(app
        .poll_prefetch_at(t0 + Duration::from_millis(500))
        .is_none());
    assert!(
        app.poll_prefetch_at(t0 + Duration::from_millis(700))
            .is_some(),
        "换行稳定后应再预热"
    );

    // 面板打开 / 非普通模式时不预热
    app.mode = Mode::Blame;
    app.cursor = CellAddress { row: 2, col: 2 };
    assert!(app.poll_prefetch_at(t0 + Duration::from_secs(5)).is_none());
    app.mode = Mode::Normal;
    app.prefetch_enabled = false;
    assert!(app.poll_prefetch_at(t0 + Duration::from_secs(6)).is_none());
}

#[test]
fn entries_and_row_view_carry_branch_names() {
    let f = LuaFixture::new();
    f.commit("v2", "改名字");

    let report = blame(&f.book, "Sheet1", 3, 3, None, 2, Some(&f.cache)).expect("blame");
    assert!(!report.branch.is_empty(), "报告应带当前分支：{report:?}");
    let lua_entry = report
        .changes
        .iter()
        .find(|entry| entry.source == "lua")
        .expect("应有 lua 条目");
    assert!(
        !lua_entry.branch.is_empty(),
        "lua 条目应带分支：{:?}",
        report.changes
    );
    let row = report.row_view.first().expect("整行视角");
    assert!(!row.branch.is_empty(), "整行条目应带分支");

    // 气泡里能看见 @分支
    let mut app = panel_app(&f.book);
    app.cursor = CellAddress { row: 2, col: 2 };
    app.start_blame().expect("start");
    app.apply_blame(Ok(report));
    let screen = compact(&render(&app));
    assert!(screen.contains('@'), "气泡应显示 @分支：{screen}");
}

#[test]
fn multiline_and_long_values_are_flattened_and_truncated() {
    assert_eq!(lazyxlsx::app::one_line("a\nb\tc   d"), "a b c d");

    let f = LuaFixture::new();
    let long_name = "超长值".repeat(40);
    std::fs::write(
        &f.lua,
        format!(
            "-- 测试表\nlocal t = {{\n\t[1001] = {{ id = 1001, name = \"{long_name}\" }},\n}}\nreturn t\n"
        ),
    )
    .expect("write lua");
    write_book(&f.book, &book_xml(&long_name, None));
    git(&f.root, &["add", "."]);
    git(&f.root, &["commit", "-q", "-m", "改成长值\n第二行说明"]);

    let report = blame(&f.book, "Sheet1", 3, 3, None, 2, Some(&f.cache)).expect("blame");
    let mut app = panel_app(&f.book);
    app.cursor = CellAddress { row: 2, col: 2 };
    app.start_blame().expect("start");
    app.apply_blame(Ok(report));
    let screen = compact(&render(&app));
    assert!(screen.contains('…'), "超长值应截断补 …：{screen}");
    assert!(
        !screen.contains(&long_name),
        "超长值不该整段铺出来（会撑破气泡）"
    );
    // 提交信息里的换行被摊平：不会出现半行黑块/错位
    assert!(
        screen.contains("第二行说明") || screen.contains("改成长值"),
        "提交标题应可见"
    );
}

#[test]
fn bubble_can_be_panned_left_and_right() {
    let f = LuaFixture::new();
    let long_name = "超长值".repeat(40);
    std::fs::write(
        &f.lua,
        format!(
            "-- 测试表\nlocal t = {{\n\t[1001] = {{ id = 1001, name = \"{long_name}\" }},\n}}\nreturn t\n"
        ),
    )
    .expect("write lua");
    write_book(&f.book, &book_xml(&long_name, None));
    git(&f.root, &["add", "."]);
    git(&f.root, &["commit", "-q", "-m", "改成长值"]);

    let report = blame(&f.book, "Sheet1", 3, 3, None, 2, Some(&f.cache)).expect("blame");
    let mut app = panel_app(&f.book);
    app.cursor = CellAddress { row: 2, col: 2 };
    app.start_blame().expect("start");
    app.apply_blame(Ok(report));

    let before = compact(&render(&app));
    assert!(before.contains('…'), "首屏应是被截断的：{before}");
    assert!(app.blame_content_width() > 40, "内容宽度应反映长值");

    app.blame_scroll_h(24);
    let after = compact(&render(&app));
    assert_ne!(before, after, "←/→ 平移后内容应变化");
    assert!(after.contains('‹'), "平移后应提示左侧还有内容：{after}");

    // 左移回去 + 越界夹紧
    app.blame_scroll_h(-24);
    let back = compact(&render(&app));
    assert!(!back.contains('‹'), "回到最左不该再有 ‹");
    app.blame_scroll_h(-9999);
    assert_eq!(
        app.blame_panel.as_ref().map(|panel| panel.h_scroll),
        Some(0),
        "左移到头应夹在 0"
    );
    app.blame_scroll_h(99_999);
    let end = compact(&render(&app));
    assert!(end.contains('‹'), "右移到头仍应提示左侧有内容");
    let _ = render(&app); // 不 panic 即可
}
