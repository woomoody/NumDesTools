//! 安全保存（T4.6）测试：默认时间戳另存、`:w!` 原地覆盖、原文件不被误改。

use std::fs;
use std::io::Write;
use std::path::{Path, PathBuf};
use std::time::{Duration, SystemTime};

use lazyxlsx::app::{apply_action_with_clipboard, App, AppAction, Mode};
use lazyxlsx::clipboard::{Clipboard, ClipboardError};
use lazyxlsx::model::{CellAddress, CellChange, SheetModel, WorkbookModel};
use lazyxlsx::save::{save_with_mode_at, timestamped_name, timestamped_target, SaveMode};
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

fn write_fixture_xlsx(path: &Path, value: &str) {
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
                r#"<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>{value}</t></is></c></row></sheetData></worksheet>"#
            ),
        ),
    ];
    for (name, content) in entries {
        writer.start_file(name, options).expect("start file");
        writer.write_all(content.as_bytes()).expect("write entry");
    }
    writer.finish().expect("finish zip");
}

fn fixture() -> (TempDir, PathBuf, WorkbookModel) {
    let dir = TempDir::new().expect("tmpdir");
    let path = dir.path().join("book.xlsx");
    write_fixture_xlsx(&path, "orig");
    let model = WorkbookModel {
        sheets: vec![SheetModel {
            name: String::from("Sheet1"),
            rows: 1,
            cols: 1,
            cells: vec![vec![String::from("orig")]],
            active_cell: None,
            top_left_cell: None,
        }],
        active_sheet_index: 0,
    };
    (dir, path, model)
}

fn edit(model: &WorkbookModel, value: &str) -> CellChange {
    CellChange {
        sheet_index: 0,
        address: CellAddress { row: 0, col: 0 },
        before: model.sheets[0].cells[0][0].clone(),
        value: value.to_string(),
    }
}

fn cell_value(path: &Path) -> String {
    let workbook = lazyxlsx::io::load_workbook(path).expect("load");
    workbook.sheets[0]
        .get(CellAddress { row: 0, col: 0 })
        .unwrap_or("")
        .to_string()
}

fn xlsx_files(dir: &Path) -> Vec<String> {
    let mut names = fs::read_dir(dir)
        .expect("read dir")
        .flatten()
        .map(|entry| entry.file_name().to_string_lossy().to_string())
        .filter(|name| name.ends_with(".xlsx"))
        .collect::<Vec<_>>();
    names.sort();
    names
}

#[test]
fn timestamped_name_keeps_stem_and_extension() {
    let name = timestamped_name(Path::new("C:/t/物品表.xlsx"), "20261015_211500");
    assert_eq!(name, "物品表_20261015_211500.xlsx");
    assert_eq!(
        timestamped_name(Path::new("C:/t/no_ext"), "20261015_211500"),
        "no_ext_20261015_211500.xlsx"
    );
}

#[test]
fn timestamped_target_is_sibling_and_never_clobbers() {
    let dir = TempDir::new().expect("tmpdir");
    let source = dir.path().join("book.xlsx");
    write_fixture_xlsx(&source, "orig");
    let now = SystemTime::UNIX_EPOCH + Duration::from_secs(1_800_000_000);

    let first = timestamped_target(&source, now);
    assert_eq!(first.parent(), source.parent(), "应与源文件同目录");
    let name = first.file_name().unwrap().to_string_lossy().to_string();
    assert!(
        name.starts_with("book_") && name.ends_with(".xlsx"),
        "{name}"
    );
    // 时间戳形如 YYYYMMDD_HHMMSS（8 位日期 + 下划线 + 6 位时间）
    let stamp = name
        .trim_start_matches("book_")
        .trim_end_matches(".xlsx")
        .to_string();
    let (date, time) = stamp.split_once('_').expect("日期_时间");
    assert_eq!(date.len(), 8, "{stamp}");
    assert!(date.chars().all(|c| c.is_ascii_digit()), "{stamp}");
    assert_eq!(time.len(), 6, "{stamp}");

    // 目标已存在 → 第二次要给别的名字，不能覆盖
    fs::write(&first, b"existing").expect("write existing");
    let second = timestamped_target(&source, now);
    assert_ne!(first, second);
    assert_eq!(
        fs::read(&first).expect("first still there"),
        b"existing",
        "已存在的副本不能被覆盖"
    );
    assert!(second
        .file_name()
        .unwrap()
        .to_string_lossy()
        .contains("_2."));
}

#[test]
fn timestamped_save_leaves_source_untouched() {
    let (_dir, path, model) = fixture();
    let before = fs::read(&path).expect("read source");
    let now = SystemTime::UNIX_EPOCH + Duration::from_secs(1_800_000_000);

    let outcome = save_with_mode_at(
        &path,
        &model,
        &[edit(&model, "edited")],
        SaveMode::Timestamped,
        now,
    )
    .expect("save");

    assert!(!outcome.in_place);
    assert!(!outcome.no_changes);
    assert_ne!(outcome.path, path, "另存必须写到新文件");
    assert!(outcome.path.exists());
    assert!(outcome.bytes > 0);

    // 源文件逐字节未变
    assert_eq!(fs::read(&path).expect("read source again"), before);
    assert_eq!(cell_value(&path), "orig", "源文件内容不该变");
    // 新副本里能看到改动
    assert_eq!(cell_value(&outcome.path), "edited");
    assert_eq!(
        outcome.file_name(),
        outcome.path.file_name().unwrap().to_string_lossy()
    );
}

#[test]
fn in_place_save_overwrites_only_when_asked() {
    let (_dir, path, model) = fixture();
    let before = fs::read(&path).expect("read source");
    let files_before = xlsx_files(path.parent().unwrap());

    let outcome = save_with_mode_at(
        &path,
        &model,
        &[edit(&model, "inplace")],
        SaveMode::InPlace,
        SystemTime::now(),
    )
    .expect("save");

    assert!(outcome.in_place);
    assert_eq!(outcome.path, path);
    assert_ne!(fs::read(&path).expect("read"), before, "原地覆盖应改源文件");
    assert_eq!(cell_value(&path), "inplace");
    assert_eq!(
        xlsx_files(path.parent().unwrap()),
        files_before,
        "原地覆盖不该多出文件"
    );
}

#[test]
fn no_changes_is_a_no_op_for_both_modes() {
    let (dir, path, model) = fixture();
    for mode in [SaveMode::Timestamped, SaveMode::InPlace] {
        let outcome = save_with_mode_at(&path, &model, &[], mode, SystemTime::now()).expect("save");
        assert!(outcome.no_changes, "无改动应标记 no_changes");
        assert_eq!(outcome.path, path);
    }
    assert_eq!(xlsx_files(dir.path()).len(), 1, "无改动不该产生新文件");
    assert_eq!(cell_value(&path), "orig");
}

#[test]
fn repeated_timestamped_saves_in_same_second_do_not_clobber() {
    let (_dir, path, model) = fixture();
    let now = SystemTime::UNIX_EPOCH + Duration::from_secs(1_800_000_000);

    let first = save_with_mode_at(
        &path,
        &model,
        &[edit(&model, "first")],
        SaveMode::Timestamped,
        now,
    )
    .expect("first save");
    let second = save_with_mode_at(
        &path,
        &model,
        &[edit(&model, "second")],
        SaveMode::Timestamped,
        now,
    )
    .expect("second save");

    assert_ne!(first.path, second.path, "同一秒两次另存要落不同文件");
    assert_eq!(cell_value(&first.path), "first");
    assert_eq!(cell_value(&second.path), "second");
    assert_eq!(cell_value(&path), "orig", "源文件始终不动");
}

#[test]
fn commands_and_dialogs_pick_the_right_save_mode() {
    let mut app = App::new(fixture().2).expect("app");
    let mut clipboard = TestClipboard;

    let submit = |app: &mut App, line: &str, clipboard: &mut TestClipboard| {
        app.mode = Mode::Command;
        app.command_buffer = String::from(line);
        apply_action_with_clipboard(app, AppAction::CommandSubmit, clipboard).expect("submit");
    };

    submit(&mut app, "w", &mut clipboard);
    assert!(app.save_requested);
    assert!(!app.save_in_place, ":w 默认安全另存");
    assert!(!app.quit_after_save);
    assert!(app.status.contains("另存"), "状态: {}", app.status);
    app.clear_save_request();

    submit(&mut app, "w!", &mut clipboard);
    assert!(app.save_requested && app.save_in_place, ":w! 才是原地覆盖");
    app.clear_save_request();

    submit(&mut app, "wq", &mut clipboard);
    assert!(app.save_requested && !app.save_in_place && app.quit_after_save);
    app.clear_save_request();
    app.quit_after_save = false;

    submit(&mut app, "wq!", &mut clipboard);
    assert!(app.save_requested && app.save_in_place && app.quit_after_save);
    app.clear_save_request();
    app.quit_after_save = false;

    // Ctrl+S 永远是安全另存（即使上一轮用过 :w!）
    submit(&mut app, "w!", &mut clipboard);
    assert!(app.save_in_place);
    apply_action_with_clipboard(&mut app, AppAction::Save, &mut clipboard).expect("ctrl+s");
    assert!(
        app.save_requested && !app.save_in_place,
        "Ctrl+S 必须回到安全模式"
    );

    // 退出确认框：s = 另存，S = 覆盖
    app.mode = Mode::QuitConfirm;
    apply_action_with_clipboard(&mut app, AppAction::ConfirmQuitSave, &mut clipboard).expect("s");
    assert!(app.save_requested && !app.save_in_place && app.quit_after_save);
    app.clear_save_request();
    app.quit_after_save = false;

    app.mode = Mode::QuitConfirm;
    apply_action_with_clipboard(&mut app, AppAction::ConfirmQuitSaveInPlace, &mut clipboard)
        .expect("S");
    assert!(app.save_requested && app.save_in_place && app.quit_after_save);
}

#[test]
fn quit_confirmation_dialog_documents_both_save_keys() {
    use ratatui::backend::TestBackend;
    use ratatui::Terminal;

    let mut app = App::new(fixture().2).expect("app");
    app.dirty = true;
    app.mode = Mode::QuitConfirm;
    let mut terminal = Terminal::new(TestBackend::new(90, 20)).expect("terminal");
    terminal
        .draw(|frame| {
            lazyxlsx::tui::draw(frame, &app);
        })
        .expect("draw");
    let buffer = terminal.backend().buffer().clone();
    let mut screen = String::new();
    for y in 0..buffer.area.height {
        for x in 0..buffer.area.width {
            let index = (y * buffer.area.width + x) as usize;
            screen.push_str(buffer.content.get(index).map(|c| c.symbol()).unwrap_or(" "));
        }
        screen.push('\n');
    }
    let compact: String = screen.chars().filter(|c| *c != ' ').collect();
    assert!(compact.contains("时间戳另存并退出"), "{screen}");
    assert!(compact.contains("原地覆盖并退出"), "{screen}");
}
