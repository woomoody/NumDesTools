//! 视图导出（T2.5）测试：当前视图（含排序/筛选）-> TSV，UTF-8+BOM，Excel 可开。

use lazyxlsx::app::{apply_action_with_clipboard, App, AppAction, SortDirection};
use lazyxlsx::clipboard::{Clipboard, ClipboardError};
use lazyxlsx::export::{default_export_path, export_view_tsv, view_to_tsv};
use lazyxlsx::model::{CellAddress, SheetModel, WorkbookModel};
use std::path::PathBuf;
use tempfile::TempDir;

/// 测试用内存剪贴板。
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

fn app_with(sheets: Vec<SheetModel>) -> App {
    let mut app = App::new_with_settings(
        WorkbookModel {
            sheets,
            active_sheet_index: 0,
        },
        None,
    )
    .expect("app");
    app.freeze_enabled = false;
    app.frozen_rows = 0;
    app.frozen_cols = 0;
    app.set_viewport(10, 4);
    app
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
fn export_follows_current_view_order() {
    let mut app = app_with(vec![sheet(vec![
        vec!["10", "keep-10"],
        vec!["9", "drop-me"],
        vec!["2", "keep-2"],
        vec!["abc", "keep-abc"],
    ])]);
    // 筛选第 1 列（只留 keep-*），再按第 0 列降序
    app.apply_filter(1, "^keep-").expect("filter");
    app.apply_sort(0, SortDirection::Descending);
    let (content, rows, cols) = view_to_tsv(&app);
    assert_eq!((rows, cols), (3, 2));
    let lines: Vec<&str> = content.lines().collect();
    assert_eq!(lines.len(), 3);
    assert_eq!(lines[0], "10\tkeep-10");
    assert_eq!(lines[1], "2\tkeep-2");
    // 降序只反转组内顺序：数值组仍在文本组之前（与 T2.1 的排序语义一致）
    assert_eq!(lines[2], "abc\tkeep-abc");
    assert!(content.ends_with('\n'), "每行都应以 \\n 结尾");
}

#[test]
fn export_sanitizes_tabs_and_newlines_inside_cells() {
    let app = app_with(vec![sheet(vec![
        vec!["a\tb", "c\nd"],
        vec!["plain", "x\ry"],
    ])]);
    let (content, _, _) = view_to_tsv(&app);
    assert!(!content.contains('\r'), "不应包含裸 CR");
    for line in content.lines() {
        assert_eq!(line.matches('\t').count(), 1, "每行只应有 1 个字段分隔符");
    }
    assert!(content.contains("a b"), "制表符应被替换为空格: {content:?}");
    assert!(content.contains("c d"), "换行应被替换为空格");
}

#[test]
fn export_writes_utf8_bom_and_chinese_roundtrip() {
    let dir = TempDir::new().expect("tmpdir");
    let path = dir.path().join("out.tsv");
    let app = app_with(vec![sheet(vec![
        vec!["编号", "名称"],
        vec!["1", "邮镇运河"],
        vec!["2", "键盘农场"],
    ])]);
    let summary = export_view_tsv(&app, &path).expect("export");
    assert_eq!((summary.rows, summary.cols), (3, 2));

    let bytes = std::fs::read(&path).expect("read back");
    assert_eq!(
        &bytes[..3],
        &[0xEF, 0xBB, 0xBF],
        "应写 UTF-8 BOM 供 Excel 识别"
    );
    let text = String::from_utf8(bytes[3..].to_vec()).expect("valid utf-8 after BOM");
    assert!(text.contains("邮镇运河"), "中文应完整保留: {text}");
    assert!(text.starts_with("编号\t名称\n"));
    // 导出文件可被再次解析为 3 行 2 列
    assert_eq!(text.lines().count(), 3);
    assert!(text.lines().all(|line| line.split('\t').count() == 2));
}

#[test]
fn default_export_path_sits_next_to_source() {
    let source = PathBuf::from("C:/tmp/表.xlsx");
    let target = default_export_path(&source);
    assert_eq!(target.file_name().unwrap(), "表.view.tsv");
    assert_eq!(target.parent().unwrap(), source.parent().unwrap());
}

#[test]
fn export_action_writes_file_and_fills_clipboard() {
    let dir = TempDir::new().expect("tmpdir");
    let source = dir.path().join("book.xlsx");
    std::fs::write(&source, b"stub").expect("seed source");

    let mut app = app_with(vec![sheet(vec![vec!["A", "B"], vec!["1", "2"]])]);
    app.set_workbook_path(&source);

    let mut clipboard = TestClipboard::default();
    apply_action_with_clipboard(&mut app, AppAction::ExportView, &mut clipboard).expect("export");

    let target = dir.path().join("book.view.tsv");
    assert!(target.exists(), "应写出默认导出文件 {}", target.display());
    assert_eq!(clipboard.text, "A\tB\n1\t2\n", "剪贴板应拿到同一份 TSV");
    assert!(
        app.status.contains("已导出") && app.status.contains("2 行 x 2 列"),
        "状态: {}",
        app.status
    );
    assert!(
        app.status.contains("剪贴板"),
        "状态应提示已复制: {}",
        app.status
    );
}

#[test]
fn export_action_without_path_reports_failure() {
    let mut app = app_with(vec![sheet(vec![vec!["A"]])]);
    let mut clipboard = TestClipboard::default();
    apply_action_with_clipboard(&mut app, AppAction::ExportView, &mut clipboard).expect("export");
    assert!(app.status.contains("导出失败"), "状态: {}", app.status);
}

#[test]
fn export_of_lazy_sheet_reports_only_loaded_rows() {
    // 懒加载：rows 报 1000，实际只有 3 行物化
    let mut model = sheet(vec![vec!["r0"], vec!["r1"], vec!["r2"]]);
    model.rows = 1000;
    let app = app_with(vec![model]);
    let (content, rows, _) = view_to_tsv(&app);
    assert_eq!(rows, 3, "只应导出已物化的行");
    assert_eq!(content.lines().count(), 3);
}

#[test]
fn export_ignores_hidden_rows_from_filter() {
    let mut app = app_with(vec![sheet(vec![
        vec!["keep"],
        vec!["hidden"],
        vec!["keep"],
    ])]);
    app.apply_filter(0, "^keep$").expect("filter");
    let (content, rows, _) = view_to_tsv(&app);
    assert_eq!(rows, 2);
    assert!(!content.contains("hidden"), "被筛掉的行不应导出");
    assert_eq!(content.lines().collect::<Vec<_>>(), vec!["keep", "keep"]);
}

#[test]
fn export_cell_address_matches_data_row() {
    // 排序后导出的行内容应与视图里看到的一致（行号列显示的是数据行号）
    let mut app = app_with(vec![sheet(vec![vec!["3"], vec!["1"], vec!["2"]])]);
    app.apply_sort(0, SortDirection::Ascending);
    let (content, _, _) = view_to_tsv(&app);
    assert_eq!(content.lines().collect::<Vec<_>>(), vec!["1", "2", "3"]);
    assert_eq!(
        app.workbook.sheets[0].get(CellAddress { row: 0, col: 0 }),
        Some("3"),
        "数据本身不应被排序改动"
    );
}
