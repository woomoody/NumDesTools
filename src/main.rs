use std::path::PathBuf;
use std::time::{Duration, Instant};

use lazyxlsx::app::App;
use lazyxlsx::dump::{render_dump, DumpOptions};
use lazyxlsx::file_picker::scan_xlsx_files;
use lazyxlsx::health::HealthReport;
use lazyxlsx::io::stream::{stream_sheet_rows, StreamOptions};
use lazyxlsx::io::{load_workbook, probe_workbook};
use lazyxlsx::loader::{LoadUpdate, SheetLoader};
use lazyxlsx::model::{SheetModel, WorkbookModel};
use lazyxlsx::tui;
use thiserror::Error;

#[derive(Debug, Error)]
enum MainError {
    #[error(
        "usage: lazyxlsx <path-to-xlsx>\n       lazyxlsx --dump <path-to-xlsx>\n       lazyxlsx --dump --skip-rows <n> <path-to-xlsx>\n       lazyxlsx --export-view <path-to-xlsx> [<out.tsv>]\n       lazyxlsx --header <path-to-xlsx>\n       lazyxlsx --check <path-to-xlsx>\n       lazyxlsx"
    )]
    Usage,
    #[error("--dump requires exactly one path argument")]
    DumpUsage,
    #[error("--skip-rows requires a non-negative integer value")]
    DumpSkipRowsUsage,
    #[error("--export-view requires a workbook path (optional output path)")]
    ExportViewUsage,
    #[error("--check requires a workbook path")]
    CheckUsage,
    #[error("cwd lookup failed: {0}")]
    Cwd(#[from] std::io::Error),
    #[error("io layer failed: {0}")]
    Io(#[from] lazyxlsx::io::XlsxError),
    #[error("app init failed: {0}")]
    App(#[from] lazyxlsx::app::AppError),
    #[error("tui failed: {0}")]
    Tui(#[from] lazyxlsx::tui::TuiError),
}

fn main() -> Result<(), MainError> {
    let args = std::env::args().skip(1).collect::<Vec<_>>();
    match args.as_slice() {
        [] => {
            let cwd = std::env::current_dir()?;
            let mut app = App::new(placeholder_workbook())?;
            match scan_xlsx_files(&cwd) {
                Ok(candidates) => {
                    app.begin_open_picker(&cwd, candidates);
                    if app.open_picker_candidates.is_empty() {
                        app.status = String::from("No .xlsx files found in current directory");
                    }
                }
                Err(err) => {
                    app.begin_open_picker(&cwd, vec![]);
                    app.status = format!("Scan failed: {err}");
                }
            }
            let fallback_path = cwd.join("lazyxlsx-placeholder.xlsx");
            tui::run(&fallback_path, &mut app)?;
        }
        [flag, path] if flag == "--dump" => {
            let workbook_path = PathBuf::from(path);
            let workbook = load_workbook(&workbook_path)?;
            print!(
                "{}",
                render_dump(&workbook_path, &workbook, DumpOptions::default())
            );
        }
        [dump_flag, skip_flag, skip, path]
            if dump_flag == "--dump" && skip_flag == "--skip-rows" =>
        {
            let row_skip = skip
                .parse::<usize>()
                .map_err(|_| MainError::DumpSkipRowsUsage)?;
            let workbook_path = PathBuf::from(path);
            let workbook = load_workbook(&workbook_path)?;
            print!(
                "{}",
                render_dump(&workbook_path, &workbook, DumpOptions { row_skip })
            );
        }
        [skip_flag, skip, dump_flag, path]
            if skip_flag == "--skip-rows" && dump_flag == "--dump" =>
        {
            let row_skip = skip
                .parse::<usize>()
                .map_err(|_| MainError::DumpSkipRowsUsage)?;
            let workbook_path = PathBuf::from(path);
            let workbook = load_workbook(&workbook_path)?;
            print!(
                "{}",
                render_dump(&workbook_path, &workbook, DumpOptions { row_skip })
            );
        }
        [flag] if flag == "--dump" => return Err(MainError::DumpUsage),
        [flag, path] if flag == "--header" => {
            let workbook_path = PathBuf::from(path);
            let probe = probe_workbook(&workbook_path)?;
            let index = probe
                .active_sheet_index
                .min(probe.sheets.len().saturating_sub(1));
            let info = probe.sheets.get(index).ok_or(MainError::Usage)?;
            let mut rows: Vec<Vec<String>> = Vec::new();
            stream_sheet_rows(
                &workbook_path,
                &info.name,
                &StreamOptions {
                    max_rows: Some(lazyxlsx::header::MAX_HEADER_ROWS + 4),
                    max_cols: None,
                },
                |_, cells| {
                    rows.push(cells);
                    true
                },
            )?;
            let sheet = SheetModel {
                name: info.name.clone(),
                rows: info.rows.max(rows.len()),
                cols: info.cols,
                cells: rows,
                active_cell: None,
                top_left_cell: None,
            };
            let detection = lazyxlsx::header::detect_header(&sheet);
            println!("{}: {}", info.name, detection.describe());
        }
        [flag, path] if flag == "--export-view" => {
            let workbook_path = PathBuf::from(path);
            let target = lazyxlsx::export::default_export_path(&workbook_path);
            let summary = export_view(&workbook_path, &target)?;
            println!(
                "exported {} rows x {} cols -> {}",
                summary.rows,
                summary.cols,
                summary.path.display()
            );
        }
        [flag, path, out] if flag == "--export-view" => {
            let workbook_path = PathBuf::from(path);
            let summary = export_view(&workbook_path, &PathBuf::from(out))?;
            println!(
                "exported {} rows x {} cols -> {}",
                summary.rows,
                summary.cols,
                summary.path.display()
            );
        }
        [flag, path] if flag == "--check" => {
            let workbook_path = PathBuf::from(path);
            check_workbook(&workbook_path)?;
        }
        [flag] if flag == "--check" => return Err(MainError::CheckUsage),
        [flag] if flag == "--export-view" => return Err(MainError::ExportViewUsage),
        [single_path] => {
            let workbook_path = PathBuf::from(single_path);
            // 优先「探针 + 懒加载」：大表也能立即出首屏，行数据由后台流式填充。
            match probe_workbook(&workbook_path) {
                Ok(probe) => {
                    let mut app = App::new(probe.to_lazy_model())?;
                    app.set_workbook_path(&workbook_path);
                    tui::run(&workbook_path, &mut app)?;
                }
                Err(_) => {
                    let workbook = load_workbook(&workbook_path)?;
                    let mut app = App::new(workbook)?;
                    app.set_workbook_path(&workbook_path);
                    tui::run(&workbook_path, &mut app)?;
                }
            }
        }
        _ => return Err(MainError::Usage),
    }
    Ok(())
}

/// `--check`：逐表流式加载后跑表体检，打印报告（只读，不写回文件）。
fn check_workbook(workbook_path: &std::path::Path) -> Result<(), MainError> {
    let probe = probe_workbook(workbook_path)?;
    let sheet_total = probe.sheets.len();
    let mut problem_sheets = 0usize;
    println!("# 表体检 {sheet_total} 张工作表");
    for (index, info) in probe.sheets.iter().enumerate() {
        let mut app = App::new(probe.to_lazy_model())?;
        app.set_workbook_path(workbook_path);
        app.sheet_index = index;
        let mut loader =
            SheetLoader::spawn(workbook_path.to_path_buf(), index, info.name.clone(), None);
        while !loader.is_done() {
            let updates = loader.poll();
            if updates.is_empty() {
                std::thread::sleep(Duration::from_millis(5));
            }
            for update in updates {
                match update {
                    LoadUpdate::Rows {
                        sheet_index, rows, ..
                    } => {
                        if !rows.is_empty() {
                            app.apply_loaded_rows(sheet_index, rows);
                        }
                    }
                    LoadUpdate::Formulas { sheet_index, cells } => {
                        app.apply_formula_cells(sheet_index, cells)
                    }
                    LoadUpdate::Displays {
                        sheet_index,
                        entries,
                    } => app.apply_display_overrides(sheet_index, entries),
                    LoadUpdate::Failed { message, .. } => {
                        println!("{}: 读取失败（{message}）", info.name);
                        continue;
                    }
                }
            }
        }
        // 表头行数用 F9 同一套启发式；检测不到明确表头就跳过表头类规则（避免误报）
        let detection = app.detect_header();
        let confident = detection.rows > 0;
        let header_rows = detection.rows.max(1);
        let report = match app.workbook.sheet(app.sheet_index) {
            Some(sheet) => {
                let mut sheet = sheet.clone();
                sheet.name = info.name.clone();
                lazyxlsx::health::check_sheet_with(&sheet, header_rows, confident)
            }
            None => HealthReport::default(),
        };
        if !report.is_clean() {
            problem_sheets += 1;
        }
        println!("{}: {}", info.name, report.summary());
        for issue in &report.issues {
            println!(
                "  [{}] {} {}：{}",
                issue.kind.severity().label(),
                issue.kind.label(),
                issue.location(),
                issue.message
            );
        }
    }
    println!("# 完成：{problem_sheets}/{sheet_total} 张工作表有问题");
    Ok(())
}

/// 无头导出：优先「探针 + 流式懒加载」（大表不整体解析 DOM），失败回落全量加载。
fn export_view(
    workbook_path: &std::path::Path,
    target: &std::path::Path,
) -> Result<lazyxlsx::export::ExportSummary, MainError> {
    let started = Instant::now();
    match probe_workbook(workbook_path) {
        Ok(probe) => {
            let mut app = App::new(probe.to_lazy_model())?;
            app.set_workbook_path(workbook_path);
            let sheet_index = app.sheet_index;
            let Some(name) = app
                .workbook
                .sheets
                .get(sheet_index)
                .map(|sheet| sheet.name.clone())
            else {
                return Err(MainError::Usage);
            };
            let mut loader =
                SheetLoader::spawn(workbook_path.to_path_buf(), sheet_index, name, None);
            while !loader.is_done() {
                let updates = loader.poll();
                if updates.is_empty() {
                    std::thread::sleep(Duration::from_millis(5));
                }
                for update in updates {
                    match update {
                        LoadUpdate::Rows {
                            sheet_index, rows, ..
                        } => {
                            if !rows.is_empty() {
                                app.apply_loaded_rows(sheet_index, rows);
                            }
                        }
                        LoadUpdate::Failed { message, .. } => {
                            eprintln!("stream failed: {message}; falling back to full load");
                            let workbook = load_workbook(workbook_path)?;
                            app = App::new_with_settings(workbook, None)?;
                            app.set_workbook_path(workbook_path);
                        }
                        LoadUpdate::Formulas { sheet_index, cells } => {
                            app.apply_formula_cells(sheet_index, cells)
                        }
                        LoadUpdate::Displays {
                            sheet_index,
                            entries,
                        } => app.apply_display_overrides(sheet_index, entries),
                    }
                }
            }
            let summary = lazyxlsx::export::export_view_tsv(&app, target)?;
            eprintln!(
                "exported via streaming in {:?} ({} rows loaded)",
                started.elapsed(),
                app.sheet_loaded_rows(sheet_index).unwrap_or(0)
            );
            Ok(summary)
        }
        Err(_) => {
            let workbook = load_workbook(workbook_path)?;
            let mut app = App::new(workbook)?;
            app.set_workbook_path(workbook_path);
            Ok(lazyxlsx::export::export_view_tsv(&app, target)?)
        }
    }
}

fn placeholder_workbook() -> WorkbookModel {
    WorkbookModel {
        sheets: vec![SheetModel {
            name: String::from("Open a workbook"),
            rows: 1,
            cols: 1,
            cells: vec![vec![String::new()]],
            active_cell: None,
            top_left_cell: None,
        }],
        active_sheet_index: 0,
    }
}
