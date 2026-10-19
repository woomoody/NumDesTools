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

const USAGE: &str = "\
usage: lazyxlsx <path-to-xlsx> [@版本] [--goto \"表名!A1\"] [--find 文本]
       lazyxlsx --dump [--skip-rows N] [--width N] <path-to-xlsx> [@版本]
       lazyxlsx --export-view <path-to-xlsx> [<out.tsv>]
       lazyxlsx --header <path-to-xlsx>
       lazyxlsx --check <path-to-xlsx>
       lazyxlsx --json inspect|read|check <path-to-xlsx> [--sheet S] [--range A1:C9] [--skip N] [--limit N] [@版本]
       lazyxlsx --json blame <path-to-xlsx> --sheet S --cell C5 [--key-col N] [--depth N]（谁的锅：该格的值变化链）
       lazyxlsx --help

@版本：@HEAD / @HEAD~2 / @<commit>（读 git 历史里的那一版，不动工作区）
--goto：打开后把光标定位到 A1 或 \"表名!A1\"（供 Scanner / 脚本联动）
--find：打开后按字面文本搜索并跳到第一处命中（行加载完成后执行）";

#[derive(Debug, Error)]
enum MainError {
    #[error("{}", USAGE)]
    Usage,
    #[error("--dump requires exactly one path argument")]
    DumpUsage,
    #[error("--skip-rows requires a non-negative integer value")]
    DumpSkipRowsUsage,
    #[error("--width requires a positive integer value")]
    DumpWidthUsage,
    #[error("--export-view requires a workbook path (optional output path)")]
    ExportViewUsage,
    #[error("--check requires a workbook path")]
    CheckUsage,
    #[error("git 版本读取失败：{0}")]
    Git(#[from] lazyxlsx::git_version::GitError),
    #[error("{0}")]
    Json(#[from] lazyxlsx::json_cli::JsonCliError),
    #[error("{0}")]
    Locate(String),
    #[error("cwd lookup failed: {0}")]
    Cwd(#[from] std::io::Error),
    #[error("io layer failed: {0}")]
    Io(#[from] lazyxlsx::io::XlsxError),
    #[error("app init failed: {0}")]
    App(#[from] lazyxlsx::app::AppError),
    #[error("tui failed: {0}")]
    Tui(#[from] lazyxlsx::tui::TuiError),
}

/// 去掉参数上多出来的双引号（可多层）。
///
/// 调用方（yazi 的 opener、cmd、其它脚本）可能把路径整体再包一层引号：`lazyxlsx ""C:\a b.xlsx""`
/// 会让含空格的路径被拆错参数（表现为退出码 2 的用法错误）。Windows 上文件名不允许含 `"`，
/// 所以这里剥离是安全的——两种调用形态都能打开文件。
fn strip_wrapping_quotes(mut arg: String) -> String {
    while arg.len() > 1 && arg.starts_with('"') {
        arg.remove(0);
    }
    while arg.len() > 1 && arg.ends_with('"') {
        arg.pop();
    }
    arg
}

fn main() {
    let code = match run() {
        Ok(code) => code,
        Err(err) => {
            eprintln!("{err}");
            // 退出码语义（对齐 excel-cli）：2 = 参数/用法错误，1 = 其它失败
            if err.is_usage_error() {
                2
            } else {
                1
            }
        }
    };
    if code != 0 {
        std::process::exit(code);
    }
}

impl MainError {
    /// 参数/用法类错误（退出码 2）。
    fn is_usage_error(&self) -> bool {
        matches!(
            self,
            MainError::Usage
                | MainError::DumpUsage
                | MainError::DumpSkipRowsUsage
                | MainError::DumpWidthUsage
                | MainError::ExportViewUsage
                | MainError::CheckUsage
                | MainError::Json(_)
                | MainError::Locate(_)
        )
    }
}

fn run() -> Result<i32, MainError> {
    let args = std::env::args()
        .skip(1)
        .map(strip_wrapping_quotes)
        .collect::<Vec<_>>();
    // 无头 JSON 接口（T4.5）：信封 + 退出码语义见 docs/json-schema.md
    if args.iter().any(|arg| arg == "--json") {
        return run_json(&args);
    }
    // --dump 自己解析参数（--skip-rows / --width 顺序任意），并**用流式读前若干行**，
    // 保证 Yazi 预览大表（7 万行）也是秒开。
    if args.iter().any(|arg| arg == "--dump") {
        let (workbook_path, options, spec) = parse_dump_args(&args)?;
        let workbook_path = match spec.as_deref() {
            Some(spec) => resolve_git_version(&workbook_path, spec)?,
            None => workbook_path,
        };
        let workbook = match build_preview_workbook(&workbook_path, &options) {
            Ok(workbook) => workbook,
            Err(_) => load_workbook(&workbook_path)?,
        };
        print!("{}", render_dump(&workbook_path, &workbook, options));
        return Ok(0);
    }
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
            // 兜底：参数里没有 --dump 时不会走到这里（上面已处理），保留以防单一路径用法
            let workbook_path = PathBuf::from(path);
            let workbook = load_workbook(&workbook_path)?;
            print!(
                "{}",
                render_dump(&workbook_path, &workbook, DumpOptions::default())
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
        [path, spec] if lazyxlsx::git_version::parse_spec(spec).is_some() => {
            let version = lazyxlsx::git_version::resolve(
                &PathBuf::from(path),
                lazyxlsx::git_version::parse_spec(spec).unwrap_or("HEAD"),
            )?;
            println!("{}", version.describe());
            open_in_tui(&version.temp_path, Some(&version), None, None)?;
        }
        _ if args.iter().any(|arg| arg == "--goto" || arg == "--find") => {
            let OpenArgs {
                path,
                spec,
                goto,
                find,
            } = parse_open_args(&args)?;
            match spec.as_deref() {
                Some(spec) => {
                    let version = lazyxlsx::git_version::resolve(&path, spec)?;
                    println!("{}", version.describe());
                    open_in_tui(
                        &version.temp_path,
                        Some(&version),
                        goto.as_deref(),
                        find.as_deref(),
                    )?;
                }
                None => open_in_tui(&path, None, goto.as_deref(), find.as_deref())?,
            }
        }
        [flag] if flag == "--help" || flag == "-h" => {
            println!("{USAGE}");
            return Ok(0);
        }
        [single_path] if single_path.starts_with('-') => return Err(MainError::Usage),
        [single_path] => {
            let workbook_path = PathBuf::from(single_path);
            // 优先「探针 + 懒加载」：大表也能立即出首屏，行数据由后台流式填充。
            open_in_tui(&workbook_path, None, None, None)?;
        }
        _ => return Err(MainError::Usage),
    }
    Ok(0)
}

/// 解析 `--json <cmd> <file> [@版本] [--sheet S] [--range R] [--skip N] [--limit N]`，
/// 跑命令并按信封契约输出（成功 → stdout，失败 → stderr）。
fn run_json(args: &[String]) -> Result<i32, MainError> {
    let (command, path, options, spec) = match lazyxlsx::json_cli::parse_args(args) {
        Ok(parsed) => parsed,
        Err(err) => {
            // 参数错误也按信封输出（command/file 为空），保证机器消费者只需解析 JSON
            let envelope = lazyxlsx::json_cli::envelope(
                "",
                std::path::Path::new(""),
                None,
                Some((err.code.as_str(), &err.message)),
            );
            eprintln!("{}", to_pretty_json(&envelope));
            return Ok(2);
        }
    };
    // blame 本身就遍历 git 历史，指到某个版本的缓存副本反而找不到仓库：显式提示并忽略。
    if command == "blame" && spec.is_some() {
        eprintln!("blame 不使用 @版本（它本身就遍历 git 历史），已按当前工作区文件追溯");
    }
    let path = match spec.as_deref() {
        Some(spec) if command != "blame" => resolve_git_version(&path, spec)?,
        _ => path,
    };
    let outcome = match lazyxlsx::json_cli::run(&command, &path, &options) {
        Ok(outcome) => outcome,
        Err(err) => {
            let envelope = lazyxlsx::json_cli::envelope(
                &command,
                &path,
                None,
                Some((err.code.as_str(), &err.message)),
            );
            eprintln!("{}", to_pretty_json(&envelope));
            return Ok(2);
        }
    };
    let envelope = lazyxlsx::json_cli::envelope(&command, &path, Some(outcome.data), None);
    println!("{}", to_pretty_json(&envelope));
    Ok(if outcome.findings { 1 } else { 0 })
}

fn to_pretty_json(value: &serde_json::Value) -> String {
    serde_json::to_string_pretty(value).unwrap_or_else(|_| String::from("{}"))
}

/// 解析 `--dump [--skip-rows N] [--width N] <path> [@版本]`（参数顺序任意）。
fn parse_dump_args(args: &[String]) -> Result<(PathBuf, DumpOptions, Option<String>), MainError> {
    let mut options = DumpOptions::default();
    let mut path: Option<PathBuf> = None;
    let mut spec: Option<String> = None;
    let mut index = 0;
    while index < args.len() {
        match args[index].as_str() {
            "--dump" => {}
            "--skip-rows" => {
                index += 1;
                options.row_skip = args
                    .get(index)
                    .and_then(|value| value.parse::<usize>().ok())
                    .ok_or(MainError::DumpSkipRowsUsage)?;
            }
            "--width" => {
                index += 1;
                let width = args
                    .get(index)
                    .and_then(|value| value.parse::<usize>().ok())
                    .filter(|value| *value > 0)
                    .ok_or(MainError::DumpWidthUsage)?;
                options.max_width = Some(width);
            }
            other if other.starts_with("--") => return Err(MainError::Usage),
            other if lazyxlsx::git_version::parse_spec(other).is_some() => {
                spec = lazyxlsx::git_version::parse_spec(other).map(String::from);
            }
            other => {
                if path.is_some() {
                    return Err(MainError::DumpUsage);
                }
                path = Some(PathBuf::from(other));
            }
        }
        index += 1;
    }
    path.map(|path| (path, options, spec))
        .ok_or(MainError::DumpUsage)
}

/// 把 `path @版本` 解析成临时文件路径（并打印一行提示到 stderr）。
fn resolve_git_version(path: &std::path::Path, spec: &str) -> Result<PathBuf, MainError> {
    let version = lazyxlsx::git_version::resolve(path, spec)?;
    eprintln!("{}", version.describe());
    Ok(version.temp_path)
}

/// 打开工作簿进 TUI（探针优先，失败回落整表加载）；带 git 版本时记录原文件；
/// 可带 `--goto` / `--find` 定位（Scanner / AI / 脚本联动，T4.2）。
fn open_in_tui(
    workbook_path: &std::path::Path,
    version: Option<&lazyxlsx::git_version::GitVersion>,
    goto: Option<&str>,
    find: Option<&str>,
) -> Result<(), MainError> {
    let mut app = match probe_workbook(workbook_path) {
        Ok(probe) => App::new(probe.to_lazy_model())?,
        Err(_) => App::new(load_workbook(workbook_path)?)?,
    };
    app.set_workbook_path(workbook_path);
    if let Some(version) = version {
        app.set_git_origin(&version.repo_root.join(&version.relative_path));
        app.status = version.describe();
    }
    if let Some(target) = goto {
        lazyxlsx::app::goto_target(&mut app, target).map_err(MainError::Locate)?;
    }
    if let Some(text) = find {
        // 懒加载表这时还没有行数据：登记为延迟搜索，等后台加载完成后在 TUI 里执行
        app.pending_find = Some(text.to_string());
    }
    tui::run(workbook_path, &mut app)?;
    Ok(())
}

/// 打开参数：路径、git 版本、`--goto` 目标、`--find` 文本（T4.2）。
struct OpenArgs {
    path: PathBuf,
    spec: Option<String>,
    goto: Option<String>,
    find: Option<String>,
}

/// 解析 `<path> [@版本] [--goto 目标] [--find 文本]`（顺序任意）。
fn parse_open_args(args: &[String]) -> Result<OpenArgs, MainError> {
    let mut path: Option<PathBuf> = None;
    let mut spec: Option<String> = None;
    let mut goto: Option<String> = None;
    let mut find: Option<String> = None;
    let mut index = 0;
    while index < args.len() {
        let arg = args[index].as_str();
        match arg {
            "--goto" | "--find" => {
                index += 1;
                let value = args.get(index).ok_or_else(|| {
                    MainError::Locate(String::from("需要取值，例如 --goto \"Sheet1!C5\""))
                })?;
                if arg == "--goto" {
                    goto = Some(value.clone());
                } else {
                    find = Some(value.clone());
                }
            }
            other if other.starts_with("--") => return Err(MainError::Usage),
            other if lazyxlsx::git_version::parse_spec(other).is_some() => {
                spec = lazyxlsx::git_version::parse_spec(other).map(String::from);
            }
            other => {
                if path.is_some() {
                    return Err(MainError::Usage);
                }
                path = Some(PathBuf::from(other));
            }
        }
        index += 1;
    }
    // 地址/文本先在进 TUI 之前校验，坏参数直接退出（可被脚本判断）
    if let Some(target) = goto.as_deref() {
        validate_goto(target)?;
    }
    path.map(|path| OpenArgs {
        path,
        spec,
        goto,
        find,
    })
    .ok_or(MainError::Usage)
}

/// 早期校验 `--goto` 取值，避免进了 TUI 才发现地址写错。
fn validate_goto(target: &str) -> Result<(), MainError> {
    let cell_ref = match target.rsplit_once('!') {
        Some((_, cell)) => cell.trim(),
        None => target.trim(),
    };
    if lazyxlsx::model::CellAddress::from_a1(cell_ref).is_none() {
        return Err(MainError::Locate(format!(
            "单元格地址不合法：{cell_ref}（要 A1 形式，可带表名如 \"Sheet1!C5\"）"
        )));
    }
    Ok(())
}

/// 只流式读预览需要的前若干行（大表预览秒开），其余用探针里的真实行列数。
fn build_preview_workbook(
    path: &std::path::Path,
    options: &DumpOptions,
) -> Result<WorkbookModel, MainError> {
    let probe = probe_workbook(path)?;
    // 空行会被跳过，留一点余量
    let want = options.row_skip + options.max_rows + 8;
    let mut sheets = Vec::new();
    for info in &probe.sheets {
        let mut rows: Vec<Vec<String>> = Vec::new();
        stream_sheet_rows(
            path,
            &info.name,
            &StreamOptions {
                max_rows: Some(want),
                max_cols: Some(64),
            },
            |_, cells| {
                rows.push(cells);
                true
            },
        )?;
        sheets.push(SheetModel {
            name: info.name.clone(),
            rows: info.rows.max(rows.len()),
            cols: info.cols,
            cells: rows,
            active_cell: None,
            top_left_cell: None,
        });
    }
    Ok(WorkbookModel {
        sheets,
        active_sheet_index: probe.active_sheet_index,
    })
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

#[cfg(test)]
mod quote_arg_tests {
    use super::strip_wrapping_quotes;

    #[test]
    fn strips_one_or_two_layers_of_wrapping_quotes() {
        assert_eq!(
            strip_wrapping_quotes(r#""C:\dir with space\a.xlsx""#.to_string()),
            r"C:\dir with space\a.xlsx"
        );
        assert_eq!(
            strip_wrapping_quotes(r#"""C:\a b.xlsx"""#.to_string()),
            r"C:\a b.xlsx"
        );
        // 只剥掉左引号（cmd 有时只留一侧）
        assert_eq!(
            strip_wrapping_quotes(r#""C:\a b.xlsx"#.to_string()),
            r"C:\a b.xlsx"
        );
    }

    #[test]
    fn leaves_clean_args_untouched() {
        assert_eq!(strip_wrapping_quotes("a.xlsx".to_string()), "a.xlsx");
        assert_eq!(strip_wrapping_quotes("--width".to_string()), "--width");
        // 前导 # 与中文不能被误伤
        assert_eq!(
            strip_wrapping_quotes("# Type表枚举查询.xlsx".to_string()),
            "# Type表枚举查询.xlsx"
        );
        // 单独的引号参数不应被清成空串
        assert_eq!(strip_wrapping_quotes("\"".to_string()), "\"");
    }
}
