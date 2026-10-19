//! 无头 JSON CLI（T4.5）：`lazyxlsx --json inspect|read|check <file> [选项]`。
//!
//! 契约见 `docs/json-schema.md`：顶层信封 + `schema_version`，stdout 只放结果、stderr 只放错误，
//! 退出码 0 成功 / 1 有 findings / 2 参数或文件错误。语义对齐 excel-cli，字段由本项目自持。

use std::path::Path;

use serde_json::{json, Value};

use crate::git_version;
use crate::health::{check_sheet_with, IssueKind};
use crate::io::probe_workbook;
use crate::io::stream::{stream_sheet_rows_ex, StreamCaptures, StreamOptions};
use crate::model::{CellAddress, SheetModel};
use crate::numfmt::NumberFormats;

/// 本 schema 的版本（见 docs/json-schema.md）。
pub const SCHEMA_VERSION: &str = "1.0";

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ErrorCode {
    InvalidArgs,
    NotFound,
    InvalidWorkbook,
    SheetNotFound,
    ReadFailed,
    GitError,
    Internal,
}

impl ErrorCode {
    pub fn as_str(self) -> &'static str {
        match self {
            Self::InvalidArgs => "invalid_args",
            Self::NotFound => "not_found",
            Self::InvalidWorkbook => "invalid_workbook",
            Self::SheetNotFound => "sheet_not_found",
            Self::ReadFailed => "read_failed",
            Self::GitError => "git_error",
            Self::Internal => "internal",
        }
    }
}

#[derive(Debug, Clone)]
pub struct JsonCliError {
    pub code: ErrorCode,
    pub message: String,
}

impl JsonCliError {
    pub fn new(code: ErrorCode, message: impl Into<String>) -> Self {
        Self {
            code,
            message: message.into(),
        }
    }
}

impl std::error::Error for JsonCliError {}

impl std::fmt::Display for JsonCliError {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        write!(f, "{}: {}", self.code.as_str(), self.message)
    }
}

#[derive(Debug, Clone, Default)]
pub struct JsonOptions {
    pub sheet: Option<String>,
    pub range: Option<String>,
    pub skip: usize,
    pub limit: Option<usize>,
    /// `blame`：目标单元格（A1 形式，如 `C5`）
    pub cell: Option<String>,
    /// `blame`：行键列（1 基）；None = 按规则自动找（第 2 行第一个非 # 字段）
    pub key_col: Option<usize>,
    /// `blame`：最多扫描多少个改动过该表的提交
    pub depth: Option<usize>,
}

impl JsonOptions {
    /// `read` 默认窗口大小。
    pub const DEFAULT_READ_LIMIT: usize = 50;
}

pub struct JsonOutcome {
    pub data: Value,
    /// `check` 发现问题时为 true → 退出码 1
    pub findings: bool,
}

/// 组装信封（成功与失败共用）。
pub fn envelope(
    command: &str,
    path: &Path,
    data: Option<Value>,
    error: Option<(&str, &str)>,
) -> Value {
    let bytes = std::fs::metadata(path).map(|meta| meta.len()).unwrap_or(0);
    let format = if bytes > 0 && path.extension().is_some() {
        "xlsx"
    } else {
        "unknown"
    };
    json!({
        "schema_version": SCHEMA_VERSION,
        "command": command,
        "file": {
            "path": path.to_string_lossy(),
            "format": format,
            "bytes": bytes,
        },
        "data": data,
        "error": error.map(|(code, message)| json!({ "code": code, "message": message })),
    })
}

/// 跑一条 JSON 命令。
pub fn run(command: &str, path: &Path, options: &JsonOptions) -> Result<JsonOutcome, JsonCliError> {
    if !path.is_file() {
        return Err(JsonCliError::new(
            ErrorCode::NotFound,
            format!("文件不存在：{}", path.display()),
        ));
    }
    let probe = probe_workbook(path).map_err(|err| {
        JsonCliError::new(
            ErrorCode::InvalidWorkbook,
            format!("无法读取工作簿 {}：{err}", path.display()),
        )
    })?;
    ensure_sheet_exists(&probe, options.sheet.as_deref())?;
    match command {
        "inspect" => inspect(path, &probe, options),
        "read" => read(path, &probe, options),
        "check" => check(path, &probe, options),
        "blame" => blame_command(path, options),
        other => Err(JsonCliError::new(
            ErrorCode::InvalidArgs,
            format!("未知的 JSON 命令「{other}」（可用：inspect / read / check / blame）"),
        )),
    }
}

fn ensure_sheet_exists(
    probe: &crate::io::WorkbookProbe,
    sheet: Option<&str>,
) -> Result<(), JsonCliError> {
    let Some(sheet) = sheet else {
        return Ok(());
    };
    if sheet_index(probe, sheet).is_none() {
        let names = probe
            .sheets
            .iter()
            .map(|info| info.name.as_str())
            .collect::<Vec<_>>()
            .join(" / ");
        return Err(JsonCliError::new(
            ErrorCode::SheetNotFound,
            format!("没有工作表「{sheet}」（现有：{names}）"),
        ));
    }
    Ok(())
}

/// 按名字（大小写不敏感）或 1 基序号找 sheet。
fn sheet_index(probe: &crate::io::WorkbookProbe, sheet: &str) -> Option<usize> {
    let trimmed = sheet.trim();
    if let Some(index) = probe
        .sheets
        .iter()
        .position(|info| info.name.eq_ignore_ascii_case(trimmed))
    {
        return Some(index);
    }
    let number = trimmed.parse::<usize>().ok()?;
    if number == 0 || number > probe.sheets.len() {
        return None;
    }
    Some(number - 1)
}

fn active_index(
    probe: &crate::io::WorkbookProbe,
    options: &JsonOptions,
) -> Result<usize, JsonCliError> {
    match options.sheet.as_deref() {
        Some(sheet) => sheet_index(probe, sheet).ok_or_else(|| {
            JsonCliError::new(ErrorCode::SheetNotFound, format!("没有工作表「{sheet}」"))
        }),
        None => Ok(probe
            .active_sheet_index
            .min(probe.sheets.len().saturating_sub(1))),
    }
}

/// 把需要的前若干行流式读进一个 SheetModel（行号与真实行号对齐）。
fn load_rows(
    path: &Path,
    sheet_name: &str,
    rows: usize,
    cols: usize,
    max_rows: Option<usize>,
) -> Result<(SheetModel, StreamCaptures), JsonCliError> {
    let mut captures = StreamCaptures::default();
    let formats = NumberFormats::load(path);
    let mut cells: Vec<Vec<String>> = Vec::new();
    stream_sheet_rows_ex(
        path,
        sheet_name,
        &StreamOptions {
            max_rows,
            max_cols: None,
        },
        Some(&formats),
        &mut captures,
        |_, row| {
            cells.push(row);
            true
        },
    )
    .map_err(|err| {
        JsonCliError::new(
            ErrorCode::ReadFailed,
            format!("读取工作表 {sheet_name} 失败：{err}"),
        )
    })?;
    let model = SheetModel {
        name: sheet_name.to_string(),
        rows: rows.max(cells.len()),
        cols,
        cells,
        active_cell: None,
        top_left_cell: None,
    };
    Ok((model, captures))
}

fn inspect(
    path: &Path,
    probe: &crate::io::WorkbookProbe,
    options: &JsonOptions,
) -> Result<JsonOutcome, JsonCliError> {
    let index = active_index(probe, options)?;
    let info = &probe.sheets[index];
    let (model, _) = load_rows(
        path,
        &info.name,
        info.rows,
        info.cols,
        Some(crate::header::MAX_HEADER_ROWS),
    )?;
    let detection = crate::header::detect_header(&model);

    let sheets: Vec<Value> = probe
        .sheets
        .iter()
        .enumerate()
        .map(|(sheet_index, sheet)| {
            let is_active = sheet_index == index;
            json!({
                "index": sheet_index,
                "name": sheet.name,
                "rows": sheet.rows,
                "cols": sheet.cols,
                "header_rows": if is_active { json!(detection.rows) } else { Value::Null },
                "header_confidence": if is_active {
                    json!(round2(detection.confidence))
                } else {
                    Value::Null
                },
            })
        })
        .collect();

    Ok(JsonOutcome {
        data: json!({
            "active_sheet": index,
            "sheet_count": probe.sheets.len(),
            "sheets": sheets,
        }),
        findings: false,
    })
}

/// 解析 `A1:D20` 之类的区域（行列闭区间，0 基返回）。
fn parse_range(range: &str) -> Result<(usize, usize, usize, usize), JsonCliError> {
    let (start, end) = range.split_once(':').unwrap_or((range, range));
    let start = CellAddress::from_a1(start.trim()).ok_or_else(|| {
        JsonCliError::new(ErrorCode::InvalidArgs, format!("区域起点不合法：{range}"))
    })?;
    let end = CellAddress::from_a1(end.trim()).ok_or_else(|| {
        JsonCliError::new(ErrorCode::InvalidArgs, format!("区域终点不合法：{range}"))
    })?;
    let (r0, r1) = (start.row.min(end.row), start.row.max(end.row));
    let (c0, c1) = (start.col.min(end.col), start.col.max(end.col));
    Ok((r0, c0, r1, c1))
}

fn read(
    path: &Path,
    probe: &crate::io::WorkbookProbe,
    options: &JsonOptions,
) -> Result<JsonOutcome, JsonCliError> {
    let index = active_index(probe, options)?;
    let info = &probe.sheets[index];
    let limit = options.limit.unwrap_or(JsonOptions::DEFAULT_READ_LIMIT);

    let (r0, c0, r1, c1, range_label) = match options.range.as_deref() {
        Some(range) => {
            let (r0, c0, r1, c1) = parse_range(range)?;
            let label = format!(
                "{}:{}",
                CellAddress { row: r0, col: c0 }.to_a1(),
                CellAddress { row: r1, col: c1 }.to_a1()
            );
            (r0, c0, r1, c1, label)
        }
        None => {
            let r0 = options.skip.min(info.rows);
            let r1 = (r0 + limit.saturating_sub(1)).min(info.rows.saturating_sub(1));
            let c0 = 0usize;
            let c1 = info.cols.saturating_sub(1);
            let label = format!(
                "{}:{}",
                CellAddress { row: r0, col: c0 }.to_a1(),
                CellAddress { row: r1, col: c1 }.to_a1()
            );
            (r0, c0, r1, c1, label)
        }
    };

    let need_rows = r1 + 1;
    let (model, captures) = load_rows(path, &info.name, info.rows, info.cols, Some(need_rows))?;

    let row_numbers: Vec<usize> = (r0..=r1).map(|row| row + 1).collect();
    let rows: Vec<Value> = (r0..=r1)
        .map(|row| {
            let line = model.cells.get(row);
            let values: Vec<Value> = (c0..=c1)
                .map(|col| {
                    let text = line
                        .and_then(|cells| cells.get(col))
                        .map(String::as_str)
                        .unwrap_or("");
                    json!(text)
                })
                .collect();
            Value::Array(values)
        })
        .collect();

    // 窗口内的 numFmt 显示差异（稀疏）
    let overrides: Vec<Value> = captures
        .displays
        .iter()
        .filter(|((row, col), _)| *row >= r0 && *row <= r1 && *col >= c0 && *col <= c1)
        .map(|((row, col), text)| json!([row, col, text]))
        .collect();

    let truncated = r1 + 1 < info.rows;

    Ok(JsonOutcome {
        data: json!({
            "sheet": { "index": index, "name": info.name, "rows": info.rows, "cols": info.cols },
            "range": range_label,
            "row_numbers": row_numbers,
            "rows": rows,
            "display_overrides": overrides,
            "truncated": truncated,
        }),
        findings: false,
    })
}

fn check(
    path: &Path,
    probe: &crate::io::WorkbookProbe,
    options: &JsonOptions,
) -> Result<JsonOutcome, JsonCliError> {
    let index = active_index(probe, options)?;
    let info = &probe.sheets[index];
    let (model, _) = load_rows(path, &info.name, info.rows, info.cols, options.limit)?;
    let detection = crate::header::detect_header(&model);
    let header_rows = detection.rows.max(1);
    let report = check_sheet_with(&model, header_rows, detection.rows > 0);

    let counts = json!({
        "blank_headers": report.count_of(IssueKind::BlankHeader),
        "duplicate_headers": report.count_of(IssueKind::DuplicateHeader),
        "blank_rows": report.count_of(IssueKind::BlankRow),
        "blank_columns": report.count_of(IssueKind::BlankColumn),
    });
    let findings: Vec<Value> = report
        .issues
        .iter()
        .filter(|issue| issue.kind != IssueKind::HeaderUnknown)
        .map(|issue| {
            json!({
                "severity": issue.kind.severity().label(),
                "kind": issue.kind.label(),
                "row": issue.row,
                "col": issue.col,
                "location": issue.location(),
                "message": issue.message,
            })
        })
        .collect();
    // 提示类（不是问题）：例如「未检测到明确表头」，不影响退出码
    let notices: Vec<Value> = report
        .issues
        .iter()
        .filter(|issue| issue.kind == IssueKind::HeaderUnknown)
        .map(|issue| json!(issue.message))
        .collect();

    Ok(JsonOutcome {
        data: json!({
            "sheet": { "index": index, "name": info.name, "rows": info.rows, "cols": info.cols },
            "header_rows": report.header_rows,
            "header_confident": report.header_confident,
            "summary": report.summary(),
            "counts": counts,
            "findings": findings,
            "notices": notices,
        }),
        findings: !report.is_clean(),
    })
}

/// `--json blame`：某格的「谁的锅」变更链。
fn blame_command(path: &Path, options: &JsonOptions) -> Result<JsonOutcome, JsonCliError> {
    let sheet = options.sheet.as_deref().ok_or_else(|| {
        JsonCliError::new(ErrorCode::InvalidArgs, "--json blame 需要 --sheet <表名>")
    })?;
    let cell_text = options.cell.as_deref().ok_or_else(|| {
        JsonCliError::new(
            ErrorCode::InvalidArgs,
            "--json blame 需要 --cell <A1 地址>（如 --cell C5）",
        )
    })?;
    let address = CellAddress::from_a1(cell_text.trim()).ok_or_else(|| {
        JsonCliError::new(
            ErrorCode::InvalidArgs,
            format!("单元格地址无法解析：「{cell_text}」（要 A1 形式，如 C5）"),
        )
    })?;
    let depth = options.depth.unwrap_or(crate::blame::DEFAULT_DEPTH);
    let report = crate::blame::blame(
        path,
        sheet,
        address.row + 1,
        address.col + 1,
        options.key_col,
        depth,
        None,
    )
    .map_err(|err| {
        let message = err.to_string();
        match err {
            crate::blame::BlameError::Git(crate::git_version::GitError::NotARepo(where_)) => {
                JsonCliError::new(
                    ErrorCode::GitError,
                    format!("不在 git 仓库里（{}），无法追溯", where_.display()),
                )
            }
            crate::blame::BlameError::Git(_) | crate::blame::BlameError::GitFailed { .. } => {
                JsonCliError::new(ErrorCode::GitError, message)
            }
            crate::blame::BlameError::Read(_) => JsonCliError::new(ErrorCode::ReadFailed, message),
            crate::blame::BlameError::Io(_) => JsonCliError::new(ErrorCode::Internal, message),
            _ => JsonCliError::new(ErrorCode::InvalidArgs, message),
        }
    })?;

    let changes = report
        .changes
        .iter()
        .map(|entry| {
            json!({
                "sha": entry.sha,
                "short": entry.short,
                "author": entry.author,
                "date": entry.date,
                "subject": entry.subject,
                "branch": entry.branch,
                "before": entry.before,
                "after": entry.after,
                "source": entry.source,
            })
        })
        .collect::<Vec<_>>();

    let row_view = report
        .row_view
        .iter()
        .map(|commit| {
            json!({
                "sha": commit.sha,
                "short": &commit.sha[..commit.sha.len().min(8)],
                "date": commit.date,
                "author": commit.author,
                "subject": commit.subject,
                "branch": commit.branch,
                "fields": commit.fields.iter().map(|change| json!({
                    "field": change.field,
                    "before": change.before,
                    "after": change.after,
                })).collect::<Vec<_>>(),
            })
        })
        .collect::<Vec<_>>();

    Ok(JsonOutcome {
        data: json!({
            "sheet": report.sheet,
            "cell": report.cell,
            "row": report.row,
            "col": report.col,
            "column_name": report.column_name,
            "key_column": report.key_column,
            "row_key": report.row_key,
            "current": report.current,
            "worktree_dirty": report.worktree_dirty,
            "commits_scanned": report.commits_scanned,
            "truncated": report.truncated,
            "source": report.source,
            "branch": report.branch,
            "lua_note": report.lua_note,
            "row_commits": report.row_commits,
            "changes": changes,
            "row_view": row_view,
        }),
        findings: false,
    })
}

fn round2(value: f32) -> f64 {
    ((f64::from(value) * 100.0).round()) / 100.0
}

/// 解析 `--json <cmd> <file> [@版本] [--sheet S] [--range R] [--skip N] [--limit N]`。
pub fn parse_args(
    args: &[String],
) -> Result<(String, std::path::PathBuf, JsonOptions, Option<String>), JsonCliError> {
    let mut command: Option<String> = None;
    let mut path: Option<std::path::PathBuf> = None;
    let mut options = JsonOptions::default();
    let mut spec: Option<String> = None;

    let mut index = 0;
    while index < args.len() {
        let arg = args[index].as_str();
        match arg {
            "--json" => {}
            "--sheet" | "--range" | "--skip" | "--limit" | "--cell" | "--key-col" | "--depth" => {
                index += 1;
                let value = args.get(index).ok_or_else(|| {
                    JsonCliError::new(ErrorCode::InvalidArgs, format!("{arg} 需要一个取值"))
                })?;
                match arg {
                    "--sheet" => options.sheet = Some(value.clone()),
                    "--range" => options.range = Some(value.clone()),
                    "--skip" => {
                        options.skip = value.parse::<usize>().map_err(|_| {
                            JsonCliError::new(
                                ErrorCode::InvalidArgs,
                                format!("--skip 需要非负整数，收到「{value}」"),
                            )
                        })?
                    }
                    "--limit" => {
                        options.limit = Some(value.parse::<usize>().map_err(|_| {
                            JsonCliError::new(
                                ErrorCode::InvalidArgs,
                                format!("--limit 需要正整数，收到「{value}」"),
                            )
                        })?)
                    }
                    "--cell" => options.cell = Some(value.clone()),
                    "--key-col" => {
                        options.key_col = Some(value.parse::<usize>().map_err(|_| {
                            JsonCliError::new(
                                ErrorCode::InvalidArgs,
                                format!("--key-col 需要正整数（1 基列号），收到「{value}」"),
                            )
                        })?)
                    }
                    "--depth" => {
                        options.depth = Some(value.parse::<usize>().map_err(|_| {
                            JsonCliError::new(
                                ErrorCode::InvalidArgs,
                                format!("--depth 需要正整数，收到「{value}」"),
                            )
                        })?)
                    }
                    _ => unreachable!(),
                }
            }
            other if other.starts_with("--") => {
                return Err(JsonCliError::new(
                    ErrorCode::InvalidArgs,
                    format!("未知选项「{other}」"),
                ))
            }
            other if git_version::parse_spec(other).is_some() => {
                spec = git_version::parse_spec(other).map(String::from);
            }
            other => {
                if command.is_none() {
                    command = Some(other.to_string());
                } else if path.is_none() {
                    path = Some(std::path::PathBuf::from(other));
                } else {
                    return Err(JsonCliError::new(
                        ErrorCode::InvalidArgs,
                        String::from("--json 只接受一条命令和一个文件路径"),
                    ));
                }
            }
        }
        index += 1;
    }

    let command = command.ok_or_else(|| {
        JsonCliError::new(
            ErrorCode::InvalidArgs,
            String::from("--json 需要命令：inspect / read / check"),
        )
    })?;
    let path = path.ok_or_else(|| {
        JsonCliError::new(
            ErrorCode::InvalidArgs,
            String::from("--json 需要一个 xlsx 路径"),
        )
    })?;
    Ok((command, path, options, spec))
}
