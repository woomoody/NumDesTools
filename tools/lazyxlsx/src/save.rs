//! 安全保存（T4.6）：默认「时间戳另存」，原地覆盖必须显式要求。
//!
//! 参考 excel-cli 的非破坏性策略：`:w` / `Ctrl+S` 永远不会覆盖源文件，
//! 而是写出 `<原名>_YYYYMMDD_HHMMSS.xlsx`；要原地覆盖得用 `:w!`（或确认框里的覆盖键）。
//! 写回仍复用既有定点补丁链路（只改被编辑的单元格，其它部件原样复制）。

use std::path::{Path, PathBuf};
use std::time::SystemTime;

use chrono::{DateTime, Local};
use thiserror::Error;

use crate::io::{save_workbook, XlsxError};
use crate::model::{CellChange, WorkbookModel};

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum SaveMode {
    /// 时间戳另存（默认，安全）
    Timestamped,
    /// 主动“另存为”，即使当前没有改动也创建副本。
    TimestampedEvenNoChanges,
    /// 原地覆盖（显式要求）
    InPlace,
}

impl SaveMode {
    pub fn is_in_place(self) -> bool {
        matches!(self, SaveMode::InPlace)
    }
}

#[derive(Debug, Error)]
pub enum SaveError {
    #[error("io 错误：{0}")]
    Io(#[from] std::io::Error),
    #[error("写回失败：{0}")]
    Workbook(#[from] XlsxError),
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct SaveOutcome {
    /// 实际写入的文件（另存时是新文件）
    pub path: PathBuf,
    pub in_place: bool,
    pub bytes: u64,
    /// 本次没有任何改动（没写盘）
    pub no_changes: bool,
}

impl SaveOutcome {
    pub fn file_name(&self) -> String {
        self.path
            .file_name()
            .map(|name| name.to_string_lossy().to_string())
            .unwrap_or_else(|| self.path.to_string_lossy().to_string())
    }
}

/// `book.xlsx` + `20261015_211500` → `book_20261015_211500.xlsx`
pub fn timestamped_name(source: &Path, stamp: &str) -> String {
    let stem = source
        .file_stem()
        .map(|stem| stem.to_string_lossy().to_string())
        .unwrap_or_else(|| String::from("workbook"));
    let extension = source
        .extension()
        .map(|ext| ext.to_string_lossy().to_string())
        .unwrap_or_else(|| String::from("xlsx"));
    format!("{stem}_{stamp}.{extension}")
}

fn format_stamp(now: SystemTime) -> String {
    let datetime: DateTime<Local> = now.into();
    datetime.format("%Y%m%d_%H%M%S").to_string()
}

/// 另存目标：同目录 + 时间戳；同一秒内重复保存自动加 `_2`、`_3`… 不覆盖已有副本。
pub fn timestamped_target(source: &Path, now: SystemTime) -> PathBuf {
    let stamp = format_stamp(now);
    let directory = source.parent().unwrap_or_else(|| Path::new("."));
    let base = timestamped_name(source, &stamp);
    let candidate = directory.join(&base);
    if !candidate.exists() {
        return candidate;
    }
    let stem = source
        .file_stem()
        .map(|stem| stem.to_string_lossy().to_string())
        .unwrap_or_else(|| String::from("workbook"));
    let extension = source
        .extension()
        .map(|ext| ext.to_string_lossy().to_string())
        .unwrap_or_else(|| String::from("xlsx"));
    for index in 2..1000 {
        let candidate = directory.join(format!("{stem}_{stamp}_{index}.{extension}"));
        if !candidate.exists() {
            return candidate;
        }
    }
    directory.join(base)
}

/// 按模式保存。另存 = 先把源文件整份复制到新路径，再在新文件上打定点补丁。
pub fn save_with_mode(
    source: &Path,
    model: &WorkbookModel,
    changes: &[CellChange],
    mode: SaveMode,
) -> Result<SaveOutcome, SaveError> {
    save_with_mode_at(source, model, changes, mode, SystemTime::now())
}

/// 与 `save_with_mode` 相同，但可注入时间（测试用）。
pub fn save_with_mode_at(
    source: &Path,
    model: &WorkbookModel,
    changes: &[CellChange],
    mode: SaveMode,
    now: SystemTime,
) -> Result<SaveOutcome, SaveError> {
    if changes.is_empty() && !matches!(mode, SaveMode::TimestampedEvenNoChanges) {
        return Ok(SaveOutcome {
            path: source.to_path_buf(),
            in_place: mode.is_in_place(),
            bytes: std::fs::metadata(source)
                .map(|meta| meta.len())
                .unwrap_or(0),
            no_changes: true,
        });
    }

    let target = match mode {
        SaveMode::InPlace => source.to_path_buf(),
        SaveMode::Timestamped | SaveMode::TimestampedEvenNoChanges => {
            let target = timestamped_target(source, now);
            std::fs::copy(source, &target)?;
            target
        }
    };

    save_workbook(&target, model, changes)?;

    Ok(SaveOutcome {
        bytes: std::fs::metadata(&target)
            .map(|meta| meta.len())
            .unwrap_or(0),
        path: target,
        in_place: mode.is_in_place(),
        no_changes: false,
    })
}
