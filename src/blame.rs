//! 「谁的锅」（blame）：用 git 历史反推某个单元格的**值变化链**。
//!
//! 移植自 NumDesTools 的 `CellGitHistoryTip`（Phase 1），规则与它保持一致：
//! - 第 2 行是字段名行，第 3 行起才是数据；
//! - 行用「**行键**」跨历史跟踪（第 2 行里第一个非空且不以 `#` 开头的列的取值），
//!   这样中间插入/删除行也能对上（不能按行号找）；
//! - 逐提交取出该表的 blob（复用 `git_version` 的按提交缓存），流式读目标 sheet、
//!   找到行键即停，只看目标列的值；值相对「更新的版本」变了就记一条。
//!
//! 性能（大表必须靠这三条，否则历史一深就卡死）：
//! 1. 只解析目标 sheet 且**命中行键立即停止**（`stream_sheet_rows` 的回调返回 false）；
//! 2. 每个提交的 blob 由 `git_version` 缓存到 `%LOCALAPPDATA%\lazyxlsx\git\`；
//! 3. `depth` 限制扫描的提交数（默认 [`DEFAULT_DEPTH`]），并在结果里标注 `truncated`；
//!    实际会多取一个更旧的提交只作参照，这样 `depth = 1` 也能判断最新那次改动。

use std::path::{Path, PathBuf};
use std::process::Command;

use crate::git_version;
use crate::io::stream::{stream_sheet_rows, StreamOptions};
use crate::io::XlsxError;
use crate::model::CellAddress;

/// 默认最多扫描多少个「改动过该表」的提交（可用 `--depth` 覆盖）。
pub const DEFAULT_DEPTH: usize = 100;

/// 字段名所在行（1 基）：第 2 行。
pub const ROW_FIELD_NAMES: usize = 2;
/// 数据起始行（1 基）。
pub const ROW_DATA_START: usize = 3;

#[derive(Debug, thiserror::Error)]
pub enum BlameError {
    #[error("{0}")]
    Git(#[from] git_version::GitError),
    #[error("io 错误：{0}")]
    Io(#[from] std::io::Error),
    #[error("读取工作表失败：{0}")]
    Read(#[from] XlsxError),
    #[error("第 {0} 行是字段名/表头行，「谁的锅」从第 {ROW_DATA_START} 行起才有意义")]
    HeaderRow(usize),
    #[error("第 {col} 列（{label}）在第 {ROW_FIELD_NAMES} 行没有字段名，或字段名以 # 开头")]
    NoColumnName { col: usize, label: String },
    #[error("第 {ROW_FIELD_NAMES} 行里找不到行键列（第一个非空且不以 # 开头的字段）")]
    NoKeyColumn,
    #[error("第 {row} 行的行键（{key_column} 列）是空的，无法跨历史跟踪这一行")]
    EmptyRowKey { row: usize, key_column: String },
    #[error("git 命令失败：git {args}\n{stderr}")]
    GitFailed { args: String, stderr: String },
}

/// 一条历史变更（新 → 旧排列）。
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct BlameEntry {
    /// 提交号；工作区未提交改动为 `worktree`
    pub sha: String,
    pub short: String,
    pub author: String,
    pub date: String,
    pub subject: String,
    /// 该提交里的值（None = 该行/该格在这个版本里不存在）
    pub before: Option<String>,
    /// 更新一版的值（即这一提交把值改成了什么）
    pub after: Option<String>,
}

/// 追溯结果。
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct BlameReport {
    pub sheet: String,
    /// A1 形式，如 `C5`
    pub cell: String,
    pub row: usize,
    pub col: usize,
    pub column_name: String,
    /// 行键列的字段名
    pub key_column: String,
    /// 行键取值
    pub row_key: String,
    /// 实际扫过的提交数
    pub commits_scanned: usize,
    /// 是否因为 depth 截断（还有更早的历史没看）
    pub truncated: bool,
    /// 工作区文件与 HEAD 不一致（最新的那条改动还没提交）
    pub worktree_dirty: bool,
    /// 工作区当前值
    pub current: Option<String>,
    pub changes: Vec<BlameEntry>,
}

/// 追溯 `path` 的 `sheet` 表里第 `row` 行、第 `col` 列（都是 1 基）的值变化链。
///
/// `key_col`：显式指定行键列（1 基）；None = 按规则自动找（第 2 行第一个非 `#` 字段）。
/// `depth`：最多扫描多少个改动过该表的提交。
/// `cache_dir`：git blob 缓存目录；None = 默认位置 / `LAZYXLSX_GIT_CACHE`。
pub fn blame(
    path: &Path,
    sheet: &str,
    row: usize,
    col: usize,
    key_col: Option<usize>,
    depth: usize,
    cache_dir: Option<&Path>,
) -> Result<BlameReport, BlameError> {
    if row < ROW_DATA_START {
        return Err(BlameError::HeaderRow(row));
    }
    let cache: Option<PathBuf> = cache_dir.map(Path::to_path_buf);

    // 仓库定位 + HEAD 版本缓存：复用 @版本 那套（同时给出 repo_root / 仓内相对路径）。
    let head = git_version::resolve_with_cache(path, "HEAD", cache.as_deref())?;
    let repo_root = head.repo_root.clone();
    let relative_path = head.relative_path.clone();

    // 第 2 行字段名：目标列名 + 行键列
    let fields = read_row(path, sheet, ROW_FIELD_NAMES)?;
    let column_name = fields.get(col - 1).cloned().unwrap_or_default();
    if column_name.trim().is_empty() || column_name.trim_start().starts_with('#') {
        return Err(BlameError::NoColumnName {
            col,
            label: crate::app::column_label(col - 1),
        });
    }
    let key_col_index = match key_col {
        Some(value) => value.saturating_sub(1),
        None => fields
            .iter()
            .position(|name| {
                let name = name.trim();
                !name.is_empty() && !name.starts_with('#')
            })
            .ok_or(BlameError::NoKeyColumn)?,
    };
    let key_column = fields.get(key_col_index).cloned().unwrap_or_default();

    // 工作区（用户眼前这一版）的行键与当前值
    let work_row = read_row(path, sheet, row)?;
    let row_key = work_row.get(key_col_index).cloned().unwrap_or_default();
    if row_key.trim().is_empty() {
        return Err(BlameError::EmptyRowKey { row, key_column });
    }
    let current = work_row.get(col - 1).cloned();

    // 历史提交（新 → 旧，只取改动过该表的）。
    // 多取一个：窗口里最早那个提交只当「更旧的参照」，否则 depth=1 时什么都判断不出来。
    // 再多取一个（不取 blob）只用来判断「还有没有更早的历史」，避免 truncated 误报。
    let probe = git_log(&repo_root, &relative_path, depth.saturating_add(2))?;
    let truncated = probe.len() > depth.saturating_add(1);
    let commits: Vec<CommitMeta> = probe.into_iter().take(depth.saturating_add(1)).collect();

    // 先为每个提交取一份「该行的值」快照（新 → 旧）
    let mut snapshots: Vec<(CommitMeta, Option<String>)> = Vec::with_capacity(commits.len());
    for commit in &commits {
        let version = git_version::resolve_with_cache(path, &commit.sha, cache.as_deref())?;
        let value = value_at_key(&version.temp_path, sheet, key_col_index, &row_key, col - 1)?;
        snapshots.push((commit.clone(), value));
    }
    let scanned = snapshots.len();
    let head_value = snapshots.first().and_then(|(_, value)| value.clone());

    let mut changes: Vec<BlameEntry> = Vec::new();
    // 工作区与 HEAD 不一致 → 最新那条变更属于「未提交」
    let worktree_dirty = head_value != current;
    if worktree_dirty {
        changes.push(BlameEntry {
            sha: String::from("worktree"),
            short: String::from("worktree"),
            author: String::new(),
            date: String::from("（未提交）"),
            subject: String::from("工作区改动"),
            before: head_value.clone(),
            after: current.clone(),
        });
    }
    // 归因规则：值从 `older` 变成 `value` —— 这次变更属于**引入 value 的那个提交**，
    // 不是保留 older 的更旧提交（否则会张冠李戴，把锅甩给上一版）。
    for index in 0..snapshots.len() {
        let (commit, value) = &snapshots[index];
        let Some((_, older)) = snapshots.get(index + 1) else {
            // 窗口里最早的提交没有更旧的参照，无法判断它改了什么
            break;
        };
        if value != older {
            changes.push(BlameEntry {
                sha: commit.sha.clone(),
                short: short_sha(&commit.sha),
                author: commit.author.clone(),
                date: commit.date.clone(),
                subject: commit.subject.clone(),
                before: older.clone(),
                after: value.clone(),
            });
        }
    }

    Ok(BlameReport {
        sheet: sheet.to_string(),
        cell: CellAddress {
            row: row - 1,
            col: col - 1,
        }
        .to_a1(),
        row,
        col,
        column_name,
        key_column,
        row_key,
        commits_scanned: scanned,
        truncated,
        worktree_dirty,
        current,
        changes,
    })
}

/// 读某一行（1 基）的全部单元格；命中即停止流式读取。
fn read_row(path: &Path, sheet: &str, row: usize) -> Result<Vec<String>, BlameError> {
    let options = StreamOptions {
        max_rows: Some(row),
        ..Default::default()
    };
    let mut out: Vec<String> = Vec::new();
    stream_sheet_rows(path, sheet, &options, |index, cells| {
        if index + 1 == row {
            out = cells;
            return false; // 拿到就停
        }
        true
    })?;
    Ok(out)
}

/// 在该版本的 sheet 里按「行键」找到那一行，返回目标列的值。
fn value_at_key(
    path: &Path,
    sheet: &str,
    key_col: usize,
    row_key: &str,
    col: usize,
) -> Result<Option<String>, BlameError> {
    let mut found: Option<Option<String>> = None;
    let options = StreamOptions::default();
    stream_sheet_rows(path, sheet, &options, |_index, cells| {
        let key = cells.get(key_col).map(String::as_str).unwrap_or("");
        if key == row_key {
            found = Some(cells.get(col).cloned());
            return false; // 命中行键即停
        }
        true
    })?;
    Ok(found.flatten())
}

#[derive(Clone)]
struct CommitMeta {
    sha: String,
    author: String,
    date: String,
    subject: String,
}

/// `git log`（只列改动过该文件的提交，新 → 旧）。
fn git_log(
    repo_root: &Path,
    relative_path: &str,
    depth: usize,
) -> Result<Vec<CommitMeta>, BlameError> {
    let args = vec![
        String::from("log"),
        String::from("--format=%H%x1f%an%x1f%ad%x1f%s"),
        String::from("--date=short"),
        String::from("-n"),
        depth.max(1).to_string(),
        String::from("--"),
        relative_path.to_string(),
    ];
    let output = Command::new("git")
        .arg("-C")
        .arg(repo_root)
        .args(&args)
        .output()
        .map_err(BlameError::Io)?;
    if !output.status.success() {
        return Err(BlameError::GitFailed {
            args: args.join(" "),
            stderr: String::from_utf8_lossy(&output.stderr).trim().to_string(),
        });
    }
    let text = String::from_utf8_lossy(&output.stdout);
    let mut out = Vec::new();
    for line in text.lines().filter(|line| !line.trim().is_empty()) {
        let mut parts = line.split('\u{1f}');
        let sha = parts.next().unwrap_or_default().to_string();
        let author = parts.next().unwrap_or_default().to_string();
        let date = parts.next().unwrap_or_default().to_string();
        let subject = parts.next().unwrap_or_default().to_string();
        if !sha.is_empty() {
            out.push(CommitMeta {
                sha,
                author,
                date,
                subject,
            });
        }
    }
    Ok(out)
}

fn short_sha(sha: &str) -> String {
    sha.get(..8).unwrap_or(sha).to_string()
}

/// 后台追溯线程送回的更新。
#[derive(Debug, Clone)]
pub enum BlameUpdate {
    Done(Result<BlameReport, String>),
}

/// 后台追溯任务：git 历史 + 逐版本流式读可能要几秒，放到 UI 线程外，
/// 由 TUI 主循环每帧 `poll()`（与 `loader::SheetLoader` 同一套模式）。
pub struct BlameJob {
    rx: std::sync::mpsc::Receiver<BlameUpdate>,
    done: bool,
}

impl BlameJob {
    pub fn spawn(
        path: PathBuf,
        sheet: String,
        row: usize,
        col: usize,
        key_col: Option<usize>,
        depth: usize,
        cache_dir: Option<PathBuf>,
    ) -> Self {
        let (tx, rx) = std::sync::mpsc::channel();
        std::thread::spawn(move || {
            let result = blame(
                &path,
                &sheet,
                row,
                col,
                key_col,
                depth,
                cache_dir.as_deref(),
            )
            .map_err(|err| err.to_string());
            let _ = tx.send(BlameUpdate::Done(result));
        });
        Self { rx, done: false }
    }

    /// 非阻塞取结果（只有一个更新）。
    pub fn poll(&mut self) -> Option<BlameUpdate> {
        match self.rx.try_recv() {
            Ok(update) => {
                self.done = true;
                Some(update)
            }
            Err(_) => None,
        }
    }

    pub fn is_done(&self) -> bool {
        self.done
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn short_sha_clamps_and_passes_through() {
        assert_eq!(short_sha("0123456789abcdef"), "01234567");
        assert_eq!(short_sha("abc"), "abc");
    }

    #[test]
    fn header_rows_are_rejected() {
        let err = blame(Path::new("nope.xlsx"), "S", 2, 1, None, 1, None);
        assert!(
            matches!(err, Err(BlameError::HeaderRow(2))),
            "第 2 行是字段名行，应直接拒绝：{err:?}"
        );
    }
}
