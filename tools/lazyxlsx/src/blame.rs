//! 「谁的锅」（blame）：用 git 历史反推某个单元格的**值变化链**。
//!
//! 移植自 NumDesTools 的 `CellGitHistoryTip`（Phase 1），规则与它保持一致：
//! - 第 2 行是字段名行，第 3 行起才是数据；
//! - 行用「**行键**」跨历史跟踪（第 2 行里第一个非空且不以 `#` 开头的列的取值），
//!   这样中间插入/删除行也能对上（不能按行号找）；
//! - 逐提交取出该表的 blob（复用 `git_version` 的按提交缓存），流式读目标 sheet、
//!   找到行键即停，只看目标列的值；值相对「更新的版本」变了就记一条。
//!
//! 两条路径（快的在前）：
//! 1. **lua 索引**（`crate::blame_lua`，移植 C# 的 `CellGitHistoryLuaIndex`）：查导出产物
//!    `Assets/LuaScripts/Tables/<表>.lua.txt` 的 git 历史（纯文本 + pickaxe），秒级覆盖全历史；
//! 2. **xlsx 逐版本**（本文件）：兜底，也是最近改动的权威来源（lua 是导表快照，滞后）。
//!    两条都走后会合并：lua 当基础链，xlsx 只扫最近 [`TAIL_DEPTH`] 个提交补未导表的尾部。
//!
//! 性能（xlsx 路径必须靠这三条，否则历史一深就卡死）：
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

/// 默认最多扫描多少个「改动过该表」的提交（走 xlsx 路径时的窗口；可用 `--depth` 覆盖）。
pub const DEFAULT_DEPTH: usize = 100;

/// lua 索引命中后，xlsx 侧只扫这么多个提交补「还没导表的」最近改动。
/// 实测 xlsx 逐版本约 0.4s/提交，所以这个值不能大；深度需求由 lua 侧的全历史覆盖。
pub const TAIL_DEPTH: usize = 20;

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
    /// 该提交所在分支（lua 索引才有；xlsx 兜底路径为空）
    pub branch: String,
    /// 该提交里的值（None = 该行/该格在这个版本里不存在）
    pub before: Option<String>,
    /// 更新一版的值（即这一提交把值改成了什么）
    pub after: Option<String>,
    /// 这条来自哪条路径：`worktree` / `xlsx` / `lua`
    pub source: String,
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
    /// 链的来源：`lua` / `xlsx` / `lua+xlsx`
    pub source: String,
    /// Unity 仓当前分支（lua 索引才有）
    pub branch: String,
    /// lua 索引没走通的原因（走通时为 None）
    pub lua_note: Option<String>,
    /// pickaxe 命中的「行级提交」数：本列没改动但这一行被改过时用来说明情况
    pub row_commits: usize,
    /// 整行视角：改动过这一行的提交 + 每次动到的字段（lua 不可用时为空）
    pub row_view: Vec<crate::blame_lua::RowCommit>,
    /// 只出了 lua 那一段、xlsx 尾部还在补扫（TUI 两段式用）
    pub partial: bool,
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
    blame_with_lua_index(path, sheet, row, col, key_col, depth, cache_dir, None)
}

/// 同 [`blame`]，但可传入**已经算好的 lua 查询结果**（TUI 两段式复用第一段，避免查两遍）。
#[allow(clippy::too_many_arguments)]
pub fn blame_with_lua_index(
    path: &Path,
    sheet: &str,
    row: usize,
    col: usize,
    key_col: Option<usize>,
    depth: usize,
    cache_dir: Option<&Path>,
    precomputed: Option<Result<crate::blame_lua::LuaIndex, String>>,
) -> Result<BlameReport, BlameError> {
    let prepared = prepare(path, sheet, row, col, key_col, cache_dir)?;

    // ---- 快路径：导出产物 lua 索引（全历史，秒级）----
    let lua_result = precomputed.unwrap_or_else(|| {
        crate::blame_lua::query_cached(
            &prepared.path,
            sheet,
            &prepared.row_key,
            &prepared.column_name,
            prepared.cache.as_deref(),
        )
    });
    let (lua_events, lua_note, row_commits, lua_newest, lua_rows, lua_current_branch) =
        match lua_result {
            Ok(index) => (
                index.events,
                None,
                index.row_commits,
                index.newest_commit_date,
                index.rows,
                index.current_branch,
            ),
            Err(reason) => (Vec::new(), Some(reason), 0, None, Vec::new(), String::new()),
        };
    // lua 走通时 xlsx 只扫最近一小段（补还没导表的改动）；没走通就按用户给的 depth 全扫
    let scan_depth = if lua_note.is_none() {
        depth.min(TAIL_DEPTH)
    } else {
        depth
    };

    // 历史提交（新 → 旧，只取改动过该表的）。
    // 多取一个：窗口里最早那个提交只当「更旧的参照」，否则 depth=1 时什么都判断不出来。
    // 再多取一个（不取 blob）只用来判断「还有没有更早的历史」，避免 truncated 误报。
    // lua 已经覆盖到 `lua_newest` 那天：xlsx 只补这之后的新提交（未导表的改动）
    let since = lua_newest.as_deref();
    let probe = git_log(
        &prepared.repo_root,
        &prepared.relative_path,
        scan_depth.saturating_add(2),
        since,
    )?;
    let truncated = probe.len() > scan_depth.saturating_add(1);
    let commits: Vec<CommitMeta> = probe
        .into_iter()
        .take(scan_depth.saturating_add(1))
        .collect();

    // 先为每个提交取一份「该行的值」快照（新 → 旧）
    let mut snapshots: Vec<(CommitMeta, Option<String>)> = Vec::with_capacity(commits.len());
    for commit in &commits {
        let version = git_version::resolve_with_cache(
            &prepared.path,
            &commit.sha,
            prepared.cache.as_deref(),
        )?;
        let value = value_at_key(
            &version.temp_path,
            sheet,
            prepared.key_col_index,
            &prepared.row_key,
            col - 1,
        )?;
        snapshots.push((commit.clone(), value));
    }
    let scanned = snapshots.len();
    // 注意：带 `--since` 时扫到的第一个提交**不一定是 HEAD**，所以 HEAD 的值要单独取，
    // 否则会把「HEAD 与工作区其实一致」误报成一条「未提交」。
    let head_value = {
        let head =
            git_version::resolve_with_cache(&prepared.path, "HEAD", prepared.cache.as_deref())?;
        value_at_key(
            &head.temp_path,
            sheet,
            prepared.key_col_index,
            &prepared.row_key,
            col - 1,
        )?
    };

    let mut changes: Vec<BlameEntry> = Vec::new();
    let mut worktree_dirty = false;
    if let Some(entry) = worktree_entry(&head_value, &prepared.current) {
        worktree_dirty = true;
        changes.push(entry);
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
                branch: String::new(),
                before: older.clone(),
                after: value.clone(),
                source: String::from("xlsx"),
            });
        }
    }

    Ok(build_report(
        &prepared,
        changes,
        lua_events,
        lua_rows,
        lua_current_branch,
        lua_note,
        row_commits,
        scanned,
        truncated,
        worktree_dirty,
        false,
    ))
}

/// 只跑 lua 那一段（TUI 两段式的第一段，秒级返回）：lua 不可用 → `Ok(None)`。
#[allow(clippy::type_complexity)]
pub fn blame_lua_stage(
    path: &Path,
    sheet: &str,
    row: usize,
    col: usize,
    key_col: Option<usize>,
    cache_dir: Option<&Path>,
) -> Result<Option<(BlameReport, crate::blame_lua::LuaIndex)>, BlameError> {
    let prepared = prepare(path, sheet, row, col, key_col, cache_dir)?;
    let Ok(index) = crate::blame_lua::query_cached(
        &prepared.path,
        sheet,
        &prepared.row_key,
        &prepared.column_name,
        prepared.cache.as_deref(),
    ) else {
        return Ok(None);
    };
    // 工作区标记要 HEAD 里这一格的值（一次 blob 解析，便宜）
    let head = git_version::resolve_with_cache(&prepared.path, "HEAD", prepared.cache.as_deref())?;
    let head_value = value_at_key(
        &head.temp_path,
        sheet,
        prepared.key_col_index,
        &prepared.row_key,
        col - 1,
    )?;
    let mut changes: Vec<BlameEntry> = Vec::new();
    let mut worktree_dirty = false;
    if let Some(entry) = worktree_entry(&head_value, &prepared.current) {
        worktree_dirty = true;
        changes.push(entry);
    }
    let row_commits = index.row_commits;
    let report = build_report(
        &prepared,
        changes,
        index.events.clone(),
        index.rows.clone(),
        index.current_branch.clone(),
        None,
        row_commits,
        0,
        false,
        worktree_dirty,
        true,
    );
    Ok(Some((report, index)))
}

/// 工作区与 HEAD 不一致时的那条「未提交」。
fn worktree_entry(head_value: &Option<String>, current: &Option<String>) -> Option<BlameEntry> {
    if head_value == current {
        return None;
    }
    Some(BlameEntry {
        sha: String::from("worktree"),
        short: String::from("worktree"),
        author: String::new(),
        date: String::from("（未提交）"),
        subject: String::from("工作区改动"),
        branch: String::new(),
        before: head_value.clone(),
        after: current.clone(),
        source: String::from("worktree"),
    })
}

/// 合并 lua 事件 + xlsx 尾部，按日期倒序（worktree 恒在最前），组装报告。
#[allow(clippy::too_many_arguments)]
fn build_report(
    prepared: &Prepared,
    mut changes: Vec<BlameEntry>,
    lua_events: Vec<crate::blame_lua::LuaEvent>,
    row_view: Vec<crate::blame_lua::RowCommit>,
    lua_current_branch: String,
    lua_note: Option<String>,
    row_commits: usize,
    scanned: usize,
    truncated: bool,
    worktree_dirty: bool,
    partial: bool,
) -> BlameReport {
    let xlsx_shas: std::collections::HashSet<String> =
        changes.iter().map(|entry| entry.sha.clone()).collect();
    changes.extend(
        lua_events
            .into_iter()
            .filter(|event| !xlsx_shas.contains(&event.sha))
            .map(|event| {
                let short = short_sha(&event.sha);
                BlameEntry {
                    sha: event.sha,
                    short,
                    author: event.author,
                    date: event.date,
                    subject: event.subject,
                    branch: event.branch,
                    before: event.before,
                    after: event.after,
                    source: String::from("lua"),
                }
            }),
    );
    let has_worktree = changes.first().is_some_and(|entry| entry.sha == "worktree");
    let (worktree, mut rest): (Vec<BlameEntry>, Vec<BlameEntry>) = if has_worktree {
        let mut iter = changes.into_iter();
        let first: Vec<BlameEntry> = iter.next().into_iter().collect();
        (first, iter.collect())
    } else {
        (Vec::new(), changes)
    };
    // 日期前 10 字符是 `YYYY-MM-DD`：lua（%ai）与 xlsx（--date=short）都能这样比
    rest.sort_by(|left, right| right.date.get(..10).cmp(&left.date.get(..10)));
    let mut changes = worktree;
    changes.extend(rest);

    let source = match (
        changes.iter().any(|entry| entry.source == "lua"),
        changes.iter().any(|entry| entry.source == "xlsx"),
    ) {
        (true, true) => String::from("lua+xlsx"),
        (true, false) => String::from("lua"),
        _ => String::from("xlsx"),
    };

    BlameReport {
        sheet: prepared.sheet.clone(),
        cell: prepared.cell.clone(),
        row: prepared.row,
        col: prepared.col,
        column_name: prepared.column_name.clone(),
        key_column: prepared.key_column.clone(),
        row_key: prepared.row_key.clone(),
        commits_scanned: scanned,
        truncated,
        worktree_dirty,
        source,
        branch: lua_current_branch,
        lua_note,
        row_commits,
        row_view,
        current: prepared.current.clone(),
        changes,
        partial,
    }
}

/// 公共准备阶段：校验行列 → 定位仓库 → 算出列名/行键列/行键/当前值。
fn prepare(
    path: &Path,
    sheet: &str,
    row: usize,
    col: usize,
    key_col: Option<usize>,
    cache_dir: Option<&Path>,
) -> Result<Prepared, BlameError> {
    if row < ROW_DATA_START {
        return Err(BlameError::HeaderRow(row));
    }
    let cache: Option<PathBuf> = cache_dir.map(Path::to_path_buf);

    // 仓库定位 + HEAD 版本缓存：复用 @版本 那套（同时给出 repo_root / 仓内相对路径）。
    let head = git_version::resolve_with_cache(path, "HEAD", cache.as_deref())?;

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

    Ok(Prepared {
        path: path.to_path_buf(),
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
        key_col_index,
        row_key,
        current: work_row.get(col - 1).cloned(),
        repo_root: head.repo_root.clone(),
        relative_path: head.relative_path.clone(),
        cache,
    })
}

/// 准备阶段的产物。
struct Prepared {
    path: PathBuf,
    sheet: String,
    cell: String,
    row: usize,
    col: usize,
    column_name: String,
    key_column: String,
    key_col_index: usize,
    row_key: String,
    current: Option<String>,
    repo_root: PathBuf,
    relative_path: String,
    cache: Option<PathBuf>,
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
    since: Option<&str>,
) -> Result<Vec<CommitMeta>, BlameError> {
    let mut args = vec![
        String::from("log"),
        String::from("--format=%H%x1f%an%x1f%ad%x1f%s"),
        String::from("--date=short"),
        String::from("-n"),
        depth.max(1).to_string(),
    ];
    if let Some(date) = since {
        args.push(format!("--since={date}"));
    }
    args.push(String::from("--"));
    args.push(relative_path.to_string());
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
    /// 第一段：只出 lua 索引（秒级），xlsx 尾部还在扫
    Partial(BlameReport),
    /// 最终结果（lua + xlsx 尾部）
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
            // 第一段：lua 索引（导出产物，全历史，秒级）→ 先让用户看到东西，
            // 结果顺带交给第二段复用，避免同一次查询跑两遍。
            let cache = cache_dir.as_deref();
            let mut lua_for_stage2 = None;
            match blame_lua_stage(&path, &sheet, row, col, key_col, cache) {
                Ok(Some((report, index))) => {
                    let _ = tx.send(BlameUpdate::Partial(report));
                    lua_for_stage2 = Some(Ok(index));
                }
                Ok(None) => {}
                Err(_) => {} // 准备阶段的问题留给最终结果统一报错
            }
            let result = blame_with_lua_index(
                &path,
                &sheet,
                row,
                col,
                key_col,
                depth,
                cache,
                lua_for_stage2,
            )
            .map_err(|err| err.to_string());
            let _ = tx.send(BlameUpdate::Done(result));
        });
        Self { rx, done: false }
    }

    /// 只跑 lua 索引的后台任务（光标行预热用；结果只进缓存，不产生中间更新）。
    pub fn spawn_lua_only(
        path: PathBuf,
        sheet: String,
        row: usize,
        col: usize,
        cache_dir: Option<PathBuf>,
    ) -> Self {
        let (tx, rx) = std::sync::mpsc::channel();
        std::thread::spawn(move || {
            let result = match blame_lua_stage(&path, &sheet, row, col, None, cache_dir.as_deref())
            {
                Ok(Some((report, _))) => Ok(report),
                Ok(None) => Err(String::from("这张表没有可用的导出 lua 索引")),
                Err(err) => Err(err.to_string()),
            };
            let _ = tx.send(BlameUpdate::Done(result));
        });
        Self { rx, done: false }
    }

    /// 非阻塞取更新（先 Partial 后 Done）。
    pub fn poll(&mut self) -> Option<BlameUpdate> {
        match self.rx.try_recv() {
            Ok(update) => {
                if matches!(update, BlameUpdate::Done(_)) {
                    self.done = true;
                }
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
