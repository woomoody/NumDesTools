//! 「谁的锅」快路径：用**导出产物** `Assets/LuaScripts/Tables/<表>.lua.txt` 的 git 历史反推列变更。
//!
//! 移植自 NumDesTools 的 `CellGitHistoryLuaIndex`，原理：
//! xlsx 是二进制，逐版本取一格要解包整份 xlsx（深行 4~8s/提交）；
//! lua.txt 是导表产出的**纯文本**，每行一条数据，`git log -G`（pickaxe）原生行级追踪极快，
//! 且一次覆盖**全部历史、所有分支**（不受 xlsx 提交窗口限制）。
//!
//! 映射关系（导出机制的逆过程）：
//! - 非 `$` 工作簿：主表 `{工作簿名}.lua.txt`；含 `$` 工作簿：`{Sheet名}.lua.txt`
//! - 拆表时主表只存 `[行键] = _sub_table_id`，数据在子表 `{表名}_{子表id}.lua.txt`；否则 `[行键] = {...}` 内联
//!
//! 已知限制（与 C# 版一致）：lua 是**导表快照**，滞后于未导表的 xlsx 改动，
//! 所以调用方只把它当基础链，最近改动仍以 xlsx 扫描为准。

use std::path::{Path, PathBuf};
use std::process::Command;

/// 缓存结构版本：改动 `LuaIndex` 字段语义时必须 +1，否则旧缓存会被当成新结构读出来
/// （`serde(default)` 会让新字段静默变默认值，比报错更难查）。
const CACHE_VERSION: u32 = 3;

/// 一条列变更事件（来自 lua.txt 的 git 历史）。
#[derive(Debug, Clone, PartialEq, Eq, serde::Serialize, serde::Deserialize)]
pub struct LuaEvent {
    pub sha: String,
    pub date: String,
    pub author: String,
    pub subject: String,
    /// 该提交所在分支（`branch -a --contains`，首个非 HEAD；取不到为空）
    #[serde(default)]
    pub branch: String,
    /// null = 该提交创建了这一行
    pub before: Option<String>,
    /// null = 该提交删除了这一行
    pub after: Option<String>,
}

/// 一行里某个字段的变化（整行视角用）。
#[derive(Debug, Clone, PartialEq, Eq, serde::Serialize, serde::Deserialize)]
pub struct RowFieldChange {
    pub field: String,
    pub before: Option<String>,
    pub after: Option<String>,
}

/// 改动过某一行的提交，附上这次动到的字段（整行视角用）。
#[derive(Debug, Clone, PartialEq, Eq, serde::Serialize, serde::Deserialize)]
pub struct RowCommit {
    pub sha: String,
    pub date: String,
    pub author: String,
    pub subject: String,
    /// 该提交所在分支（取不到为空）
    #[serde(default)]
    pub branch: String,
    pub fields: Vec<RowFieldChange>,
}

/// lua 索引查询结果。
#[derive(Debug, Clone, PartialEq, Eq, serde::Serialize, serde::Deserialize)]
pub struct LuaIndex {
    /// 实际用的 lua 文件（拆表时是子表）
    pub source: PathBuf,
    /// 改过这一行（pickaxe 命中）的提交数
    pub row_commits: usize,
    /// 本列真实变更（新 → 旧）
    pub events: Vec<LuaEvent>,
    /// 整行视角：改动过这一行的提交 + 每次动到的字段（新 → 旧；与 events 同一次解析产出）
    #[serde(default)]
    pub rows: Vec<RowCommit>,
    /// pickaxe 里最新的那条提交日期（`YYYY-MM-DD`）；xlsx 尾部只扫这之后的新提交
    pub newest_commit_date: Option<String>,
    /// Unity 仓当前分支（`rev-parse --abbrev-ref HEAD`）
    #[serde(default)]
    pub current_branch: String,
    pub elapsed_ms: u128,
    /// 是否来自本地缓存
    pub cached: bool,
}

/// 查询 `xlsx` 的 `sheet` 里 `row_key` 行的 `col_name` 列变更历史。
/// 找不到 Unity 工程 / 没导出 / pickaxe 无命中 → Err(原因)，由调用方回退 xlsx 路径。
pub fn query(xlsx: &Path, sheet: &str, row_key: &str, col_name: &str) -> Result<LuaIndex, String> {
    query_cached(xlsx, sheet, row_key, col_name, None)
}

/// 同 [`query`]，带磁盘缓存：pickaxe 实测 3.5s 起（Code 仓 pack 近 4 GiB），
/// 缓存键 = Unity 仓 HEAD + 目标文件 + 行键 + 列名 —— 同一格再查几乎瞬时。
pub fn query_cached(
    xlsx: &Path,
    sheet: &str,
    row_key: &str,
    col_name: &str,
    cache_dir: Option<&Path>,
) -> Result<LuaIndex, String> {
    let started = std::time::Instant::now();
    let owned = xlsx.canonicalize().unwrap_or_else(|_| xlsx.to_path_buf());
    let xlsx = owned.as_path();
    let stem = xlsx
        .file_stem()
        .and_then(|name| name.to_str())
        .ok_or_else(|| String::from("工作簿名无法解析"))?;
    let base = lua_base_name(stem, sheet)?;
    let root = resolve_unity_root(xlsx, &base)
        .ok_or_else(|| format!("没找到含 Assets/LuaScripts/Tables/{base}.lua.txt 的 Unity 工程"))?;
    let head = run_git(&root, &["rev-parse", "HEAD"])
        .unwrap_or_default()
        .trim()
        .to_string();

    let mut hasher = std::collections::hash_map::DefaultHasher::new();
    std::hash::Hash::hash(
        &(
            CACHE_VERSION,
            head.as_str(),
            base.as_str(),
            row_key,
            col_name,
        ),
        &mut hasher,
    );
    let digest = std::hash::Hasher::finish(&hasher);
    // 目录走 `git_version::cache_root` 这个唯一真源：显式目录 > LAZYXLSX_GIT_CACHE > %LOCALAPPDATA%
    let cache_path = crate::git_version::cache_root(cache_dir)
        .join("blame")
        .join(format!("{digest:016x}.json"));
    if let Ok(text) = std::fs::read_to_string(&cache_path) {
        if let Ok(mut index) = serde_json::from_str::<LuaIndex>(&text) {
            index.cached = true;
            index.elapsed_ms = started.elapsed().as_millis();
            return Ok(index);
        }
    }

    let index = query_uncached(&root, &base, row_key, col_name, started)?;
    if let Some(parent) = cache_path.parent() {
        let _ = std::fs::create_dir_all(parent);
    }
    let mut plain = index.clone();
    plain.cached = false;
    if let Ok(text) = serde_json::to_string(&plain) {
        let _ = std::fs::write(&cache_path, text);
    }
    Ok(index)
}

fn query_uncached(
    root: &Path,
    base: &str,
    row_key: &str,
    col_name: &str,
    started: std::time::Instant,
) -> Result<LuaIndex, String> {
    let current_branch = run_git(root, &["rev-parse", "--abbrev-ref", "HEAD"])
        .unwrap_or_default()
        .trim()
        .to_string();
    let main_lua = root
        .join("Assets")
        .join("LuaScripts")
        .join("Tables")
        .join(format!("{base}.lua.txt"));
    if !main_lua.is_file() {
        return Err(format!("主表 lua 不存在：{}", main_lua.display()));
    }
    let target = resolve_target_lua(&main_lua, base, row_key)?;
    let relative = relative_slash_path(root, &target);

    // 一次 `git log -p -G`：既做 pickaxe（只留改过该行的提交），又带上补丁，
    // 避免「每提交起一个 git 进程」——实测那样每提交要 1~2s。
    let pattern = row_pattern(row_key);
    let log_out = run_git(
        root,
        &[
            "log",
            "--all",
            "--format=%x01%H%x1f%ai%x1f%an%x1f%s",
            "-p",
            "-G",
            &pattern,
            "--",
            &relative,
        ],
    )?;
    let commits = parse_log_with_patches(&log_out);
    if commits.is_empty() {
        return Err(format!(
            "pickaxe 未找到改过这一行的提交（{}）",
            target.display()
        ));
    }

    // 分支信息：`branch -a --contains` 每个提交一次（与 C# 的 GetBranch 同口径：首个非 HEAD）。
    // 条目通常不多，但仍给上限，避免某行有几百条历史时把时间都花在查分支上。
    const BRANCH_LOOKUP_LIMIT: usize = 40;
    let branch_of = |sha: &str| -> String {
        run_git(
            root,
            &[
                "branch",
                "-a",
                "--contains",
                sha,
                "--format=%(refname:short)",
            ],
        )
        .unwrap_or_default()
        .lines()
        .map(str::trim)
        .find(|line| !line.is_empty() && !line.contains("HEAD"))
        .unwrap_or_default()
        .to_string()
    };

    let mut rows: Vec<RowCommit> = Vec::new();
    for commit in &commits {
        let mut old_fields: Vec<(String, String)> = Vec::new();
        let mut new_fields: Vec<(String, String)> = Vec::new();
        for line in &commit.patch {
            let bytes = line.as_bytes();
            if bytes.is_empty() || (bytes[0] != b'-' && bytes[0] != b'+') {
                continue;
            }
            // 跳过 `--- a/file` / `+++ b/file` 这类补丁头
            if line.starts_with("---") || line.starts_with("+++") {
                continue;
            }
            if !row_line_matches(line, row_key) {
                continue;
            }
            let fields = parse_fields(&line[1..]);
            if bytes[0] == b'-' {
                old_fields = fields;
            } else {
                new_fields = fields;
            }
        }
        // 只记真实变化的字段（含创建/删除）；其它无关行在这里被滤掉
        let old_map: std::collections::HashMap<&str, &str> = old_fields
            .iter()
            .map(|(name, value)| (name.as_str(), value.as_str()))
            .collect();
        let changed: Vec<RowFieldChange> = new_fields
            .iter()
            .map(|(name, value)| {
                let before = old_map.get(name.as_str()).map(|text| (*text).to_string());
                RowFieldChange {
                    field: name.clone(),
                    before: before.clone(),
                    after: Some(value.clone()),
                }
            })
            .chain(old_fields.iter().filter_map(|(name, value)| {
                if new_fields.iter().any(|(other, _)| other == name) {
                    None
                } else {
                    Some(RowFieldChange {
                        field: name.clone(),
                        before: Some(value.clone()),
                        after: None,
                    })
                }
            }))
            .filter(|change| change.before != change.after)
            .collect();
        if !changed.is_empty() {
            let branch = if rows.len() < BRANCH_LOOKUP_LIMIT {
                branch_of(&commit.sha)
            } else {
                String::new()
            };
            rows.push(RowCommit {
                sha: commit.sha.clone(),
                date: commit.date.clone(),
                author: commit.author.clone(),
                subject: commit.subject.clone(),
                branch,
                fields: changed,
            });
        }
    }

    // 列视角直接从整行视角派生：同一列在这条提交里真的变了才算
    let mut events = Vec::new();
    for row in &rows {
        for change in &row.fields {
            if change.field == col_name {
                events.push(LuaEvent {
                    sha: row.sha.clone(),
                    date: row.date.clone(),
                    author: row.author.clone(),
                    subject: row.subject.clone(),
                    branch: row.branch.clone(),
                    before: change.before.clone(),
                    after: change.after.clone(),
                });
            }
        }
    }
    // 只保留 creation / deletion 之外的普通变化顺序：git log 已是新 → 旧，字段顺序按仓库原样
    events.sort_by(|left, right| right.date.get(..10).cmp(&left.date.get(..10)));

    Ok(LuaIndex {
        source: target,
        row_commits: commits.len(),
        events,
        rows,
        newest_commit_date: commits
            .first()
            .and_then(|commit| commit.date.get(..10).map(str::to_string)),
        current_branch,
        elapsed_ms: started.elapsed().as_millis(),
        cached: false,
    })
}

/// 导出用的 lua 基名：工作簿名含 `$` 用 Sheet 名，否则用工作簿名。
pub fn lua_base_name(workbook_stem: &str, sheet: &str) -> Result<String, String> {
    if workbook_stem.contains('$') {
        let sheet = sheet.trim();
        if sheet.is_empty() {
            return Err(String::from(
                "含 $ 的工作簿缺少有效 Sheet 名，无法确定导出 lua 路径",
            ));
        }
        Ok(sheet.to_string())
    } else {
        Ok(workbook_stem.to_string())
    }
}

/// 从 xlsx 出发找 Unity 工程根（含 `Assets/LuaScripts/Tables/<base>.lua.txt`）。
/// 逐级向上找：本级目录自身、以及本级的兄弟目录（`C:\M1Work\Public\...` ↔ `C:\M1Work\Code`）。
fn resolve_unity_root(xlsx: &Path, base: &str) -> Option<PathBuf> {
    let mut dir = xlsx.parent()?.to_path_buf();
    loop {
        // 1) 本级目录自己就是 Unity 工程
        if is_unity_project(&dir) && lua_exists(&dir, base) {
            return Some(dir);
        }
        // 2) 兄弟目录里的 Unity 工程（表目录的兄弟项目，如 `M1Work\Public` ↔ `M1Work\Code`）
        if let Ok(entries) = std::fs::read_dir(&dir) {
            let mut hits: Vec<PathBuf> = entries
                .flatten()
                .map(|entry| entry.path())
                .filter(|path| path.is_dir() && is_unity_project(path) && lua_exists(path, base))
                .collect();
            hits.sort();
            if hits.len() == 1 {
                return Some(hits.remove(0));
            }
        }
        dir = dir.parent()?.to_path_buf();
    }
}

fn is_unity_project(dir: &Path) -> bool {
    dir.join("Assets").is_dir() && dir.join("ProjectSettings").is_dir()
}

fn lua_exists(root: &Path, base: &str) -> bool {
    root.join("Assets")
        .join("LuaScripts")
        .join("Tables")
        .join(format!("{base}.lua.txt"))
        .is_file()
}

/// 主表行 → 目标文件：拆表索引行（`[键] = 1101`）→ 子表；内联行（`= {`）→ 主表。
fn resolve_target_lua(main_lua: &Path, base: &str, row_key: &str) -> Result<PathBuf, String> {
    let content =
        std::fs::read_to_string(main_lua).map_err(|err| format!("读主表 lua 失败：{err}"))?;
    let dir = main_lua.parent().unwrap_or(Path::new("."));
    for line in content.lines() {
        if !row_line_matches(line, row_key) {
            continue;
        }
        if let Some(shard) = shard_index(line) {
            let path = dir.join(format!("{base}_{shard}.lua.txt"));
            return if path.is_file() {
                Ok(path)
            } else {
                Err(format!(
                    "主表行 {row_key} 指向的子表 lua 不存在：{}",
                    path.display()
                ))
            };
        }
        if line.contains("= {") {
            return Ok(main_lua.to_path_buf());
        }
        return Err(format!("主表行 {row_key} 不是内联数据或数字子表索引"));
    }
    Err(format!("主表中未找到行 {row_key}（可能还没导表）"))
}

/// 行尾形态 `= 1101,` 的拆表索引。
fn shard_index(line: &str) -> Option<String> {
    let trimmed = line.trim_end().trim_end_matches(',');
    let eq = trimmed.rfind('=')?;
    let tail = trimmed[eq + 1..].trim();
    if !tail.is_empty() && tail.chars().all(|c| c.is_ascii_digit()) {
        return Some(tail.to_string());
    }
    None
}

/// 行匹配：数字键 `[1101]` 或字符串键 `["xxx"]`。
fn row_line_matches(line: &str, row_key: &str) -> bool {
    line.contains(&format!("[{row_key}]")) || line.contains(&format!("[\"{row_key}\"]"))
}

/// pickaxe 用的正则（数字键 → `\[1101\]`）。
fn row_pattern(row_key: &str) -> String {
    let escaped = regex_escape(row_key);
    if row_key.chars().next().is_some_and(|c| c.is_ascii_digit()) {
        format!(r"\[{escaped}\]")
    } else {
        format!(r#"\["{escaped}"\]"#)
    }
}

/// 手写转义（只处理正则元字符，避免为了这一处引入依赖）。
fn regex_escape(text: &str) -> String {
    let mut out = String::with_capacity(text.len());
    for ch in text.chars() {
        if matches!(
            ch,
            '\\' | '.' | '+' | '*' | '?' | '(' | ')' | '|' | '[' | ']' | '{' | '}' | '^' | '$'
        ) {
            out.push('\\');
        }
        out.push(ch);
    }
    out
}

/// 读取一个 lua 值：字符串（带转义）/ 配平花括号的表 / 裸值。返回 (原文, 下一个下标)。
fn read_lua_value(chars: &[char], start: usize) -> (String, usize) {
    let mut i = start;
    let mut out = String::new();
    match chars.get(i) {
        Some('"') => {
            out.push('"');
            i += 1;
            while i < chars.len() {
                let ch = chars[i];
                if ch == '\\' && i + 1 < chars.len() {
                    out.push(ch);
                    out.push(chars[i + 1]);
                    i += 2;
                    continue;
                }
                out.push(ch);
                i += 1;
                if ch == '"' {
                    break;
                }
            }
        }
        Some('{') => {
            let mut depth = 0i32;
            while i < chars.len() {
                match chars[i] {
                    '{' => depth += 1,
                    '}' => {
                        depth -= 1;
                        if depth == 0 {
                            out.push('}');
                            break;
                        }
                    }
                    _ => {}
                }
                out.push(chars[i]);
                i += 1;
            }
        }
        _ => {
            while i < chars.len() && chars[i] != ',' && chars[i] != '}' {
                out.push(chars[i]);
                i += 1;
            }
        }
    }
    (out.trim().to_string(), i)
}

/// 解析一行 lua 表里的所有 `字段 = 值`（整行视角用）。
fn parse_fields(line: &str) -> Vec<(String, String)> {
    let chars: Vec<char> = line.chars().collect();
    let mut out = Vec::new();
    let mut i = 0;
    while i < chars.len() {
        if !(chars[i].is_ascii_alphabetic() || chars[i] == '_') {
            i += 1;
            continue;
        }
        let start = i;
        while i < chars.len() && (chars[i].is_ascii_alphanumeric() || chars[i] == '_') {
            i += 1;
        }
        let name: String = chars[start..i].iter().collect();
        let mut j = i;
        while j < chars.len() && chars[j] == ' ' {
            j += 1;
        }
        if j >= chars.len() || chars[j] != '=' {
            continue; // 不是赋值，继续往后扫
        }
        j += 1;
        while j < chars.len() && chars[j] == ' ' {
            j += 1;
        }
        let (value, next) = read_lua_value(&chars, j);
        if !value.is_empty() {
            out.push((name, value));
        }
        i = next.max(i + 1);
    }
    out
}

fn relative_slash_path(root: &Path, file: &Path) -> String {
    let root = root.canonicalize().unwrap_or_else(|_| root.to_path_buf());
    let file = file.canonicalize().unwrap_or_else(|_| file.to_path_buf());
    let relative = file.strip_prefix(&root).unwrap_or(&file);
    relative.to_string_lossy().replace('\\', "/")
}

/// 一次 `git log -p` 的输出：按提交切分，附上该提交对本文件的补丁行。
struct CommitPatch {
    sha: String,
    date: String,
    author: String,
    subject: String,
    patch: Vec<String>,
}

/// 解析 `git log --format=%x01%H%x1f… -p` 的输出。
/// 提交头以 `\x01` 开头（正文行不会带这个控制字符），其余行都算补丁内容。
fn parse_log_with_patches(text: &str) -> Vec<CommitPatch> {
    let mut out: Vec<CommitPatch> = Vec::new();
    for line in text.lines() {
        if let Some(rest) = line.strip_prefix('\u{1}') {
            let mut parts = rest.split('\u{1f}');
            let sha = parts.next().unwrap_or_default().trim().to_string();
            let date = parts.next().unwrap_or_default().trim().to_string();
            let author = parts.next().unwrap_or_default().trim().to_string();
            let subject = parts.next().unwrap_or_default().trim().to_string();
            if sha.len() >= 8 {
                out.push(CommitPatch {
                    sha,
                    date,
                    author,
                    subject,
                    patch: Vec::new(),
                });
            }
            continue;
        }
        if let Some(last) = out.last_mut() {
            last.patch.push(line.to_string());
        }
    }
    out
}

fn run_git(cwd: &Path, args: &[&str]) -> Result<String, String> {
    let output = Command::new("git")
        .arg("-C")
        .arg(cwd)
        .args(args)
        .output()
        .map_err(|err| format!("执行 git 失败：{err}"))?;
    if !output.status.success() {
        return Err(format!(
            "git {} 失败：{}",
            args.join(" "),
            String::from_utf8_lossy(&output.stderr).trim()
        ));
    }
    Ok(String::from_utf8_lossy(&output.stdout).to_string())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn lua_base_name_follows_export_rule() {
        assert_eq!(
            lua_base_name("MapDataProto", "map_proto").unwrap(),
            "MapDataProto"
        );
        assert_eq!(lua_base_name("配置$A", "Sheet7").unwrap(), "Sheet7");
        assert!(lua_base_name("配置$A", "  ").is_err());
    }

    #[test]
    fn row_matching_and_pattern() {
        assert!(row_line_matches("\t[76440112] = { id = 1 }", "76440112"));
        assert!(row_line_matches("\t[\"abc\"] = { id = 1 }", "abc"));
        assert!(!row_line_matches("\t[76440113] = { id = 1 }", "76440112"));
        assert_eq!(row_pattern("76440112"), r"\[76440112\]");
        assert_eq!(row_pattern("abc"), r#"\["abc"\]"#);
    }

    #[test]
    fn shard_index_only_for_bare_numbers() {
        assert_eq!(shard_index("\t[1101] = 1101,"), Some(String::from("1101")));
        assert_eq!(shard_index("\t[1101] = { id = 1 },"), None);
    }

    #[test]
    fn parse_fields_reads_every_assignment() {
        let line =
            r#"[76440112] = { id = 76440112, name = "地图", list = {{1,2},{3}}, flag = true }"#;
        let fields = parse_fields(line);
        let names: Vec<&str> = fields.iter().map(|(name, _)| name.as_str()).collect();
        assert_eq!(names, vec!["id", "name", "list", "flag"]);
        assert_eq!(fields[1].1, r#""地图""#);
        assert_eq!(fields[2].1, "{{1,2},{3}}");
    }

    #[test]
    fn parse_fields_handles_strings_braces_and_bare() {
        let line = r#"[1] = { id = 1, name = "a\"b", list = {{1,2},{3}}, last = 9 }"#;
        let fields = parse_fields(line);
        let get = |key: &str| {
            fields
                .iter()
                .find(|(name, _)| name == key)
                .map(|(_, value)| value.as_str())
        };
        assert_eq!(get("id"), Some("1"));
        assert_eq!(get("name"), Some(r#""a\"b""#));
        assert_eq!(get("list"), Some("{{1,2},{3}}"));
        assert_eq!(get("last"), Some("9"));
        assert_eq!(get("missing"), None);
    }
}
