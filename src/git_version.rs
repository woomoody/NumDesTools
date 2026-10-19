//! Git 版本查看（T4.3）：把某次提交里的 xlsx 取出来开成临时文件，再用正常的读取链路打开。
//!
//! 这是 lazyxlsx 相对 VisiData / excel-cli 的独家能力：不 checkout、不动工作区，
//! 直接看历史版本的表内容（含排序/筛选/表体检等全部只读能力）。

use std::io::Write;
use std::path::{Path, PathBuf};
use std::process::Command;

use thiserror::Error;

#[derive(Debug, Error)]
pub enum GitError {
    #[error("io 错误：{0}")]
    Io(#[from] std::io::Error),
    #[error("不是 git 仓库：{0}")]
    NotARepo(PathBuf),
    #[error("git 命令失败：git {args}\n{stderr}")]
    GitFailed { args: String, stderr: String },
    #[error("找不到版本「{0}」（试试 HEAD / HEAD~1 / 提交号）")]
    RevisionNotFound(String),
    #[error("版本「{spec}」里没有这个文件：{path}")]
    PathNotInRevision { spec: String, path: String },
    #[error("这个文件不在仓库工作区内：{0}")]
    OutsideRepo(PathBuf),
}

/// 解析好的 git 版本文件。
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct GitVersion {
    /// 用户给的版本串（HEAD / HEAD~2 / 提交号）
    pub spec: String,
    /// 解析出的完整提交号
    pub commit: String,
    pub repo_root: PathBuf,
    /// 相对仓库根、以 `/` 分隔的路径（git 要求的形式）
    pub relative_path: String,
    /// 取出来的临时文件（名称里带短提交号，便于在标题栏辨认）
    pub temp_path: PathBuf,
}

impl GitVersion {
    pub fn short_commit(&self) -> &str {
        self.commit.get(..7).unwrap_or(&self.commit)
    }

    /// 状态栏提示。
    pub fn describe(&self) -> String {
        format!(
            "git 版本 {}（{}）· 保存只会写到临时副本，不影响原文件",
            self.short_commit(),
            self.spec
        )
    }
}

/// 命令行参数形如 `@HEAD` / `@HEAD~2` / `@abc1234` → 返回去掉 `@` 的版本串。
pub fn parse_spec(arg: &str) -> Option<&str> {
    arg.strip_prefix('@').filter(|spec| !spec.is_empty())
}

/// 把 `path` 在 `spec` 版本里的内容取到临时文件并返回。
pub fn resolve(path: &Path, spec: &str) -> Result<GitVersion, GitError> {
    resolve_with_cache(path, spec, None)
}

/// 同 `resolve`，但可显式指定缓存目录（测试用；None = 走默认位置/环境变量）。
pub fn resolve_with_cache(
    path: &Path,
    spec: &str,
    cache_dir: Option<&Path>,
) -> Result<GitVersion, GitError> {
    let directory = path
        .parent()
        .filter(|parent| !parent.as_os_str().is_empty())
        .map(Path::to_path_buf)
        .unwrap_or_else(|| PathBuf::from("."));
    let directory = if directory.is_dir() {
        directory
    } else {
        std::env::current_dir()?
    };

    let root_text = run_git(&["rev-parse", "--show-toplevel"], &directory)
        .map_err(|_| GitError::NotARepo(directory.clone()))?;
    let repo_root = PathBuf::from(root_text.trim());
    let repo_root = simplify_path(repo_root.canonicalize().unwrap_or(repo_root));

    let file_path = simplify_path(path.canonicalize().unwrap_or_else(|_| path.to_path_buf()));
    let relative = file_path
        .strip_prefix(&repo_root)
        .map_err(|_| GitError::OutsideRepo(file_path.clone()))?;
    let relative_path = relative
        .components()
        .map(|component| component.as_os_str().to_string_lossy().to_string())
        .collect::<Vec<_>>()
        .join("/");

    let commit = run_git(
        &["rev-parse", "--verify", &format!("{spec}^{{commit}}")],
        &repo_root,
    )
    .map_err(|_| GitError::RevisionNotFound(spec.to_string()))?
    .trim()
    .to_string();

    let bytes = run_git_bytes(&["show", &format!("{commit}:{relative_path}")], &repo_root)
        .map_err(|_| GitError::PathNotInRevision {
            spec: spec.to_string(),
            path: relative_path.clone(),
        })?;

    let temp_path = write_temp_copy(&file_path, &commit, &bytes, cache_dir)?;

    Ok(GitVersion {
        spec: spec.to_string(),
        commit,
        repo_root,
        relative_path,
        temp_path,
    })
}

/// 临时副本路径：`%LOCALAPPDATA%\lazyxlsx\git\<原名>@<短提交号>.xlsx`
/// （可用 `LAZYXLSX_GIT_CACHE` 覆盖，测试与多用户场景用得到）。
/// 缓存根目录的**唯一真源**：显式目录 > `LAZYXLSX_GIT_CACHE` > `%LOCALAPPDATA%\lazyxlsx\git`。
/// （测试只给显式目录或环境变量，绝不写用户真实目录。）
pub fn cache_root(cache_dir: Option<&Path>) -> PathBuf {
    match cache_dir {
        Some(dir) => dir.to_path_buf(),
        None => match std::env::var_os("LAZYXLSX_GIT_CACHE") {
            Some(dir) => PathBuf::from(dir),
            None => std::env::var_os("LOCALAPPDATA")
                .map(PathBuf::from)
                .unwrap_or_else(std::env::temp_dir)
                .join("lazyxlsx")
                .join("git"),
        },
    }
}

fn write_temp_copy(
    source: &Path,
    commit: &str,
    bytes: &[u8],
    cache_dir: Option<&Path>,
) -> Result<PathBuf, GitError> {
    let base = cache_root(cache_dir);
    std::fs::create_dir_all(&base)?;

    let stem = source
        .file_stem()
        .and_then(|stem| stem.to_str())
        .unwrap_or("workbook");
    let extension = source
        .extension()
        .and_then(|ext| ext.to_str())
        .unwrap_or("xlsx");
    let short = commit.get(..7).unwrap_or(commit);
    let target = base.join(format!("{stem}@{short}.{extension}"));

    let mut file = std::fs::File::create(&target)?;
    file.write_all(bytes)?;
    Ok(target)
}

/// 去掉 Windows 规范化产生的 `\\?\` 前缀（避免路径显示/比较里出现 UNC 前缀）。
fn simplify_path(path: PathBuf) -> PathBuf {
    let text = path.to_string_lossy().to_string();
    if let Some(rest) = text.strip_prefix(r"\\?\UNC\") {
        return PathBuf::from(format!(r"\\{rest}"));
    }
    if let Some(rest) = text.strip_prefix(r"\\?\") {
        return PathBuf::from(rest);
    }
    path
}

fn run_git(args: &[&str], cwd: &Path) -> Result<String, GitError> {
    let output = Command::new("git")
        .args(args)
        .current_dir(cwd)
        .output()
        .map_err(|_| GitError::NotARepo(cwd.to_path_buf()))?;
    if !output.status.success() {
        return Err(GitError::GitFailed {
            args: args.join(" "),
            stderr: String::from_utf8_lossy(&output.stderr).trim().to_string(),
        });
    }
    Ok(String::from_utf8_lossy(&output.stdout).to_string())
}

fn run_git_bytes(args: &[&str], cwd: &Path) -> Result<Vec<u8>, GitError> {
    let output = Command::new("git")
        .args(args)
        .current_dir(cwd)
        .output()
        .map_err(|_| GitError::NotARepo(cwd.to_path_buf()))?;
    if !output.status.success() {
        return Err(GitError::GitFailed {
            args: args.join(" "),
            stderr: String::from_utf8_lossy(&output.stderr).trim().to_string(),
        });
    }
    Ok(output.stdout)
}
