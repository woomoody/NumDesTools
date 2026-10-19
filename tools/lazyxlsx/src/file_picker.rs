use std::ffi::OsStr;
use std::fs;
use std::path::{Path, PathBuf};
use thiserror::Error;

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct CandidateFile {
    pub relative_path: PathBuf,
    pub absolute_path: PathBuf,
}

#[derive(Debug, Error)]
pub enum PickerError {
    #[error("invalid picker root: {0}")]
    InvalidRoot(PathBuf),
    #[error("failed to canonicalize picker root {path}: {source}")]
    CanonicalizeRoot {
        path: PathBuf,
        source: std::io::Error,
    },
}

pub fn scan_xlsx_files(root: &Path) -> Result<Vec<CandidateFile>, PickerError> {
    if !root.is_dir() {
        return Err(PickerError::InvalidRoot(root.to_path_buf()));
    }

    let canonical_root =
        fs::canonicalize(root).map_err(|source| PickerError::CanonicalizeRoot {
            path: root.to_path_buf(),
            source,
        })?;

    let mut out = Vec::new();
    scan_dir_recursive(&canonical_root, &canonical_root, &mut out);
    // 相对路径不区分大小写排序（同级按原样兜底），并按绝对路径去重（软链接/重复扫描）
    out.sort_by(|left, right| {
        let left_key = left.relative_path.to_string_lossy().to_lowercase();
        let right_key = right.relative_path.to_string_lossy().to_lowercase();
        left_key
            .cmp(&right_key)
            .then_with(|| left.relative_path.cmp(&right.relative_path))
    });
    out.dedup_by(|left, right| left.absolute_path == right.absolute_path);
    Ok(out)
}

pub fn filter_candidates<'a>(items: &'a [CandidateFile], query: &str) -> Vec<&'a CandidateFile> {
    if query.trim().is_empty() {
        return items.iter().collect();
    }
    items
        .iter()
        .filter(|item| {
            let rel = item.relative_path.to_string_lossy();
            let name = item
                .relative_path
                .file_name()
                .and_then(OsStr::to_str)
                .unwrap_or_default();
            is_subsequence(query, name) || is_subsequence(query, &rel)
        })
        .collect()
}

pub fn is_subsequence(query: &str, text: &str) -> bool {
    let mut query_chars = query.chars();
    let mut current = match query_chars.next() {
        Some(ch) => ch,
        None => return true,
    };

    for text_ch in text.chars() {
        if text_ch.eq_ignore_ascii_case(&current) {
            current = match query_chars.next() {
                Some(next) => next,
                None => return true,
            };
        }
    }
    false
}

fn scan_dir_recursive(root: &Path, dir: &Path, out: &mut Vec<CandidateFile>) {
    let Ok(entries) = fs::read_dir(dir) else {
        return;
    };

    for entry in entries.flatten() {
        let Ok(file_type) = entry.file_type() else {
            continue;
        };

        let path = entry.path();
        if file_type.is_dir() {
            if file_type.is_symlink() {
                continue;
            }
            scan_dir_recursive(root, &path, out);
            continue;
        }

        if !file_type.is_file() || !is_xlsx_file(&path) {
            continue;
        }

        let Ok(absolute_path) = fs::canonicalize(&path) else {
            continue;
        };
        let Ok(relative_path) = absolute_path.strip_prefix(root) else {
            continue;
        };
        out.push(CandidateFile {
            relative_path: relative_path.to_path_buf(),
            absolute_path,
        });
    }
}

fn is_xlsx_file(path: &Path) -> bool {
    path.extension()
        .and_then(OsStr::to_str)
        .is_some_and(|ext| ext.eq_ignore_ascii_case("xlsx"))
}
