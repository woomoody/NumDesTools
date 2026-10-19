use serde::{Deserialize, Serialize};
use std::collections::BTreeMap;
use std::env;
use std::fs;
use std::io;
use std::path::{Path, PathBuf};
use thiserror::Error;

pub const DEFAULT_FROZEN_ROWS: usize = 4;
pub const DEFAULT_FROZEN_COLS: usize = 2;

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct WorkbookSettings {
    pub spotlight_enabled: bool,
    pub frozen_rows: usize,
    #[serde(default = "default_frozen_cols")]
    pub frozen_cols: usize,
    pub freeze_enabled: bool,
    /// 手动列宽：key = "sheet:col"（0 基），value = 显示宽度
    #[serde(default)]
    pub col_widths: std::collections::BTreeMap<String, u16>,
}

impl Default for WorkbookSettings {
    fn default() -> Self {
        Self {
            spotlight_enabled: true,
            frozen_rows: DEFAULT_FROZEN_ROWS,
            frozen_cols: DEFAULT_FROZEN_COLS,
            freeze_enabled: true,
            col_widths: std::collections::BTreeMap::new(),
        }
    }
}

/// 手动列宽 key：`sheet:col`。
pub fn column_width_key(sheet: usize, col: usize) -> String {
    format!("{sheet}:{col}")
}

/// 解析手动列宽 key。
pub fn parse_column_width_key(key: &str) -> Option<(usize, usize)> {
    let (sheet, col) = key.split_once(':')?;
    Some((sheet.parse().ok()?, col.parse().ok()?))
}

fn default_frozen_cols() -> usize {
    DEFAULT_FROZEN_COLS
}

#[derive(Debug, Error)]
pub enum SettingsError {
    #[error("settings io error: {0}")]
    Io(#[from] io::Error),
    #[error("settings serialization error: {0}")]
    Json(#[from] serde_json::Error),
}

#[derive(Debug, Clone)]
pub struct SettingsStore {
    path: Option<PathBuf>,
    entries: BTreeMap<String, WorkbookSettings>,
}

impl SettingsStore {
    pub fn disabled() -> Self {
        Self {
            path: None,
            entries: BTreeMap::new(),
        }
    }

    pub fn from_path(path: PathBuf) -> Self {
        let entries = fs::read_to_string(&path)
            .ok()
            .and_then(|content| serde_json::from_str(&content).ok())
            .unwrap_or_default();
        Self {
            path: Some(path),
            entries,
        }
    }

    pub fn default_path() -> Option<PathBuf> {
        env::var_os("LOCALAPPDATA")
            .map(PathBuf::from)
            .map(|root| root.join("lazyxlsx").join("settings.json"))
    }

    pub fn load(&self, workbook_path: &Path) -> WorkbookSettings {
        self.entries
            .get(&canonical_key(workbook_path))
            .cloned()
            .unwrap_or_default()
    }

    pub fn save(
        &mut self,
        workbook_path: &Path,
        settings: WorkbookSettings,
    ) -> Result<(), SettingsError> {
        let Some(path) = &self.path else {
            return Ok(());
        };
        self.entries.insert(canonical_key(workbook_path), settings);
        let content = serde_json::to_vec_pretty(&self.entries)?;
        let parent = path.parent().ok_or_else(|| {
            io::Error::new(io::ErrorKind::InvalidInput, "settings path has no parent")
        })?;
        fs::create_dir_all(parent)?;
        let temporary = path.with_extension("json.tmp");
        fs::write(&temporary, content)?;
        fs::rename(temporary, path).or_else(|error| {
            if error.kind() == io::ErrorKind::AlreadyExists {
                fs::remove_file(path)?;
                fs::rename(path.with_extension("json.tmp"), path)
            } else {
                Err(error)
            }
        })?;
        Ok(())
    }
}

fn canonical_key(path: &Path) -> String {
    fs::canonicalize(path)
        .or_else(|_| {
            if path.is_absolute() {
                Ok(path.to_path_buf())
            } else {
                env::current_dir().map(|cwd| cwd.join(path))
            }
        })
        .unwrap_or_else(|_| path.to_path_buf())
        .to_string_lossy()
        .into_owned()
}

#[cfg(test)]
mod tests {
    use super::*;
    use tempfile::TempDir;

    #[test]
    fn path_keyed_settings_are_isolated_and_persisted() {
        let temp = TempDir::new().expect("tempdir");
        let workbook_a = temp.path().join("a.xlsx");
        let workbook_b = temp.path().join("b.xlsx");
        fs::write(&workbook_a, b"").expect("workbook a");
        fs::write(&workbook_b, b"").expect("workbook b");
        let config_path = temp.path().join("lazyxlsx").join("settings.json");
        let mut store = SettingsStore::from_path(config_path.clone());
        let changed = WorkbookSettings {
            spotlight_enabled: false,
            frozen_rows: 0,
            frozen_cols: 0,
            freeze_enabled: false,
            col_widths: std::collections::BTreeMap::new(),
        };

        store
            .save(&workbook_a, changed.clone())
            .expect("save settings");
        assert_eq!(store.load(&workbook_a), changed);
        assert_eq!(store.load(&workbook_b), WorkbookSettings::default());

        let reloaded = SettingsStore::from_path(config_path);
        assert_eq!(reloaded.load(&workbook_a), changed);
    }

    #[test]
    fn malformed_settings_use_defaults() {
        let temp = TempDir::new().expect("tempdir");
        let path = temp.path().join("settings.json");
        fs::write(&path, b"not json").expect("malformed config");
        assert_eq!(
            SettingsStore::from_path(path).load(temp.path().join("book.xlsx").as_path()),
            WorkbookSettings::default()
        );
    }

    #[test]
    fn legacy_settings_missing_frozen_cols_default_to_two() {
        let content = r#"{
            "spotlight_enabled": false,
            "frozen_rows": 7,
            "freeze_enabled": true
        }"#;
        let settings: WorkbookSettings = serde_json::from_str(content).expect("legacy settings");

        assert_eq!(settings.frozen_rows, 7);
        assert_eq!(settings.frozen_cols, 2);
    }
}
