//! 播放状态持久化：退出不丢——上次听的歌、播放位置、播放列表、音量、播放模式、所选来源。
//!
//! 存到 `%LOCALAPPDATA%\lazymusic\state.json`（和登录凭据同目录，不进仓库）。
//! 写入用 "临时文件 + rename"，避免中途崩了留个半截文件。

use crate::backend::Song;
use std::path::{Path, PathBuf};

/// 需要跨次启动记住的东西
#[derive(Debug, Clone, Default, PartialEq, serde::Serialize, serde::Deserialize)]
pub struct State {
    #[serde(default)]
    pub quality: String,
    #[serde(default)]
    pub volume: i64,
    /// 播放模式名（LoopAll / LoopAllReverse / Shuffle / RepeatOne）
    #[serde(default)]
    pub mode: String,
    /// 上次播放的歌 + 停在第几秒
    #[serde(default)]
    pub song: Option<Song>,
    /// 正在播放的来源（与来源栏选中项分离，猜你喜欢后台续批要用）
    #[serde(default)]
    pub playback_source_id: String,
    #[serde(default)]
    pub pos: f64,
    /// 播放列表（队列）与播放到第几首
    #[serde(default)]
    pub queue: Vec<Song>,
    #[serde(default)]
    pub queue_pos: usize,
    /// 从根到当前节点的 id 路径（用来复位来源面板）
    #[serde(default)]
    pub node_ids: Vec<String>,
}

/// 运行态目录：%LOCALAPPDATA%\lazymusic
pub fn runtime_dir() -> PathBuf {
    let base = std::env::var("LOCALAPPDATA")
        .ok()
        .filter(|s| !s.trim().is_empty())
        .map(PathBuf::from)
        .unwrap_or_else(std::env::temp_dir);
    base.join("lazymusic")
}

pub fn state_path() -> PathBuf {
    runtime_dir().join("state.json")
}

/// 读状态；文件不存在/内容坏了都退化成默认值（绝不能因此起不来）
pub fn load_from(path: &Path) -> State {
    match std::fs::read_to_string(path) {
        Ok(text) => serde_json::from_str(&text).unwrap_or_default(),
        Err(_) => State::default(),
    }
}

/// 写状态（临时文件 + rename）
pub fn save_to(path: &Path, st: &State) -> Result<(), String> {
    if let Some(dir) = path.parent() {
        std::fs::create_dir_all(dir).map_err(|e| format!("建目录失败: {e}"))?;
    }
    let text = serde_json::to_string_pretty(st).map_err(|e| format!("序列化失败: {e}"))?;
    let tmp = path.with_extension("json.tmp");
    std::fs::write(&tmp, text).map_err(|e| format!("写临时文件失败: {e}"))?;
    std::fs::rename(&tmp, path).map_err(|e| format!("替换状态文件失败: {e}"))
}

pub fn load() -> State {
    load_from(&state_path())
}

pub fn save(st: &State) -> Result<(), String> {
    save_to(&state_path(), st)
}

#[cfg(test)]
mod tests {
    use super::*;

    fn tmp(name: &str) -> PathBuf {
        std::env::temp_dir().join(format!("lazymusic-state-test-{name}.json"))
    }

    fn sample() -> State {
        State {
            quality: "FLAC".into(),
            volume: 85,
            mode: "Shuffle".into(),
            song: Some(Song {
                mid: "001abc".into(),
                name: "测试曲".into(),
                singer: "某人".into(),
                duration: 231,
                ..Song::default()
            }),
            playback_source_id: "songs:guess".into(),
            pos: 42.5,
            queue: vec![Song {
                mid: "001abc".into(),
                ..Song::default()
            }],
            queue_pos: 0,
            node_ids: vec!["root".into(), "folder:mylists".into(), "pl:1".into()],
        }
    }

    #[test]
    fn round_trip_keeps_everything() {
        let p = tmp("roundtrip");
        let _ = std::fs::remove_file(&p);
        let st = sample();
        save_to(&p, &st).expect("保存应成功");
        let back = load_from(&p);
        assert_eq!(back, st, "存取必须无损");
        let _ = std::fs::remove_file(&p);
    }

    #[test]
    fn legacy_state_defaults_missing_playback_source() {
        let old = r#"{"node_ids":["songs:guess"],"queue":[]}"#;
        let st: State = serde_json::from_str(old).expect("旧版状态文件仍应可读取");
        assert!(st.playback_source_id.is_empty());
    }

    #[test]
    fn missing_file_is_default_not_error() {
        let p = tmp("missing");
        let _ = std::fs::remove_file(&p);
        assert_eq!(load_from(&p), State::default());
    }

    #[test]
    fn corrupt_file_degrades_to_default() {
        let p = tmp("corrupt");
        std::fs::write(&p, "{ 这不是 JSON").unwrap();
        assert_eq!(load_from(&p), State::default(), "坏文件不能让程序起不来");
        let _ = std::fs::remove_file(&p);
    }
}
