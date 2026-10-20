//! 界面状态（纯数据，方便测）。

use crate::backend::Song;
use ratatui::widgets::{ListState, TableState};

#[derive(PartialEq, Clone, Copy, Debug)]
pub enum Focus {
    Sources,
    Songs,
}

pub struct Source {
    pub id: String,
    pub name: String,
}

pub struct App {
    pub sources: Vec<Source>,
    pub src_state: ListState,
    pub songs: Vec<Song>,
    pub song_state: TableState,
    pub focus: Focus,
    pub status: String,
    pub now: Option<Song>,
    pub quality: String,
    pub pos: f64,
    pub dur: f64,
    pub paused: bool,
    pub lyric: String,
    pub input: Option<String>,
    pub logged_in: bool,
    pub quit: bool,
    pub help: bool,
    /// 全屏歌词视图（l 切换）
    pub lyric_full: bool,
    /// 登录二维码内容（Some 时终端内弹窗显示）
    pub qr_data: Option<String>,
    /// 歌词视图的手动滚动偏移（相对"当前行"）
    pub lyric_offset: i32,
    /// 播放模式
    pub mode: PlayMode,
    /// 音量（0~130，跟 mpv 同步）
    pub volume: i64,
    /// 已经加载过歌曲的来源 id（用于"左栏一换、右栏自动刷新"）
    pub loaded_source_id: String,
}

impl Default for App {
    fn default() -> Self {
        Self::new()
    }
}

impl App {
    pub fn new() -> App {
        let sources = vec![
            Source {
                id: "guess".into(),
                name: "猜你喜欢".into(),
            },
            Source {
                id: "favs".into(),
                name: "我喜欢的红心".into(),
            },
            Source {
                id: "daily".into(),
                name: "每日30首".into(),
            },
        ];
        let mut src_state = ListState::default();
        src_state.select(Some(0));
        let mut song_state = TableState::default();
        song_state.select(Some(0));
        App {
            sources,
            src_state,
            songs: Vec::new(),
            song_state,
            focus: Focus::Songs,
            status: "启动中…".into(),
            now: None,
            quality: String::new(),
            pos: 0.0,
            dur: 0.0,
            paused: false,
            lyric: String::new(),
            input: None,
            logged_in: false,
            quit: false,
            help: false,
            lyric_full: false,
            qr_data: None,
            lyric_offset: 0,
            mode: PlayMode::LoopAll,
            volume: 100,
            loaded_source_id: String::new(),
        }
    }

    pub fn src_index(&self) -> usize {
        self.src_state.selected().unwrap_or(0)
    }

    pub fn song_index(&self) -> usize {
        self.song_state.selected().unwrap_or(0)
    }

    pub fn cur_source_name(&self) -> String {
        self.sources
            .get(self.src_index())
            .map(|s| s.name.clone())
            .unwrap_or_default()
    }

    pub fn cur_source_id(&self) -> String {
        self.sources
            .get(self.src_index())
            .map(|s| s.id.clone())
            .unwrap_or_default()
    }

    /// 当前来源是否还没加载（左栏移动后要自动拉右侧列表）
    pub fn needs_reload(&self) -> bool {
        self.cur_source_id() != self.loaded_source_id
    }

    /// 用后端 /lists 的结果替换来源列表（尽量保持当前选中项）
    pub fn set_sources(&mut self, list: Vec<(String, String)>) {
        if list.is_empty() {
            return;
        }
        let cur_id = self.cur_source_id();
        self.sources = list
            .into_iter()
            .map(|(id, name)| Source { id, name })
            .collect();
        let idx = self
            .sources
            .iter()
            .position(|s| s.id == cur_id)
            .unwrap_or(0);
        self.src_state.select(Some(idx));
    }

    pub fn set_songs(&mut self, songs: Vec<Song>) {
        let keep = self.song_index();
        self.songs = songs;
        let n = self.songs.len();
        self.song_state
            .select(Some(if n == 0 { 0 } else { keep.min(n - 1) }));
    }

    /// ↑/k：在当前面板上移
    pub fn move_up(&mut self) {
        match self.focus {
            Focus::Sources => {
                let i = self.src_index();
                if self.sources.is_empty() {
                    return;
                }
                let n = self.sources.len();
                self.src_state.select(Some((i + n - 1) % n));
            }
            Focus::Songs => {
                let i = self.song_index();
                if self.songs.is_empty() {
                    return;
                }
                let n = self.songs.len();
                self.song_state.select(Some((i + n - 1) % n));
            }
        }
    }

    /// ↓/j：在当前面板下移
    pub fn move_down(&mut self) {
        match self.focus {
            Focus::Sources => {
                let i = self.src_index();
                if self.sources.is_empty() {
                    return;
                }
                let n = self.sources.len();
                self.src_state.select(Some((i + 1) % n));
            }
            Focus::Songs => {
                let i = self.song_index();
                if self.songs.is_empty() {
                    return;
                }
                let n = self.songs.len();
                self.song_state.select(Some((i + 1) % n));
            }
        }
    }

    pub fn toggle_focus(&mut self) {
        self.focus = match self.focus {
            Focus::Sources => Focus::Songs,
            Focus::Songs => Focus::Sources,
        };
    }

    /// 进度比例 0.0~1.0
    pub fn progress(&self) -> f64 {
        if self.dur > 0.0 && self.pos > 0.0 {
            (self.pos / self.dur).clamp(0.0, 1.0)
        } else {
            0.0
        }
    }

    /// 解析歌词为 (秒, 文本) 列表
    pub fn lyric_lines(&self) -> Vec<(f64, String)> {
        let mut out = Vec::new();
        for line in self.lyric.lines() {
            let Some((ts, text)) = line.split_once(']') else {
                continue;
            };
            let ts = ts.trim_start_matches('[');
            let mut parts = ts.split(':');
            let (m, s) = (parts.next(), parts.next());
            let (Some(m), Some(s)) = (m, s) else { continue };
            let secs = m.parse::<f64>().unwrap_or(0.0) * 60.0 + s.parse::<f64>().unwrap_or(0.0);
            let t = text.trim();
            if !t.is_empty() {
                out.push((secs, t.to_string()));
            }
        }
        out
    }

    /// 当前歌词行（简单按时间轴挑最后一条已过的）
    pub fn current_lyric(&self) -> Option<String> {
        if self.lyric.is_empty() {
            return None;
        }
        let mut current = None;
        for line in self.lyric.lines() {
            let Some((ts, text)) = line.split_once(']') else {
                continue;
            };
            let ts = ts.trim_start_matches('[');
            let mut parts = ts.split(':');
            let (m, s) = (parts.next(), parts.next());
            let (Some(m), Some(s)) = (m, s) else { continue };
            let secs = m.parse::<f64>().unwrap_or(0.0) * 60.0 + s.parse::<f64>().unwrap_or(0.0);
            if secs <= self.pos && !text.trim().is_empty() {
                current = Some(text.trim().to_string());
            }
        }
        current
    }
}

/// 播放模式（沿用 QQ 音乐的口径）
#[derive(PartialEq, Clone, Copy, Debug)]
pub enum PlayMode {
    /// 连播：正向列表循环
    LoopAll,
    /// 反序连播：反向列表循环
    LoopAllReverse,
    /// 随机播放
    Shuffle,
    /// 单曲循环
    RepeatOne,
}

impl PlayMode {
    pub fn next(self) -> PlayMode {
        match self {
            PlayMode::LoopAll => PlayMode::LoopAllReverse,
            PlayMode::LoopAllReverse => PlayMode::Shuffle,
            PlayMode::Shuffle => PlayMode::RepeatOne,
            PlayMode::RepeatOne => PlayMode::LoopAll,
        }
    }

    pub fn label(self) -> &'static str {
        match self {
            PlayMode::LoopAll => "连播",
            PlayMode::LoopAllReverse => "反序连播",
            PlayMode::Shuffle => "随机",
            PlayMode::RepeatOne => "单曲循环",
        }
    }
}

/// 下一首的下标（纯函数；随机源由调用方注入，方便测试）
pub fn next_index(mode: PlayMode, cur: usize, len: usize, rng: usize) -> usize {
    if len == 0 {
        return 0;
    }
    match mode {
        PlayMode::LoopAll => (cur + 1) % len,
        PlayMode::LoopAllReverse => (cur + len - 1) % len,
        PlayMode::Shuffle => {
            if len <= 1 {
                0
            } else {
                let mut n = rng % len;
                if n == cur {
                    n = (n + 1) % len;
                }
                n
            }
        }
        PlayMode::RepeatOne => cur.min(len - 1),
    }
}

/// 上一首的下标
pub fn prev_index(mode: PlayMode, cur: usize, len: usize, rng: usize) -> usize {
    if len == 0 {
        return 0;
    }
    match mode {
        PlayMode::LoopAll => (cur + len - 1) % len,
        PlayMode::LoopAllReverse => (cur + 1) % len,
        PlayMode::Shuffle => {
            if len <= 1 {
                0
            } else {
                let mut n = rng % len;
                if n == cur {
                    n = (n + len - 1) % len;
                }
                n
            }
        }
        PlayMode::RepeatOne => cur.min(len - 1),
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn play_modes_advance_correctly() {
        let len = 4;
        assert_eq!(next_index(PlayMode::LoopAll, 0, len, 0), 1);
        assert_eq!(
            next_index(PlayMode::LoopAll, 3, len, 0),
            0,
            "连播应回到开头"
        );
        assert_eq!(
            next_index(PlayMode::LoopAllReverse, 0, len, 0),
            3,
            "反序应往前"
        );
        assert_eq!(prev_index(PlayMode::LoopAll, 0, len, 0), 3);
        assert_eq!(
            next_index(PlayMode::RepeatOne, 2, len, 0),
            2,
            "单曲循环原地"
        );
        for rng in 0..32 {
            let n = next_index(PlayMode::Shuffle, 1, len, rng);
            assert_ne!(n, 1, "随机不应原地重复");
            assert!(n < len);
        }
    }

    #[test]
    fn mode_cycles_through_all() {
        let mut m = PlayMode::LoopAll;
        let mut seen = vec![m];
        for _ in 0..3 {
            m = m.next();
            seen.push(m);
        }
        assert_eq!(seen.len(), 4);
        assert_eq!(m.next(), PlayMode::LoopAll, "应回到起点");
    }

    #[test]
    fn needs_reload_tracks_selected_source() {
        let mut app = App::new();
        assert!(app.needs_reload(), "一开始就该加载");
        app.loaded_source_id = app.cur_source_id();
        assert!(!app.needs_reload());
        app.focus = Focus::Sources; // 默认焦点在歌曲栏，切来源得先把焦点放左栏
        app.move_down();
        assert!(app.needs_reload(), "换来源后必须重新加载");
    }

    #[test]
    fn move_wraps_around() {
        let mut app = App::new();
        app.focus = Focus::Sources;
        app.move_up();
        assert_eq!(app.src_index(), app.sources.len() - 1);
        app.move_down();
        assert_eq!(app.src_index(), 0);
    }

    #[test]
    fn progress_is_clamped() {
        let mut app = App::new();
        app.pos = 50.0;
        app.dur = 100.0;
        assert!((app.progress() - 0.5).abs() < 1e-6);
        app.pos = 500.0;
        assert!((app.progress() - 1.0).abs() < 1e-6);
    }

    #[test]
    fn lyric_line_picked_by_time() {
        let mut app = App::new();
        app.lyric = "[00:01.00]第一句\n[00:10.00]第二句\n".into();
        app.pos = 5.0;
        assert_eq!(app.current_lyric(), Some("第一句".to_string()));
        app.pos = 20.0;
        assert_eq!(app.current_lyric(), Some("第二句".to_string()));
    }

    #[test]
    fn set_songs_keeps_index_in_range() {
        let mut app = App::new();
        app.set_songs(vec![Song::default(); 3]);
        app.song_state.select(Some(2));
        app.set_songs(vec![Song::default()]);
        assert_eq!(app.song_index(), 0);
    }
}
