//! 界面状态（纯数据，方便测）。

use crate::backend::Song;
use ratatui::widgets::ListState;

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
    pub song_state: ListState,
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
        let mut song_state = ListState::default();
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

    pub fn selected_song(&self) -> Option<Song> {
        self.songs.get(self.song_index()).cloned()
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

#[cfg(test)]
mod tests {
    use super::*;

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
