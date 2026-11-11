//! Keep terminal paste data out of the shortcut dispatcher.
//! Crossterm 0.28's native Windows reader reports bracket markers as Key events,
//! not Event::Paste, so decode those markers here without changing mouse/VT modes.
use crate::app::App;
use crossterm::event::{Event, KeyCode, KeyEvent, KeyEventKind, KeyModifiers};
use std::time::{Duration, Instant};

const START: &str = "\x1b[200~";
const END: &str = "\x1b[201~";
const ESC_WAIT: Duration = Duration::from_millis(50);
const MAX_PASTE_BYTES: usize = 16 * 1024;
const MAX_INPUT_BYTES: usize = 4096;

#[derive(Default)]
pub struct PasteGuard {
    prefix: String,
    prefix_keys: Vec<KeyEvent>,
    prefix_at: Option<Instant>,
    body: Option<String>,
    end_prefix: String,
}

impl PasteGuard {
    pub fn flush_expired(&mut self, now: Instant) -> Vec<Event> {
        if self
            .prefix_at
            .is_some_and(|at| now.saturating_duration_since(at) >= ESC_WAIT)
        {
            self.flush_prefix()
        } else {
            Vec::new()
        }
    }

    fn flush_prefix(&mut self) -> Vec<Event> {
        self.prefix.clear();
        self.prefix_at = None;
        self.prefix_keys.drain(..).map(Event::Key).collect()
    }

    pub fn push(&mut self, event: Event, now: Instant) -> Vec<Event> {
        // Only expire a standalone Esc when the event queue is empty. A slow
        // application frame must not split an already queued paste opener.
        let mut out = Vec::new();
        let key = match event {
            Event::Key(key) if key.kind == KeyEventKind::Press => key,
            Event::Key(_) => return out,
            Event::Paste(mut text) => {
                truncate_utf8(&mut text, MAX_PASTE_BYTES);
                out.push(Event::Paste(text));
                return out;
            }
            other => {
                out.push(other);
                return out;
            }
        };
        let text = key_text(key);
        if let Some(body) = self.body.as_mut() {
            // Never replay pasted key events as commands, including Enter/Ctrl+C.
            for ch in text.unwrap_or_default().chars() {
                self.end_prefix.push(ch);
                while !END.starts_with(&self.end_prefix) {
                    let first = self.end_prefix.chars().next().unwrap();
                    self.end_prefix.drain(..first.len_utf8());
                    if body.len() + first.len_utf8() <= MAX_PASTE_BYTES {
                        body.push(first);
                    }
                }
                if self.end_prefix == END {
                    self.end_prefix.clear();
                    out.push(Event::Paste(self.body.take().unwrap()));
                    break;
                }
            }
            return out;
        }
        if !self.prefix.is_empty() {
            let candidate = format!("{}{}", self.prefix, text.as_deref().unwrap_or_default());
            if text.is_some() && START.starts_with(&candidate) {
                self.prefix = candidate;
                self.prefix_keys.push(key);
                if self.prefix == START {
                    self.prefix.clear();
                    self.prefix_keys.clear();
                    self.prefix_at = None;
                    self.body = Some(String::new());
                }
                return out;
            }
            out.extend(self.flush_prefix());
        }
        if matches!(text.as_deref(), Some("\x1b" | "\x1b[")) {
            self.prefix = text.unwrap();
            self.prefix_keys.push(key);
            self.prefix_at = Some(now);
        } else {
            out.push(Event::Key(key));
        }
        out
    }
}

fn key_text(key: KeyEvent) -> Option<String> {
    match key.code {
        KeyCode::Esc => Some("\x1b".into()),
        KeyCode::Char('[') if key.modifiers.contains(KeyModifiers::ALT) => Some("\x1b[".into()),
        KeyCode::Char(ch) => Some(ch.to_string()),
        KeyCode::Enter => Some("\n".into()),
        KeyCode::Tab => Some("\t".into()),
        _ => None,
    }
}

fn truncate_utf8(text: &mut String, max: usize) {
    let mut end = max.min(text.len());
    while !text.is_char_boundary(end) {
        end -= 1;
    }
    text.truncate(end);
}

pub fn handle_paste(app: &mut App, text: &str) {
    let Some(buffer) = app.input.as_mut() else {
        return;
    };
    for ch in text.chars() {
        let ch = if matches!(ch, '\r' | '\n' | '\t') {
            ' '
        } else {
            ch
        };
        if ch.is_control() {
            continue;
        }
        if buffer.len() + ch.len_utf8() > MAX_INPUT_BYTES {
            break;
        }
        buffer.push(ch);
    }
    if app.input_filter {
        app.filter = if buffer.trim().is_empty() {
            None
        } else {
            Some(buffer.clone())
        };
        app.reapply_filter();
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn key(ch: char) -> Event {
        Event::Key(KeyEvent::new(
            match ch {
                '\x1b' => KeyCode::Esc,
                '\n' | '\r' => KeyCode::Enter,
                '\t' => KeyCode::Tab,
                c => KeyCode::Char(c),
            },
            KeyModifiers::NONE,
        ))
    }

    fn feed(guard: &mut PasteGuard, text: &str, now: Instant) -> Vec<Event> {
        text.chars()
            .flat_map(|ch| guard.push(key(ch), now))
            .collect()
    }

    #[test]
    fn windows_bracketed_paste_never_dispatches_payload_shortcuts() {
        let mut guard = PasteGuard::default();
        let text = "q\nsLfnpa123 /中文🎵";
        let events = feed(&mut guard, &format!("{START}{text}{END}"), Instant::now());
        assert_eq!(events, vec![Event::Paste(text.into())]);
        let mut app = App::new();
        let old_volume = app.volume;
        handle_paste(&mut app, text);
        assert!(!app.quit);
        assert!(app.input.is_none());
        assert_eq!(app.volume, old_volume);
        assert!(app.now.is_none());
    }

    #[test]
    fn release_events_and_split_markers_do_not_leak_commands() {
        let mut guard = PasteGuard::default();
        let now = Instant::now();
        let mut events = Vec::new();
        for ch in format!("{START}q\n{END}").chars() {
            let Event::Key(press) = key(ch) else {
                unreachable!()
            };
            events.extend(guard.push(Event::Key(press), now));
            events.extend(guard.push(
                Event::Key(KeyEvent {
                    kind: KeyEventKind::Release,
                    ..press
                }),
                now,
            ));
        }
        assert_eq!(events, vec![Event::Paste("q\n".into())]);
    }

    #[test]
    fn alt_encoded_open_marker_is_supported() {
        let now = Instant::now();
        let mut guard = PasteGuard::default();
        assert!(guard
            .push(
                Event::Key(KeyEvent::new(KeyCode::Char('['), KeyModifiers::ALT)),
                now
            )
            .is_empty());
        assert_eq!(
            feed(&mut guard, &format!("200~q{END}"), now),
            vec![Event::Paste("q".into())]
        );
    }

    #[test]
    fn standalone_escape_and_normal_typing_are_not_lost() {
        let now = Instant::now();
        let mut guard = PasteGuard::default();
        assert!(guard.push(key('\x1b'), now).is_empty());
        assert_eq!(guard.flush_expired(now + ESC_WAIT), vec![key('\x1b')]);
        assert_eq!(guard.push(key('q'), now), vec![key('q')]);
        assert!(guard.push(key('\x1b'), now).is_empty());
        assert_eq!(guard.push(key('h'), now), vec![key('\x1b'), key('h')]);
    }

    #[test]
    fn queued_marker_is_not_expired_after_a_slow_frame() {
        let mut guard = PasteGuard::default();
        let now = Instant::now();
        assert!(guard.push(key('\x1b'), now).is_empty());
        // The application may spend a slow frame fetching lyrics. Bytes already
        // queued by the terminal must take precedence over the standalone-Esc timer.
        assert_eq!(
            feed(
                &mut guard,
                &format!("[200~q{END}"),
                now + Duration::from_secs(2)
            ),
            vec![Event::Paste("q".into())]
        );
    }

    #[test]
    fn native_paste_is_atomic_and_search_does_not_submit_multiline_text() {
        let mut guard = PasteGuard::default();
        let event = Event::Paste("周杰伦\r\nq\ts\x03".into());
        assert_eq!(guard.push(event.clone(), Instant::now()), vec![event]);
        let mut app = App::new();
        app.input = Some(String::new());
        handle_paste(&mut app, "周杰伦\r\nq\ts\x03");
        assert_eq!(app.input.as_deref(), Some("周杰伦  q s"));
        assert!(!app.quit);
    }

    #[test]
    fn huge_unicode_paste_is_bounded_and_trailing_real_key_still_works() {
        let mut guard = PasteGuard::default();
        let now = Instant::now();
        let events = feed(
            &mut guard,
            &format!("{START}{}{END}j", "歌".repeat(20000)),
            now,
        );
        assert_eq!(events.len(), 2);
        let Event::Paste(text) = &events[0] else {
            panic!("expected one atomic paste")
        };
        assert!(text.len() <= MAX_PASTE_BYTES);
        assert_eq!(events[1], key('j'));
        let mut app = App::new();
        app.input = Some(String::new());
        handle_paste(&mut app, text);
        assert!(app.input.unwrap().len() <= MAX_INPUT_BYTES);
    }

    #[test]
    fn local_filter_accepts_paste_without_affecting_playback() {
        let mut app = App::new();
        app.set_songs(vec![
            crate::backend::Song {
                name: "中文歌".into(),
                ..Default::default()
            },
            crate::backend::Song {
                name: "other".into(),
                ..Default::default()
            },
        ]);
        app.input = Some(String::new());
        app.input_filter = true;
        handle_paste(&mut app, "中文");
        assert_eq!(app.vis_len(), 1);
        assert_eq!(app.input.as_deref(), Some("中文"));
        assert!(app.now.is_none());
    }
}
