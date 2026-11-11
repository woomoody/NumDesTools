//! Session restoration: playback history and freshly fetched recommendations have separate lifetimes.
use crate::{
    app::{App, PlayMode},
    backend::{self, Song},
    state::State,
};

pub fn restore_playback(app: &mut App, saved: &State) -> Option<(String, f64)> {
    app.mode = PlayMode::from_key(&saved.mode);
    if !saved.queue.is_empty() {
        app.queue = saved.queue.clone();
        app.queue_pos = saved.queue_pos.min(app.queue.len() - 1);
        app.sync_queue_cursor();
    }
    let mut resume = None;
    if let Some(song) = saved.song.clone() {
        app.now = Some(song.clone());
        app.pos = saved.pos.max(0.0);
        app.dur = song.duration as f64;
        app.paused = true;
        app.lyric.clear();
        if saved.pos > 1.0 {
            app.status = format!(
                "上次听到「{}」{} · 按空格继续",
                song.name,
                backend::fmt_time(saved.pos)
            );
            resume = Some((song.mid, saved.pos));
        }
    }
    if !saved.playback_source_id.is_empty() {
        app.playback_source_id = saved.playback_source_id.clone();
    } else if !saved.node_ids.is_empty() {
        app.playback_source_id = app.cur_source_id();
    }
    // Saved playback history is resumable, but is not a recommendation for this new session.
    app.guess_cache.clear();
    resume
}

pub fn guess_seen(app: &App) -> String {
    let mut mids = Vec::new();
    for song in app
        .guess_cache
        .iter()
        .chain(&app.queue)
        .chain(app.now.iter())
    {
        if !song.mid.is_empty() && !mids.contains(&song.mid) {
            mids.push(song.mid.clone());
        }
    }
    mids.join(",")
}

/// Fetching a visible source must never change the restored playback queue or start playback.
pub fn load_initial_songs(
    app: &mut App,
    fetch: impl FnOnce(&str, &str) -> Result<Vec<Song>, String>,
) -> Result<Vec<Song>, String> {
    let id = app.cur_source_id();
    let name = app.cur_source_name();
    let songs = fetch(&id, &guess_seen(app))?;
    if id == "songs:guess" {
        if songs.is_empty() {
            return Err("后端没有返回新歌".into());
        }
        app.guess_cache = songs.clone();
    }
    app.loaded_source_id = id;
    app.loaded_source_name = name;
    app.set_songs(songs.clone());
    Ok(songs)
}

#[cfg(test)]
mod tests {
    use super::*;

    fn song(mid: &str) -> Song {
        Song {
            mid: mid.into(),
            name: mid.into(),
            duration: 180,
            ..Default::default()
        }
    }
    fn saved_guess() -> State {
        let queue: Vec<_> = (0..55).map(|i| song(&format!("old-{i}"))).collect();
        State {
            song: Some(queue[51].clone()),
            queue,
            queue_pos: 51,
            playback_source_id: "songs:guess".into(),
            pos: 50.2,
            node_ids: vec!["songs:guess".into()],
            ..Default::default()
        }
    }
    fn select(app: &mut App, id: &str) {
        let level = app.level_mut().unwrap();
        let row = level
            .rows
            .iter()
            .position(|row| row.is_some_and(|i| level.items[i].id == id))
            .unwrap();
        level.state.select(Some(row));
    }
    fn fresh() -> Vec<Song> {
        (0..5).map(|i| song(&format!("new-{i}"))).collect()
    }

    #[test]
    fn restored_queue_is_not_a_fresh_recommendation_cache() {
        let saved = saved_guess();
        let mut app = App::new();
        let resume = restore_playback(&mut app, &saved);
        assert!(
            app.guess_cache.is_empty(),
            "old playback queue must not become this session's recommendation cache"
        );
        assert_eq!(app.queue, saved.queue);
        assert_eq!(app.queue_pos, 51);
        assert_eq!(app.now, saved.song);
        assert_eq!(resume, Some(("old-51".into(), 50.2)));
        assert!(app.paused);
    }

    #[test]
    fn startup_guess_then_daily_then_guess_reuses_only_the_new_batch() {
        let saved = saved_guess();
        let mut app = App::new();
        restore_playback(&mut app, &saved);
        select(&mut app, "songs:guess");
        load_initial_songs(&mut app, |id, seen| {
            assert_eq!(id, "songs:guess");
            assert!(seen.split(',').any(|mid| mid == "old-51"));
            Ok(fresh())
        })
        .unwrap();
        assert_eq!(app.guess_cache, fresh());
        assert_eq!(app.songs, fresh());
        assert_eq!(app.queue, saved.queue);
        assert_eq!(app.now, saved.song);
        assert_eq!(app.pos, saved.pos);
        assert!(app.paused);
        // Start a daily song, then return to Guess: only the display should change.
        select(&mut app, "songs:daily");
        let daily = vec![song("daily-current")];
        app.set_songs(daily.clone());
        app.queue_from(&daily, 0);
        app.now = Some(daily[0].clone());
        app.playback_source_id = "songs:daily".into();
        app.pos = 12.3;
        app.paused = false;
        select(&mut app, "songs:guess");
        app.restore_guess();
        assert_eq!(app.songs, fresh());
        assert_eq!(app.queue, daily);
        assert_eq!(app.now.as_ref().unwrap().mid, "daily-current");
        assert_eq!(app.pos, 12.3);
        assert!(!app.paused);
    }

    #[test]
    fn startup_daily_leaves_guess_empty_until_first_visit() {
        let saved = saved_guess();
        let mut app = App::new();
        restore_playback(&mut app, &saved);
        select(&mut app, "songs:daily");
        load_initial_songs(&mut app, |id, _| {
            assert_eq!(id, "songs:daily");
            Ok(vec![song("daily")])
        })
        .unwrap();
        assert!(app.guess_cache.is_empty());
        assert_eq!(app.songs[0].mid, "daily");
        assert_eq!(app.queue, saved.queue);
        select(&mut app, "songs:guess");
        load_initial_songs(&mut app, |_, _| Ok(fresh())).unwrap();
        assert_eq!(app.guess_cache, fresh());
    }

    #[test]
    fn failed_first_fetch_does_not_relabel_old_history_as_new_recommendations() {
        let saved = saved_guess();
        let mut app = App::new();
        restore_playback(&mut app, &saved);
        select(&mut app, "songs:guess");
        assert!(load_initial_songs(&mut app, |_, _| Err("offline".into())).is_err());
        assert!(app.guess_cache.is_empty());
        assert!(app.songs.is_empty());
        assert_eq!(app.queue, saved.queue);
        load_initial_songs(&mut app, |_, _| Ok(fresh())).unwrap();
        assert_eq!(app.guess_cache, fresh());
    }

    #[test]
    fn guess_dedup_includes_now_even_if_it_is_outside_queue() {
        let mut app = App::new();
        app.queue = vec![song("queued")];
        app.now = Some(song("outside"));
        app.guess_cache = vec![song("queued"), song("new")];
        let seen = guess_seen(&app);
        assert_eq!(seen, "queued,new,outside");
    }

    #[test]
    fn legacy_state_retains_inferred_playback_source_without_caching_old_batch() {
        let mut saved = saved_guess();
        saved.playback_source_id.clear();
        let mut app = App::new();
        select(&mut app, "songs:guess");
        restore_playback(&mut app, &saved);
        assert_eq!(app.playback_source_id, "songs:guess");
        assert!(app.guess_cache.is_empty());
        assert_eq!(app.queue, saved.queue);
    }
}
