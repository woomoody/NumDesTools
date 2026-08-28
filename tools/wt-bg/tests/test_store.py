from wtbg.store import StateStore


def test_load_returns_empty_state_when_no_file(tmp_path):
    store = StateStore(tmp_path / "state.json")
    assert store.load() == {}


def test_save_then_load_round_trips_engine_state(tmp_path):
    store = StateStore(tmp_path / "state.json")
    state = {
        "seq": 7,
        "images": {
            "a.png": {
                "skip_count": 3,
                "excluded": True,
                "is_new": False,
                "last_shown": 2,
                "shown_count": 0,
            }
        },
    }
    store.save(state)
    assert store.load() == state


def test_save_replaces_state_atomically_without_tmp_leftover(tmp_path):
    store = StateStore(tmp_path / "state.json")

    store.save({"pending_new": [["new.png", ["night"]]]})

    assert store.load()["pending_new"] == [["new.png", ["night"]]]
    assert not (tmp_path / "state.json.tmp").exists()
