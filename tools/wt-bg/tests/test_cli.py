from datetime import datetime, timedelta, timezone

from wtbg.cli import (
    MIN_INTERVAL_SEC,
    _elapsed_sec,
    _move_if_excluded,
    _record_panel_skips,
    cmd_backfill_tags,
    daily_batch_counts,
    _rename_on_add,
)
from wtbg.engine import RotationEngine


def test_daily_batch_counts_are_capacity_based():
    assert daily_batch_counts(151) == (0, 0)
    assert daily_batch_counts(150) == (2, 2)
    assert daily_batch_counts(100) == (2, 2)
    assert daily_batch_counts(99) == (4, 2)
    assert daily_batch_counts(80) == (4, 2)
    assert daily_batch_counts(79) == (6, 2)
    assert daily_batch_counts(40) == (6, 2)
    assert daily_batch_counts(39) == (8, 2)
    assert daily_batch_counts(0) == (8, 2)


def test_vision_rename_preserves_generation_provenance(monkeypatch, tmp_path):
    source = tmp_path / "lazycreat-geode.png"
    source.write_bytes(b"image")
    monkeypatch.setattr("wtbg.cli.LIBRARY_DIR", tmp_path)
    monkeypatch.setattr(
        "wtbg.cli.describe_image", lambda _: {"slug": "crystal-cave", "tags": []}
    )

    renamed, _ = _rename_on_add(source.name, is_ai=True, taken={source.name})

    assert renamed == "lazycreat-crystal-cave-ai.png"
    assert (tmp_path / renamed).exists()


def test_vision_rename_failure_keeps_source_specific_name(monkeypatch, tmp_path):
    source = tmp_path / "litellm-geode.png"
    source.write_bytes(b"image")
    monkeypatch.setattr("wtbg.cli.LIBRARY_DIR", tmp_path)
    monkeypatch.setattr(
        "wtbg.cli.describe_image",
        lambda _: (_ for _ in ()).throw(RuntimeError("vision down")),
    )

    try:
        _rename_on_add(source.name, is_ai=True, taken={source.name})
    except RuntimeError:
        pass

    assert source.exists()


def test_elapsed_none_when_missing_or_blank():
    assert _elapsed_sec(None) is None
    assert _elapsed_sec("") is None


def test_elapsed_none_when_unparseable():
    assert _elapsed_sec("not a date") is None


def test_recent_switch_blocks_gate():
    now = datetime.now(timezone.utc)
    last = (now - timedelta(seconds=60)).isoformat()
    assert _elapsed_sec(last, now=now) == 60.0
    assert 60 < MIN_INTERVAL_SEC  # gate would block


def test_old_switch_passes_gate():
    now = datetime.now(timezone.utc)
    last = (now - timedelta(seconds=MIN_INTERVAL_SEC + 1)).isoformat()
    assert _elapsed_sec(last, now=now) >= MIN_INTERVAL_SEC


def test_naive_timestamp_treated_as_utc():
    now = datetime.now(timezone.utc)
    last = (now - timedelta(seconds=10)).replace(tzinfo=None).isoformat()
    assert _elapsed_sec(last, now=now) == 10.0


def test_move_if_excluded_relocates_score_zero_file(monkeypatch, tmp_path):
    (tmp_path / "a.png").write_bytes(b"x")
    excluded_dir = tmp_path / "excluded"
    monkeypatch.setattr("wtbg.cli.LIBRARY_DIR", tmp_path)
    monkeypatch.setattr("wtbg.cli.EXCLUDED_DIR", excluded_dir)

    eng = RotationEngine({}, ["a.png"])
    for _ in range(4):  # score starts at 3, drops to 0 after 3 skips
        eng.record_skip("a.png")
    _move_if_excluded(eng, "a.png")

    assert not (tmp_path / "a.png").exists()
    assert (excluded_dir / "a.png").exists()
    assert "a.png" not in eng.image_ids
    assert "a.png" not in eng.to_state()["images"]


def test_move_if_excluded_is_idempotent_when_backup_already_exists(
    monkeypatch, tmp_path
):
    (tmp_path / "a.png").write_bytes(b"active")
    excluded_dir = tmp_path / "excluded"
    excluded_dir.mkdir()
    (excluded_dir / "a.png").write_bytes(b"backup")
    monkeypatch.setattr("wtbg.cli.LIBRARY_DIR", tmp_path)
    monkeypatch.setattr("wtbg.cli.EXCLUDED_DIR", excluded_dir)

    eng = RotationEngine({}, ["a.png"])
    for _ in range(4):
        eng.record_skip("a.png")

    _move_if_excluded(eng, "a.png")

    assert not (tmp_path / "a.png").exists()
    assert (excluded_dir / "a.png").read_bytes() == b"backup"
    assert "a.png" not in eng.image_ids


def test_move_if_excluded_removes_stale_missing_file_from_state(monkeypatch, tmp_path):
    excluded_dir = tmp_path / "excluded"
    monkeypatch.setattr("wtbg.cli.LIBRARY_DIR", tmp_path)
    monkeypatch.setattr("wtbg.cli.EXCLUDED_DIR", excluded_dir)

    eng = RotationEngine({}, ["missing.png"])
    for _ in range(4):
        eng.record_skip("missing.png")

    _move_if_excluded(eng, "missing.png")

    assert "missing.png" not in eng.image_ids
    assert "missing.png" not in eng.to_state()["images"]


def test_move_if_excluded_leaves_non_excluded_file_alone(monkeypatch, tmp_path):
    (tmp_path / "a.png").write_bytes(b"x")
    excluded_dir = tmp_path / "excluded"
    monkeypatch.setattr("wtbg.cli.LIBRARY_DIR", tmp_path)
    monkeypatch.setattr("wtbg.cli.EXCLUDED_DIR", excluded_dir)

    eng = RotationEngine({}, ["a.png"])
    eng.record_skip("a.png")  # score 3 -> 2, not excluded yet

    _move_if_excluded(eng, "a.png")

    assert (tmp_path / "a.png").exists()
    assert not excluded_dir.exists()


def test_panel_skips_every_image_before_confirmed_target():
    eng = RotationEngine({}, ["a", "b", "c", "d"])

    _record_panel_skips(eng, ["a", "b", "c", "d"])

    scores = eng.to_state()["images"]
    assert scores["a"]["score"] == 2
    assert scores["b"]["score"] == 2
    assert scores["c"]["score"] == 2
    assert scores["d"]["score"] == 3


def test_panel_skips_each_wrapped_image_only_once():
    eng = RotationEngine({}, ["a", "b", "c"])

    _record_panel_skips(eng, ["a", "b", "c", "a", "b"])

    scores = eng.to_state()["images"]
    assert scores["a"]["score"] == 2
    assert scores["b"]["score"] == 2
    assert scores["c"]["score"] == 2


def test_backfill_tags_only_fills_empty_tags(monkeypatch, tmp_path):
    for name in ("tagged.jpeg", "untagged.jpeg"):
        (tmp_path / name).write_bytes(b"x")
    state = {
        "images": {
            "tagged.jpeg": {"tags": ["water"]},
            "untagged.jpeg": {"tags": []},
        }
    }
    monkeypatch.setattr("wtbg.cli.LIBRARY_DIR", tmp_path)
    monkeypatch.setattr("wtbg.cli.STATE_PATH", tmp_path / "state.json")
    from wtbg.store import StateStore

    StateStore(tmp_path / "state.json").save(state)
    calls = []
    monkeypatch.setattr(
        "wtbg.cli.describe_image",
        lambda path: calls.append(path) or {"tags": ["night", "lake"]},
    )
    monkeypatch.setattr("wtbg.cli._git_commit_lib", lambda _: None)

    assert cmd_backfill_tags() == 0
    result = StateStore(tmp_path / "state.json").load()["images"]
    assert result["tagged.jpeg"]["tags"] == ["water"]
    assert result["untagged.jpeg"]["tags"] == ["night", "lake"]
    assert calls == [str(tmp_path / "untagged.jpeg")]


def test_backfill_tags_preserves_state_and_retries_failures(
    monkeypatch, tmp_path, capsys
):
    image = tmp_path / "untagged.jpeg"
    image.write_bytes(b"x")
    state = {
        "images": {"untagged.jpeg": {"tags": [], "score": 1, "shown_count": 7}},
        "queue": ["untagged.jpeg"],
        "seq": 12,
        "last_switch_at": "stamp",
    }
    monkeypatch.setattr("wtbg.cli.LIBRARY_DIR", tmp_path)
    monkeypatch.setattr("wtbg.cli.STATE_PATH", tmp_path / "state.json")
    from wtbg.store import StateStore

    StateStore(tmp_path / "state.json").save(state)
    monkeypatch.setattr(
        "wtbg.cli.describe_image",
        lambda _: (_ for _ in ()).throw(RuntimeError("failed")),
    )
    monkeypatch.setattr("wtbg.cli._git_commit_lib", lambda _: None)

    assert cmd_backfill_tags() == 0
    result = StateStore(tmp_path / "state.json").load()
    assert result["images"]["untagged.jpeg"]["tags"] == []
    assert result["images"]["untagged.jpeg"]["score"] == 1
    assert result["queue"] == ["untagged.jpeg"]
    assert result["seq"] == 12
    assert result["last_switch_at"] == "stamp"
    assert "failed" in capsys.readouterr().err


def test_daily_passes_negative_constraints_to_search_and_generation(
    monkeypatch, tmp_path
):
    from wtbg import cli

    captured = {}
    monkeypatch.setattr(cli, "LIBRARY_DIR", tmp_path)
    monkeypatch.setattr(cli, "STATE_PATH", tmp_path / "state.json")
    monkeypatch.setattr(cli, "TASTE_PATH", tmp_path / "taste.json")
    monkeypatch.setattr(cli, "daily_batch_counts", lambda _: (1, 1))
    monkeypatch.setattr(cli, "_git_commit_lib", lambda _: None)
    monkeypatch.setattr(
        cli,
        "summarize_taste",
        lambda *args: {
            "search_keywords": ["forest"],
            "gen_prompt": "quiet forest",
            "negative_keywords": ["red", "crowded"],
            "negative_prompt": "Avoid red and crowded themes",
        },
    )

    def fake_search(query, count, dest_dir, api_key, negative_keywords=None):
        captured["search"] = (query, count, negative_keywords)
        return []

    def fake_generate(prompt, dest_dir, api_key):
        captured["generation"] = prompt
        return "gen.png"

    monkeypatch.setattr(cli, "search_pexels", fake_search)
    monkeypatch.setattr(cli, "generate_image", fake_generate)

    assert cli.cmd_daily() == 0

    assert captured["search"] == ("forest", 1, ["red", "crowded"])
    assert "Avoid red and crowded themes" in captured["generation"]
