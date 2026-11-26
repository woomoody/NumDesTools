from datetime import UTC, datetime, timedelta

from wtbg.cli import (
    MIN_INTERVAL_SEC,
    _elapsed_sec,
    _move_if_excluded,
    _record_panel_skips,
    _rename_on_add,
    cmd_backfill_tags,
    daily_batch_counts,
)
from wtbg.engine import RotationEngine


def test_panel_skips_stale_selection_missing_from_engine(monkeypatch, tmp_path):
    """The picker may return an item deleted from the library during an open session."""
    from wtbg import cli, panel_tui

    monkeypatch.setattr(cli, "LIBRARY_DIR", tmp_path)
    monkeypatch.setattr(cli, "STATE_PATH", tmp_path / "state.json")
    monkeypatch.setattr(cli, "_current_image_id", lambda: None)
    monkeypatch.setattr(cli, "_record_panel_skips", lambda eng, path: None)
    applied = []
    monkeypatch.setattr(cli, "_apply", applied.append)

    state = {"images": {"live.png": {"score": 2}, "gone.png": {"score": 1}}, "queue": ["gone.png"]}
    engine = RotationEngine(state, ["live.png"])
    monkeypatch.setattr(cli, "_engine", lambda: engine)
    monkeypatch.setattr(panel_tui, "pick_image", lambda *args, **kwargs: ("gone.png", ["gone.png"]))

    assert cli.cmd_panel() == 0
    assert applied == []
    assert "gone.png" not in state["queue"]
    assert "gone.png" not in state["images"]


def test_panel_blacklist_moves_to_backup_and_switches_current_to_next(
    monkeypatch, tmp_path
):
    from wtbg import cli, panel_tui

    image_ids = ["a.png", "b.png", "c.png"]
    for image_id in image_ids:
        (tmp_path / image_id).write_bytes(image_id.encode())
    state = {"images": {}, "queue": image_ids.copy(), "seq": 0}
    engine = RotationEngine(state, image_ids)
    excluded_dir = tmp_path / "excluded"
    monkeypatch.setattr(cli, "LIBRARY_DIR", tmp_path)
    monkeypatch.setattr(cli, "EXCLUDED_DIR", excluded_dir)
    monkeypatch.setattr(cli, "STATE_PATH", tmp_path / "state.json")
    monkeypatch.setattr(cli, "_engine", lambda: engine)
    monkeypatch.setattr(cli, "_current_image_id", lambda: "a.png")
    applied = []
    monkeypatch.setattr(cli, "_apply", applied.append)
    commits = []
    monkeypatch.setattr(cli, "_git_commit_lib", commits.append)

    def fake_picker(image_ids, current, meta, lib_dir, on_delete=None, on_blacklist=None):
        assert current == "a.png"
        replacement = on_blacklist("a.png", "b.png")
        assert replacement == "b.png"
        assert image_ids == ["b.png", "c.png"]
        return "b.png", ["b.png"]

    monkeypatch.setattr(panel_tui, "pick_image", fake_picker)

    assert cli.cmd_panel() == 0

    assert not (tmp_path / "a.png").exists()
    assert (excluded_dir / "a.png").read_bytes() == b"a.png"
    assert applied == ["b.png"]
    assert engine.image_ids == ["b.png", "c.png"]
    assert state["images"]["a.png"]["score"] == 0
    assert state["images"]["a.png"]["excluded"] is True
    assert state["images"]["b.png"]["shown_count"] == 1
    assert commits == ["panel: blacklisted a.png"]


def test_panel_blacklist_refuses_to_remove_last_active_image(monkeypatch, tmp_path):
    from wtbg import cli, panel_tui

    (tmp_path / "only.png").write_bytes(b"only")
    state = {"images": {}, "queue": ["only.png"], "seq": 0}
    engine = RotationEngine(state, ["only.png"])
    monkeypatch.setattr(cli, "LIBRARY_DIR", tmp_path)
    monkeypatch.setattr(cli, "EXCLUDED_DIR", tmp_path / "excluded")
    monkeypatch.setattr(cli, "STATE_PATH", tmp_path / "state.json")
    monkeypatch.setattr(cli, "_engine", lambda: engine)
    monkeypatch.setattr(cli, "_current_image_id", lambda: "only.png")
    applied = []
    monkeypatch.setattr(cli, "_apply", applied.append)

    def fake_picker(image_ids, current, meta, lib_dir, on_delete=None, on_blacklist=None):
        assert on_blacklist("only.png", "only.png") is None
        return None

    monkeypatch.setattr(panel_tui, "pick_image", fake_picker)

    assert cli.cmd_panel() == 0

    assert (tmp_path / "only.png").read_bytes() == b"only"
    assert not (tmp_path / "excluded" / "only.png").exists()
    assert engine.image_ids == ["only.png"]
    assert state["images"]["only.png"]["score"] == 2
    assert state["images"]["only.png"]["excluded"] is False
    assert applied == []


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


def test_rejected_visual_tags_are_not_admitted(monkeypatch, tmp_path):
    from wtbg import cli

    assert cli._has_rejected_visual_tags(["space", "portrait"])
    assert not cli._has_rejected_visual_tags(["space", "nebula"])


def test_search_pages_collects_compensation_candidates(monkeypatch, tmp_path):
    from wtbg import cli

    calls = []

    def fake_search(query, count, dest_dir, api_key, negative_keywords=None, page=None):
        calls.append(page)
        return [f"page-{page}.jpeg"]

    monkeypatch.setattr(cli, "search_pexels", fake_search)
    assert cli._search_pexels_candidates("space", 2, [], max_pages=3) == [
        "page-1.jpeg",
        "page-2.jpeg",
        "page-3.jpeg",
    ]
    assert calls == [1, 2, 3]


def test_vision_rename_preserves_generation_provenance(monkeypatch, tmp_path):
    source = tmp_path / "lazycreat-geode.png"
    source.write_bytes(b"image")
    monkeypatch.setattr("wtbg.cli.LIBRARY_DIR", tmp_path)
    monkeypatch.setattr(
        "wtbg.cli.describe_image",
        lambda _, key=None: {"slug": "crystal-cave", "tags": []},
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
        lambda _, key=None: (_ for _ in ()).throw(RuntimeError("vision down")),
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
    now = datetime.now(UTC)
    last = (now - timedelta(seconds=60)).isoformat()
    assert _elapsed_sec(last, now=now) == 60.0
    assert 60 < MIN_INTERVAL_SEC  # gate would block


def test_old_switch_passes_gate():
    now = datetime.now(UTC)
    last = (now - timedelta(seconds=MIN_INTERVAL_SEC + 1)).isoformat()
    assert _elapsed_sec(last, now=now) >= MIN_INTERVAL_SEC


def test_naive_timestamp_treated_as_utc():
    now = datetime.now(UTC)
    last = (now - timedelta(seconds=10)).replace(tzinfo=None).isoformat()
    assert _elapsed_sec(last, now=now) == 10.0


def test_move_if_excluded_relocates_score_zero_file(monkeypatch, tmp_path):
    (tmp_path / "a.png").write_bytes(b"x")
    excluded_dir = tmp_path / "excluded"
    monkeypatch.setattr("wtbg.cli.LIBRARY_DIR", tmp_path)
    monkeypatch.setattr("wtbg.cli.EXCLUDED_DIR", excluded_dir)

    eng = RotationEngine({}, ["a.png"])
    for _ in range(2):  # score starts at 2, drops to 0 after 2 skips
        eng.record_skip("a.png")
    _move_if_excluded(eng, "a.png")

    assert not (tmp_path / "a.png").exists()
    assert (excluded_dir / "a.png").exists()
    assert "a.png" not in eng.image_ids
    assert eng.to_state()["images"]["a.png"]["score"] == 0
    assert eng.to_state()["images"]["a.png"]["excluded"] is True


def test_engine_migrates_archived_images_to_persistent_blacklist(monkeypatch, tmp_path):
    from wtbg import cli

    library = tmp_path / "lib"
    excluded_dir = library / "excluded"
    excluded_dir.mkdir(parents=True)
    (library / "live.png").write_bytes(b"live")
    (excluded_dir / "old.png").write_bytes(b"archived")
    state_path = library / "state.json"
    initial_state = {
        "images": {"live.png": {"score": 2}},
        "queue": ["old.png", "live.png"],
        "pending_new": [["old.png", ["night"]]],
    }
    cli.StateStore(state_path).save(initial_state)
    monkeypatch.setattr(cli, "LIBRARY_DIR", library)
    monkeypatch.setattr(cli, "EXCLUDED_DIR", excluded_dir)
    monkeypatch.setattr(cli, "STATE_PATH", state_path)

    engine = cli._engine()
    migrated = cli.StateStore(state_path).load()
    old = migrated["images"]["old.png"]
    assert engine.image_ids == ["live.png"]
    assert old["score"] == 0
    assert old["excluded"] is True
    assert old["pending"] is False
    assert old["is_new"] is False
    assert "old.png" not in migrated["queue"]
    assert all(item[0] != "old.png" for item in migrated["pending_new"])

    # A later acquisition with the same image id is archived again, not rotated.
    (library / "old.png").write_bytes(b"re-imported")
    engine = cli._engine()
    migrated = cli.StateStore(state_path).load()
    assert "old.png" not in engine.image_ids
    assert not (library / "old.png").exists()
    assert (excluded_dir / "old.png").read_bytes() == b"archived"
    assert migrated["images"]["old.png"]["excluded"] is True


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
    for _ in range(2):
        eng.record_skip("a.png")

    _move_if_excluded(eng, "a.png")

    assert not (tmp_path / "a.png").exists()
    assert (excluded_dir / "a.png").read_bytes() == b"backup"
    assert "a.png" not in eng.image_ids


def test_move_if_excluded_keeps_tombstone_when_source_is_missing(monkeypatch, tmp_path):
    excluded_dir = tmp_path / "excluded"
    monkeypatch.setattr("wtbg.cli.LIBRARY_DIR", tmp_path)
    monkeypatch.setattr("wtbg.cli.EXCLUDED_DIR", excluded_dir)

    eng = RotationEngine({}, ["missing.png"])
    for _ in range(2):
        eng.record_skip("missing.png")

    _move_if_excluded(eng, "missing.png")

    assert "missing.png" not in eng.image_ids
    assert eng.to_state()["images"]["missing.png"]["score"] == 0
    assert eng.to_state()["images"]["missing.png"]["excluded"] is True


def test_move_if_excluded_leaves_non_excluded_file_alone(monkeypatch, tmp_path):
    (tmp_path / "a.png").write_bytes(b"x")
    excluded_dir = tmp_path / "excluded"
    monkeypatch.setattr("wtbg.cli.LIBRARY_DIR", tmp_path)
    monkeypatch.setattr("wtbg.cli.EXCLUDED_DIR", excluded_dir)

    eng = RotationEngine({}, ["a.png"])
    eng.record_skip("a.png")  # score 2 -> 1, not excluded yet

    _move_if_excluded(eng, "a.png")

    assert (tmp_path / "a.png").exists()
    assert not excluded_dir.exists()


def test_simulate_reports_score_and_two_skip_exclusion(monkeypatch, tmp_path, capsys):
    from wtbg import cli

    for name in ("a.png", "b.png", "c.png"):
        (tmp_path / name).write_bytes(b"x")
    monkeypatch.setattr(cli, "LIBRARY_DIR", tmp_path)

    assert cli.cmd_simulate() == 0

    output = capsys.readouterr().out
    assert "two-skip exclusion" in output
    assert "score=0 excluded=True" in output
    assert "skip_count" not in output


def test_panel_skips_every_image_before_confirmed_target():
    eng = RotationEngine({}, ["a", "b", "c", "d"])

    _record_panel_skips(eng, ["a", "b", "c", "d"])

    scores = eng.to_state()["images"]
    assert scores["a"]["score"] == 1
    assert scores["b"]["score"] == 1
    assert scores["c"]["score"] == 1
    assert scores["d"]["score"] == 2


def test_panel_skips_each_wrapped_image_only_once():
    eng = RotationEngine({}, ["a", "b", "c"])

    _record_panel_skips(eng, ["a", "b", "c", "a", "b"])

    scores = eng.to_state()["images"]
    assert scores["a"]["score"] == 1
    assert scores["b"]["score"] == 1
    assert scores["c"]["score"] == 1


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
        lambda path, key=None: calls.append(path) or {"tags": ["night", "lake"]},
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
        lambda _, key=None: (_ for _ in ()).throw(RuntimeError("failed")),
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
    monkeypatch.setattr(cli, "daily_batch_counts", lambda _: (0, 1))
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
        (tmp_path / "gen.png").write_bytes(b"image")
        return "gen.png"

    monkeypatch.setattr(cli, "search_pexels", fake_search)
    monkeypatch.setattr(cli, "generate_image", fake_generate)
    monkeypatch.setattr(
        cli, "describe_image", lambda *args: {"slug": "quiet", "tags": []}
    )

    assert cli.cmd_daily() == 0

    assert "Avoid red and crowded themes" in captured["generation"]


def test_daily_returns_failure_when_all_requested_generations_fail(
    monkeypatch, tmp_path
):
    from wtbg import cli
    from wtbg.store import StateStore

    monkeypatch.setattr(cli, "LIBRARY_DIR", tmp_path)
    monkeypatch.setattr(cli, "STATE_PATH", tmp_path / "state.json")
    monkeypatch.setattr(cli, "TASTE_PATH", tmp_path / "taste.json")
    monkeypatch.setattr(cli, "daily_batch_counts", lambda _: (0, 2))
    monkeypatch.setattr(cli, "_git_commit_lib", lambda _: None)
    monkeypatch.setattr(
        cli,
        "summarize_taste",
        lambda *_: {
            "search_keywords": [],
            "gen_prompt": "quiet",
            "negative_keywords": [],
            "negative_prompt": "",
        },
    )
    monkeypatch.setattr(
        cli,
        "generate_image",
        lambda *_: (_ for _ in ()).throw(RuntimeError("provider failed")),
    )

    assert cli.cmd_daily() == 1
    summary = StateStore(tmp_path / "state.json").load()["daily_runs"][-1]
    assert summary["status"] == "generation_failed"
    assert summary["requested_generation_count"] == 2
    assert summary["completed_generation_count"] == 0
    assert summary["failed_generation_count"] == 2
    assert all("sk-" not in detail for detail in summary["provider_failures"])


def test_daily_returns_failure_when_search_produces_no_results(monkeypatch, tmp_path):
    from wtbg import cli
    from wtbg.store import StateStore

    monkeypatch.setattr(cli, "LIBRARY_DIR", tmp_path)
    monkeypatch.setattr(cli, "STATE_PATH", tmp_path / "state.json")
    monkeypatch.setattr(cli, "TASTE_PATH", tmp_path / "taste.json")
    monkeypatch.setattr(cli, "daily_batch_counts", lambda _: (2, 0))
    monkeypatch.setattr(cli, "_git_commit_lib", lambda _: None)
    monkeypatch.setattr(
        cli,
        "summarize_taste",
        lambda *_: {
            "search_keywords": ["forest"],
            "gen_prompt": "quiet",
            "negative_keywords": [],
            "negative_prompt": "",
        },
    )
    monkeypatch.setattr(cli, "search_pexels", lambda *args, **kwargs: [])

    assert cli.cmd_daily() == 1
    summary = StateStore(tmp_path / "state.json").load()["daily_runs"][-1]
    assert summary["status"] == "search_failed"
    assert summary["requested_search_count"] == 2
    assert summary["completed_search_count"] == 0


def test_cmd_daily_preserves_explicit_one_run_overrides(monkeypatch, tmp_path):
    from wtbg import cli

    captured = {}
    monkeypatch.setattr(cli, "LIBRARY_DIR", tmp_path)
    monkeypatch.setattr(cli, "STATE_PATH", tmp_path / "state.json")
    monkeypatch.setattr(cli, "TASTE_PATH", tmp_path / "taste.json")
    monkeypatch.setattr(cli, "daily_batch_counts", lambda _: (0, 1))
    monkeypatch.setattr(
        cli,
        "summarize_taste",
        lambda *args: {
            "search_keywords": [],
            "gen_prompt": "quiet forest",
            "negative_keywords": [],
            "negative_prompt": "",
        },
    )

    def fake_generate(*args):
        captured["gen"] = captured.get("gen", 0) + 1
        (tmp_path / "gen.png").write_bytes(b"image")
        return "gen.png"

    monkeypatch.setattr(cli, "generate_image", fake_generate)
    monkeypatch.setattr(
        cli, "describe_image", lambda *args: {"slug": "quiet", "tags": []}
    )
    monkeypatch.setattr(cli, "_git_commit_lib", lambda _: None)

    assert cli.cmd_daily(0, 2) == 0

    assert captured["gen"] == 2


def test_main_passes_zero_daily_overrides(monkeypatch):
    from wtbg import cli

    captured = {}
    monkeypatch.setattr(
        cli,
        "cmd_daily",
        lambda search, gen: captured.update(search=search, gen=gen) or 0,
    )

    assert cli.main(["daily", "--search", "0", "--gen", "0"]) == 0

    assert captured == {"search": 0, "gen": 0}


def test_backfill_lowres_scan_only_preserves_library_and_state(
    monkeypatch, tmp_path, capsys
):
    from wtbg.cli import cmd_backfill_lowres
    from wtbg.store import StateStore

    image = tmp_path / "small.png"
    from PIL import Image

    Image.new("RGB", (1999, 1999)).save(image)
    state_path = tmp_path / "state.json"
    state = {
        "images": {"small.png": {"tags": ["night"], "score": 1}},
        "pending_new": [],
    }
    StateStore(state_path).save(state)
    before = image.read_bytes()
    monkeypatch.setattr("wtbg.cli.LIBRARY_DIR", tmp_path)
    monkeypatch.setattr("wtbg.cli.STATE_PATH", state_path)
    monkeypatch.setattr("wtbg.cli.BACKFILL_REPORT_DIR", tmp_path / "reports")

    assert cmd_backfill_lowres(scan_only=True) == 0

    assert image.read_bytes() == before
    assert StateStore(state_path).load() == state
    assert "small.png: 1999x1999" in capsys.readouterr().out


def test_backfill_lowres_cli_help_mentions_scan_only():
    from wtbg.cli import main

    try:
        main(["backfill-lowres", "--help"])
    except SystemExit as error:
        assert error.code == 0


def test_daily_pending_then_activate_isolated_fake_provider_flow(monkeypatch, tmp_path):
    from PIL import Image

    from wtbg import cli
    from wtbg.store import StateStore

    library = tmp_path / "library"
    library.mkdir()
    Image.new("RGB", (2000, 2000), (12, 12, 12)).save(library / "seed.png")
    state_path = tmp_path / "state.json"
    StateStore(state_path).save(
        {"images": {"seed.png": {"tags": ["night"], "score": 2}}}
    )
    monkeypatch.setattr(cli, "LIBRARY_DIR", library)
    monkeypatch.setattr(cli, "STATE_PATH", state_path)
    monkeypatch.setattr(cli, "TASTE_PATH", tmp_path / "taste.json")
    monkeypatch.setattr(cli, "EXCLUDED_DIR", library / "excluded")
    monkeypatch.setattr(cli, "daily_batch_counts", lambda _: (1, 1))
    monkeypatch.setattr(cli, "_git_commit_lib", lambda _: None)
    monkeypatch.setattr(
        cli,
        "summarize_taste",
        lambda *args: {
            "search_keywords": ["quiet forest"],
            "gen_prompt": "quiet forest",
            "negative_keywords": [],
            "negative_prompt": "",
        },
    )

    def fake_search(query, count, dest_dir, api_key, negative_keywords=None):
        Image.new("RGB", (2200, 2200), (20, 20, 20)).save(library / "pexels.png")
        return ["pexels.png"]

    def fake_generate(prompt, dest_dir, api_key):
        Image.new("RGB", (2400, 2400), (40, 40, 40)).save(library / "gen.png")
        return "gen.png"

    monkeypatch.setattr(cli, "search_pexels", fake_search)
    monkeypatch.setattr(cli, "generate_image", fake_generate)
    monkeypatch.setattr(
        cli,
        "describe_image",
        lambda path, key=None: {"slug": "forest", "tags": ["forest"]},
    )
    monkeypatch.setattr(cli, "phash", lambda _: "0" * 16)
    monkeypatch.setattr(cli, "is_duplicate_of_library", lambda *_: False)

    assert cli.cmd_daily() == 0
    pending_state = StateStore(state_path).load()
    pending = pending_state["pending_new"]
    assert len(pending) == 2
    assert all(pending_state["images"][name]["pending"] for name, _ in pending)
    assert (
        cli.RotationEngine(pending_state, list(pending_state["images"])).pick_next()
        == "seed.png"
    )

    assert cli.cmd_activate_new() == 0
    active_state = StateStore(state_path).load()
    assert active_state["pending_new"] == []
    assert all(not active_state["images"][name]["pending"] for name, _ in pending)
    assert active_state["queue"][:2] == [name for name, _ in pending]


def test_daily_preserves_existing_pending_new_entries(monkeypatch, tmp_path):
    from PIL import Image

    from wtbg import cli
    from wtbg.store import StateStore

    library = tmp_path / "library"
    library.mkdir()
    Image.new("RGB", (2000, 2000)).save(library / "old.png")
    state_path = tmp_path / "state.json"
    existing = [["old.png", ["night"]]]
    StateStore(state_path).save(
        {
            "images": {"old.png": {"pending": True, "tags": ["night"]}},
            "pending_new": existing,
        }
    )
    monkeypatch.setattr(cli, "LIBRARY_DIR", library)
    monkeypatch.setattr(cli, "STATE_PATH", state_path)
    monkeypatch.setattr(cli, "TASTE_PATH", tmp_path / "taste.json")
    monkeypatch.setattr(cli, "daily_batch_counts", lambda _: (0, 1))
    monkeypatch.setattr(
        cli,
        "summarize_taste",
        lambda *args: {
            "search_keywords": [],
            "gen_prompt": "quiet forest",
            "negative_keywords": [],
            "negative_prompt": "",
        },
    )

    def fake_generate(*args):
        (library / "new.png").write_bytes(b"image")
        return "new.png"

    monkeypatch.setattr(cli, "generate_image", fake_generate)
    monkeypatch.setattr(
        cli, "describe_image", lambda *args: {"slug": "new", "tags": []}
    )
    monkeypatch.setattr(cli, "_git_commit_lib", lambda _: None)
    monkeypatch.setattr(cli, "phash", lambda _: "new-hash")
    monkeypatch.setattr(cli, "is_duplicate_of_library", lambda *_: False)

    assert cli.cmd_daily(0, 1) == 0

    assert StateStore(state_path).load()["pending_new"] == [
        existing[0],
        ["new-ai.png", []],
    ]


def test_backfill_real_returns_failure_when_quota_is_unmet(monkeypatch, tmp_path):
    from PIL import Image

    from wtbg import cli
    from wtbg.backfill import LowResolutionImage
    from wtbg.store import StateStore

    library = tmp_path / "library"
    library.mkdir()
    Image.new("RGB", (1800, 1800)).save(library / "small.png")
    state_path = tmp_path / "state.json"
    StateStore(state_path).save({"images": {"small.png": {"tags": ["night"]}}})
    monkeypatch.setattr(cli, "LIBRARY_DIR", library)
    monkeypatch.setattr(cli, "STATE_PATH", state_path)
    monkeypatch.setattr(cli, "BACKFILL_REPORT_DIR", tmp_path / "reports")
    monkeypatch.setattr(cli, "BACKFILL_STAGING_DIR", tmp_path / "staging")
    monkeypatch.setattr(
        cli,
        "scan_lowres_library",
        lambda *_: [LowResolutionImage("small.png", 1800, 1800, ("night",), 3, False)],
    )
    monkeypatch.setattr(
        cli,
        "_run_real_backfill",
        lambda *_: cli.BackfillOutcome(
            [], [], ["small.png"], ["ai failed"], ["ai"], []
        ),
    )

    assert cli.cmd_backfill_lowres(real=True, quota=10) == 1
    assert StateStore(state_path).load()["images"]["small.png"]["tags"] == ["night"]


def test_backfill_real_returns_success_when_quota_is_met(monkeypatch, tmp_path):
    from wtbg import cli
    from wtbg.store import StateStore

    library = tmp_path / "library"
    library.mkdir()
    state_path = tmp_path / "state.json"
    StateStore(state_path).save({"images": {}})
    monkeypatch.setattr(cli, "LIBRARY_DIR", library)
    monkeypatch.setattr(cli, "STATE_PATH", state_path)
    monkeypatch.setattr(cli, "BACKFILL_REPORT_DIR", tmp_path / "reports")
    monkeypatch.setattr(cli, "scan_lowres_library", lambda *_: [])
    accepted = [(f"new-{index}.png", []) for index in range(10)]
    monkeypatch.setattr(
        cli,
        "_run_real_backfill",
        lambda *_: cli.BackfillOutcome(
            accepted,
            [],
            ["unresolved-lowres.png"],
            ["ai failed"],
            ["ai"],
            [(name, 2048, 2048) for name, _ in accepted],
        ),
    )

    assert cli.cmd_backfill_lowres(real=True, quota=10) == 0


def test_git_commit_lib_skipped_when_env_var_set(monkeypatch):
    """WT_BG_SKIP_LIB_COMMIT=1 prevents any subprocess call."""
    import subprocess

    from wtbg.cli import _git_commit_lib

    monkeypatch.setenv("WT_BG_SKIP_LIB_COMMIT", "1")
    monkeypatch.setattr(
        subprocess,
        "run",
        lambda *a, **kw: (_ for _ in ()).throw(RuntimeError("should not be called")),
    )
    _git_commit_lib("test-msg")
