import json

from PIL import Image

from wtbg.backfill import (
    scan_lowres_library,
    stage_candidate,
    validate_candidate,
    write_scan_report,
)


def test_scan_lowres_library_uses_maximum_dimension(tmp_path):
    Image.new("RGB", (1999, 3000)).save(tmp_path / "portrait.jpg")
    Image.new("RGB", (3000, 1999)).save(tmp_path / "landscape.jpg")
    Image.new("RGB", (2000, 2000)).save(tmp_path / "square.png")

    result = scan_lowres_library(tmp_path, {})

    assert result == []


def test_scan_lowres_library_reports_decompression_bomb(tmp_path, monkeypatch):
    bomb = tmp_path / "bomb.png"
    bomb.write_bytes(b"provider-file")
    original_open = Image.open

    def open_image(path):
        if path == bomb:
            raise Image.DecompressionBombError("image exceeds safety limit")
        return original_open(path)

    monkeypatch.setattr(Image, "open", open_image)

    result = scan_lowres_library(tmp_path, {})

    assert len(result) == 1
    assert result[0].filename == "bomb.png"
    assert result[0].width == 0
    assert result[0].height == 0
    assert result[0].error == "image exceeds safety limit"


def test_scan_lowres_library_defaults_missing_score_to_two(tmp_path):
    Image.new("RGB", (1800, 1800)).save(tmp_path / "small.png")

    result = scan_lowres_library(tmp_path, {"images": {"small.png": {}}})

    assert result[0].score == 2


def test_real_backfill_evaluates_ai_when_search_provider_fails(monkeypatch, tmp_path):
    from wtbg import cli
    from wtbg.backfill import LowResolutionImage

    library = tmp_path / "library"
    library.mkdir()
    staging = tmp_path / "staging"
    generated = staging / "generated.png"
    staging.mkdir()
    Image.new("RGB", (2000, 2000)).save(generated)
    record = LowResolutionImage("small.png", 1800, 1800, ("night",), 2, False)
    monkeypatch.setattr(cli, "LIBRARY_DIR", library)
    monkeypatch.setattr(cli, "STATE_PATH", tmp_path / "state.json")
    monkeypatch.setattr(cli, "BACKFILL_STAGING_DIR", staging)
    monkeypatch.setattr(cli, "_library_hashes", list)
    monkeypatch.setattr(cli, "scan_library", lambda _: [])
    monkeypatch.setattr(
        cli,
        "search_pexels",
        lambda *args, **kwargs: (_ for _ in ()).throw(RuntimeError("pexels down")),
    )
    monkeypatch.setattr(cli, "generate_image", lambda *args, **kwargs: generated.name)
    monkeypatch.setattr(cli, "phash", lambda _: "0" * 16)
    monkeypatch.setattr(cli, "is_duplicate_of_library", lambda *args: False)

    state = {"images": {}}
    outcome = cli._run_real_backfill([record], state)

    assert len(outcome.accepted) == 1
    assert (library / outcome.accepted[0][0]).exists()
    assert state["images"][outcome.accepted[0][0]]["score"] == 2
    assert any("pexels" in failure.lower() for failure in outcome.provider_failures)


def test_real_backfill_cycles_targets_until_global_quota(monkeypatch, tmp_path):
    from wtbg import cli
    from wtbg.backfill import LowResolutionImage

    library = tmp_path / "library"
    library.mkdir()
    staging = tmp_path / "staging"
    state_path = tmp_path / "state.json"
    records = [
        LowResolutionImage("small-a.png", 1800, 1800, ("night",), 2, False),
        LowResolutionImage("small-b.png", 1700, 1900, ("forest",), 3, False),
    ]
    search_calls = []
    monkeypatch.setattr(cli, "LIBRARY_DIR", library)
    monkeypatch.setattr(cli, "STATE_PATH", state_path)
    monkeypatch.setattr(cli, "BACKFILL_STAGING_DIR", staging)
    monkeypatch.setattr(cli, "PEXELS_KEY", "fake-pexels")
    monkeypatch.setattr(cli, "API_KEY", "fake-ai")
    monkeypatch.setattr(cli, "_library_hashes", list)
    monkeypatch.setattr(cli, "scan_library", lambda _: [])
    monkeypatch.setattr(cli, "phash", lambda path: str(path))
    monkeypatch.setattr(cli, "is_duplicate_of_library", lambda *args: False)

    def fake_search(
        query,
        count,
        dest_dir,
        api_key,
        negative_keywords,
        page=None,
        skip_existing=False,
    ):
        search_calls.append(query)
        index = len(search_calls)
        names = [f"pexels-{index}-a.png", f"pexels-{index}-b.png"]
        for name in names:
            Image.new("RGB", (2000, 2000)).save(staging / name)
        return names

    def fake_generate(*args, **kwargs):
        raise RuntimeError("ai unavailable")

    monkeypatch.setattr(cli, "search_pexels", fake_search)
    monkeypatch.setattr(cli, "generate_image", fake_generate)

    outcome = cli._run_real_backfill(records, {"images": {}}, 3, 2)

    assert len(outcome.accepted) == 3
    assert len(search_calls) == 2
    assert all(name.startswith("pexels-") for name, _ in outcome.accepted)
    assert len(outcome.provider_failures) == 2
    assert outcome.unresolved == []


def test_real_backfill_uses_fresh_pexels_pages_and_2k_generation(monkeypatch, tmp_path):
    from wtbg import cli
    from wtbg.backfill import LowResolutionImage

    library = tmp_path / "library"
    library.mkdir()
    staging = tmp_path / "staging"
    records = [LowResolutionImage("small.png", 1800, 1800, ("night",), 2, False)]
    pages = []
    sizes = []

    monkeypatch.setattr(cli, "LIBRARY_DIR", library)
    monkeypatch.setattr(cli, "STATE_PATH", tmp_path / "state.json")
    monkeypatch.setattr(cli, "BACKFILL_STAGING_DIR", staging)
    monkeypatch.setattr(cli, "PEXELS_KEY", "fake-pexels")
    monkeypatch.setattr(cli, "_library_hashes", list)
    monkeypatch.setattr(cli, "scan_library", lambda _: [])
    monkeypatch.setattr(cli, "phash", lambda path: str(path))
    monkeypatch.setattr(cli, "is_duplicate_of_library", lambda *args: False)

    def fake_search(
        query,
        count,
        dest_dir,
        api_key,
        negative_keywords,
        page=None,
        skip_existing=False,
    ):
        pages.append(page)
        name = f"pexels-{page}.png"
        staging.mkdir(parents=True, exist_ok=True)
        Image.new("RGB", (2000, 2000)).save(staging / name)
        return [name]

    def fake_generate(prompt, dest_dir, api_key, size=None):
        sizes.append(size)
        raise RuntimeError("ai unavailable")

    monkeypatch.setattr(cli, "search_pexels", fake_search)
    monkeypatch.setattr(cli, "generate_image", fake_generate)

    outcome = cli._run_real_backfill(records, {"images": {}}, 2, 2)

    assert len(outcome.accepted) == 2
    assert pages == [1, 2]
    assert sizes == ["2048x2048", "2048x2048"]


def test_real_backfill_records_actual_accepted_dimensions(monkeypatch, tmp_path):
    from wtbg import cli
    from wtbg.backfill import LowResolutionImage

    library = tmp_path / "library"
    library.mkdir()
    staging = tmp_path / "staging"
    staged = staging / "candidate.png"
    staging.mkdir()
    Image.new("RGB", (2400, 2100)).save(staged)
    record = LowResolutionImage("small.png", 1800, 1800, ("night",), 2, False)
    monkeypatch.setattr(cli, "LIBRARY_DIR", library)
    monkeypatch.setattr(cli, "STATE_PATH", tmp_path / "state.json")
    monkeypatch.setattr(cli, "BACKFILL_STAGING_DIR", staging)
    monkeypatch.setattr(cli, "PEXELS_KEY", "test-pexels-key")
    monkeypatch.setattr(cli, "_library_hashes", list)
    monkeypatch.setattr(cli, "scan_library", lambda _: [])
    monkeypatch.setattr(cli, "search_pexels", lambda *args, **kwargs: [staged.name])
    monkeypatch.setattr(
        cli,
        "generate_image",
        lambda *args, **kwargs: (_ for _ in ()).throw(RuntimeError("ai unavailable")),
    )
    monkeypatch.setattr(cli, "phash", lambda _: "candidate")
    monkeypatch.setattr(cli, "is_duplicate_of_library", lambda *args: False)

    outcome = cli._run_real_backfill([record], {"images": {}}, 1, 1)

    assert outcome.accepted_dimensions == [("candidate.png", 2400, 2100)]


def test_real_backfill_does_not_repeat_staged_pexels_candidates(monkeypatch, tmp_path):
    from wtbg import cli
    from wtbg.backfill import LowResolutionImage

    library = tmp_path / "library"
    library.mkdir()
    staging = tmp_path / "staging"
    staging.mkdir()
    Image.new("RGB", (2000, 2000)).save(staging / "pexels-photo-1.jpeg")
    record = LowResolutionImage("small.png", 1800, 1800, ("night",), 2, False)
    calls = []
    monkeypatch.setattr(cli, "LIBRARY_DIR", library)
    monkeypatch.setattr(cli, "STATE_PATH", tmp_path / "state.json")
    monkeypatch.setattr(cli, "BACKFILL_STAGING_DIR", staging)
    monkeypatch.setattr(cli, "PEXELS_KEY", "fake-pexels")
    monkeypatch.setattr(cli, "_library_hashes", list)
    monkeypatch.setattr(cli, "scan_library", lambda _: [])
    monkeypatch.setattr(cli, "phash", lambda path: str(path))
    monkeypatch.setattr(cli, "is_duplicate_of_library", lambda *args: False)

    def fake_search(*args, **kwargs):
        calls.append(kwargs)
        return []

    monkeypatch.setattr(cli, "search_pexels", fake_search)
    monkeypatch.setattr(
        cli,
        "generate_image",
        lambda *args, **kwargs: (_ for _ in ()).throw(RuntimeError("ai unavailable")),
    )

    cli._run_real_backfill([record], {"images": {}}, 1, 1)

    assert calls == [{"page": 1, "skip_existing": True}]


def test_real_backfill_reports_quota_shortfall_after_bounded_attempts(
    monkeypatch, tmp_path
):
    from wtbg import cli
    from wtbg.backfill import LowResolutionImage

    library = tmp_path / "library"
    library.mkdir()
    staging = tmp_path / "staging"
    records = [
        LowResolutionImage("small-a.png", 1800, 1800, ("night",), 2, False),
        LowResolutionImage("small-b.png", 1700, 1900, ("forest",), 3, False),
    ]
    search_calls = []
    monkeypatch.setattr(cli, "LIBRARY_DIR", library)
    monkeypatch.setattr(cli, "STATE_PATH", tmp_path / "state.json")
    monkeypatch.setattr(cli, "BACKFILL_STAGING_DIR", staging)
    monkeypatch.setattr(cli, "PEXELS_KEY", "fake-pexels")
    monkeypatch.setattr(cli, "API_KEY", "fake-ai")
    monkeypatch.setattr(cli, "_library_hashes", list)
    monkeypatch.setattr(cli, "scan_library", lambda _: [])

    def fake_search(*args, **kwargs):
        search_calls.append(True)
        raise RuntimeError("pexels unavailable")

    def fake_generate(*args, **kwargs):
        raise RuntimeError("ai unavailable")

    monkeypatch.setattr(cli, "search_pexels", fake_search)
    monkeypatch.setattr(cli, "generate_image", fake_generate)

    outcome = cli._run_real_backfill(records, {"images": {}}, 3, 4)

    assert outcome.accepted == []
    assert len(search_calls) == 4
    assert outcome.unresolved == ["small-a.png", "small-b.png"]
    assert len(outcome.provider_failures) == 8


def test_validate_candidate_accepts_any_orientation_with_2000px_dimension(tmp_path):
    candidate = tmp_path / "candidate.png"
    Image.new("RGB", (4000, 1999)).save(candidate)

    result = validate_candidate(candidate)

    assert result.accepted is True
    assert result.reason == "accepted"


def test_scan_report_serializes_dimensions_and_metadata(tmp_path):
    Image.new("RGB", (1800, 1800)).save(tmp_path / "portrait.jpg")

    report = write_scan_report(
        scan_lowres_library(
            tmp_path, {"images": {"portrait.jpg": {"tags": ["night"], "score": 2}}}
        ),
        tmp_path / "reports",
        tmp_path,
        tmp_path / "state.json",
    )

    payload = json.loads(report.read_text(encoding="utf-8"))
    assert payload["images"][0]["filename"] == "portrait.jpg"
    assert payload["images"][0]["tags"] == ["night"]


def test_stage_candidate_writes_only_outside_library(tmp_path):
    source = tmp_path / "provider.png"
    Image.new("RGB", (2000, 2000)).save(source)
    staging = tmp_path / "staging"

    staged = stage_candidate(source, staging)

    assert staged == staging / "provider.png"
    assert staged.exists()
    assert source.exists()
