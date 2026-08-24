from pathlib import Path

import pytest

from lazycreat.browser import build_endpoint, lock_path
from lazycreat.config import Config
from lazycreat.errors import LazycreatError
from lazycreat.workflows import parse_status, strip_preview_query


def test_strip_preview_query_keeps_original_path() -> None:
    assert strip_preview_query("https://assets.example/a.png?x-oss-process=image/resize,w_400") == (
        "https://assets.example/a.png"
    )


def test_parse_status_requires_completed_url() -> None:
    assert parse_status({"status": "processing", "progress": 30, "url": None}).url is None
    assert parse_status(
        {"status": "completed", "progress": 100, "url": "https://a/video.mp4"}
    ).url == ("https://a/video.mp4")


def test_config_uses_requested_environment_names(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    monkeypatch.setenv("LAZYCREAT_CDP_PORT", "9333")
    monkeypatch.setenv("CHROME_PATH", "C:/Chrome/chrome.exe")
    monkeypatch.setenv("CHROME_PROFILE", str(tmp_path / "profile"))
    config = Config()
    assert config.cdp_port == 9333
    assert config.chrome_path == Path("C:/Chrome/chrome.exe")
    assert config.chrome_profile == tmp_path / "profile"
    assert build_endpoint(config.cdp_port) == "http://127.0.0.1:9333"
    assert lock_path(config.chrome_profile) == tmp_path / "profile.lazycreat.lock"


def test_invalid_status_is_rejected() -> None:
    with pytest.raises(LazycreatError):
        parse_status({"status": "failed", "progress": 0, "url": None})
