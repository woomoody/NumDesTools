import io
import json

import pytest
from PIL import Image

from lazycreat.errors import GenerationError
from lazycreat.platform_image import _content_image_url, generate_platform_image, run_request


class FakeResponse:
    def __init__(self, payload=None, content=b"", status_code=200):
        self.payload = payload or {}
        self.content = content
        self.status_code = status_code

    def raise_for_status(self):
        if self.status_code >= 400:
            import requests

            raise requests.HTTPError(str(self.status_code), response=self)

    def json(self):
        return self.payload


def tiny_png() -> bytes:
    buffer = io.BytesIO()
    Image.new("RGB", (2, 2), color="black").save(buffer, format="PNG")
    return buffer.getvalue()


def test_status_requests_for_multiple_ids_are_spaced_after_each_response(monkeypatch):
    clock = [100.0]
    calls = []
    visits = {}

    def fake_get(url, headers=None, timeout=None):
        if "/status/" not in url:
            return FakeResponse({"url": "/media/result.png"})
        content_id = url.rsplit("/", 1)[-1]
        calls.append((content_id, clock[0]))
        visits[content_id] = visits.get(content_id, 0) + 1
        clock[0] += 5
        return FakeResponse({"status": "processing" if visits[content_id] == 1 else "completed"})

    monkeypatch.delenv("LAZYCREAT_STATUS_INTERVAL_SECONDS", raising=False)
    monkeypatch.setattr("lazycreat.platform_image.requests.get", fake_get)
    monkeypatch.setattr("lazycreat.platform_image.time.monotonic", lambda: clock[0])
    monkeypatch.setattr(
        "lazycreat.platform_image.time.sleep",
        lambda seconds: clock.__setitem__(0, clock[0] + seconds),
    )

    assert _content_image_url(["a", "b"], {}) == "/media/result.png"
    assert sorted(visits.values()) == [2, 2]
    assert [when for _, when in calls] == [100, 165, 230, 295]


def test_status_interval_can_be_increased(monkeypatch):
    clock = [0.0]
    calls = []

    def fake_get(url, headers=None, timeout=None):
        if "/status/" in url:
            calls.append(clock[0])
            return FakeResponse({"status": "processing" if len(calls) == 1 else "completed"})
        return FakeResponse({"url": "/media/result.png"})

    def sleep(seconds):
        clock[0] += seconds

    monkeypatch.setenv("LAZYCREAT_STATUS_INTERVAL_SECONDS", "90")
    monkeypatch.setattr("lazycreat.platform_image.requests.get", fake_get)
    monkeypatch.setattr("lazycreat.platform_image.time.monotonic", lambda: clock[0])
    monkeypatch.setattr("lazycreat.platform_image.time.sleep", sleep)

    assert _content_image_url(["a"], {}) == "/media/result.png"
    assert calls == [0, 90]


def test_status_wait_rechecks_clock_after_early_sleep(monkeypatch):
    clock = [0.0]
    calls = []

    def fake_get(url, headers=None, timeout=None):
        if "/status/" not in url:
            return FakeResponse({"url": "/media/result.png"})
        calls.append(clock[0])
        return FakeResponse({"status": "processing" if len(calls) == 1 else "completed"})

    def early_sleep(seconds):
        clock[0] += min(seconds, 30)

    monkeypatch.delenv("LAZYCREAT_STATUS_INTERVAL_SECONDS", raising=False)
    monkeypatch.setattr("lazycreat.platform_image.requests.get", fake_get)
    monkeypatch.setattr("lazycreat.platform_image.time.monotonic", lambda: clock[0])
    monkeypatch.setattr("lazycreat.platform_image.time.sleep", early_sleep)
    assert _content_image_url(["a"], {}) == "/media/result.png"
    assert calls == [0, 60]


def test_status_429_stops_and_reports_retry_after(monkeypatch):
    calls = []
    response = FakeResponse(status_code=429)
    response.headers = {"Retry-After": "180"}

    def fake_get(url, headers=None, timeout=None):
        calls.append(url)
        return response

    monkeypatch.setattr("lazycreat.platform_image.requests.get", fake_get)
    with pytest.raises(GenerationError, match=r"429.*180"):
        _content_image_url(["a", "b"], {})
    assert len(calls) == 1


@pytest.mark.parametrize("value", ["59", "0", "-1", "nan", "1.5", "9" * 400])
def test_invalid_interval_is_rejected_before_token_or_paid_post(monkeypatch, tmp_path, value):
    calls = []
    monkeypatch.setenv("LAZYCREAT_STATUS_INTERVAL_SECONDS", value)
    monkeypatch.setattr(
        "lazycreat.platform_image._read_platform_token", lambda *_: calls.append("token")
    )
    monkeypatch.setattr(
        "lazycreat.platform_image.requests.post", lambda *a, **kw: calls.append("post")
    )
    with pytest.raises(GenerationError, match="LAZYCREAT_STATUS_INTERVAL_SECONDS"):
        generate_platform_image("prompt", tmp_path)
    assert calls == []


def test_paid_submission_is_not_repeated_on_status_429(monkeypatch, tmp_path):
    calls = []
    limited = FakeResponse(status_code=429)
    limited.headers = {"Retry-After": "120"}

    def post(*args, **kwargs):
        calls.append("post")
        return FakeResponse({"content_ids": ["one"]})

    def get(*args, **kwargs):
        calls.append("get")
        return limited

    monkeypatch.delenv("LAZYCREAT_STATUS_INTERVAL_SECONDS", raising=False)
    monkeypatch.setattr("lazycreat.platform_image._read_platform_token", lambda *_: "fixture")
    monkeypatch.setattr("lazycreat.platform_image.requests.post", post)
    monkeypatch.setattr("lazycreat.platform_image.requests.get", get)
    with pytest.raises(GenerationError, match="429"):
        generate_platform_image("prompt", tmp_path)
    assert calls == ["post", "get"]


def test_platform_api_writes_image_to_requested_album(monkeypatch, tmp_path):
    token_file = tmp_path / "platform.token"
    token_file.write_text("secret-token", encoding="utf-8")
    image_bytes = tiny_png()
    captured = {}

    def fake_post(url, json=None, headers=None, timeout=None):
        captured.update(url=url, json=json, headers=headers, timeout=timeout)
        return FakeResponse({"status": "processing", "content_ids": ["image-1"]})

    def fake_get(url, headers=None, timeout=None):
        captured.setdefault("get_calls", []).append(
            {"url": url, "headers": headers, "timeout": timeout}
        )
        if url.endswith("/api/content/status/image-1"):
            return FakeResponse({"status": "completed"})
        if url.endswith("/api/content/image-1"):
            return FakeResponse({"url": "/media/generated.png"})
        return FakeResponse(content=image_bytes)

    monkeypatch.setattr("lazycreat.platform_image.requests.post", fake_post)
    monkeypatch.setattr("lazycreat.platform_image.requests.get", fake_get)

    result = generate_platform_image(
        "dark monochrome starfield", tmp_path / "out", token_file=token_file
    )

    assert captured["url"] == "https://ai.solotopiax.com/api/image/generate"
    assert captured["json"] == {
        "prompt": "dark monochrome starfield",
        "model": "gemini-3-pro-image",
        "type": "text",
        "n": 1,
        "size": "4:3",
        "user_id": 149,
        "album_id": 6202,
        "prompt_extend": True,
        "image_size": "2K",
        "output_mime_type": "image/png",
        "temperature": 1,
        "top_p": 0.95,
    }
    assert captured["headers"] == {"Authorization": "Bearer secret-token"}
    assert captured["timeout"] == 300
    assert [call["url"] for call in captured["get_calls"]] == [
        "https://ai.solotopiax.com/api/content/status/image-1",
        "https://ai.solotopiax.com/api/content/image-1",
        "https://ai.solotopiax.com/media/generated.png",
    ]
    assert captured["get_calls"][0]["headers"] == {
        "Authorization": "Bearer secret-token"
    }
    assert captured["get_calls"][1]["headers"] == {
        "Authorization": "Bearer secret-token"
    }
    assert result.name.startswith("lazycreat-platform-")
    assert result.suffix == ".png"
    assert result.read_bytes() == image_bytes


def test_platform_401_requests_token_refresh_without_echoing_token(monkeypatch, tmp_path):
    token_file = tmp_path / "platform.token"
    token_file.write_text("must-not-be-printed", encoding="utf-8")
    monkeypatch.setattr(
        "lazycreat.platform_image.requests.post",
        lambda *args, **kwargs: FakeResponse(status_code=401),
    )

    with pytest.raises(GenerationError, match="401") as error:
        generate_platform_image("prompt", tmp_path / "out", token_file=token_file)

    assert "copy(localStorage.token)" in str(error.value)
    assert "must-not-be-printed" not in str(error.value)
    assert not (tmp_path / "out").exists()


def test_platform_request_json_defaults_to_album_6202(monkeypatch, tmp_path):
    output = tmp_path / "generated.png"
    request_file = tmp_path / "request.json"
    request_file.write_text(
        json.dumps({"prompt": "prompt", "output_dir": str(tmp_path)}),
        encoding="utf-8",
    )
    captured = {}

    def fake_generate(prompt, output_dir, size, album_id):
        captured.update(
            prompt=prompt, output_dir=output_dir, size=size, album_id=album_id
        )
        return output

    monkeypatch.setattr(
        "lazycreat.platform_image.generate_platform_image", fake_generate
    )

    assert run_request(request_file) == output
    assert captured == {
        "prompt": "prompt",
        "output_dir": str(tmp_path),
        "size": "2304x1728",
        "album_id": 6202,
    }


def test_platform_image_cli_emits_machine_readable_path(monkeypatch, tmp_path, capsys):
    from lazycreat.cli import main

    output = tmp_path / "lazycreat-platform-test.png"
    request_file = tmp_path / "request.json"
    request_file.write_text(
        json.dumps({"prompt": "prompt", "output_dir": str(tmp_path)}),
        encoding="utf-8",
    )
    monkeypatch.setattr("lazycreat.platform_image.run_request", lambda _: output)

    assert main(["platform-image", "--request", str(request_file)]) == 0
    assert json.loads(capsys.readouterr().out) == {"path": str(output.resolve())}
