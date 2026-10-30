import io
import json

import pytest
from PIL import Image

from lazycreat.errors import GenerationError
from lazycreat.platform_image import generate_platform_image, run_request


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
