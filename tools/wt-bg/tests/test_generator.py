import base64
from pathlib import Path

import pytest
import requests

from wtbg import generator
from wtbg.generator import generate_image


class FakeResponse:
    def __init__(self, payload=None, status_code=200):
        self.payload = payload or {}
        self.status_code = status_code

    def raise_for_status(self):
        if self.status_code >= 400:
            raise requests.HTTPError(str(self.status_code), response=self)

    def json(self):
        return self.payload


def test_generate_image_posts_default_body_and_writes_png(monkeypatch, tmp_path):
    captured = {}
    b64 = base64.b64encode(b"PNGDATA").decode()

    def fake_post(url, json=None, headers=None, timeout=None):
        captured.update(url=url, json=json, headers=headers, timeout=timeout)
        return FakeResponse({"data": [{"b64_json": b64}]})

    monkeypatch.setattr("wtbg.generator.requests.post", fake_post)

    name = generate_image("a dark starfield", str(tmp_path), "sk-test")

    assert captured["url"] == "https://litellm.solotopia.net/v1/images/generations"
    assert captured["json"] == {
        "model": "gpt-image-2",
        "prompt": "a dark starfield",
        "n": 1,
        "size": "2304x1728",
    }
    assert captured["headers"] == {"Authorization": "Bearer sk-test"}
    assert captured["timeout"] == 300
    assert name.startswith("litellm-") and name.endswith(".png")
    assert (tmp_path / name).read_bytes() == b"PNGDATA"


def test_generate_image_explicit_overrides(monkeypatch, tmp_path):
    captured = {}
    b64 = base64.b64encode(b"PNGDATA").decode()

    def fake_post(url, json=None, headers=None, timeout=None):
        captured.update(url=url, json=json)
        return FakeResponse({"data": [{"b64_json": b64}]})

    monkeypatch.setattr("wtbg.generator.requests.post", fake_post)

    name = generate_image(
        "a dark starfield",
        str(tmp_path),
        "sk-test",
        "https://gw",
        "gpt-image-2",
        "2048x2048",
    )

    assert captured["url"] == "https://gw/images/generations"
    assert captured["json"]["size"] == "2048x2048"
    assert name.startswith("litellm-")


def test_litellm_failure_delegates_to_lazycreat(monkeypatch, tmp_path):
    captured = {}

    def fake_post(url, json=None, headers=None, timeout=None):
        return FakeResponse(status_code=422)

    def fake_lazycreat(prompt, dest_dir, size):
        captured.update(prompt=prompt, dest_dir=dest_dir, size=size)
        image = tmp_path / "lazycreat-platform-test.png"
        image.write_bytes(b"PLATFORMPNG")
        return image.name

    monkeypatch.setattr("wtbg.generator.requests.post", fake_post)
    monkeypatch.setattr("wtbg.generator._generate_via_lazycreat", fake_lazycreat)

    name = generate_image("a dark starfield", str(tmp_path), "sk-test")

    assert captured == {
        "prompt": "a dark starfield",
        "dest_dir": str(tmp_path),
        "size": "2304x1728",
    }
    assert name == "lazycreat-platform-test.png"
    assert (tmp_path / name).read_bytes() == b"PLATFORMPNG"


def test_litellm_and_lazycreat_errors_are_both_reported(monkeypatch, tmp_path):
    def fake_post(url, json=None, headers=None, timeout=None):
        return FakeResponse(status_code=422)

    def fake_lazycreat(*args, **kwargs):
        raise RuntimeError("平台返回 401，token 已过期")

    monkeypatch.setattr("wtbg.generator.requests.post", fake_post)
    monkeypatch.setattr("wtbg.generator._generate_via_lazycreat", fake_lazycreat)

    with pytest.raises(RuntimeError, match="LiteLLM 图像生成失败") as error:
        generate_image("a dark starfield", str(tmp_path), "sk-test")

    assert "lazycreat 平台兜底也失败" in str(error.value)
    assert "401" in str(error.value)


def test_lazycreat_adapter_calls_platform_module_with_album_6202(monkeypatch, tmp_path):
    lazycreat_source = Path(__file__).resolve().parents[2] / "lazycreat" / "src"
    monkeypatch.setattr(generator, "LAZYCREAT_SOURCE_DIR", lazycreat_source)
    monkeypatch.syspath_prepend(str(lazycreat_source))

    from lazycreat import platform_image

    captured = {}

    def fake_platform_image(prompt, output_dir, size, album_id=6202):
        captured.update(
            prompt=prompt, output_dir=output_dir, size=size, album_id=album_id
        )
        path = Path(output_dir) / "lazycreat-platform-test.png"
        path.write_bytes(b"platform")
        return path

    monkeypatch.setattr(
        platform_image, "generate_platform_image", fake_platform_image
    )

    filename = generator._generate_via_lazycreat(
        "dark wallpaper", str(tmp_path), "2304x1728"
    )

    assert captured == {
        "prompt": "dark wallpaper",
        "output_dir": str(tmp_path),
        "size": "2304x1728",
        "album_id": 6202,
    }
    assert filename == "lazycreat-platform-test.png"
