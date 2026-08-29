import base64

import pytest

from wtbg.generator import generate_image


class _FakeResp:
    def __init__(self, payload):
        self._payload = payload

    def raise_for_status(self):
        pass

    def json(self):
        return self._payload


def test_generate_image_posts_default_body_and_writes_png(monkeypatch, tmp_path):
    captured = {}
    b64 = base64.b64encode(b"PNGDATA").decode()

    def fake_post(url, json=None, headers=None, timeout=None):
        captured.update(url=url, json=json, headers=headers, timeout=timeout)
        return _FakeResp({"data": [{"b64_json": b64}]})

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
        return _FakeResp({"data": [{"b64_json": b64}]})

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


def test_generate_image_requires_b64_payload(monkeypatch, tmp_path):
    def fake_post(url, json=None, headers=None, timeout=None):
        return _FakeResp({"data": []})

    monkeypatch.setattr("wtbg.generator.requests.post", fake_post)

    with pytest.raises((KeyError, IndexError)):
        generate_image("a dark starfield", str(tmp_path), "sk-test")
