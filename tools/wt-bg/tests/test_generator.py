import base64

import pytest
import requests

from wtbg.generator import generate_image


class _FakeResp:
    def __init__(self, payload=None, status_code=200):
        self._payload = payload or {}
        self.status_code = status_code

    def raise_for_status(self):
        if self.status_code >= 400:
            raise requests.HTTPError(str(self.status_code), response=self)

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
    # LiteLLM 返回畸形响应（data 空）同样走 fallback；platform 缺 token 文件时
    # 必须报"未找到 token 文件"，绝不能读到真实 ~/.solotopia_token 发出真请求
    def fake_post(url, json=None, headers=None, timeout=None):
        return _FakeResp({"data": []})

    monkeypatch.setattr("wtbg.generator.requests.post", fake_post)
    monkeypatch.setattr(
        "wtbg.generator.PLATFORM_TOKEN_FILE", tmp_path / "no-such-token"
    )

    with pytest.raises(RuntimeError, match="未找到平台 token 文件"):
        generate_image("a dark starfield", str(tmp_path), "sk-test")


def test_generate_image_falls_back_to_platform_on_gateway_failure(
    monkeypatch, tmp_path
):
    captured = {}

    def fake_post(url, json=None, headers=None, timeout=None):
        # litellm 入口失败（模拟图像模型下架）→ platform 入口正常返回
        if "litellm" in url:
            return _FakeResp({}, status_code=404)
        captured["platform_url"] = url
        captured["platform_json"] = json
        captured["platform_headers"] = headers
        return _FakeResp({"image_url": "https://ai-assets.example/platform/out.png"})

    def fake_get(url, timeout=None):
        captured["download_url"] = url
        return _FakeBytesResp(b"PLATFORMPNG")

    monkeypatch.setattr("wtbg.generator.requests.post", fake_post)
    monkeypatch.setattr("wtbg.generator.requests.get", fake_get)
    monkeypatch.setattr(
        "wtbg.generator.PLATFORM_TOKEN_FILE", tmp_path / ".solotopia_token"
    )
    (tmp_path / ".solotopia_token").write_text("tok-abc", encoding="utf-8")

    name = generate_image("a dark starfield", str(tmp_path), "sk-test")

    assert captured["platform_url"] == "https://ai.solotopiax.com/api/image/generate"
    assert captured["platform_json"]["model"] == "gpt-image-2-azure"
    assert captured["platform_json"]["size"] == "2304x1728"
    assert captured["platform_headers"] == {"Authorization": "Bearer tok-abc"}
    assert captured["download_url"] == "https://ai-assets.example/platform/out.png"
    assert name.startswith("platform-") and name.endswith(".png")
    assert (tmp_path / name).read_bytes() == b"PLATFORMPNG"


def test_platform_fallback_401_mentions_token_refresh(monkeypatch, tmp_path):
    def fake_post(url, json=None, headers=None, timeout=None):
        status = 404 if "litellm" in url else 401
        return _FakeResp({}, status_code=status)

    monkeypatch.setattr("wtbg.generator.requests.post", fake_post)
    monkeypatch.setattr(
        "wtbg.generator.PLATFORM_TOKEN_FILE", tmp_path / ".solotopia_token"
    )
    (tmp_path / ".solotopia_token").write_text("expired", encoding="utf-8")

    with pytest.raises(RuntimeError, match="copy\\(localStorage\\.token\\)"):
        generate_image("a dark starfield", str(tmp_path), "sk-test")


class _FakeBytesResp:
    def __init__(self, content):
        self._content = content

    def raise_for_status(self):
        pass

    @property
    def content(self):
        return self._content
