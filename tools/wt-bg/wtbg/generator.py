"""Generate background images via the LiteLLM gateway.

lazycreat (browser automation) was removed from the scheduled flow: it failed
every unattended run (hidden DOM duplicates, model ignoring size, GBK-mangled
diagnostics). The gateway honors size (verified 2304x1728) and needs no
browser session. lazycreat remains a standalone manual tool in tools/lazycreat.

Fallback chain: LiteLLM gateway first; when the gateway image models are
unavailable (e.g. temporarily taken down), the platform web API
(ai.solotopiax.com /api/image/generate, same gpt-image-2-azure backend,
2304x1728 verified 2026-09-04) is used instead. The platform token lives in
~/.solotopia_token (web login localStorage token); when it expires the error
message includes the browser-console command to fetch a fresh one.
"""

from __future__ import annotations

import base64
import os
import secrets
from pathlib import Path

import requests

from wtbg.keys import request_with_fallback

DEFAULT_BASE = "https://litellm.solotopia.net/v1"
DEFAULT_MODEL = "gpt-image-2"
DEFAULT_SIZE = "2304x1728"  # 2K landscape; gateway honors it (verified)

PLATFORM_API = "https://ai.solotopiax.com/api/image/generate"
PLATFORM_MODEL = "gpt-image-2-azure"
PLATFORM_USER_ID = 149
PLATFORM_ALBUM_ID = 4638
PLATFORM_TOKEN_FILE = Path("~/.solotopia_token")

TOKEN_EXPIRED_HINT = (
    "platform token 可能已过期：浏览器登录 ai.solotopiax.com → "
    "DevTools console 执行 copy(localStorage.token) → "
    "把剪贴板内容更新到 ~/.solotopia_token 后重试"
)


def _platform_token() -> str:
    path = PLATFORM_TOKEN_FILE.expanduser()
    if not path.exists():
        raise RuntimeError(f"未找到平台 token 文件：{path}（{TOKEN_EXPIRED_HINT}）")
    token = path.read_text(encoding="utf-8").strip()
    if not token:
        raise RuntimeError(f"平台 token 文件为空：{path}（{TOKEN_EXPIRED_HINT}）")
    return token


def _generate_via_platform(prompt: str, dest_dir: str, size: str) -> str:
    """Generate via the platform web API and save the returned image. Returns file name."""
    token = _platform_token()
    resp = requests.post(
        PLATFORM_API,
        json={
            "prompt": prompt,
            "model": PLATFORM_MODEL,
            "type": "text",
            "n": 1,
            "size": size,
            "user_id": PLATFORM_USER_ID,
            "album_id": PLATFORM_ALBUM_ID,
        },
        headers={"Authorization": f"Bearer {token}"},
        timeout=300,
    )
    if resp.status_code == 401:
        raise RuntimeError(f"平台返回 401（{TOKEN_EXPIRED_HINT}）")
    resp.raise_for_status()
    image_url = resp.json().get("image_url", "")
    if not image_url:
        raise RuntimeError(f"平台响应缺少 image_url：{resp.text[:200]}")

    image = requests.get(image_url, timeout=120)
    image.raise_for_status()
    dest = Path(dest_dir) / f"platform-{secrets.token_hex(4)}.png"
    dest.parent.mkdir(parents=True, exist_ok=True)
    dest.write_bytes(image.content)
    return dest.name


def generate_image(
    prompt: str,
    dest_dir: str,
    api_key: str | None = None,
    base_url: str = DEFAULT_BASE,
    model: str = DEFAULT_MODEL,
    size: str = DEFAULT_SIZE,
) -> str:
    body = {"model": model, "prompt": prompt, "n": 1, "size": size}

    def _call(k: str) -> requests.Response:
        return requests.post(
            f"{base_url}/images/generations",
            json=body,
            headers={"Authorization": f"Bearer {k}"},
            timeout=300,
        )

    try:
        resp = request_with_fallback(_call, [api_key] if api_key else None)
        b64 = resp.json()["data"][0]["b64_json"]
    except Exception:
        # LiteLLM 图像模型下架/网关失败 → 平台网页 API 兜底（同款 gpt-image-2 后端）
        return _generate_via_platform(prompt, dest_dir, size)
    dest = Path(dest_dir) / f"litellm-{secrets.token_hex(4)}.png"
    dest.parent.mkdir(parents=True, exist_ok=True)
    dest.write_bytes(base64.b64decode(b64))
    return dest.name
