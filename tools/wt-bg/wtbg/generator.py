"""Generate WT backgrounds through LiteLLM, then lazycreat's platform API."""

from __future__ import annotations

import base64
import os
import re
import secrets
import sys
from pathlib import Path

import requests

from wtbg.keys import request_with_fallback

DEFAULT_BASE = "https://litellm.solotopia.net/v1"
DEFAULT_MODEL = "gpt-image-2"
DEFAULT_SIZE = "2304x1728"  # 2K landscape; gateway honors it (verified)
_DEFAULT_LAZYCREAT_SOURCE = (
    Path(__file__).resolve().parents[2] / "lazycreat" / "src"
)
LAZYCREAT_SOURCE_DIR = Path(
    os.environ.get("LAZYCREAT_SOURCE_DIR", str(_DEFAULT_LAZYCREAT_SOURCE))
)


def _safe_error(error: Exception) -> str:
    detail = re.sub(r"Bearer\s+\S+", "Bearer <redacted>", str(error), flags=re.IGNORECASE)
    detail = re.sub(r"\bsk-[A-Za-z0-9_-]+", "sk-<redacted>", detail)
    return detail[:600]


def _generate_via_lazycreat(prompt: str, dest_dir: str, size: str) -> str:
    # Import in-process: scheduled wt-bg runs under pythonw and must not spawn a console.
    source_dir = LAZYCREAT_SOURCE_DIR.resolve()
    if not source_dir.is_dir():
        raise RuntimeError(f"lazycreat 源码目录不存在：{source_dir}")
    source = str(source_dir)
    if source not in sys.path:
        sys.path.insert(0, source)

    try:
        from lazycreat.platform_image import generate_platform_image
    except ImportError as error:
        raise RuntimeError(f"无法加载 lazycreat 平台图像生成模块：{error}") from error

    image_path = generate_platform_image(prompt, dest_dir, size=size)
    if not image_path.is_file():
        raise RuntimeError("lazycreat 返回成功，但生成文件不存在")
    return image_path.name


def generate_image(
    prompt: str,
    dest_dir: str,
    api_key: str | None = None,
    base_url: str = DEFAULT_BASE,
    model: str = DEFAULT_MODEL,
    size: str = DEFAULT_SIZE,
) -> str:
    body = {"model": model, "prompt": prompt, "n": 1, "size": size}

    def _call(key: str) -> requests.Response:
        return requests.post(
            f"{base_url}/images/generations",
            json=body,
            headers={"Authorization": f"Bearer {key}"},
            timeout=300,
        )

    try:
        response = request_with_fallback(_call, [api_key] if api_key else None)
        image_data = response.json()["data"][0]["b64_json"]
        image_bytes = base64.b64decode(image_data, validate=True)
        if not image_bytes:
            raise ValueError("LiteLLM returned an empty image")
    except Exception as litellm_error:  # noqa: BLE001 - any gateway failure triggers fallback
        try:
            return _generate_via_lazycreat(prompt, dest_dir, size)
        except Exception as lazycreat_error:
            message = (
                f"LiteLLM 图像生成失败（{_safe_error(litellm_error)}）；"
                f"lazycreat 平台兜底也失败（{_safe_error(lazycreat_error)}）"
            )
            raise RuntimeError(message) from lazycreat_error

    destination = Path(dest_dir) / f"litellm-{secrets.token_hex(4)}.png"
    destination.parent.mkdir(parents=True, exist_ok=True)
    destination.write_bytes(image_bytes)
    return destination.name
