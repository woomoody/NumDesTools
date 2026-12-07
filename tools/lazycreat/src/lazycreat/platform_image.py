"""Generate Nano Banana Pro images through ai.solotopiax.com's image API.

This platform-token integration is not a GPT/ChatGPT login fallback. wt-bg uses
it only after its primary LiteLLM image request fails.
"""

from __future__ import annotations

import io
import json
import math
import os
import re
import secrets
import time
from pathlib import Path
from urllib.parse import urljoin, urlsplit

import requests
from PIL import Image, UnidentifiedImageError

from lazycreat.errors import DownloadError, GenerationError

PLATFORM_ORIGIN = "https://ai.solotopiax.com"
PLATFORM_API = f"{PLATFORM_ORIGIN}/api/image/generate"
PLATFORM_MODEL = "gemini-3-pro-image"  # Nano Banana Pro, per platform model catalog
PLATFORM_USER_ID = 149
DEFAULT_ALBUM_ID = 6202
DEFAULT_SIZE = "2304x1728"  # 4:3 aspect ratio; rendered at Nano Pro 2K
PLATFORM_IMAGE_SIZE = "2K"
PLATFORM_OUTPUT_MIME_TYPE = "image/png"
PLATFORM_GENERATION_TIMEOUT_SECONDS = 15 * 60
PLATFORM_POLL_INTERVAL_SECONDS = 60
PLATFORM_MAX_POLL_INTERVAL_SECONDS = 86400
MAX_IMAGE_BYTES = 512 * 1024 * 1024
_IMAGE_SUFFIXES = {"PNG": ".png", "JPEG": ".jpg", "WEBP": ".webp"}
_SUPPORTED_ASPECT_RATIOS = {"1:1", "2:3", "3:2", "3:4", "4:3", "9:16", "16:9", "21:9"}
TOKEN_EXPIRED_HINT = (
    "平台 token 可能已过期：登录 ai.solotopiax.com，在 DevTools console 执行 "
    "copy(localStorage.token)，并更新 ~/.solotopia_token 后重试"
)


def _safe_response_detail(response: requests.Response) -> str:
    detail = getattr(response, "text", "") or ""
    detail = re.sub(r"Bearer\s+\S+", "Bearer <redacted>", detail, flags=re.IGNORECASE)
    detail = re.sub(
        r"\beyJ[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+",
        "<JWT redacted>",
        detail,
    )
    return detail[:500]


def _read_platform_token(token_file: Path | str | None = None) -> str:
    path = Path(
        token_file
        or os.environ.get("LAZYCREAT_PLATFORM_TOKEN_FILE", "~/.solotopia_token")
    ).expanduser()
    try:
        token = path.read_text(encoding="utf-8").strip()
    except FileNotFoundError as error:
        raise GenerationError(f"平台 token 文件不存在：{path}（{TOKEN_EXPIRED_HINT}）") from error
    except OSError as error:
        raise GenerationError(f"无法读取平台 token 文件：{path}（{error}）") from error
    if not token:
        raise GenerationError(f"平台 token 文件为空：{path}（{TOKEN_EXPIRED_HINT}）")
    return token


def _aspect_ratio(size: str) -> str:
    value = size.strip()
    if value in _SUPPORTED_ASPECT_RATIOS:
        return value
    match = re.fullmatch(r"(\d+)\s*[xX]\s*(\d+)", value)
    if not match:
        raise GenerationError(f"不支持的 Nano Pro 图片比例：{size}")
    width, height = (int(part) for part in match.groups())
    if width <= 0 or height <= 0:
        raise GenerationError(f"无效的图片尺寸：{size}")
    divisor = math.gcd(width, height)
    ratio = f"{width // divisor}:{height // divisor}"
    if ratio not in _SUPPORTED_ASPECT_RATIOS:
        raise GenerationError(f"平台不支持图片比例：{ratio}")
    return ratio


def _response_json(response: requests.Response, stage: str) -> dict:
    if response.status_code == 401:
        raise GenerationError(f"{stage}返回 401（{TOKEN_EXPIRED_HINT}）")
    if response.status_code == 429:
        retry_after = response.headers.get("Retry-After", "unspecified")[:128]
        raise GenerationError(f"{stage}返回 429；Retry-After: {retry_after!r}；已停止")
    try:
        response.raise_for_status()
        payload = response.json()
    except (requests.RequestException, ValueError) as error:
        detail = _safe_response_detail(response)
        suffix = f"；响应摘要：{detail}" if detail else ""
        raise GenerationError(f"{stage}失败：{error}{suffix}") from error
    if not isinstance(payload, dict):
        raise GenerationError(f"{stage}返回了无效 JSON")
    return payload


def _status_interval_seconds() -> int:
    raw = os.environ.get("LAZYCREAT_STATUS_INTERVAL_SECONDS", str(PLATFORM_POLL_INTERVAL_SECONDS))
    try:
        interval = int(raw)
    except ValueError as error:
        raise GenerationError(
            "LAZYCREAT_STATUS_INTERVAL_SECONDS 必须是 60..86400 的整数"
        ) from error
    if not PLATFORM_POLL_INTERVAL_SECONDS <= interval <= PLATFORM_MAX_POLL_INTERVAL_SECONDS:
        raise GenerationError("LAZYCREAT_STATUS_INTERVAL_SECONDS 必须是 60..86400 的整数")
    return interval


def _content_image_url(
    content_ids: list[object], headers: dict[str, str], poll_interval_seconds: int | None = None
) -> str:
    interval = (
        _status_interval_seconds() if poll_interval_seconds is None else poll_interval_seconds
    )
    pending = {str(content_id) for content_id in content_ids if str(content_id)}
    if not pending:
        raise GenerationError("平台响应缺少 image_url/content_ids")

    deadline = time.monotonic() + PLATFORM_GENERATION_TIMEOUT_SECONDS
    next_status_time = None
    completed: list[str] = []
    last_error = ""
    while pending and time.monotonic() < deadline:
        for content_id in tuple(pending):
            while next_status_time is not None:
                wait = next_status_time - time.monotonic()
                if wait <= 0:
                    break
                if next_status_time >= deadline:
                    break
                time.sleep(wait)
            if time.monotonic() >= deadline or (
                next_status_time is not None and next_status_time >= deadline
            ):
                break
            try:
                response = requests.get(
                    f"{PLATFORM_ORIGIN}/api/content/status/{content_id}",
                    headers=headers,
                    timeout=30,
                )
            except requests.RequestException as error:
                last_error = str(error)
                continue
            finally:
                next_status_time = time.monotonic() + interval
            status = _response_json(response, "查询 Nano Pro 生成状态")
            if status.get("status") == "completed":
                pending.remove(content_id)
                completed.append(content_id)
            elif status.get("status") == "failed":
                pending.remove(content_id)
                last_error = str(status.get("error") or "Nano Pro 图片生成失败")
        if pending and next_status_time is not None and next_status_time >= deadline:
            break

    if pending:
        detail = f"：{last_error}" if last_error else ""
        raise GenerationError(f"等待 Nano Pro 图片生成超时{detail}")
    if not completed:
        raise GenerationError(last_error or "Nano Pro 图片生成失败")

    for content_id in completed:
        response = requests.get(
            f"{PLATFORM_ORIGIN}/api/content/{content_id}",
            headers=headers,
            timeout=30,
        )
        content = _response_json(response, "读取 Nano Pro 图片地址")
        url = content.get("url")
        if isinstance(url, str) and url.strip():
            return url
    raise GenerationError("Nano Pro 任务完成，但平台没有返回图片地址")


def generate_platform_image(
    prompt: str,
    output_dir: Path | str,
    size: str = DEFAULT_SIZE,
    album_id: int = DEFAULT_ALBUM_ID,
    token_file: Path | str | None = None,
) -> Path:
    """Generate one Nano Banana Pro image and save it into ``output_dir``."""
    if not prompt.strip():
        raise GenerationError("平台图像生成 prompt 不能为空")
    if album_id <= 0:
        raise GenerationError("album_id 必须是正整数")

    interval = _status_interval_seconds()
    token = _read_platform_token(token_file)
    headers = {"Authorization": f"Bearer {token}"}
    body = {
        "prompt": prompt,
        "model": PLATFORM_MODEL,
        "type": "text",
        "n": 1,
        "size": _aspect_ratio(size),
        "user_id": PLATFORM_USER_ID,
        "album_id": album_id,
        "prompt_extend": True,
        "image_size": PLATFORM_IMAGE_SIZE,
        "output_mime_type": PLATFORM_OUTPUT_MIME_TYPE,
        "temperature": 1,
        "top_p": 0.95,
    }
    try:
        response = requests.post(PLATFORM_API, json=body, headers=headers, timeout=300)
    except requests.RequestException as error:
        raise GenerationError(f"平台图像生成请求失败：{error}") from error
    payload = _response_json(response, "平台 Nano Pro 图像生成")

    image_url = payload.get("image_url")
    if not isinstance(image_url, str) or not image_url.strip():
        content_ids = payload.get("content_ids")
        if not isinstance(content_ids, list):
            raise GenerationError("平台响应缺少 image_url/content_ids")
        image_url = _content_image_url(content_ids, headers, interval)
    image_url = urljoin(f"{PLATFORM_ORIGIN}/", image_url)

    download_headers = None
    if urlsplit(image_url).netloc == urlsplit(PLATFORM_ORIGIN).netloc:
        download_headers = headers
    try:
        image_response = requests.get(image_url, headers=download_headers, timeout=120)
        image_response.raise_for_status()
    except requests.RequestException as error:
        raise DownloadError(f"平台生成图下载失败：{error}") from error

    image_bytes = image_response.content
    if not image_bytes:
        raise DownloadError("平台生成图为空")
    if len(image_bytes) > MAX_IMAGE_BYTES:
        raise DownloadError("平台生成图超过 512 MiB 安全上限")
    try:
        with Image.open(io.BytesIO(image_bytes)) as image:
            image_format = image.format
            image.verify()
    except (UnidentifiedImageError, OSError, SyntaxError) as error:
        raise DownloadError(f"平台返回的内容不是可读取的图片：{error}") from error

    suffix = _IMAGE_SUFFIXES.get(image_format or "")
    if suffix is None:
        raise DownloadError(f"不支持的平台图片格式：{image_format or 'unknown'}")

    destination = Path(output_dir)
    destination.mkdir(parents=True, exist_ok=True)
    image_path = destination / f"lazycreat-platform-{secrets.token_hex(4)}{suffix}"
    image_path.write_bytes(image_bytes)
    return image_path


def run_request(request_path: Path | str) -> Path:
    """Run a JSON request used by the lazycreat CLI and wt-bg integration."""
    path = Path(request_path)
    try:
        request = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError) as error:
        raise GenerationError(f"无法读取平台图像请求文件：{error}") from error
    if not isinstance(request, dict):
        raise GenerationError("平台图像请求必须是 JSON 对象")

    prompt = request.get("prompt")
    output_dir = request.get("output_dir")
    size = request.get("size", DEFAULT_SIZE)
    album_id = request.get("album_id", DEFAULT_ALBUM_ID)
    if not isinstance(prompt, str):
        raise GenerationError("平台图像请求缺少字符串 prompt")
    if not isinstance(output_dir, str) or not output_dir.strip():
        raise GenerationError("平台图像请求缺少 output_dir")
    if not isinstance(size, str):
        raise GenerationError("平台图像请求的 size 必须是字符串")
    if isinstance(album_id, bool) or not isinstance(album_id, int):
        raise GenerationError("平台图像请求的 album_id 必须是整数")

    return generate_platform_image(prompt, output_dir, size, album_id)
