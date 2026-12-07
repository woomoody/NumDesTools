from __future__ import annotations

import json
import re
from dataclasses import dataclass
from io import BytesIO
from pathlib import Path
from urllib.parse import urlsplit, urlunsplit

import anyio
from PIL import Image, UnidentifiedImageError
from playwright.async_api import APIResponse, Locator, Page, expect
from playwright.async_api import Error as PlaywrightError
from playwright.async_api import TimeoutError as PlaywrightTimeoutError

from .config import Config
from .errors import DownloadError, GenerationError, LazycreatError, RateLimitedDownloadError
from .models import AssetKind, GenerateRequest
from .output import make_run_dir
from .platform_image import _status_interval_seconds

_IMAGE_SIZE_LABELS = {
    "2K": "2K 横向 (2304x1728)",
    "2K Landscape": "2K 横向 (2304x1728)",
    "2048x2048": "2K 正方形 (2048x2048)",
    "2304x1728": "2K 横向 (2304x1728)",
    "1728x2304": "2K 纵向 (1728x2304)",
    "2K Square": "2K 正方形 (2048x2048)",
    "2K Portrait": "2K 纵向 (1728x2304)",
}
# 尺寸按钮的标签都以 "(宽x高)" 结尾，页面其他按钮（数量/格式/图例等）不含该形态。
# 页面存在隐藏的重复区块，get_by_role 默认排除隐藏元素，因此页面级查找只会命中可见按钮。
_SIZE_LABEL_PATTERN = re.compile(r"\(\d+x\d+\)$")


@dataclass(frozen=True, slots=True)
class StatusResult:
    status: str
    progress: int
    url: str | None


def strip_preview_query(url: str) -> str:
    parts = urlsplit(url)
    return urlunsplit((parts.scheme, parts.netloc, parts.path, "", ""))


def parse_status(payload: dict[str, str | int | None]) -> StatusResult:
    status = payload.get("status")
    progress = payload.get("progress", 0)
    url = payload.get("url")
    if not isinstance(status, str) or status not in {"processing", "completed"}:
        raise LazycreatError(f"视频状态无效：{json.dumps(payload, ensure_ascii=False)}")
    if not isinstance(progress, int) or not 0 <= progress <= 100:
        raise LazycreatError("视频状态进度无效")
    if url is not None and not isinstance(url, str):
        raise LazycreatError("视频状态 URL 无效")
    return StatusResult(status, progress, url)


async def fill_request(page: Page, request: GenerateRequest) -> None:
    if request.reference_images:
        await page.locator('input[type="file"]').first.set_input_files(
            [str(path) for path in request.reference_images]
        )
    prompt = page.locator(
        {
            AssetKind.IMAGE: '[data-testid="image-prompt"]',
            AssetKind.VIDEO: '[data-testid="video-prompt"]',
            AssetKind.VOICE: '[data-testid="voice-prompt"]',
        }[request.kind]
    ).first
    if await prompt.count() == 0:
        prompt = page.locator("textarea").first
    await prompt.fill(request.prompt)
    if request.model is not None:
        labels = await page.locator("h3").all_text_contents()
        model_index = next(
            (index for index, label in enumerate(labels) if label.strip() == request.model),
            None,
        )
        if model_index is None:
            available = ", ".join(label.strip() for label in labels if label.strip()) or "无"
            raise LazycreatError(f"未找到请求的模型标签：{request.model}；可用标签：{available}")
        await page.locator("h3").nth(model_index).click()
    for name, value in request.parameters.items():
        if request.kind is AssetKind.IMAGE and name == "size":
            size = _IMAGE_SIZE_LABELS.get(str(value), str(value))
            option = page.get_by_role("button", name=size, exact=True).first
            if await option.count() == 0:
                candidates = page.get_by_role("button").filter(has_text=_SIZE_LABEL_PATTERN)
                available = ", ".join(await candidates.all_text_contents()) or "无"
                raise LazycreatError(f"未找到请求的图片尺寸：{value}；可用尺寸：{available}")
            await option.click()
            continue
        control = page.get_by_label(name, exact=True).first
        if await control.count():
            await control.fill(str(value))
            continue
        option = page.get_by_role("button", name=str(value), exact=True).last
        if await option.count():
            await option.click()


async def _save_response(
    response: APIResponse, destination: Path, kind: AssetKind, max_bytes: int
) -> Path:
    if not response.ok:
        if response.status == 429:
            retry_after = response.headers.get("retry-after", "unspecified")[:128]
            raise RateLimitedDownloadError(
                f"下载 {kind.value} 失败：HTTP 429；Retry-After: {retry_after}"
            )
        raise DownloadError(f"下载 {kind.value} 失败：HTTP {response.status}")
    content_type = response.headers.get("content-type", "").split(";", 1)[0].lower()
    allowed = {
        AssetKind.IMAGE: {"image/png", "image/jpeg", "image/webp"},
        AssetKind.VIDEO: {"video/mp4", "video/webm", "application/octet-stream"},
        AssetKind.VOICE: {"audio/mpeg", "audio/mp4", "audio/ogg", "audio/wav", "audio/x-wav"},
    }[kind]
    if content_type not in allowed:
        raise DownloadError(f"下载内容类型不受支持：{content_type or '未知'}")
    body = await response.body()
    if not body or len(body) > max_bytes:
        raise DownloadError(f"下载内容大小无效：{len(body)} bytes")
    if kind is AssetKind.IMAGE:
        try:
            with Image.open(BytesIO(body)) as image:
                image.verify()
        except (UnidentifiedImageError, OSError) as exc:
            raise DownloadError("下载图片内容不是有效图像") from exc
    destination.write_bytes(body)
    return destination


async def _get_media(
    page: Page, url: str, destination: Path, kind: AssetKind, max_bytes: int
) -> Path:
    try:
        response = await page.request.get(url)
    except PlaywrightError as exc:
        raise DownloadError(f"下载 {kind.value} 失败：{exc}") from exc
    return await _save_response(response, destination, kind, max_bytes)


async def download_image(page: Page, output_dir: Path, max_bytes: int, index: int) -> Path:
    try:
        await page.locator('button[title="下载图片"]').last.wait_for(
            state="attached", timeout=300_000
        )
    except PlaywrightTimeoutError as exc:
        raise GenerationError("等待图片生成结果超时") from exc
    images = page.locator("img[src]")
    for image_index in range(await images.count() - 1, -1, -1):
        source = await images.nth(image_index).get_attribute("src")
        if source and not source.startswith("data:"):
            original = strip_preview_query(source)
            for attempt in range(3):
                try:
                    return await _get_media(
                        page,
                        original,
                        output_dir / f"image-{index:02d}.png",
                        AssetKind.IMAGE,
                        max_bytes,
                    )
                except RateLimitedDownloadError:
                    raise
                except DownloadError:
                    if attempt == 2:
                        raise
                    await anyio.sleep(1)
    raise GenerationError("图片生成完成但没有原始媒体地址")


def video_task_ids(payload: object) -> list[str]:
    if not isinstance(payload, dict):
        return []
    candidates = [payload.get("id"), payload.get("ids"), payload.get("content_ids")]
    for candidate in candidates:
        if isinstance(candidate, (str, int)):
            return [str(candidate)]
        if isinstance(candidate, list):
            ids = [str(value) for value in candidate if isinstance(value, (str, int))]
            if ids:
                return ids
    return []


async def download_video(
    page: Page, response: APIResponse, output_dir: Path, max_bytes: int, index: int, timeout: int,
    poll_interval_seconds: int | None = None,
) -> Path:
    interval = (
        _status_interval_seconds() if poll_interval_seconds is None else poll_interval_seconds
    )
    if not response.ok:
        raise LazycreatError(f"视频任务提交失败：HTTP {response.status}")
    payload = await response.json()
    task_ids = video_task_ids(payload)
    if not task_ids:
        raise LazycreatError("视频任务响应缺少 id")
    task_id = task_ids[0]
    with anyio.fail_after(timeout):
        while True:
            status_response = await page.request.get(
                f"https://ai.solotopiax.com/api/content/status/{task_id}"
            )
            if not status_response.ok:
                if status_response.status == 429:
                    retry_after = status_response.headers.get("retry-after", "unspecified")[:128]
                    raise LazycreatError(
                        f"视频状态查询失败：HTTP 429；Retry-After: {retry_after!r}；已停止"
                    )
                raise LazycreatError(f"视频状态查询失败：HTTP {status_response.status}")
            status_payload = await status_response.json()
            if not isinstance(status_payload, dict):
                raise LazycreatError("视频状态响应不是对象")
            status = parse_status(status_payload)
            if status.status == "completed":
                if status.url is None:
                    raise LazycreatError("视频已完成但没有媒体地址")
                return await _get_media(
                    page,
                    status.url,
                    output_dir / f"video-{index:02d}.mp4",
                    AssetKind.VIDEO,
                    max_bytes,
                )
            await anyio.sleep(interval)


async def download_voice(page: Page, output_dir: Path, max_bytes: int, index: int) -> Path:
    audio = page.locator("audio[src]").last
    try:
        await audio.wait_for(state="attached", timeout=300_000)
        source = await audio.get_attribute("src")
    except PlaywrightTimeoutError as exc:
        raise LazycreatError("等待语音生成超时") from exc
    if not source:
        raise LazycreatError("语音生成完成但没有音频地址")
    return await _get_media(
        page, source, output_dir / f"voice-{index:02d}.mp3", AssetKind.VOICE, max_bytes
    )


async def _image_button_diagnostic(page: Page, button: Locator) -> str:
    labels = [
        label.strip() for label in await page.locator("h3").all_text_contents() if label.strip()
    ]
    disabled = await button.is_disabled()
    return f"button_disabled={disabled}; model_labels={', '.join(labels) or '无'}"


async def generate_one(
    request: GenerateRequest, page: Page, output_dir: Path, index: int, config: Config
) -> Path:
    await fill_request(page, request)
    button = page.locator(
        {
            AssetKind.IMAGE: '[data-testid="image-generate"]',
            AssetKind.VIDEO: '[data-testid="video-generate"]',
            AssetKind.VOICE: '[data-testid="voice-generate"]',
        }[request.kind]
    ).first
    if await button.count() == 0:
        raise LazycreatError(f"未找到 {request.kind.value} 生成控件")
    match request.kind:
        case AssetKind.IMAGE:
            try:
                await expect(button).to_be_enabled(timeout=30_000)
            except PlaywrightTimeoutError as exc:
                diagnostic = await _image_button_diagnostic(page, button)
                raise GenerationError(f"图片生成按钮在 30 秒内未启用：{diagnostic}") from exc
            await button.click()
            return await download_image(page, output_dir, config.download_max_bytes, index)
        case AssetKind.VIDEO:
            interval = _status_interval_seconds()
            async with page.expect_response(
                lambda response: "/api/video/generate" in response.url
            ) as event:
                await button.click()
            return await download_video(
                page,
                await event.value,
                output_dir,
                config.download_max_bytes,
                index,
                config.generation_timeout_sec,
                interval,
            )
        case AssetKind.VOICE:
            await button.click()
            return await download_voice(page, output_dir, config.download_max_bytes, index)


async def generate(request: GenerateRequest, page: Page, config: Config) -> list[Path]:
    output_dir = make_run_dir(request.output_dir, request.kind.value)
    results: list[Path] = []
    for index in range(request.count):
        result = await generate_one(request, page, output_dir, index + 1, config)
        results.append(result)
        print(f"已串行完成第 {index + 1}/{request.count} 个：{result}")
    return results
