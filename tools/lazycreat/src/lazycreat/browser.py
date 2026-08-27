from __future__ import annotations

import os
import subprocess
from dataclasses import dataclass
from pathlib import Path

import anyio
from playwright.async_api import (
    Browser,
    Page,
    Playwright,
    async_playwright,
)
from playwright.async_api import (
    Error as PlaywrightError,
)
from playwright.async_api import (
    TimeoutError as PlaywrightTimeoutError,
)

from .config import Config
from .errors import AuthenticationRequiredError, BrowserConnectionError


@dataclass(slots=True)
class BrowserSession:
    playwright: Playwright
    browser: Browser
    page: Page
    owns_page: bool

    async def close(self) -> None:
        if self.owns_page and not self.page.is_closed():
            await self.page.close()
        await self.playwright.stop()


def build_endpoint(port: int) -> str:
    return f"http://127.0.0.1:{port}"


def lock_path(profile: Path) -> Path:
    return profile.with_suffix(".lazycreat.lock")


def _acquire_lock(profile: Path) -> int:
    path = lock_path(profile)
    try:
        return os.open(path, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
    except FileExistsError as exc:
        raise BrowserConnectionError(f"lazycreat Chrome 启动锁已被占用：{path}") from exc


def _release_lock(profile: Path, handle: int) -> None:
    os.close(handle)
    lock_path(profile).unlink(missing_ok=True)


def _start_chrome(config: Config) -> int:
    if not config.chrome_path.is_file():
        raise BrowserConnectionError(f"找不到 Chrome：{config.chrome_path}")
    config.chrome_profile.mkdir(parents=True, exist_ok=True)
    handle = _acquire_lock(config.chrome_profile)
    subprocess.Popen(
        [
            str(config.chrome_path),
            f"--remote-debugging-port={config.cdp_port}",
            f"--user-data-dir={config.chrome_profile}",
            "--start-minimized",
            "https://ai.solotopiax.com",
        ],
        creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
    )
    return handle


async def connect_to_cdp_with_retry(playwright: Playwright, endpoint: str) -> Browser:
    for attempt in range(240):
        try:
            return await playwright.chromium.connect_over_cdp(endpoint, timeout=1_000)
        except (PlaywrightError, PlaywrightTimeoutError, OSError):
            if attempt == 239:
                raise BrowserConnectionError(f"连接 CDP 超时：{endpoint}")
            await anyio.sleep(0.25)
    raise BrowserConnectionError(f"连接 CDP 超时：{endpoint}")


async def connect(config: Config, route: str) -> BrowserSession:
    playwright = await async_playwright().start()
    endpoint = config.cdp_endpoint
    try:
        browser = await playwright.chromium.connect_over_cdp(endpoint, timeout=2_000)
    except (PlaywrightError, PlaywrightTimeoutError, OSError):
        lock_handle: int | None = None
        try:
            lock_handle = _start_chrome(config)
            browser = await connect_to_cdp_with_retry(playwright, endpoint)
            _release_lock(config.chrome_profile, lock_handle)
            lock_handle = None
        except BrowserConnectionError:
            if lock_handle is not None:
                _release_lock(config.chrome_profile, lock_handle)
            await playwright.stop()
            raise
    except Exception as exc:  # noqa: BLE001
        await playwright.stop()
        raise BrowserConnectionError(f"无法连接独立浏览器 CDP：{endpoint}") from exc

    pages = [page for context in browser.contexts for page in context.pages]
    matching = next((page for page in pages if route in page.url), None)
    if matching is None:
        if not browser.contexts:
            await playwright.stop()
            raise BrowserConnectionError("CDP 浏览器没有可用的浏览器上下文")
        matching = await browser.contexts[0].new_page()
        await matching.goto(f"https://ai.solotopiax.com{route}", wait_until="domcontentloaded")
    if "/login" in matching.url or await matching.get_by_text("登录").count():
        await playwright.stop()
        raise AuthenticationRequiredError("请在专用 lazycreat profile 中手动登录")
    return BrowserSession(playwright, browser, matching, False)
