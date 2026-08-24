from dataclasses import dataclass

from playwright.async_api import Browser, Page, async_playwright

from .errors import BrowserConnectionError


@dataclass
class BrowserSession:
    playwright: object
    browser: Browser
    page: Page
    owns_page: bool

    async def close(self) -> None:
        if self.owns_page and not self.page.is_closed():
            await self.page.close()
        await self.playwright.stop()


async def connect(endpoint: str, route: str) -> BrowserSession:
    playwright = await async_playwright().start()
    try:
        browser = await playwright.chromium.connect_over_cdp(endpoint)
    except Exception as exc:
        await playwright.stop()
        raise BrowserConnectionError(f"无法连接独立浏览器 CDP：{endpoint}") from exc

    pages = [page for context in browser.contexts for page in context.pages]
    matching = next((page for page in pages if route in page.url), None)
    if matching is not None:
        return BrowserSession(playwright, browser, matching, False)

    if not browser.contexts:
        await playwright.stop()
        raise BrowserConnectionError("CDP 浏览器没有可用的浏览器上下文")
    page = await browser.contexts[0].new_page()
    await page.goto(f"https://ai.solotopiax.com/{route}", wait_until="domcontentloaded")
    return BrowserSession(playwright, browser, page, True)
