from __future__ import annotations

import base64
from pathlib import Path

import pytest
from playwright.async_api import TimeoutError as PlaywrightTimeoutError

from lazycreat.config import Config
from lazycreat.errors import DownloadError, GenerationError, LazycreatError
from lazycreat.models import AssetKind, GenerateRequest
from lazycreat.workflows import (
    _save_response,
    download_image,
    download_video,
    fill_request,
    generate_one,
)

_PNG_BYTES = base64.b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII="
)


class FakeLocator:
    def __init__(
        self,
        page: FakePage,
        selector: str,
        labels: list[str] | None = None,
        label: str | None = None,
    ) -> None:
        self.page = page
        self.selector = selector
        self.labels = labels if labels is not None else page.model_labels
        self.label = label

    @property
    def first(self) -> FakeLocator:
        return self

    @property
    def last(self) -> FakeLocator:
        return self

    async def count(self) -> int:
        if self.selector == "h3":
            return len(self.labels)
        if self.selector == "size-buttons":
            return len(self.labels)
        if self.selector == '[data-testid="image-generate"]':
            return int(self.page.generate_button_present)
        return 0

    async def all_text_contents(self) -> list[str]:
        return self.labels

    def filter(self, *, has_text: str | object) -> FakeLocator:
        if hasattr(has_text, "search"):
            matched = [label for label in self.labels if has_text.search(label)]
        else:
            matched = [label for label in self.labels if has_text in label]
        return FakeLocator(self.page, self.selector, matched)

    def locator(self, selector: str) -> FakeLocator:
        return FakeLocator(self.page, selector, [])

    def get_by_role(
        self, role: str, *, name: str | None = None, exact: bool = False
    ) -> FakeLocator:
        labels = (
            self.page.size_labels
            if name is None
            else ([name] if name in self.page.size_labels else [])
        )
        return FakeLocator(self.page, "size-buttons", labels, labels[-1] if labels else None)

    def nth(self, index: int) -> FakeLocator:
        return FakeLocator(self.page, self.selector, label=self.labels[index])

    async def click(self) -> None:
        if self.selector == '[data-testid="image-generate"]':
            self.page.generate_button_clicks += 1
            return
        if self.label is None and len(self.labels) == 1:
            self.page.clicked_labels.append(self.labels[0])
            return
        if self.label is None:
            raise AssertionError("a locator without a label must not be clicked")
        self.page.clicked_labels.append(self.label)

    async def fill(self, value: str) -> None:
        self.page.filled_values.append(value)

    async def is_disabled(self) -> bool:
        if self.selector != '[data-testid="image-generate"]':
            return False
        if len(self.page.generate_button_disabled_states) > 1:
            return self.page.generate_button_disabled_states.pop(0)
        return (
            self.page.generate_button_disabled_states[0]
            if self.page.generate_button_disabled_states
            else True
        )


class FakePage:
    def __init__(self, model_labels: list[str]) -> None:
        self.model_labels = model_labels
        self.size_labels = [
            "正方形 (1024x1024)",
            "横向 (1152x864)",
            "2K 正方形 (2048x2048)",
            "2K 横向 (2304x1728)",
            "2K 纵向 (1728x2304)",
        ]
        self.located_selectors: list[str] = []
        self.clicked_labels: list[str] = []
        self.filled_values: list[str] = []
        self.generate_button_present = False
        self.generate_button_clicks = 0
        self.generate_button_disabled_states: list[bool] = []
        self.expectation_timeouts: list[int] = []

    def locator(self, selector: str) -> FakeLocator:
        self.located_selectors.append(selector)
        return FakeLocator(self, selector)

    def get_by_label(self, name: str, *, exact: bool) -> FakeLocator:
        return FakeLocator(self, f"label:{name}", [])

    def get_by_role(
        self, role: str, *, name: str | None = None, exact: bool = False
    ) -> FakeLocator:
        labels = self.size_labels if name is None else ([name] if name in self.size_labels else [])
        return FakeLocator(self, "size-buttons", labels, labels[-1] if labels else None)


class FakeEnabledExpectation:
    def __init__(self, locator: FakeLocator) -> None:
        self.locator = locator

    async def to_be_enabled(self, *, timeout: int) -> None:
        self.locator.page.expectation_timeouts.append(timeout)
        for _ in range(len(self.locator.page.generate_button_disabled_states)):
            if not await self.locator.is_disabled():
                return
        raise PlaywrightTimeoutError("button stayed disabled")


class FakeResponse:
    ok = True
    status = 200
    headers = {"content-type": "image/png"}

    def __init__(self, body: bytes) -> None:
        self._body = body

    async def body(self) -> bytes:
        return self._body


class FakeRequest:
    def __init__(self, responses: list[FakeResponse]) -> None:
        self.responses = responses
        self.calls = 0

    async def get(self, url: str) -> FakeResponse:
        self.calls += 1
        return self.responses.pop(0)


class FakeImageLocator:
    @property
    def last(self) -> FakeImageLocator:
        return self

    async def wait_for(self, *, state: str, timeout: int) -> None:
        return None

    async def count(self) -> int:
        return 1

    def nth(self, index: int) -> FakeImageLocator:
        return self

    async def get_attribute(self, name: str) -> str:
        return "https://assets.example/image.png?preview=1"


class FakeDownloadPage:
    def __init__(self, responses: list[FakeResponse]) -> None:
        self.request = FakeRequest(responses)

    def locator(self, selector: str) -> FakeImageLocator:
        return FakeImageLocator()


def make_request(tmp_path: Path, model: str | None = None) -> GenerateRequest:
    return GenerateRequest(
        kind=AssetKind.IMAGE,
        prompt="a test prompt",
        model=model,
        output_dir=tmp_path,
    )


@pytest.mark.anyio
async def test_explicit_model_uses_exact_runtime_dom_label(tmp_path: Path) -> None:
    page = FakePage(["Model Pro", "Current Default"])

    await fill_request(page, make_request(tmp_path, "Model Pro"))

    assert page.clicked_labels == ["Model Pro"]


@pytest.mark.anyio
async def test_missing_explicit_model_fails_with_available_runtime_labels(tmp_path: Path) -> None:
    page = FakePage(["Model Pro", "Current Default"])

    with pytest.raises(LazycreatError) as error:
        await fill_request(page, make_request(tmp_path, "Model"))

    message = str(error.value)
    assert "Model" in message
    assert "Model Pro" in message
    assert "Current Default" in message
    assert page.clicked_labels == []


@pytest.mark.anyio
async def test_missing_model_leaves_website_model_selection_untouched(tmp_path: Path) -> None:
    page = FakePage(["Model Pro", "Current Default"])

    await fill_request(page, make_request(tmp_path))

    assert "h3" not in page.located_selectors
    assert page.clicked_labels == []
    assert page.filled_values == ["a test prompt"]


@pytest.mark.anyio
async def test_logical_2k_landscape_clicks_current_size_button(tmp_path: Path) -> None:
    page = FakePage(["Model Pro"])
    request = make_request(tmp_path)
    request = request.model_copy(update={"parameters": {"size": "2K Landscape"}})

    await fill_request(page, request)

    assert page.clicked_labels == ["2K 横向 (2304x1728)"]


@pytest.mark.anyio
@pytest.mark.parametrize(
    ("requested", "expected"),
    [
        ("2048x2048", "2K 正方形 (2048x2048)"),
        ("2304x1728", "2K 横向 (2304x1728)"),
        ("1728x2304", "2K 纵向 (1728x2304)"),
    ],
)
async def test_raw_size_maps_to_current_size_button(
    tmp_path: Path, requested: str, expected: str
) -> None:
    page = FakePage(["Model Pro"])
    request = make_request(tmp_path).model_copy(update={"parameters": {"size": requested}})

    await fill_request(page, request)

    assert page.clicked_labels == [expected]


@pytest.mark.anyio
async def test_unavailable_explicit_size_reports_available_size_labels(tmp_path: Path) -> None:
    page = FakePage(["Model Pro"])
    request = make_request(tmp_path).model_copy(update={"parameters": {"size": "4K Landscape"}})

    with pytest.raises(LazycreatError) as error:
        await fill_request(page, request)

    message = str(error.value)
    assert "4K Landscape" in message
    assert "2K 横向 (2304x1728)" in message
    assert page.clicked_labels == []


@pytest.mark.anyio
async def test_generate_one_waits_for_disabled_image_button_to_enable(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    page = FakePage(["Model Pro"])
    page.generate_button_present = True
    page.generate_button_disabled_states = [True, False]
    downloaded = tmp_path / "image-01.png"

    async def fake_download_image(page, output_dir, max_bytes, index):
        return downloaded

    monkeypatch.setattr("lazycreat.workflows.expect", FakeEnabledExpectation)
    monkeypatch.setattr("lazycreat.workflows.download_image", fake_download_image)

    result = await generate_one(make_request(tmp_path, "Model Pro"), page, tmp_path, 1, Config())

    assert result == downloaded
    assert page.generate_button_clicks == 1
    assert page.expectation_timeouts == [30_000]


@pytest.mark.anyio
async def test_generate_one_reports_disabled_button_state_after_timeout(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    page = FakePage(["Model Pro", "Current Default"])
    page.generate_button_present = True
    page.generate_button_disabled_states = [True]

    monkeypatch.setattr("lazycreat.workflows.expect", FakeEnabledExpectation)

    with pytest.raises(GenerationError) as error:
        await generate_one(make_request(tmp_path, "Model Pro"), page, tmp_path, 1, Config())

    message = str(error.value)
    assert "button_disabled=True" in message
    assert "Model Pro" in message
    assert "Current Default" in message
    assert "a test prompt" not in message
    assert page.generate_button_clicks == 0


@pytest.mark.anyio
async def test_invalid_image_bytes_are_rejected_before_writing(tmp_path: Path) -> None:
    destination = tmp_path / "image-01.png"

    with pytest.raises(DownloadError):
        await _save_response(FakeResponse(b"not an image"), destination, AssetKind.IMAGE, 100)

    assert not destination.exists()


@pytest.mark.anyio
async def test_image_download_retries_after_media_url_is_available(tmp_path: Path) -> None:
    page = FakeDownloadPage([FakeResponse(b"not an image"), FakeResponse(_PNG_BYTES)])

    result = await download_image(page, tmp_path, 100, 1)

    assert result.read_bytes() == _PNG_BYTES
    assert page.request.calls == 2


@pytest.mark.anyio
async def test_image_download_does_not_retry_http_429(tmp_path: Path) -> None:
    class RateLimitedResponse(FakeResponse):
        ok = False
        status = 429
        headers = {"retry-after": "180"}

    page = FakeDownloadPage([RateLimitedResponse(b""), FakeResponse(_PNG_BYTES)])

    with pytest.raises(DownloadError, match=r"429.*180"):
        await download_image(page, tmp_path, 100, 1)

    assert page.request.calls == 1
    assert not (tmp_path / "image-01.png").exists()


@pytest.mark.anyio
async def test_video_status_network_queries_use_configured_interval(tmp_path, monkeypatch):
    calls = []
    sleeps = []

    class Response:
        ok = True

        def __init__(self, payload):
            self.payload = payload

        async def json(self):
            return self.payload

    class Request:
        async def get(self, url):
            calls.append(url)
            status = "processing" if len(calls) == 1 else "completed"
            return Response({"status": status, "url": "https://example.invalid/video.mp4"})

    class Page:
        request = Request()

    async def fake_sleep(seconds):
        sleeps.append(seconds)

    async def fake_get_media(*args):
        return tmp_path / "video-01.mp4"

    monkeypatch.setenv("LAZYCREAT_STATUS_INTERVAL_SECONDS", "90")
    monkeypatch.setattr("lazycreat.workflows.anyio.sleep", fake_sleep)
    monkeypatch.setattr("lazycreat.workflows._get_media", fake_get_media)
    result = await download_video(Page(), Response({"id": "id-1"}), tmp_path, 100, 1, 1800)
    assert result == tmp_path / "video-01.mp4"
    assert len(calls) == 2
    assert sleeps == [90]


@pytest.mark.anyio
async def test_video_status_429_stops_without_retry(tmp_path):
    class Response:
        def __init__(self, ok, payload):
            self.ok = ok
            self.status = 200 if ok else 429
            self.headers = {"retry-after": "180"}
            self.payload = payload

        async def json(self):
            return self.payload

    class Request:
        def __init__(self):
            self.calls = 0

        async def get(self, url):
            self.calls += 1
            return Response(False, {})

    class Page:
        request = Request()

    with pytest.raises(LazycreatError, match=r"429.*180"):
        await download_video(Page(), Response(True, {"id": "id-1"}), tmp_path, 100, 1, 1800)
    assert Page.request.calls == 1


@pytest.mark.anyio
async def test_generation_and_download_failures_are_distinct() -> None:
    assert issubclass(GenerationError, LazycreatError)
    assert issubclass(DownloadError, LazycreatError)
