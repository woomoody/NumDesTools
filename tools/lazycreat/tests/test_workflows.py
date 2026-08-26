from __future__ import annotations

import base64
from pathlib import Path

import pytest

from lazycreat.errors import DownloadError, GenerationError, LazycreatError
from lazycreat.models import AssetKind, GenerateRequest
from lazycreat.workflows import _save_response, download_image, fill_request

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
        return 0

    async def all_text_contents(self) -> list[str]:
        return self.labels

    def filter(self, *, has_text: str) -> FakeLocator:
        return FakeLocator(
            self.page,
            self.selector,
            [label for label in self.labels if has_text in label],
        )

    def nth(self, index: int) -> FakeLocator:
        return FakeLocator(self.page, self.selector, label=self.labels[index])

    async def click(self) -> None:
        if self.label is None and len(self.labels) == 1:
            self.page.clicked_labels.append(self.labels[0])
            return
        if self.label is None:
            raise AssertionError("a locator without a label must not be clicked")
        self.page.clicked_labels.append(self.label)

    async def fill(self, value: str) -> None:
        self.page.filled_values.append(value)


class FakePage:
    def __init__(self, model_labels: list[str]) -> None:
        self.model_labels = model_labels
        self.located_selectors: list[str] = []
        self.clicked_labels: list[str] = []
        self.filled_values: list[str] = []

    def locator(self, selector: str) -> FakeLocator:
        self.located_selectors.append(selector)
        return FakeLocator(self, selector)

    def get_by_text(self, text: str, *, exact: bool) -> FakeLocator:
        labels = [label for label in self.model_labels if label == text] if exact else []
        return FakeLocator(self, "text", labels, labels[-1] if labels else None)

    def get_by_label(self, name: str, *, exact: bool) -> FakeLocator:
        return FakeLocator(self, f"label:{name}", [])

    def get_by_role(self, role: str, *, name: str, exact: bool) -> FakeLocator:
        return FakeLocator(self, f"role:{role}:{name}", [])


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
async def test_generation_and_download_failures_are_distinct() -> None:
    assert issubclass(GenerationError, LazycreatError)
    assert issubclass(DownloadError, LazycreatError)
