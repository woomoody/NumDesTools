from pathlib import Path

import pytest

from lazycreat.models import AssetKind, GenerateRequest


def test_request_supports_multiple_reference_images(tmp_path: Path) -> None:
    refs = [tmp_path / "a.png", tmp_path / "b.webp"]
    for ref in refs:
        ref.write_bytes(b"image")

    request = GenerateRequest(
        kind=AssetKind.IMAGE,
        prompt="test",
        reference_images=refs,
        output_dir=tmp_path / "out",
    )

    assert request.reference_images == refs


def test_reference_image_size_is_limited(tmp_path: Path) -> None:
    ref = tmp_path / "large.png"
    ref.write_bytes(b"x" * (10 * 1024 * 1024 + 1))

    with pytest.raises(ValueError, match="超过 10MB"):
        GenerateRequest(
            kind=AssetKind.IMAGE, prompt="test", reference_images=[ref], output_dir=tmp_path
        )
