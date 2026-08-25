"""Tests for wtbg.phash — perceptual hash similarity for dedupe."""

from pathlib import Path
from PIL import Image

from wtbg.phash import phash, hamming_distance, are_similar


def _make_image(path: Path, color, size=(32, 32), vary=0, seed=0):
    """Create an image file. With vary>0, adds per-pixel noise (texture) so
    pHash has real structure to hash — solid-color images produce degenerate
    hashes (all-0 DCT) that don't reflect real wallpaper diversity."""
    import random

    random.seed(seed)
    img = Image.new("RGB", size)
    px = img.load()
    for y in range(size[1]):
        for x in range(size[0]):
            if vary == 0:
                px[x, y] = color
            else:
                px[x, y] = tuple(
                    max(0, min(255, c + random.randint(-vary, vary))) for c in color
                )
    path.parent.mkdir(parents=True, exist_ok=True)
    img.save(path)


def test_phash_returns_string(tmp_path):
    p = tmp_path / "a.png"
    _make_image(p, (10, 10, 10))
    h = phash(str(p))
    assert isinstance(h, str)
    # pHash of a 32x32 image → 8x8 = 64 bits = 16 hex chars
    assert len(h) == 16
    assert all(c in "0123456789abcdef" for c in h)


def test_phash_identical_images_same_hash(tmp_path):
    a = tmp_path / "a.png"
    b = tmp_path / "b.png"
    _make_image(a, (30, 60, 90))
    _make_image(b, (30, 60, 90))
    assert phash(str(a)) == phash(str(b))


def test_phash_similar_images_similar_hash(tmp_path):
    """Two near-identical textured images (slightly different base colors, same
    noise pattern) should have hashes that differ in only a few bits."""
    a = tmp_path / "a.png"
    b = tmp_path / "b.png"
    _make_image(a, (30, 60, 90), size=(64, 64), vary=12, seed=1)
    _make_image(b, (35, 65, 95), size=(64, 64), vary=12, seed=1)  # same texture, close color
    d = hamming_distance(phash(str(a)), phash(str(b)))
    assert d <= 10  # similar → few differing bits


def test_phash_different_images_large_distance(tmp_path):
    """A solid dark image and a bright checkerboard have very different hashes."""
    dark = tmp_path / "dark.png"
    bright = tmp_path / "bright.png"
    _make_image(dark, (5, 5, 5), size=(64, 64))
    # checkerboard via PIL
    cb = Image.new("RGB", (64, 64))
    px = cb.load()
    for y in range(64):
        for x in range(64):
            px[x, y] = (255, 255, 255) if (x + y) % 2 == 0 else (0, 0, 0)
    bright.parent.mkdir(parents=True, exist_ok=True)
    cb.save(bright)
    d = hamming_distance(phash(str(dark)), phash(str(bright)))
    assert d > 20  # very different


def test_hamming_distance_same_hash_is_zero():
    assert hamming_distance("abc0", "abc0") == 0


def test_hamming_distance_one_bit_diff():
    # "0" vs "1" in the last hex digit → 1 differing bit
    assert hamming_distance("0000", "0001") == 1


def test_hamming_distance_unequal_length_raises():
    import pytest

    with pytest.raises(ValueError):
        hamming_distance("abc", "abcd")


def test_are_similar_within_threshold(tmp_path):
    a = tmp_path / "a.png"
    b = tmp_path / "b.png"
    _make_image(a, (30, 60, 90), size=(64, 64), vary=12, seed=1)
    _make_image(b, (32, 62, 92), size=(64, 64), vary=12, seed=1)
    assert are_similar(phash(str(a)), phash(str(b)), threshold=8)


def test_are_similar_beyond_threshold(tmp_path):
    a = tmp_path / "a.png"
    b = tmp_path / "b.png"
    _make_image(a, (5, 5, 5), size=(64, 64))
    cb = Image.new("RGB", (64, 64))
    px = cb.load()
    for y in range(64):
        for x in range(64):
            px[x, y] = (255, 255, 255) if (x + y) % 2 == 0 else (0, 0, 0)
    cb.save(b)
    assert not are_similar(phash(str(a)), phash(str(b)), threshold=8)
