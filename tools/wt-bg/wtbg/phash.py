"""Perceptual hash (pHash) for finding near-duplicate images.

Uses a simplified DCT-based pHash: resize to 32x32 grayscale, compute the
2D DCT, take the top-left 8x8 low-frequency block (skipping the DC term),
and threshold against the median → a 64-bit hash as a hex string.

Two near-identical images produce hashes that differ in only a few bits
(small Hamming distance); genuinely different images differ in many bits.

Only depends on Pillow (already in pyproject). No imagehash dependency.
"""

from __future__ import annotations
import math
from functools import lru_cache
from pathlib import Path

from PIL import Image

_HASH_BITS = 8  # 8x8 = 64-bit hash


def phash(path: str, hash_size: int = _HASH_BITS) -> str:
    """Compute the perceptual hash of an image file as a hex string.

    Returns a hex string of length 2*hash_size*hash_size/4
    (64 bits → 16 hex chars for the default 8x8).
    """
    img = Image.open(path).convert("L").resize(
        (hash_size * 4, hash_size * 4), Image.LANCZOS
    )
    pixels = list(img.get_flattened_data() if hasattr(img, "get_flattened_data") else img.getdata())
    w = h = hash_size * 4
    dct = _dct2d(pixels, w, h)
    # Take the top-left hash_size x hash_size block (low frequencies).
    lowfreq = [dct[r * w + c] for r in range(hash_size) for c in range(hash_size)]
    # Threshold against the median (excluding the DC term at [0,0], which is
    # just overall brightness and not useful for structure).
    values = sorted(lowfreq[1:])
    median = values[len(values) // 2]
    bits = [1 if v > median else 0 for v in lowfreq]
    # Pack 64 bits → 16 hex chars.
    return _bits_to_hex(bits)


def hamming_distance(a: str, b: str) -> int:
    """Bit-level Hamming distance between two equal-length hex hash strings."""
    if len(a) != len(b):
        raise ValueError(f"hash length mismatch: {len(a)} vs {len(b)}")
    n1 = int(a, 16)
    n2 = int(b, 16)
    return bin(n1 ^ n2).count("1")


def are_similar(a: str, b: str, threshold: int = 8) -> bool:
    """True if two hashes are within `threshold` bits of each other."""
    return hamming_distance(a, b) <= threshold


# ── DCT helpers ──────────────────────────────────────────────────────────


@lru_cache(maxsize=1)
def _dct_matrix(n: int) -> list[list[float]]:
    """Precompute the 1D DCT-II basis matrix for size n."""
    m = [[0.0] * n for _ in range(n)]
    for i in range(n):
        for k in range(n):
            m[i][k] = math.cos(
                math.pi * (2 * k + 1) * i / (2 * n)
            ) * (1.0 / math.sqrt(n) if i == 0 else math.sqrt(2.0 / n))
    return m


def _dct2d(pixels: list[int], w: int, h: int) -> list[float]:
    """2D DCT-II via two 1D passes (rows then columns). Returns w*h floats."""
    mx = _dct_matrix(w)
    my = _dct_matrix(h)
    # rows: tmp[r][k] = sum_c pixels[r*w+c] * mx[k][c]
    tmp = [0.0] * (h * w)
    for r in range(h):
        row = pixels[r * w : (r + 1) * w]
        for k in range(w):
            s = 0.0
            mk = mx[k]
            for c in range(w):
                s += row[c] * mk[c]
            tmp[r * w + k] = s
    # cols: out[j][k] = sum_r tmp[r*w+k] * my[j][r]
    out = [0.0] * (h * w)
    for k in range(w):
        col = [tmp[r * w + k] for r in range(h)]
        for j in range(h):
            s = 0.0
            mj = my[j]
            for r in range(h):
                s += col[r] * mj[r]
            out[j * w + k] = s
    return out


def _bits_to_hex(bits: list[int]) -> str:
    """Pack a list of 0/1 bits (MSB first) into a hex string."""
    n = 0
    for b in bits:
        n = (n << 1) | (1 if b else 0)
    # pad to a whole number of hex digits
    hexlen = (len(bits) + 3) // 4
    return format(n, f"0{hexlen}x")
