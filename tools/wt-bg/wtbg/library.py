"""Image library: scan a directory for background image files."""

from __future__ import annotations
from pathlib import Path
from urllib.parse import urlparse

import requests

_IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".webp", ".bmp"}


def url_to_filename(url: str) -> str:
    """Derive a filename from a URL, ignoring any query string."""
    return urlparse(url).path.rsplit("/", 1)[-1]


def scan_library(dir_path: str) -> list[str]:
    """Return image filenames (not full paths) in a flat library directory."""
    d = Path(dir_path)
    if not d.exists():
        return []
    return sorted(
        p.name for p in d.iterdir() if p.is_file() and p.suffix.lower() in _IMAGE_EXTS
    )


def download_image(url: str, dest_dir: str) -> str:
    """Download a URL into dest_dir under its basename. Returns the filename."""
    fn = url_to_filename(url)
    dest = Path(dest_dir) / fn
    dest.parent.mkdir(parents=True, exist_ok=True)
    resp = requests.get(url, timeout=60)
    resp.raise_for_status()
    dest.write_bytes(resp.content)
    return fn
