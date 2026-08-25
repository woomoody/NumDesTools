"""Edit Windows Terminal settings.json to point at a background image.

WT hot-reloads settings on save; pointing ``profiles.defaults.backgroundImage``
at a new filename (each library image is a distinct file) makes WT read the new
image, sidestepping its same-path background cache.
"""

from __future__ import annotations
import json
import os
from pathlib import Path

WT_SETTINGS_PATH = (
    r"C:\Users\cent\AppData\Local\Packages"
    r"\Microsoft.WindowsTerminal_8wekyb3d8bbwe\LocalState\settings.json"
)


def set_background_image(settings: dict, image_path: str) -> dict:
    profiles = settings.setdefault("profiles", {})
    defaults = profiles.setdefault("defaults", {})
    defaults["backgroundImage"] = image_path
    return settings


def apply_background_to_file(settings_path: str, image_path: str) -> None:
    """Point WT's defaults.backgroundImage at image_path and save atomically.

    Atomic write (tmp + os.replace) so a crash mid-write never corrupts the
    user's WT settings.json.
    """
    p = Path(settings_path)
    settings = json.loads(p.read_text(encoding="utf-8"))
    set_background_image(settings, image_path)
    blob = json.dumps(settings, indent=2, ensure_ascii=False)
    tmp = p.with_suffix(p.suffix + ".tmp")
    tmp.write_text(blob, encoding="utf-8")
    os.replace(tmp, p)
