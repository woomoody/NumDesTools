"""One-time low-resolution library backfill primitives."""

from __future__ import annotations

import json
import os
import shutil
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Final, TypedDict

from PIL import Image

from wtbg.engine import RotationEngine

MIN_DIMENSION: Final = 2000


class ImageMetadata(TypedDict, total=False):
    """Known state metadata used by the scan."""

    tags: list[str]
    score: int
    pending: bool


class BackfillState(TypedDict, total=False):
    """State shape required by the read-only scanner."""

    images: dict[str, ImageMetadata]


@dataclass(frozen=True, slots=True)
class LowResolutionImage:
    """An image below the admission minimum, with state metadata."""

    filename: str
    width: int
    height: int
    tags: tuple[str, ...]
    score: int
    pending: bool
    error: str | None = None


@dataclass(frozen=True, slots=True)
class CandidateValidation:
    """Validation result for a staged replacement candidate."""

    filename: str
    width: int
    height: int
    accepted: bool
    reason: str


def scan_lowres_library(
    library_dir: Path, state: BackfillState
) -> list[LowResolutionImage]:
    """Read image dimensions and state metadata without modifying either."""
    images = state.get("images", {})
    records: list[LowResolutionImage] = []
    for path in sorted(library_dir.iterdir()) if library_dir.exists() else []:
        if not path.is_file() or path.suffix.lower() not in {
            ".png",
            ".jpg",
            ".jpeg",
            ".webp",
            ".bmp",
        }:
            continue
        try:
            with Image.open(path) as image:
                if max(image.width, image.height) >= MIN_DIMENSION:
                    continue
                metadata = images.get(path.name, {})
                records.append(
                    LowResolutionImage(
                        path.name,
                        image.width,
                        image.height,
                        tuple(metadata.get("tags", [])),
                        metadata.get("score", RotationEngine._DEFAULT_SCORE),
                        metadata.get("pending", False),
                    )
                )
        except (Image.DecompressionBombError, OSError, SyntaxError) as error:
            metadata = images.get(path.name, {})
            records.append(
                LowResolutionImage(
                    path.name,
                    0,
                    0,
                    tuple(metadata.get("tags", [])),
                    metadata.get("score", RotationEngine._DEFAULT_SCORE),
                    metadata.get("pending", False),
                    str(error),
                )
            )
    return records


def validate_candidate(path: Path) -> CandidateValidation:
    """Accept readable images with at least one dimension at the minimum."""
    try:
        with Image.open(path) as image:
            width, height = image.size
            accepted = max(width, height) >= MIN_DIMENSION
            reason = "accepted" if accepted else "maximum dimension is below 2000px"
            return CandidateValidation(path.name, width, height, accepted, reason)
    except (Image.DecompressionBombError, OSError, SyntaxError) as error:
        return CandidateValidation(path.name, 0, 0, False, f"unreadable image: {error}")


def write_scan_report(
    records: list[LowResolutionImage],
    report_dir: Path,
    library_dir: Path,
    state_path: Path,
) -> Path:
    """Write a JSON scan manifest outside the production library."""
    report_dir.mkdir(parents=True, exist_ok=True)
    report_path = report_dir / "lowres-scan.json"
    payload = {
        "library_dir": str(library_dir),
        "state_path": str(state_path),
        "minimum_dimension": MIN_DIMENSION,
        "count": len(records),
        "images": [asdict(record) for record in records],
    }
    payload["images"] = [
        {**item, "tags": list(item["tags"])} for item in payload["images"]
    ]
    temp_path = report_path.with_suffix(".tmp")
    temp_path.write_text(
        json.dumps(payload, indent=2, ensure_ascii=False), encoding="utf-8"
    )
    os.replace(temp_path, report_path)
    return report_path


def write_manifest(payload: dict[str, object], report_dir: Path, name: str) -> Path:
    """Write a JSON manifest atomically outside the production library."""
    report_dir.mkdir(parents=True, exist_ok=True)
    report_path = report_dir / name
    temp_path = report_path.with_suffix(".tmp")
    temp_path.write_text(
        json.dumps(payload, indent=2, ensure_ascii=False), encoding="utf-8"
    )
    os.replace(temp_path, report_path)
    return report_path


def stage_candidate(source: Path, staging_dir: Path) -> Path:
    """Copy a provider result into staging without touching the library."""
    staging_dir.mkdir(parents=True, exist_ok=True)
    destination = staging_dir / source.name
    shutil.copyfile(source, destination)
    return destination
