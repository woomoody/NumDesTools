"""Search images via the Pexels API (key required). Returns downloaded
filenames in the library dir. Skips already-downloaded (by pexels photo id).
"""

from __future__ import annotations

from pathlib import Path

import requests

from wtbg.phash import are_similar

PEXELS_API = "https://api.pexels.com/v1/search"


def is_duplicate_of_library(
    new_hash: str, existing_hashes: list[str], threshold: int = 8
) -> bool:
    """True if `new_hash` is within `threshold` bits of any existing library hash.

    Used after a web/AI image is downloaded to reject near-duplicates before
    they enter rotation. Pure (no I/O) so it can be tested without files.
    """
    return any(are_similar(new_hash, h, threshold) for h in existing_hashes)


def search_pexels(
    query: str,
    count: int,
    dest_dir: str,
    api_key: str,
    negative_keywords: list[str] | None = None,
    page: int | None = None,
    skip_existing: bool = False,
) -> list[str]:
    """Search Pexels and download up to ``count`` photos.

    ``page`` remains available for one-shot callers. The daily flow uses
    ``_search_pexels_candidates`` in ``cli.py`` so duplicate/provider results
    are replaced from later pages instead of silently reducing the batch.
    """
    negative = negative_keywords or []
    search_query = " ".join([query, *(f"-{keyword}" for keyword in negative)])
    params = {"query": search_query, "per_page": count}
    if page is not None:
        params["page"] = page
    resp = requests.get(
        PEXELS_API,
        params=params,
        headers={"Authorization": api_key},
        timeout=30,
    )
    resp.raise_for_status()
    return _download_photos(
        resp.json().get("photos", []),
        count,
        dest_dir,
        negative,
        skip_existing,
    )


def _download_photos(
    photos: list[dict],
    count: int,
    dest_dir: str,
    negative: list[str],
    skip_existing: bool,
) -> list[str]:
    fns: list[str] = []
    lowered_negative = [keyword.lower() for keyword in negative]
    accepted = [
        photo
        for photo in photos
        if not any(
            keyword in str(photo.get("alt", "")).lower() for keyword in lowered_negative
        )
    ]
    for p in accepted[:count]:
        url = p["src"]["original"]
        fn = f"pexels-photo-{p['id']}.jpeg"
        dest = Path(dest_dir) / fn
        if dest.exists():
            if skip_existing:
                continue
            fns.append(fn)
            continue
        r = requests.get(url, timeout=60)
        r.raise_for_status()
        dest.write_bytes(r.content)
        fns.append(fn)
    return fns
