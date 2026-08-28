"""Taste summary — derive search keywords + gen prompt from the library's
non-excluded (preferred) images' feature tags, via one LLM call. Stored in
taste.json (in the library, git-managed) so the daily task can use the derived
keywords for pexels search + the prompt for gpt-image-2, instead of a hardcoded
static prompt.
"""

from __future__ import annotations
import json
import re
from collections import Counter
from pathlib import Path

import requests

from wtbg.engine import RotationEngine
from wtbg.keys import request_with_fallback

DEFAULT_BASE = "https://litellm.solotopia.net/v1"
DEFAULT_MODEL = "gemini-2.5-pro"

_FALLBACK = {
    "search_keywords": ["dark abstract wallpaper", "starfield space"],
    "gen_prompt": (
        "Dark abstract wallpaper, diffuse, no point focal object, "
        "strictly dark grayscale, subtle depth, suitable as a wide terminal wallpaper"
    ),
    "negative_keywords": [],
    "negative_prompt": "",
}


def summarize_taste(
    state: dict,
    api_key: str | None = None,
    base_url: str = DEFAULT_BASE,
    model: str = DEFAULT_MODEL,
) -> dict:
    """Aggregate the non-excluded images' tags → one LLM call →
    {'search_keywords': [...], 'gen_prompt': '...'}. Falls back to a default
    if there are no tags or the LLM fails."""
    imgs = state.get("images", {})
    active_tags: list[str] = []
    excluded_tags: list[str] = []
    for s in imgs.values():
        if s.get("excluded", False):
            excluded_tags.extend(s.get("tags", []))
            continue
        # ponytail: score IS the weight — tags repeated score times (0..4).
        # excluded/zero-score images contribute nothing (分少基本不考虑).
        weight = s.get("score", RotationEngine._DEFAULT_SCORE)
        if weight > 0:
            active_tags.extend(s.get("tags", []) * weight)
    negative_keywords = list(dict.fromkeys(excluded_tags))
    negative_prompt = (
        "Avoid these rejected image themes: " + ", ".join(negative_keywords)
        if negative_keywords
        else ""
    )
    if not active_tags:
        result = dict(_FALLBACK)
        result["negative_keywords"] = negative_keywords
        result["negative_prompt"] = negative_prompt
        return result

    top = Counter(active_tags).most_common(15)
    tag_str = ", ".join(t for t, _ in top)
    excluded_str = ", ".join(negative_keywords) or "none"
    prompt = (
        f"A user's background-image library ALREADY has images covering these themes: {tag_str}. "
        "Derive NEW image directions that are DIFFERENT from and not duplicative of what's "
        "already in the library: "
        "(1) 3-5 search keywords for a photo search (pexels) — short phrases a person would "
        f"search, DISTINCT from the existing themes ({tag_str}); "
        f"Do not use or repeat these rejected themes: {excluded_str}. "
        "(2) one image-generation prompt (for gpt-image-2) describing a NEW image matching the "
        "user's general taste but a DIFFERENT subject/composition than what's already there. "
        'Return ONLY JSON: {"search_keywords":["...","..."],"gen_prompt":"..."}'
    )
    try:

        def _call(k: str) -> requests.Response:
            return requests.post(
                f"{base_url}/chat/completions",
                headers={"Authorization": f"Bearer {k}"},
                json={
                    "model": model,
                    "messages": [{"role": "user", "content": prompt}],
                },
                timeout=120,
            )

        resp = request_with_fallback(_call, [api_key] if api_key else None)
        payload = resp.json()
        if isinstance(payload, str):
            content = payload
        else:
            content = payload["choices"][0]["message"]["content"]
        m = re.search(r"\{.*\}", content, re.S)
        if not m:
            result = dict(_FALLBACK)
            result["negative_keywords"] = negative_keywords
            result["negative_prompt"] = negative_prompt
            return result
        result = json.loads(m.group(0))
        result["negative_keywords"] = negative_keywords
        result["negative_prompt"] = negative_prompt
        return result
    except (KeyError, TypeError, ValueError, requests.exceptions.RequestException):
        result = dict(_FALLBACK)
        result["negative_keywords"] = negative_keywords
        result["negative_prompt"] = negative_prompt
        return result


def load_taste(path: str | Path) -> dict:
    p = Path(path)
    if not p.exists():
        return {}
    return json.loads(p.read_text(encoding="utf-8"))


def save_taste(path: str | Path, taste: dict) -> None:
    p = Path(path)
    p.parent.mkdir(parents=True, exist_ok=True)
    p.write_text(json.dumps(taste, indent=2, ensure_ascii=False), encoding="utf-8")
