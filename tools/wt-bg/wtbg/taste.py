"""Taste summary — wallpaper-tier anchored theme planning via one LLM call.

Design (2026-08-29 rework): theme tiers are the anchor, not the enemy.

- Seed tiers (hardcoded): 星空/夜空、水面、近纯色暗纹理 — always positive.
- Earned tiers: any non-seed tag carried by >=2 active images with mean score
  >= 3 graduates automatically — liked expansions grow the tier list slowly.
- Excluded images' tags become negative keywords ONLY if the tag is not a
  tier — the drift bug (starry themes learned as "rejected") is fixed there,
  and negatives are capped (they once grew to 88 tags of noise).
- Every output gen_prompt is wrapped with the wallpaper skeleton (dark,
  diffuse, no focal point, no people) in code, not left to LLM obedience.
"""

from __future__ import annotations
import json
import re
from collections import Counter
from pathlib import Path

import requests

from wtbg.keys import request_with_fallback

DEFAULT_BASE = "https://litellm.solotopia.net/v1"
# gemini-2.5-pro was removed from the gateway; keep this aligned with the
# working vision model used by wtbg.naming.
DEFAULT_MODEL = "gemini-3.1-pro-preview-customtools"

# ── 主题档位生态 ──────────────────────────────────────────────────────────────

SEED_TIER_TAGS: frozenset[str] = frozenset(
    {
        # 星空 / 夜空
        "stars",
        "night",
        "sky",
        "milkyway",
        "galaxy",
        "nebula",
        "space",
        "cosmos",
        "astronomy",
        "starfield",
        # 水面
        "water",
        "ocean",
        "lake",
        "ripples",
        "reflection",
        "sea",
        "underwater",
        # 近纯色暗纹理
        "texture",
        "fog",
        "gradient",
        "minimalist",
        "monochrome",
    }
)

_MIN_TIER_IMAGES = 2
_MIN_TIER_MEAN_SCORE = 3.0
_MAX_NEGATIVE_KEYWORDS = 15

# 任何主题都必须遵守的壁纸硬约束（代码拼接，不依赖 LLM 自觉）
PROMPT_SKELETON = (
    "Dark, diffuse, no point focal object, no people, no text, "
    "strictly suitable as a dark wide terminal wallpaper"
)

# 搜索侧固定硬排除（与主题无关，壁纸 fitness）
HARD_NEGATIVE_KEYWORDS = ["people", "person", "portrait", "face", "text", "watermark"]

_FALLBACK = {
    "search_keywords": ["dark starfield wallpaper", "dark water surface"],
    "gen_prompt": (
        "Dark starfield and dark water surface variations, diffuse, "
        "strictly dark, subtle depth, suitable as a wide terminal wallpaper"
    ),
    "negative_keywords": [],
    "negative_prompt": "",
}


def _earned_tier_tags(state: dict) -> set[str]:
    """非种子 tag 毕业条件：>=2 张活动图携带 且平均分 >=3（用户真的喜欢）。"""
    counts: dict[str, int] = {}
    totals: dict[str, int] = {}
    for s in state.get("images", {}).values():
        if s.get("pending") or s.get("orphaned") or s.get("excluded"):
            continue
        score = s.get("score", 2)
        for tag in s.get("tags", []):
            counts[tag] = counts.get(tag, 0) + 1
            totals[tag] = totals.get(tag, 0) + score
    return {
        tag
        for tag, count in counts.items()
        if tag not in SEED_TIER_TAGS
        and count >= _MIN_TIER_IMAGES
        and totals[tag] / count >= _MIN_TIER_MEAN_SCORE
    }


def tier_tags(state: dict) -> set[str]:
    """当前全部主题档位 = 种子档 + 已毕业拓展档。"""
    return set(SEED_TIER_TAGS) | _earned_tier_tags(state)


def _negative_keywords(state: dict, tiers: set[str]) -> list[str]:
    """排除图 tag → 负面词；档位 tag 永不入选；按排除次数取 top N。"""
    counts: Counter[str] = Counter()
    for s in state.get("images", {}).values():
        if (
            not s.get("pending", False)
            and not s.get("orphaned", False)
            and s.get("excluded", False)
        ):
            for tag in s.get("tags", []):
                if tag not in tiers:
                    counts[tag] += 1
    return [tag for tag, _ in counts.most_common(_MAX_NEGATIVE_KEYWORDS)]


def _with_skeleton(gen_prompt: str) -> str:
    return f"{gen_prompt.rstrip('.')}. {PROMPT_SKELETON}."


def summarize_taste(
    state: dict,
    api_key: str | None = None,
    base_url: str = DEFAULT_BASE,
    model: str = DEFAULT_MODEL,
) -> dict:
    """档位锚定的主题策划：一次 LLM 调用 → search_keywords + gen_prompt。"""
    tiers = tier_tags(state)
    negative_keywords = _negative_keywords(state, tiers)
    negative_prompt = (
        "Avoid these rejected image themes: " + ", ".join(negative_keywords)
        if negative_keywords
        else ""
    )

    # 活动图权重（score 加权）取 top tags，用于"避免构图重复"
    active_tags: list[str] = []
    for s in state.get("images", {}).values():
        if (
            s.get("pending", False)
            or s.get("orphaned", False)
            or s.get("excluded", False)
        ):
            continue
        weight = s.get("score", 2)
        if weight > 0:
            active_tags.extend(s.get("tags", []) * weight)
    top_active = [t for t, _ in Counter(active_tags).most_common(10)]

    def _fallback() -> dict:
        result = dict(_FALLBACK)
        result["gen_prompt"] = _with_skeleton(result["gen_prompt"])
        result["negative_keywords"] = negative_keywords
        result["negative_prompt"] = negative_prompt
        return result

    if not active_tags:
        result = _fallback()
        result["fallback_reason"] = "no_active_tags"
        return result

    tiers_str = ", ".join(sorted(tiers))
    prompt = (
        "You are a wallpaper theme planner. HARD CONSTRAINTS for every image: "
        f"{PROMPT_SKELETON}.\n\n"
        f"Protected theme tiers (always positive, NEVER avoid): {tiers_str}.\n\n"
        "Task: pick ONE main variation angle from the tiers and output 3-5 short "
        "English pexels search keywords + one English generation prompt. The "
        "variation must stay inside the tier's mood (different composition, "
        "depth or subject than these already-covered tags: "
        f"{', '.join(top_active) or 'none'}).\n\n"
        "Slow expansion: you may add AT MOST ONE adjacent expansion angle per "
        "run. It must satisfy the hard constraints and feel adjacent to the "
        "existing tiers (e.g. aurora, mountain silhouettes, dune textures, "
        "geometric light-and-shadow). Liked expansions gradually grow into new "
        "protected tiers.\n\n"
        f"Do not use or repeat these rejected themes: "
        f"{', '.join(negative_keywords) or 'none'}.\n\n"
        'Return ONLY JSON: {"search_keywords":["..."],"gen_prompt":"..."}'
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
        content = (
            payload
            if isinstance(payload, str)
            else payload["choices"][0]["message"]["content"]
        )
        m = re.search(r"\{.*\}", content, re.S)
        if not m:
            result = _fallback()
            result["fallback_reason"] = "invalid_llm_json"
            return result
        result = json.loads(m.group(0))
        result["gen_prompt"] = _with_skeleton(result.get("gen_prompt", ""))
        result["negative_keywords"] = negative_keywords
        result["negative_prompt"] = negative_prompt
        return result
    except (KeyError, TypeError, ValueError, requests.exceptions.RequestException):
        result = _fallback()
        result["fallback_reason"] = "llm_request_failed"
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
