"""主题档位生态：种子档固定，拓展档靠用户反馈自动毕业/滑出。"""

from wtbg.taste import (
    HARD_NEGATIVE_KEYWORDS,
    PROMPT_SKELETON,
    SEED_TIER_TAGS,
    summarize_taste,
    tier_tags,
)


class _FakeResp:
    def __init__(self, content):
        self._c = content

    def raise_for_status(self):
        pass

    def json(self):
        return {"choices": [{"message": {"content": self._c}}]}


def _json_body(payload: dict):
    import json

    return _FakeResp(json.dumps(payload))


def test_earned_tier_tags_graduates_liked_directions():
    state = {
        "images": {
            "a.png": {"excluded": False, "score": 3, "tags": ["aurora", "night"]},
            "b.png": {"excluded": False, "score": 4, "tags": ["aurora", "sky"]},
        }
    }

    tiers = tier_tags(state)

    assert "aurora" in tiers  # 2 张活动图均分 3.5 → 毕业
    assert "night" in tiers and "sky" in tiers  # 种子档恒在


def test_earned_tier_tags_requires_two_active_images_with_mean_score_three():
    state = {
        "images": {
            "a.png": {"excluded": False, "score": 3, "tags": ["dune"]},
            "b.png": {"excluded": False, "score": 2, "tags": ["dune"]},  # 均分 2.5
            "c.png": {"excluded": False, "score": 4, "tags": ["solo"]},  # 仅 1 张
            "d.png": {"excluded": True, "score": 0, "tags": ["gone"]},
            "e.png": {"excluded": False, "score": 4, "tags": ["gone"]},
        }
    }

    tiers = tier_tags(state)

    assert "dune" not in tiers
    assert "solo" not in tiers
    assert "gone" not in tiers  # excluded 不参与毕业


def test_excluded_seed_theme_tags_never_become_negative():
    """核心档位不可被排除历史学反：stars 在排除图里也不得进负面词。"""
    state = {
        "images": {
            "rejected1.png": {"excluded": True, "tags": ["stars", "jellyfish"]},
            "rejected2.png": {"excluded": True, "tags": ["stars", "crowded"]},
        }
    }

    result = summarize_taste(state, None)

    assert "stars" not in result["negative_keywords"]
    assert set(result["negative_keywords"]) == {"jellyfish", "crowded"}


def test_negative_keywords_capped_at_fifteen():
    state = {
        "images": {
            f"ex{i}.png": {"excluded": True, "tags": [f"bad{i}"]} for i in range(20)
        }
    }

    result = summarize_taste(state, None)

    assert len(result["negative_keywords"]) == 15


def test_gen_prompt_always_carries_wallpaper_skeleton(monkeypatch):
    state = {"images": {"a.png": {"excluded": False, "tags": ["stars"]}}}

    def fake_post(url, json=None, headers=None, timeout=None):
        return _json_body(
            {
                "search_keywords": ["deep starfield"],
                "gen_prompt": "deep starfield gradient",
            }
        )

    monkeypatch.setattr("wtbg.taste.requests.post", fake_post)
    result = summarize_taste(state, "k")

    assert "no point focal object" in result["gen_prompt"]
    assert "no people" in result["gen_prompt"]


def test_tier_tags_never_become_negative_even_when_not_liked(monkeypatch):
    """拓展档一旦毕业，即便后续有该主题图被排除，也不回退成负面词。"""
    state = {
        "images": {
            "liked1.png": {"excluded": False, "score": 4, "tags": ["aurora"]},
            "liked2.png": {"excluded": False, "score": 3, "tags": ["aurora"]},
            "rejected.png": {"excluded": True, "tags": ["aurora", "bright"]},
        }
    }

    def fake_post(url, json=None, headers=None, timeout=None):
        return _json_body(
            {"search_keywords": ["aurora ridge"], "gen_prompt": "aurora ridge"}
        )

    monkeypatch.setattr("wtbg.taste.requests.post", fake_post)
    result = summarize_taste(state, "k")

    assert "aurora" not in result["negative_keywords"]
    assert "bright" in result["negative_keywords"]


def test_summarize_taste_prompt_contains_tiers_and_expansion_rule(monkeypatch):
    state = {"images": {"a.png": {"excluded": False, "tags": ["stars"]}}}
    captured = {}

    def fake_post(url, json=None, headers=None, timeout=None):
        captured["prompt"] = json["messages"][0]["content"]
        return _json_body(
            {"search_keywords": ["dark starfield"], "gen_prompt": "starfield"}
        )

    monkeypatch.setattr("wtbg.taste.requests.post", fake_post)
    summarize_taste(state, "k")

    prompt = captured["prompt"]
    assert "stars" in prompt  # 档位清单进提示词
    assert "expansion" in prompt.lower()  # 慢拓展规则进提示词
    assert PROMPT_SKELETON in prompt  # 壁纸硬约束进提示词


def test_hard_negative_keywords_are_wallpaper_fitness():
    assert "people" in HARD_NEGATIVE_KEYWORDS
    assert "watermark" in HARD_NEGATIVE_KEYWORDS
