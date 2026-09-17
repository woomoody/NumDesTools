import json

from wtbg.taste import _negative_keywords, summarize_taste, tier_tags


class _FakeResp:
    def __init__(self, content):
        self._c = content

    def raise_for_status(self):
        pass

    def json(self):
        return {"choices": [{"message": {"content": self._c}}]}


def test_summarize_taste_derives_from_non_excluded_tags(monkeypatch):
    state = {
        "images": {
            "a.png": {"excluded": False, "tags": ["dark", "starfield", "space"]},
            "b.png": {"excluded": False, "tags": ["dark", "nebula", "space", "calm"]},
            "c.png": {"excluded": True, "tags": ["unwanted", "bad"]},  # excluded → skip
        }
    }
    captured = {}

    def fake_post(url, json=None, headers=None, timeout=None):
        captured["url"] = url
        captured["body"] = json
        captured["auth"] = headers["Authorization"]
        return _FakeResp(
            '{"search_keywords":["dark starfield","nebula space"],"gen_prompt":"dark diffuse starfield with nebula, calm"}'
        )

    monkeypatch.setattr("wtbg.taste.requests.post", fake_post)
    result = summarize_taste(state, "gw-key")

    assert "dark starfield" in result["search_keywords"]
    assert "nebula" in result["gen_prompt"]
    # Excluded tags are sent only as negative feedback, not positive taste.
    sent_prompt = captured["body"]["messages"][0]["content"]
    assert "unwanted" in sent_prompt
    assert "bad" in sent_prompt
    assert "dark" in sent_prompt  # active tag IS sent
    assert result["negative_keywords"] == ["unwanted", "bad"]
    assert "unwanted" in result["negative_prompt"]
    assert "bad" in result["negative_prompt"]
    assert captured["auth"] == "Bearer gw-key"


def test_summarize_taste_fallback_when_no_tags():
    state = {"images": {"a.png": {"excluded": False, "tags": []}}}
    result = summarize_taste(state, "gw-key")
    assert "search_keywords" in result
    assert "gen_prompt" in result
    assert "negative_keywords" in result
    assert "negative_prompt" in result
    assert len(result["search_keywords"]) > 0
    assert result["fallback_reason"] == "no_active_tags"


def test_summarize_taste_output_derives_negative_schema_from_excluded_tags(
    monkeypatch,
):
    state = {
        "images": {
            "active.png": {"excluded": False, "tags": ["calm"]},
            "excluded.png": {
                "excluded": True,
                "tags": ["red", "red", "crowded"],
            },
        }
    }

    monkeypatch.setattr(
        "wtbg.taste.requests.post",
        lambda *args, **kwargs: _FakeResp(
            '{"search_keywords":["lake"],"gen_prompt":"lake"}'
        ),
    )

    result = summarize_taste(state, "k")

    assert set(result) == {
        "search_keywords",
        "gen_prompt",
        "negative_keywords",
        "negative_prompt",
    }
    assert result["negative_keywords"] == ["red", "crowded"]


def test_summarize_taste_prompt_includes_diversity_constraint(monkeypatch):
    """gen_prompt/search 应该被要求规避库内已有题材（不要生成/搜和现有相似的图）。
    taste 拿到非排除图的 tags，应该在发给 LLM 的 prompt 里明确要求'不同'。"""
    state = {
        "images": {
            "a.png": {"excluded": False, "tags": ["starfield", "dark", "space"]},
            "b.png": {"excluded": False, "tags": ["starfield", "nebula", "calm"]},
        }
    }
    captured = {}

    def fake_post(url, json=None, headers=None, timeout=None):
        captured["body"] = json
        return _FakeResp('{"search_keywords":["forest"],"gen_prompt":"lush forest"}')

    monkeypatch.setattr("wtbg.taste.requests.post", fake_post)
    summarize_taste(state, "k")

    sent = captured["body"]["messages"][0]["content"]
    # 必须明确要求规避重复 / 生成不同题材
    assert any(
        w in sent.lower()
        for w in ["different", "distinct", "avoid", "not similar", "diverse"]
    ), (
        "taste prompt should instruct the LLM to derive images DIFFERENT from existing tags"
    )


def test_summarize_taste_preserves_excluded_tags_as_negative_feedback(monkeypatch):
    captured = {}
    state = {
        "images": {
            "liked.png": {"excluded": False, "score": 4, "tags": ["forest"]},
            "rejected.png": {
                "excluded": True,
                "score": 0,
                "tags": ["mushrooms", "neon"],
            },
        }
    }

    def fake_post(url, json=None, headers=None, timeout=None):
        captured["prompt"] = json["messages"][0]["content"]
        return _FakeResp('{"search_keywords":["stone"],"gen_prompt":"stone"}')

    monkeypatch.setattr("wtbg.taste.requests.post", fake_post)
    result = summarize_taste(state, "k")

    assert result["negative_keywords"] == ["mushrooms", "neon"]
    assert "mushrooms" in result["negative_prompt"]
    assert "neon" in captured["prompt"]


def test_pending_images_do_not_graduate_or_create_negative_feedback():
    state = {
        "images": {
            "pending-a.png": {
                "pending": True,
                "excluded": False,
                "score": 4,
                "tags": ["aurora"],
            },
            "pending-b.png": {
                "pending": True,
                "excluded": True,
                "score": 0,
                "tags": ["neon"],
            },
        }
    }

    assert "aurora" not in tier_tags(state)
    assert "neon" not in _negative_keywords(state, tier_tags(state))


def test_activated_images_resume_taste_learning():
    state = {
        "images": {
            "active-a.png": {
                "pending": False,
                "excluded": False,
                "score": 4,
                "tags": ["aurora"],
            },
            "active-b.png": {
                "pending": False,
                "excluded": False,
                "score": 4,
                "tags": ["aurora"],
            },
        }
    }

    assert "aurora" in tier_tags(state)


def test_orphaned_images_do_not_affect_taste_learning():
    state = {
        "images": {
            "missing.png": {
                "orphaned": True,
                "excluded": False,
                "score": 4,
                "tags": ["aurora"],
            },
            "missing-rejected.png": {
                "orphaned": True,
                "excluded": True,
                "tags": ["neon"],
            },
        }
    }

    assert "aurora" not in tier_tags(state)
    assert "neon" not in _negative_keywords(state, tier_tags(state))
