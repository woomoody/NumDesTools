import random

from wtbg.engine import RotationEngine


def test_pick_next_returns_an_image_from_library():
    random.seed(0)
    engine = RotationEngine(state={}, image_ids=["a.png", "b.png"])
    nxt = engine.pick_next()
    assert nxt in ("a.png", "b.png")


def test_shuffle_no_repeat_within_cycle():
    random.seed(0)
    ids = ["a", "b", "c", "d", "e"]
    engine = RotationEngine(state={}, image_ids=ids)
    cycle1 = []
    for _ in range(len(ids)):
        n = engine.pick_next()
        cycle1.append(n)
        engine.record_shown(n)
    # each shown exactly once in a cycle (no repeat)
    assert sorted(cycle1) == sorted(ids)
    # next cycle: still each once (a fresh shuffle)
    cycle2 = []
    for _ in range(len(ids)):
        n = engine.pick_next()
        cycle2.append(n)
        engine.record_shown(n)
    assert sorted(cycle2) == sorted(ids)


def test_skip_advances_and_two_strikes_exclude_at_zero():
    random.seed(0)
    ids = ["a", "b", "c", "d", "e", "f"]
    engine = RotationEngine(state={}, image_ids=ids)
    cur = engine.pick_next()
    engine.record_shown(cur)
    nxt = engine.record_skip(cur)
    assert nxt != cur and nxt in ids
    assert engine.to_state()["images"][cur]["score"] == 1
    # one more skip → score 0 → excluded
    engine.record_skip(cur)
    assert engine.to_state()["images"][cur]["excluded"] is True
    assert engine.to_state()["images"][cur]["score"] == 0
    # never shows again; record stays (file not deleted)
    for _ in range(len(ids) * 3):
        n = engine.pick_next()
        engine.record_shown(n)
        assert n != cur
    assert cur in engine.to_state()["images"]


def test_new_batch_shown_first():
    random.seed(0)
    ids = ["old1", "old2", "old3", "new1", "new2"]
    engine = RotationEngine(state={}, image_ids=ids)
    engine.inject_new_batch(["new1", "new2"])
    firsts = set()
    for _ in range(2):
        n = engine.pick_next()
        engine.record_shown(n)
        firsts.add(n)
    assert firsts == {"new1", "new2"}


def test_liked_images_shown_before_neutral():
    random.seed(0)
    ids = ["liked1", "liked2", "neutral1", "neutral2", "neutral3"]
    engine = RotationEngine(state={}, image_ids=ids)
    engine.record_like("liked1")
    engine.record_like("liked2")
    firsts = []
    for _ in range(2):
        n = engine.pick_next()
        engine.record_shown(n)
        firsts.append(n)
    assert set(firsts) == {"liked1", "liked2"}  # 红心 tier before 其他


def test_default_score_is_two():
    engine = RotationEngine(state={}, image_ids=["a", "b"])

    assert engine.to_state()["images"]["a"]["score"] == 2
    assert engine.to_state()["images"]["b"]["score"] == 2


def test_repeated_likes_raise_score_to_four_only():
    engine = RotationEngine(state={}, image_ids=["a"])

    assert engine.to_state()["images"]["a"]["score"] == 2
    engine.record_like("a")
    assert engine.to_state()["images"]["a"]["score"] == 3
    engine.record_like("a")
    assert engine.to_state()["images"]["a"]["score"] == 4
    engine.record_like("a")
    assert engine.to_state()["images"]["a"]["score"] == 4


def test_like_cannot_revive_score_zero_excluded_image():
    engine = RotationEngine(state={}, image_ids=["a"])
    engine.record_skip("a")
    engine.record_skip("a")

    engine.record_like("a")

    image = engine.to_state()["images"]["a"]
    assert image["score"] == 0
    assert image["excluded"] is True


def test_blacklist_sets_score_zero_excluded_and_removes_from_queue():
    engine = RotationEngine(state={"queue": ["a", "b", "c"]}, image_ids=["a", "b", "c"])

    engine.blacklist_image("b")

    image = engine.to_state()["images"]["b"]
    assert image["score"] == 0
    assert image["excluded"] is True
    assert image["is_new"] is False
    assert "b" not in engine.to_state()["queue"]
    assert engine.pick_next() == "a"


def test_queue_tier_order_new_high_mid_low():
    random.seed(0)
    ids = ["new1", "liked1", "mid1", "neutral1", "skip1", "skipX"]
    engine = RotationEngine(state={"images": {}, "seq": 0, "queue": []}, image_ids=ids)
    img = engine._state["images"]
    img["new1"]["is_new"] = True
    img["liked1"]["score"] = 4  # 红心加满
    img["mid1"]["score"] = 3
    img["neutral1"]["score"] = 2
    img["skip1"]["score"] = 1
    img["skipX"]["score"] = 0
    img["skipX"]["excluded"] = True  # 淘汰
    order = []
    for _ in range(5):  # skipX excluded → 5 active
        n = engine.pick_next()
        engine.record_shown(n)
        order.append(n)
    assert order == ["new1", "liked1", "mid1", "neutral1", "skip1"]  # 新→4→3→2→1
    assert "skipX" not in order  # score 0 excluded, never enters queue


def test_reset_weights_clears_queue_resets_active_and_preserves_excluded():
    random.seed(0)
    engine = RotationEngine(state={}, image_ids=["a", "b", "c"])
    engine.record_skip("a")
    engine.record_skip("a")
    engine.record_skip("b")  # b remains active at score 1
    engine.inject_new_batch(["b"])
    engine.reset_weights()
    s = engine.to_state()["images"]
    assert s["a"]["score"] == 0
    assert s["a"]["excluded"] is True
    assert s["b"]["score"] == 2
    assert s["b"]["excluded"] is False
    assert s["b"]["is_new"] is True  # daily-batch priority preserved
    assert engine.to_state().get("queue") == []  # queue cleared → fresh reshuffle
    assert engine.pick_next() == "b"  # is_new wins the next pick


def test_rename_image_moves_state_key_and_keeps_history():
    random.seed(0)
    engine = RotationEngine(state={}, image_ids=["a.png", "b.png"])
    engine.record_shown("a.png")
    engine.record_skip("b.png")
    engine.rename_image("a.png", "cool-water.png", tags=["water", "calm"])
    s = engine.to_state()["images"]
    assert "a.png" not in s
    assert "cool-water.png" in s
    assert s["cool-water.png"]["shown_count"] == 1  # history preserved across rename
    assert s["cool-water.png"]["tags"] == ["water", "calm"]
    assert "cool-water.png" in engine.image_ids
    assert "a.png" not in engine.image_ids
    assert "a.png" not in engine.to_state().get("queue", [])


def test_engine_backfills_new_fields_into_old_state_entries():
    state = {
        "images": {
            "a.png": {
                "last_shown": -1,
                "shown_count": 0,
                "skip_count": 0,  # legacy field
                "excluded": False,
                "is_new": False,
            }
        },
        "seq": 0,
    }
    engine = RotationEngine(state=state, image_ids=["a.png", "b.png"])
    engine.pick_next()  # no KeyError on missing score/tags/queue
    engine.record_like("a.png")
    assert engine.to_state()["images"]["a.png"]["score"] == 3  # 2 + heart
    assert engine.to_state()["images"]["b.png"]["score"] == 2  # new, default


def test_migrates_legacy_like_skip_to_score():
    state = {
        "images": {"x.png": {"like_count": 1, "skip_count": 1, "excluded": False}},
        "seq": 0,
    }
    engine = RotationEngine(state=state, image_ids=["x.png"])
    # score = 2 + 1 (liked) - 1 (skipped) = 2
    assert engine.to_state()["images"]["x.png"]["score"] == 2

    state2 = {
        "images": {"y.png": {"like_count": 0, "skip_count": 5, "excluded": True}},
        "seq": 0,
    }
    engine2 = RotationEngine(state=state2, image_ids=["y.png"])
    assert engine2.to_state()["images"]["y.png"]["score"] == 0  # excluded → 0


def test_like_caps_at_4_and_no_effect_when_excluded():
    engine = RotationEngine(state={}, image_ids=["a", "b"])
    img = engine._state["images"]
    img["a"]["score"] = 4
    img["b"]["score"] = 0
    img["b"]["excluded"] = True
    engine.record_like("a")  # already 4 → stays 4
    engine.record_like("b")  # excluded (0) → no effect
    assert engine.to_state()["images"]["a"]["score"] == 4
    assert engine.to_state()["images"]["b"]["score"] == 0


def test_pending_images_skipped_until_cleared():
    random.seed(0)
    ids = ["new1", "old1", "old2"]
    engine = RotationEngine(state={}, image_ids=ids)
    img = engine._state["images"]
    img["new1"]["pending"] = True  # daily 新图，9am 前不播
    picks = []
    for _ in range(2):
        n = engine.pick_next()
        engine.record_shown(n)
        picks.append(n)
    assert "new1" not in picks  # pending 跳过
    # activate: pending=False + inject 前置 → 先播
    img["new1"]["pending"] = False
    engine.inject_new_batch(["new1"])
    assert engine.pick_next() == "new1"
