from wtbg.panel_tui import _line


def test_line_uses_two_hearts_when_score_is_missing():
    assert "♥♥" in _line("a.png", None, {})


def test_line_renders_zero_score_without_hearts():
    assert "♥" not in _line("a.png", None, {"a.png": {"score": 0}})


def test_blacklist_moves_selection_to_next_item(monkeypatch):
    import io
    import os

    from wtbg import panel_tui

    image_ids = ["a.png", "b.png", "c.png"]
    meta = {image_id: {"score": 2} for image_id in image_ids}
    keys = iter([b"b", b"\r"])
    monkeypatch.setattr(panel_tui.msvcrt, "getch", lambda: next(keys))
    monkeypatch.setattr(panel_tui.os, "get_terminal_size", lambda: os.terminal_size((80, 24)))
    monkeypatch.setattr(panel_tui, "CHAFA", None)
    monkeypatch.setattr(panel_tui.sys, "stdout", io.StringIO())
    calls = []

    def blacklist(image_id, next_id):
        calls.append((image_id, next_id))
        image_ids.remove(image_id)
        meta.pop(image_id)
        return next_id if image_id == "a.png" else None

    result = panel_tui.pick_image(
        image_ids, "a.png", meta, on_blacklist=blacklist
    )

    assert calls == [("a.png", "b.png")]
    assert result == ("b.png", ["b.png"])
    assert image_ids == ["b.png", "c.png"]
    assert meta["b.png"]["score"] == 2
