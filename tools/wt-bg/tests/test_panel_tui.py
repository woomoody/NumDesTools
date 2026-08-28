from wtbg.panel_tui import _line


def test_line_uses_two_hearts_when_score_is_missing():
    assert "♥♥" in _line("a.png", None, {})


def test_line_renders_zero_score_without_hearts():
    assert "♥" not in _line("a.png", None, {"a.png": {"score": 0}})
