from pathlib import Path

src = Path(__file__).parents[1] / "src" / "main.cpp"
text = src.read_text(encoding="utf-8")
assert "static bool cycleDying = false;" not in text
assert "if (!exiting && !cycleDying && cycleProgress >= 1.0f)" in text
assert "if (cycleDying && (now - exitStart) >= DIE_DURATION)" in text
assert "if (exiting && (now - exitStart) >= DIE_DURATION)" not in text
assert "case WM_CLOSE" in (Path(__file__).parents[1] / "src" / "win32_gl.cpp").read_text(encoding="utf-8")
print("lifecycle source checks passed")
