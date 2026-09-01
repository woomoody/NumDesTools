from pathlib import Path

root = Path(__file__).parents[1]
main = (root / "src" / "main.cpp").read_text(encoding="utf-8")
header = (root / "src" / "win32_gl.h").read_text(encoding="utf-8")
impl = (root / "src" / "win32_gl.cpp").read_text(encoding="utf-8")
assert "Win32GL_TakeTrayExit" in header
assert "Win32GL_TakeTrayExit" in impl
assert "if (!exiting && Win32GL_TakeTrayExit())" in main
assert "if (cycleDying && (now - exitStart) >= DIE_DURATION)" in main
assert "if (bornProgress < 0.0f) {" in main
assert "Win32GL_Hide(wgl);" in main
print("tray exit regression checks passed")
