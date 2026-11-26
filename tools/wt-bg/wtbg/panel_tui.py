"""Picker for the wt-bg side panel (Ctrl+Shift+B). Runs inside a WT split-pane:
a fixed image-preview area on top (always showing the currently highlighted
item), a plain text list below (filename + score + tags), ↑↓/jk to move,
Enter picks, Esc/q cancels.

No curses. curses on Windows keeps its own full-screen buffer and a
stdscr.refresh() can repaint rows it thinks are still blank, wiping out a
sixel image drawn out-of-band (confirmed: chafa produced valid 70-400KB sixel
payloads with rc=0, yet nothing stayed on screen — the two write paths were
fighting over the same rows). Plain ANSI cursor positioning + msvcrt.getch()
(stdlib, no screen-buffer abstraction to fight with) sidesteps that class of
bug entirely. chafa is given the real stdout fd directly (not piped through
Python) because it ioctls the tty to detect cell pixel geometry for sixel; a
captured/piped stdout degrades to a flat grey block.
"""

from __future__ import annotations
import msvcrt
import os
import shutil
import subprocess
import sys

from wtbg.engine import RotationEngine

CHAFA = shutil.which("chafa")


def _line(iid: str, current: str | None, meta: dict) -> str:
    mark = "*" if iid == current else " "
    entry = meta.get(iid, {})
    score = "♥" * entry.get("score", RotationEngine._DEFAULT_SCORE)
    tags = ",".join(entry.get("tags", []))
    return f"{mark} {score:<4} {iid}" + (f"  [{tags}]" if tags else "")


def _draw_thumb(iid: str, lib_dir: str, cols: int, rows: int) -> None:
    if not CHAFA or cols < 4 or rows < 4:
        return
    blank = "".join(f"\x1b[{r + 1};1H" + " " * cols for r in range(rows))
    sys.stdout.write(blank + "\x1b[1;1H")
    sys.stdout.flush()
    try:
        subprocess.run(
            [CHAFA, "--format=sixel", f"--size={cols}x{rows}", f"{lib_dir}\\{iid}"],
            stdout=sys.stdout.fileno(),
            stderr=subprocess.DEVNULL,
            timeout=3,
        )
    except Exception:
        pass
    sys.stdout.flush()


def pick_image(
    image_ids: list[str],
    current: str | None,
    meta: dict | None = None,
    lib_dir: str | None = None,
    on_delete=None,
    on_blacklist=None,
) -> str | tuple[str, list[str]] | None:
    """Blocking picker (plain ANSI, no curses). ``meta`` is the state.json
    ``images`` dict (score/tags per id), display only. ``lib_dir`` enables the
    sixel preview (skipped if chafa isn't installed). Shift+D deletes the
    highlighted image after confirmation; b blacklists it through
    ``on_blacklist`` (which removes it from the active ``image_ids`` list while
    retaining its score-zero tombstone in state, and returns a replacement
    current id when the displayed image was blacklisted).
    Returns the picked id and confirmed movement path, or None if cancelled/
    empty (including deleting the last remaining image)."""
    if not image_ids:
        return None
    meta = meta or {}
    show_thumb = bool(lib_dir and CHAFA)
    idx = image_ids.index(current) if current in image_ids else 0
    top = 0
    drawn = None  # (idx, list_w, img_h) already rendered as the preview
    path = [image_ids[idx]]
    status = ""

    # Alt-screen (like lazygit/yazi) — no scrollback in this buffer, so WT never
    # shows a scrollbar for it (that's what the wide grey bar next to the panel
    # actually was: a normal-screen-buffer scrollbar, not the pane divider).
    sys.stdout.write("\x1b[?1049h\x1b[?25l\x1b[2J")
    sys.stdout.flush()
    try:
        while True:
            w, h = os.get_terminal_size()
            list_w = w  # fill the actual pane width — no artificial cap (WT's own
            # split-pane border sits right at the real edge, capping narrower than
            # the pane just leaves a blank strip that reads as an extra-wide gap)
            img_h = max(6, h // 2) if show_thumb else 0
            list_top = img_h + 1
            visible = max(1, h - list_top - 1)
            if idx < top:
                top = idx
            elif idx >= top + visible:
                top = idx - visible + 1

            instruction = "↑↓/jk 移动  Enter 选择  b 拉黑(♥0)并备份  Shift+D 删除  Esc/q 取消"
            if status:
                instruction += "  " + status
            sys.stdout.write(
                f"\x1b[{list_top};1H\x1b[2K" + instruction[:list_w]
            )
            for row, i in enumerate(range(top, min(top + visible, len(image_ids)))):
                text = _line(image_ids[i], current, meta)[:list_w]
                if i == idx:
                    text = f"\x1b[7m{text}\x1b[0m"
                sys.stdout.write(f"\x1b[{list_top + 1 + row};1H\x1b[2K{text}")
            sys.stdout.flush()

            state = (idx, list_w, img_h)
            if show_thumb and state != drawn:
                _draw_thumb(image_ids[idx], lib_dir, list_w, img_h)
                drawn = state

            key = msvcrt.getch()
            if key in (b"\xe0", b"\x00"):  # arrow keys: 2-byte scancode sequence
                key2 = msvcrt.getch()
                if key2 == b"H":
                    idx = (idx - 1) % len(image_ids)
                    path.append(image_ids[idx])
                elif key2 == b"P":
                    idx = (idx + 1) % len(image_ids)
                    path.append(image_ids[idx])
            elif key == b"k":
                idx = (idx - 1) % len(image_ids)
                path.append(image_ids[idx])
            elif key == b"j":
                idx = (idx + 1) % len(image_ids)
                path.append(image_ids[idx])
            elif key in (b"\r", b"\n"):
                return image_ids[idx], path
            elif key in (b"\x1b", b"q"):
                return None
            elif key in (b"b", b"B") and on_blacklist:
                victim = image_ids[idx]
                if len(image_ids) <= 1:
                    status = "至少保留一张活动图片，不能拉黑最后一张"
                    continue
                next_id = image_ids[(idx + 1) % len(image_ids)]
                try:
                    replacement_current = on_blacklist(victim, next_id)
                except Exception as exc:
                    status = f"拉黑失败：{exc}"
                    continue
                if victim in image_ids:
                    status = "拉黑失败：图片仍在活动列表"
                    continue
                if not image_ids:
                    return None
                if next_id in image_ids:
                    idx = image_ids.index(next_id)
                else:
                    idx %= len(image_ids)
                if replacement_current in image_ids:
                    current = replacement_current
                path = [image_ids[idx]]
                status = f"已拉黑♥0并备份：{victim} → {image_ids[idx]}"
                drawn = None
            elif key == b"D" and on_delete:
                victim = image_ids[idx]
                sys.stdout.write(
                    f"\x1b[{list_top};1H\x1b[2K删除 {victim} ？按 y 确认，其它键取消"[
                        :list_w
                    ]
                )
                sys.stdout.flush()
                if msvcrt.getch() in (b"y", b"Y"):
                    on_delete(victim)
                    if not image_ids:
                        return None
                    idx = min(idx, len(image_ids) - 1)
                    drawn = None
    finally:
        sys.stdout.write("\x1b[?25h\x1b[?1049l")
        sys.stdout.flush()
