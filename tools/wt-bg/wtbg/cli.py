"""WT background rotator CLI.

Subcommands:
  import-seed <urls.txt>  download favorite images into the library (one-time)
  rotate                  pick + apply next background (run by scheduler every N min)
  skip                    skip the current background, show next (run by hotkey)
  panel                   open the in-pane picker (Ctrl+Shift+B), pick != current = skip
  taste                   summarize library tags → taste.json (search keywords + gen prompt)
  daily                   taste → search 8 pexels + gen 2 AI → rename-on-add + inject
"""

from __future__ import annotations

import argparse
import json
import os
import re
import shutil
import sys
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass
from datetime import UTC, datetime
from pathlib import Path

import requests

# Allow running as a standalone script (python .../wtbg/cli.py) from any cwd,
# so Task Scheduler / hotkey invocations don't need -m or a working dir.
sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from wtbg.backfill import (
    MIN_DIMENSION,
    LowResolutionImage,
    scan_lowres_library,
    validate_candidate,
    write_manifest,
    write_scan_report,
)
from wtbg.engine import RotationEngine
from wtbg.generator import DEFAULT_MODEL, generate_image
from wtbg.library import download_image, scan_library, url_to_filename
from wtbg.naming import describe_image
from wtbg.phash import phash
from wtbg.search import is_duplicate_of_library, search_pexels
from wtbg.store import StateStore
from wtbg.taste import HARD_NEGATIVE_KEYWORDS, save_taste, summarize_taste
from wtbg.wt_settings import WT_SETTINGS_PATH, apply_background_to_file

LIBRARY_DIR = Path(r"C:\Users\cent\Pictures\WT\lib")
STATE_PATH = Path(r"C:\Users\cent\Pictures\WT\lib\state.json")
# 不设 LITELLM_KEY 时传 None，让 generate_image/summarize_taste 走 wtbg.keys 的
# cent→休眠→车厘子 故障转移链；设了就强制用那一个（不 fallback，方便调试/指定单key）。
API_KEY = os.environ.get("LITELLM_KEY") or os.environ.get("LITELLM_API_KEY")
# diffuse, no point-focal (multi-pane safe); dark, no color band
GEN_PROMPT = (
    "Dark monochrome starfield background, diffuse, no point focal object, "
    "no milky way band, strictly dark grayscale, subtle depth and atmosphere, "
    "suitable as a wide terminal wallpaper"
)
# daily batch is capacity-based: search + generate only when the active library
# is below 50 images. 50+ pauses acquisition until exclusions bring it down.
GEN_COUNT = 2
SEARCH_COUNT = 2


def daily_batch_counts(active_count: int) -> tuple[int, int]:
    """Return (web_search_count, ai_generation_count) for the active library."""
    if active_count > 150:
        return (0, 0)
    if active_count >= 100:
        return (2, 2)
    if active_count >= 80:
        return (4, 2)
    if active_count >= 40:
        return (6, 2)
    return (8, 2)


PEXELS_KEY = os.environ.get("PEXELS_API_KEY")
TASTE_PATH = LIBRARY_DIR / "taste.json"
# score-0 (excluded) images are moved here instead of staying mixed into the
# active library — engine.py only flags `excluded`, this is the file move.
EXCLUDED_DIR = LIBRARY_DIR / "excluded"

# pHash dedupe threshold (Hamming bits). Lower = stricter (fewer false kills,
# more dups slip through); higher = looser (catches more dups but risks
# removing legitimately distinct images). 6 ≈ "very similar"; the dedupe
# command uses this, and search/gen reject images within this of existing.
DEDUPE_THRESHOLD = 6
BACKFILL_GENERATION_SIZE = "2048x2048"
BACKFILL_REPORT_DIR = Path(
    r"C:\Users\cent\Documents\NumDesOutput\codex-tasks\wt-bg-backfill"
)
BACKFILL_STAGING_DIR = BACKFILL_REPORT_DIR / "staging"

# Vision tags are a second safety gate: Pexels' alt text can ignore negative
# query terms (for example, a portrait returned for "dark water").
REJECTED_VISUAL_TAGS = frozenset(
    {
        "man",
        "woman",
        "person",
        "people",
        "portrait",
        "face",
        "human",
        "child",
        "children",
        "boy",
        "girl",
        "profile",
        "selfie",
        "body",
    }
)


def _has_rejected_visual_tags(tags: list[str]) -> bool:
    return any(tag.strip().lower().replace("_", " ") in REJECTED_VISUAL_TAGS for tag in tags)


# WT command-palette entries: Ctrl+Shift+P → "切换背景图" / "❤ 加红心".
# newTab actions that run `skip`/`like` and exit 0; WT's default
# closeOnExit=graceful auto-closes the tab. For instant use, the Ctrl+Shift+B
# (skip) and Ctrl+Shift+L (like) AHK hotkeys have no tab flash.
_VENV = r"C:\Pro\ExcelToolsAlbum\ExcelDna-Pro\NumDesTools\tools\wt-bg\.venv\Scripts\python.exe"
_CLI = r"C:\Pro\ExcelToolsAlbum\ExcelDna-Pro\NumDesTools\tools\wt-bg\wtbg\cli.py"


def _palette_action(name: str, action_id: str, subcmd: str) -> dict:
    # newWindow opens a SEPARATE WT window (not a tab in the current window),
    # runs the CLI synchronously, pwsh exits 0 → tab closes → empty window
    # closes. Leaves the current WT window's tabs/focus untouched.
    return {
        "command": {
            "action": "newWindow",
            "commandline": f"pwsh -NoProfile -NonInteractive -Command \"& '{_VENV}' '{_CLI}' {subcmd}\"",
        },
        "icon": "🖼" if subcmd == "skip" else "❤",
        "id": action_id,
        "name": name,
    }


PALETTE_ACTIONS = [
    _palette_action("wt背景切换", "User.wtbg.skip", "skip"),
    _palette_action("wt背景加红心", "User.wtbg.like", "like"),
]


# Auto-rotate gate: skip if the last switch (auto or manual) was less than
# this many seconds ago. Kept under schtasks' 15min so clock drift doesn't
# bump a valid rotate into the next slot (doubling the gap to 30min).
MIN_INTERVAL_SEC = 14 * 60


def _now_iso() -> str:
    return datetime.now(UTC).isoformat()


def _elapsed_sec(last_iso: str | None, now: datetime | None = None) -> float | None:
    """Seconds since ``last_iso``, or None if missing/unparseable. Gate logic."""
    if not last_iso:
        return None
    try:
        dt = datetime.fromisoformat(last_iso)
    except ValueError:
        return None
    if dt.tzinfo is None:
        dt = dt.replace(tzinfo=UTC)
    return ((now or datetime.now(UTC)) - dt).total_seconds()


def _engine() -> RotationEngine:
    state = StateStore(STATE_PATH).load()
    image_ids = scan_library(str(LIBRARY_DIR))
    eng = RotationEngine(state, image_ids)
    dirty = _reconcile_excluded_history(eng)
    active_ids = set(image_ids)
    for image_id in list(state.get("images", {})):
        entry = state["images"][image_id]
        if image_id not in active_ids:
            if not entry.get("orphaned") or entry.get("pending"):
                entry["orphaned"] = True
                entry["pending"] = False
                dirty = True
        elif entry.pop("orphaned", None) is not None:
            dirty = True
    for image_id in image_ids:
        entry = eng.to_state().get("images", {}).get(image_id, {})
        if (
            entry.get("excluded")
            or entry.get("score", RotationEngine._DEFAULT_SCORE) <= 0
        ):
            entry["excluded"] = True
            _move_if_excluded(eng, image_id)
            dirty = True
    if dirty:
        _save(eng)
    return eng


def _reconcile_excluded_history(eng: RotationEngine) -> bool:
    """Restore archived blacklist files as persistent score-zero tombstones."""
    state = eng.to_state()
    images = state.setdefault("images", {})
    archived_ids = set(scan_library(str(EXCLUDED_DIR)))
    dirty = False

    for image_id in archived_ids:
        entry = images.setdefault(image_id, {})
        for key, value in RotationEngine._DEFAULTS.items():
            if key not in entry:
                entry[key] = list(value) if isinstance(value, list) else value
                dirty = True
        for key, value in (
            ("score", 0),
            ("excluded", True),
            ("is_new", False),
            ("pending", False),
        ):
            if entry.get(key) != value:
                entry[key] = value
                dirty = True

    queue = state.get("queue", [])
    active_queue = [image_id for image_id in queue if image_id not in archived_ids]
    if active_queue != queue:
        state["queue"] = active_queue
        dirty = True

    pending = state.get("pending_new", [])
    active_pending = [
        item
        for item in pending
        if (item[0] if isinstance(item, (list, tuple)) and item else item)
        not in archived_ids
    ]
    if active_pending != pending:
        state["pending_new"] = active_pending
        dirty = True

    return dirty


def _library_hashes(exclude: set[str] | None = None) -> list[str]:
    """pHash of every image currently in the library dir. Used to reject
    near-duplicate downloads/AI gens before they enter rotation. `exclude`
    filenames are skipped (e.g. a just-downloaded file being checked)."""
    out: list[str] = []
    excl = exclude or set()
    for fn in scan_library(str(LIBRARY_DIR)):
        if fn in excl:
            continue
        try:
            out.append(phash(str(LIBRARY_DIR / fn)))
        except Exception:
            # unreadable/corrupt image — skip rather than crash the daily batch
            continue
    return out


def _save(engine: RotationEngine) -> None:
    StateStore(STATE_PATH).save(engine.to_state())


def _persist(engine: RotationEngine) -> None:
    """Save state + stamp last_switch_at (only after a real switch: rotate/skip)."""
    state = engine.to_state()
    state["last_switch_at"] = _now_iso()
    StateStore(STATE_PATH).save(state)


def _safe_failure_detail(error: Exception) -> str:
    detail = str(error)
    detail = re.sub(r"Bearer\s+\S+", "Bearer <redacted>", detail, flags=re.IGNORECASE)
    return re.sub(r"\bsk-[A-Za-z0-9_-]+", "sk-<redacted>", detail)


def _append_daily_run(state: dict, summary: dict) -> None:
    state.setdefault("daily_runs", []).append(summary)
    StateStore(STATE_PATH).save(state)


def _current_image_id() -> str | None:
    """The basename of the image WT currently shows in profiles.defaults."""
    try:
        settings = json.loads(Path(WT_SETTINGS_PATH).read_text(encoding="utf-8"))
        bg = settings.get("profiles", {}).get("defaults", {}).get("backgroundImage")
        return Path(bg).name if bg else None
    except Exception:
        return None


def _apply(image_id: str) -> None:
    apply_background_to_file(WT_SETTINGS_PATH, str(LIBRARY_DIR / image_id))


def _move_if_excluded(eng: RotationEngine, image_id: str) -> None:
    """Move a score-zero image out of the active library, preserving its
    score-zero state tombstone so the same id cannot re-enter rotation.

    The state can outlive the file (manual cleanup) and an earlier failed move
    can leave the same basename in ``excluded``.  Neither case should crash a
    skip/panel action or leave a dead item in the picker.
    """
    entry = eng.to_state().get("images", {}).get(image_id)
    if not entry or not entry.get("excluded"):
        return

    src = LIBRARY_DIR / image_id
    EXCLUDED_DIR.mkdir(parents=True, exist_ok=True)
    dst = EXCLUDED_DIR / image_id
    if src.exists():
        if dst.exists():
            # It was already backed up by an earlier attempt; do not overwrite
            # the backup.  The active copy is now safe to remove.
            src.unlink()
        else:
            src.rename(dst)

    # Whether the source was missing or already backed up, remove it from the
    # active rotation list while retaining the excluded historical state.
    eng.exclude_from_rotation(image_id)


def _record_panel_skips(eng: RotationEngine, path: list[str]) -> None:
    """Commit each distinct image before the confirmed target as one skip."""
    seen: set[str] = set()
    for image_id in path[:-1]:
        if image_id in eng.image_ids and image_id not in seen:
            eng.record_skip(image_id)
            _move_if_excluded(eng, image_id)
            seen.add(image_id)


def _git_commit_lib(msg: str) -> None:
    """Best-effort git add+commit of the library dir (images + state). No-op if not a repo."""
    if os.environ.get("WT_BG_SKIP_LIB_COMMIT") == "1":
        return
    import subprocess

    lib = str(LIBRARY_DIR)
    if not (LIBRARY_DIR / ".git").exists():
        return
    try:
        subprocess.run(["git", "-C", lib, "add", "-A"], check=True, capture_output=True)
        subprocess.run(["git", "-C", lib, "commit", "-m", msg], capture_output=True)
    except Exception:
        pass


def cmd_import(urls_file: str) -> int:
    LIBRARY_DIR.mkdir(parents=True, exist_ok=True)
    eng = _engine()
    urls = [
        ln.strip()
        for ln in Path(urls_file).read_text(encoding="utf-8").splitlines()
        if ln.strip()
    ]
    for url in urls:
        fn = url_to_filename(url)
        if (LIBRARY_DIR / fn).exists():
            continue
        try:
            download_image(url, str(LIBRARY_DIR))
            print(f"  + {fn}")
        except Exception as ex:
            print(f"  ! {fn}: {ex}", file=sys.stderr)
    _save(eng)
    _git_commit_lib(f"import-seed: +{len(urls)} urls")
    return 0


def cmd_rotate(force: bool = False) -> int:
    state = StateStore(STATE_PATH).load()
    if not force:
        elapsed = _elapsed_sec(state.get("last_switch_at"))
        if elapsed is not None and elapsed < MIN_INTERVAL_SEC:
            print(
                f"rotate: {int(elapsed)}s since last switch (< {MIN_INTERVAL_SEC}s), skip"
            )
            return 0
    eng = RotationEngine(state, scan_library(str(LIBRARY_DIR)))
    nxt = eng.pick_next()
    if not nxt:
        print("library empty", file=sys.stderr)
        return 1
    _apply(nxt)
    eng.record_shown(nxt)
    _persist(eng)
    print(nxt)
    return 0


def cmd_reshuffle() -> int:
    """Clear the queue so pick_next rebuilds by score tier (新→满分→中性→减分),
    then apply the first pick immediately. Bypasses the 15min gate (manual)."""
    state = StateStore(STATE_PATH).load()
    state["queue"] = []
    eng = RotationEngine(state, scan_library(str(LIBRARY_DIR)))
    nxt = eng.pick_next()
    if not nxt:
        print("library empty", file=sys.stderr)
        return 1
    _apply(nxt)
    eng.record_shown(nxt)
    _persist(eng)
    print(f"reshuffled -> {nxt}")
    return 0


def cmd_activate_new() -> int:
    """Activate today's pending new batch (9am) — clear pending + inject to
    front of queue so the next rotate shows them first."""
    state = StateStore(STATE_PATH).load()
    pending = state.get("pending_new", [])
    if not pending:
        print("no pending new to activate")
        return 0
    eng = RotationEngine(state, scan_library(str(LIBRARY_DIR)))
    imgs = eng.to_state().setdefault("images", {})
    for n, tags in pending:
        if n in imgs:
            imgs[n]["pending"] = False
    eng.inject_new_batch([n for n, _ in pending])
    for n, tags in pending:
        if tags:
            eng.set_tags(n, tags)
    state = eng.to_state()
    state["pending_new"] = []
    StateStore(STATE_PATH).save(state)
    _git_commit_lib(f"activate 9am: {len(pending)} new")
    print(f"activated {len(pending)} new (queue front)")
    return 0


def cmd_skip() -> int:
    eng = _engine()
    cur = _current_image_id()
    if cur and cur in eng.image_ids:
        nxt = eng.record_skip(cur)
        _move_if_excluded(eng, cur)
    else:
        nxt = eng.pick_next()  # current not in library: advance without recording
    if not nxt:
        print("library empty", file=sys.stderr)
        return 1
    _apply(nxt)
    eng.record_shown(nxt)  # mark the newly-shown image so the next rotate advances
    _persist(eng)  # manual switch — reset the auto-rotate gate timer
    print(nxt)
    return 0


def cmd_panel() -> int:
    """Ctrl+Shift+B: open the in-pane picker. Enter picks; b blacklists and
    archives the highlighted image; Shift+D permanently deletes it."""
    from wtbg.panel_tui import pick_image

    eng = _engine()
    cur = _current_image_id()

    def _on_delete(iid: str) -> None:
        eng.remove_image(iid)
        p = LIBRARY_DIR / iid
        if p.exists():
            p.unlink()
        _save(eng)
        _git_commit_lib(f"panel: deleted {iid}")

    def _on_blacklist(iid: str, next_id: str) -> str | None:
        nonlocal cur
        if (
            iid not in eng.image_ids
            or next_id not in eng.image_ids
            or next_id == iid
            or not (LIBRARY_DIR / iid).is_file()
            or not (LIBRARY_DIR / next_id).is_file()
        ):
            return None
        if not any(candidate != iid for candidate in eng.image_ids):
            return None

        was_current = iid == cur
        previous_entry = dict(eng.to_state()["images"][iid])
        previous_queue = list(eng.to_state().get("queue", []))
        previous_ids = eng.image_ids.copy()
        if was_current:
            try:
                _apply(next_id)
            except Exception as exc:
                print(f"panel: cannot switch to {next_id}: {exc}", file=sys.stderr)
                return None

        eng.blacklist_image(iid)
        try:
            _move_if_excluded(eng, iid)
        except Exception as exc:
            eng.to_state()["images"][iid] = previous_entry
            eng.to_state()["queue"] = previous_queue
            eng.image_ids[:] = previous_ids
            if was_current:
                try:
                    _apply(iid)
                except Exception:
                    pass
            print(f"panel: cannot archive {iid}: {exc}", file=sys.stderr)
            return None

        if was_current:
            eng.record_shown(next_id)
            _persist(eng)
            cur = next_id
        else:
            _save(eng)
        _git_commit_lib(f"panel: blacklisted {iid}")
        return next_id if was_current else None

    result = pick_image(
        eng.image_ids,
        cur,
        eng.to_state().get("images", {}),
        str(LIBRARY_DIR),
        _on_delete,
        on_blacklist=_on_blacklist,
    )
    if isinstance(result, tuple):
        chosen, path = result
    else:
        chosen, path = result, [result] if result else []
    if not chosen or chosen == cur:
        return 0
    if chosen not in eng.image_ids:
        # The picker can outlive an external library cleanup. Never apply a
        # stale filename from its snapshot; reconcile it from state and queue.
        eng.remove_image(chosen)
        _save(eng)
        print(f"picker selection no longer exists: {chosen}", file=sys.stderr)
        return 0
    if cur and cur in eng.image_ids:
        _record_panel_skips(eng, path)
    _apply(chosen)
    eng.record_shown(chosen)
    _persist(eng)  # manual switch — reset the auto-rotate gate timer
    print(chosen)
    return 0


def _rename_on_add(old_fn: str, is_ai: bool, taken: set[str]) -> tuple[str, list[str]]:
    """Describe + rename a newly-added image by content (vision). AI images get a
    -ai suffix; web images don't. Returns (new_filename, tags)."""
    d = describe_image(str(LIBRARY_DIR / old_fn), API_KEY)
    slug = d.get("slug", "image")
    provenance = next(
        (
            prefix
            for prefix in ("lazycreat-", "litellm-", "gen-")
            if old_fn.startswith(prefix)
        ),
        "",
    )
    if provenance:
        slug = provenance + slug
    if is_ai:
        slug += "-ai"
    new = _unique_name(slug, Path(old_fn).suffix, taken)
    os.rename(LIBRARY_DIR / old_fn, LIBRARY_DIR / new)
    return new, d.get("tags", [])


def cmd_taste() -> int:
    """Summarize the library's taste (non-excluded tags → LLM → taste.json) for
    the next daily. Run manually or as part of cmd_daily."""
    eng = _engine()
    taste = summarize_taste(eng.to_state(), API_KEY)
    save_taste(TASTE_PATH, taste)
    print(
        f"taste.json saved:\n  search_keywords={taste.get('search_keywords')}\n  "
        f"gen_prompt={taste.get('gen_prompt', '')[:100]}"
    )
    return 0


def cmd_backfill_tags() -> int:
    """Fill missing image tags without renaming files or changing scores."""
    eng = _engine()
    images = eng.to_state()["images"]
    targets = [iid for iid in eng.image_ids if not images[iid].get("tags")]
    if not targets:
        print("nothing to backfill (all images have tags)")
        return 0

    done = 0

    def work(image_id: str) -> tuple[str, dict | None]:
        try:
            return image_id, describe_image(str(LIBRARY_DIR / image_id), API_KEY)
        except Exception as ex:
            print(f"  ! {image_id}: {ex}", file=sys.stderr)
            return image_id, None

    with ThreadPoolExecutor(max_workers=5) as pool:
        futures = [pool.submit(work, image_id) for image_id in targets]
        for future in as_completed(futures):
            image_id, details = future.result()
            tags = details.get("tags") if details else None
            if not tags:
                continue
            eng.set_tags(image_id, tags)
            print(f"  + {image_id}: {', '.join(tags)}")
            done += 1

    _save(eng)
    _git_commit_lib(f"backfill-tags: {done} images")
    print(f"backfilled {done}/{len(targets)}")
    return 0


def _backfill_prompt(record: LowResolutionImage) -> str:
    """Derive a provider prompt from the target's recorded style tags."""
    style = ", ".join(record.tags) or "dark atmospheric terminal wallpaper"
    return f"{GEN_PROMPT}; preserve style cues: {style}; high resolution"


@dataclass(frozen=True, slots=True)
class BackfillOutcome:
    accepted: list[tuple[str, list[str]]]
    rejected: list[str]
    unresolved: list[str]
    provider_failures: list[str]
    providers: list[str]
    accepted_dimensions: list[tuple[str, int, int]]


def _admit_backfill_candidates(
    candidates: list[Path],
    taken: set[str],
    existing_hashes: list[str],
    rejected: list[str],
) -> list[tuple[Path, tuple[int, int]]]:
    """Return validated, non-duplicate staged candidates only."""
    accepted: list[tuple[Path, tuple[int, int]]] = []
    for candidate in candidates:
        validation = validate_candidate(candidate)
        if not validation.accepted:
            rejected.append(f"{candidate.name}: {validation.reason}")
            continue
        try:
            candidate_hash = phash(str(candidate))
        except (OSError, ValueError):
            rejected.append(f"{candidate.name}: unreadable for dedupe")
            continue
        if is_duplicate_of_library(candidate_hash, existing_hashes, DEDUPE_THRESHOLD):
            rejected.append(f"{candidate.name}: near-duplicate")
            continue
        existing_hashes.append(candidate_hash)
        accepted.append((candidate, (validation.width, validation.height)))
    return accepted


def _run_real_backfill(
    records: list[LowResolutionImage],
    state: dict,
    quota: int = 10,
    max_attempts: int | None = None,
) -> BackfillOutcome:
    """Generate bounded target-cycled candidates and append them as pending."""
    BACKFILL_STAGING_DIR.mkdir(parents=True, exist_ok=True)
    taken = set(scan_library(str(LIBRARY_DIR)))
    existing_hashes = _library_hashes()
    accepted: list[tuple[str, list[str]]] = []
    rejected: list[str] = []
    unresolved: list[str] = []
    provider_failures: list[str] = []
    providers: list[str] = []
    accepted_dimensions: list[tuple[str, int, int]] = []
    attempts = max_attempts if max_attempts is not None else max(1, len(records))
    unresolved_names = {record.filename for record in records}
    for attempt in range(attempts):
        if len(accepted) >= quota or not records:
            break
        record = records[attempt % len(records)]
        candidates: list[Path] = []
        query = " ".join(record.tags) or "dark atmospheric wallpaper"
        if PEXELS_KEY:
            try:
                providers.append("pexels")
                for filename in search_pexels(
                    query,
                    3,
                    str(BACKFILL_STAGING_DIR),
                    PEXELS_KEY,
                    [],
                    page=attempt + 1,
                    skip_existing=True,
                ):
                    candidates.append(BACKFILL_STAGING_DIR / filename)
            except (
                OSError,
                RuntimeError,
                ValueError,
                requests.exceptions.RequestException,
            ) as error:
                provider_failures.append(f"{record.filename}: pexels: {error}")
        else:
            provider_failures.append(f"{record.filename}: pexels: API key missing")
        try:
            providers.append("ai")
            generated = generate_image(
                _backfill_prompt(record),
                str(BACKFILL_STAGING_DIR),
                API_KEY,
                size=BACKFILL_GENERATION_SIZE,
            )
            candidates.append(BACKFILL_STAGING_DIR / generated)
        except (
            OSError,
            RuntimeError,
            ValueError,
            requests.exceptions.RequestException,
        ) as error:
            provider_failures.append(f"{record.filename}: ai: {error}")
        admitted = _admit_backfill_candidates(
            candidates, taken, existing_hashes, rejected
        )
        for candidate, (width, height) in admitted:
            if len(accepted) >= quota:
                break
            new_name = _unique_name(candidate.stem, candidate.suffix, taken)
            destination = LIBRARY_DIR / new_name
            temporary = destination.with_suffix(destination.suffix + ".tmp")
            shutil.copyfile(candidate, temporary)
            os.replace(temporary, destination)
            accepted.append((new_name, list(record.tags)))
            accepted_dimensions.append((new_name, width, height))
            unresolved_names.discard(record.filename)
        if len(accepted) >= quota:
            break
    if len(accepted) < quota:
        unresolved.extend(
            record.filename for record in records if record.filename in unresolved_names
        )
    if accepted:
        images = state.setdefault("images", {})
        pending = state.setdefault("pending_new", [])
        for filename, tags in accepted:
            images[filename] = {
                "is_new": True,
                "pending": True,
                "score": RotationEngine._DEFAULT_SCORE,
                "last_shown": -1,
                "shown_count": 0,
                "excluded": False,
                "tags": tags,
            }
            pending.append([filename, tags])
        StateStore(STATE_PATH).save(state)
    return BackfillOutcome(
        accepted,
        rejected,
        unresolved,
        provider_failures,
        list(dict.fromkeys(providers)),
        accepted_dimensions,
    )


def cmd_backfill_lowres(
    scan_only: bool = False, real: bool = False, quota: int = 10
) -> int:
    """Scan low-resolution images and optionally stage future replacements."""
    state = StateStore(STATE_PATH).load()
    records = scan_lowres_library(LIBRARY_DIR, state)
    report = write_scan_report(records, BACKFILL_REPORT_DIR, LIBRARY_DIR, STATE_PATH)
    print(f"low-res images: {len(records)} (maximum dimension below {MIN_DIMENSION}px)")
    for record in records:
        metadata = ", ".join(record.tags) or "no tags"
        print(
            f"  {record.filename}: {record.width}x{record.height}; tags={metadata}; score={record.score}; pending={record.pending}"
        )
    print(f"scan report: {report}")
    if scan_only or not real:
        print("scan-only: library and state unchanged")
        return 0
    outcome = _run_real_backfill(records, state, quota, max(1, quota * 2))
    manifest = {
        "mode": "real",
        "minimum_dimension": MIN_DIMENSION,
        "staging_dir": str(BACKFILL_STAGING_DIR),
        "targets": [record.filename for record in records],
        "quota": quota,
        "accepted": [filename for filename, _ in outcome.accepted],
        "accepted_dimensions": [
            {"filename": filename, "width": width, "height": height}
            for filename, width, height in outcome.accepted_dimensions
        ],
        "rejected": outcome.rejected,
        "unresolved": outcome.unresolved,
        "provider_failures": outcome.provider_failures,
        "providers": outcome.providers,
    }
    manifest_path = write_manifest(
        manifest, BACKFILL_REPORT_DIR, "lowres-manifest.json"
    )
    print(
        f"accepted {len(outcome.accepted)} replacement(s); "
        f"unresolved {len(outcome.unresolved)}; staging manifest: {manifest_path}"
    )
    return int(len(outcome.accepted) < quota)


def _search_pexels_candidates(
    query: str,
    count: int,
    negative_keywords: list[str],
    max_pages: int = 5,
) -> list[str]:
    """Collect compensation candidates across provider pages.

    The daily caller applies pHash and state admission after this function, so
    it must receive more than ``count`` candidates when the first page is
    already in the library or near-duplicate.
    """
    candidates: list[str] = []
    seen: set[str] = set()
    for page in range(1, max_pages + 1):
        try:
            page_candidates = search_pexels(
                query,
                count,
                str(LIBRARY_DIR),
                PEXELS_KEY,
                negative_keywords=negative_keywords,
                page=page,
            )
        except TypeError as error:
            # Keep unit-test/manual adapters with the original five-argument
            # provider signature working while the production provider uses
            # paging for compensation.
            if "unexpected keyword argument 'page'" not in str(error):
                raise
            page_candidates = search_pexels(
                query,
                count,
                str(LIBRARY_DIR),
                PEXELS_KEY,
                negative_keywords=negative_keywords,
            )
        for filename in page_candidates:
            if filename not in seen:
                seen.add(filename)
                candidates.append(filename)
    return candidates


def cmd_daily(search_count: int | None = None, gen_count: int | None = None) -> int:
    """Daily batch: (1) taste summary (tags → LLM → taste.json), (2) search
    `search_count` pexels images by derived keywords, (3) generate `gen_count`
    AI images by derived prompt, (4) rename-on-add (vision) + tag + inject."""
    LIBRARY_DIR.mkdir(parents=True, exist_ok=True)
    eng = _engine()
    state = eng.to_state()
    capacity_search, capacity_gen = daily_batch_counts(len(eng.image_ids))
    search_count = capacity_search if search_count is None else search_count
    gen_count = capacity_gen if gen_count is None else gen_count
    if search_count == 0 and gen_count == 0:
        print(
            f"daily: library has {len(eng.image_ids)} active images (>50), skip search + generation"
        )
        return 0

    # 1. taste summary
    taste = summarize_taste(state, API_KEY)
    save_taste(TASTE_PATH, taste)
    keywords = taste.get("search_keywords", [])
    gen_prompt = taste.get("gen_prompt") or GEN_PROMPT
    negative_keywords = taste.get("negative_keywords", [])
    negative_prompt = taste.get("negative_prompt", "")
    taste_fallback_reason = taste.get("fallback_reason")
    if negative_prompt:
        gen_prompt = f"{gen_prompt}. {negative_prompt}."
    print(f"taste: kw={keywords} prompt={gen_prompt[:70]}...")

    taken = set(eng.image_ids)
    new_entries: list[tuple[str, list[str]]] = []

    # 2. search pexels (spread across derived keywords)
    existing_hashes = _library_hashes()
    searched = 0
    search_failures: list[str] = []
    evaluation_failures: list[str] = []
    taste_failures = [f"taste:{taste_fallback_reason}"] if taste_fallback_reason else []
    for kw in keywords:
        if searched >= search_count:
            break
        need = search_count - searched
        try:
            fns = _search_pexels_candidates(
                kw,
                need,
                [
                    *negative_keywords,
                    *HARD_NEGATIVE_KEYWORDS,
                ],
                max_pages=5,
            )
        except Exception as ex:
            print(f"  ! search '{kw}': {ex}", file=sys.stderr)
            search_failures.append(f"search:{_safe_failure_detail(ex)}")
            continue
        for fn in fns:
            if searched >= search_count:
                break
            if fn in taken:
                continue
            # dedupe: reject if too similar to an existing library image
            try:
                new_hash = phash(str(LIBRARY_DIR / fn))
            except Exception:
                new_hash = ""
            if new_hash and is_duplicate_of_library(
                new_hash, existing_hashes, DEDUPE_THRESHOLD
            ):
                print(f"  ~ skip [web:{kw}] {fn} (near-duplicate of existing)")
                try:
                    (LIBRARY_DIR / fn).unlink()
                except Exception:
                    pass
                continue
            if new_hash:
                existing_hashes.append(new_hash)
            taken.add(fn)
            try:
                new, tags = _rename_on_add(fn, is_ai=False, taken=taken)
                if _has_rejected_visual_tags(tags):
                    print(f"  ~ skip [web:{kw}] {fn} (rejected visual tags: {tags})")
                    evaluation_failures.append(
                        f"search:rejected_visual_tags {fn}: {','.join(tags)}"
                    )
                    try:
                        (LIBRARY_DIR / new).unlink()
                    except OSError:
                        pass
                    taken.discard(fn)
                    taken.discard(new)
                    continue
                print(f"  + [web:{kw}] {new}")
            except Exception as ex:
                print(f"  ! name {fn}, kept: {ex}", file=sys.stderr)
                evaluation_failures.append(f"naming:{_safe_failure_detail(ex)}")
                new, tags = fn, []
            new_entries.append((new, tags))
            searched += 1
        # Later pages are compensation candidates. Remove any downloaded
        # candidates that were not accepted; otherwise paging would silently
        # grow the library outside state.json.
        for fn in fns:
            if fn not in taken:
                try:
                    (LIBRARY_DIR / fn).unlink()
                except OSError:
                    pass

    # 3. generate AI images (by derived prompt)
    gen_done = 0
    generation_failures: list[str] = []
    for _ in range(gen_count):
        try:
            fn = generate_image(gen_prompt, str(LIBRARY_DIR), API_KEY)
        except Exception as ex:
            print(f"  ! gen failed: {ex}", file=sys.stderr)
            generation_failures.append(f"generation:{_safe_failure_detail(ex)}")
            continue
        # dedupe: reject if the generated image is too similar to existing
        try:
            new_hash = phash(str(LIBRARY_DIR / fn))
        except Exception:
            new_hash = ""
        if new_hash and is_duplicate_of_library(
            new_hash, existing_hashes, DEDUPE_THRESHOLD
        ):
            print(f"  ~ skip [ai] {fn} (near-duplicate of existing)")
            generation_failures.append("generation:near-duplicate")
            try:
                (LIBRARY_DIR / fn).unlink()
            except Exception:
                pass
            continue
        if new_hash:
            existing_hashes.append(new_hash)
        try:
            new, tags = _rename_on_add(fn, is_ai=True, taken=taken)
            print(f"  + [ai] {new}")
        except Exception as ex:
            print(f"  ! name {fn}, kept: {ex}", file=sys.stderr)
            evaluation_failures.append(f"naming:{_safe_failure_detail(ex)}")
            new, tags = fn, []
        new_entries.append((new, tags))
        gen_done += 1

    # 4. mark pending (9am activation) + save + git — new images stay out of
    # rotation until `activate-new` runs at 09:00 (user wants 9am start, not 3am).
    if new_entries:
        eng = _engine()  # rescan includes the new files
        state = eng.to_state()
        imgs = state.setdefault("images", {})
        for n, tags in new_entries:
            entry = imgs.setdefault(n, {})
            entry["is_new"] = True
            entry["pending"] = True
            if tags:
                entry["tags"] = tags
        pending_new = state.setdefault("pending_new", [])
        pending_new.extend([n, tags] for n, tags in new_entries)
        StateStore(STATE_PATH).save(state)
    failed_generations = gen_count - gen_done
    if failed_generations:
        status = "generation_failed" if gen_done == 0 else "partial_generation"
    elif evaluation_failures:
        status = "partial_evaluation"
    elif search_failures or searched < search_count:
        status = "search_failed"
    elif taste_failures:
        status = "taste_fallback"
    else:
        status = "full_success" if gen_count else "search_only_success"
    state = StateStore(STATE_PATH).load()
    _append_daily_run(
        state,
        {
            "timestamp": _now_iso(),
            "model": DEFAULT_MODEL,
            "requested_generation_count": gen_count,
            "completed_generation_count": gen_done,
            "failed_generation_count": failed_generations,
            "requested_search_count": search_count,
            "completed_search_count": searched,
            "status": status,
            "provider_failures": [
                *generation_failures,
                *search_failures,
                *evaluation_failures,
                *taste_failures,
                *(
                    [f"search:incomplete {searched}/{search_count}"]
                    if searched < search_count
                    else []
                ),
            ],
        },
    )
    _git_commit_lib(
        f"daily: +{len(new_entries)} ({searched} search + {gen_done} gen, pending 9am)"
    )
    print(
        f"+{len(new_entries)} new ({searched} search + {gen_done} gen), pending 9am activation"
    )
    return int(status not in {"full_success", "search_only_success"})


def cmd_reset_weights() -> int:
    """Reset active scores and history without reviving excluded images."""
    eng = _engine()
    eng.reset_weights()
    _save(eng)
    print(
        f"reset: active scores reset to {RotationEngine._DEFAULT_SCORE}; excluded preserved; "
        "last_shown/shown_count cleared; is_new preserved"
    )
    return 0


def cmd_simulate() -> int:
    """Demo the preference logic on a throwaway state — no writes to state.json.
    Shows round-robin, skip pushback, and two-skip exclusion."""
    ids = scan_library(str(LIBRARY_DIR))
    if not ids:
        print("library empty", file=sys.stderr)
        return 1
    eng = RotationEngine({}, ids)
    print(f"library: {len(ids)} images (throwaway state, not saved)")
    print("-- round-robin (first 4) --")
    for _ in range(4):
        n = eng.pick_next()
        print(f"  show {n}")
        eng.record_shown(n)
    print("-- skip the next one twice, watch it pushed back --")
    target = eng.pick_next()
    for _ in range(2):
        nxt = eng.record_skip(target)
        print(f"  skip {target} -> next {nxt}")
        eng.record_shown(nxt)
    print(f"  {target} now? {eng.to_state()['images'][target]}")
    print("-- two-skip exclusion (skip an id 2x) --")
    victim = ids[0]
    for _ in range(2):
        eng.record_skip(victim)
    st = eng.to_state()["images"][victim]
    print(
        f"  {victim}: score={st['score']} excluded={st['excluded']} (file NOT deleted)"
    )
    return 0


_AUTO_PREFIXES = ("pexels-photo-", "gen-", "lazycreat-", "litellm-")


def _unique_name(slug: str, ext: str, taken: set[str]) -> str:
    base = slug or "image"
    name = f"{base}{ext}"
    n = 2
    while name in taken or (LIBRARY_DIR / name).exists():
        name = f"{base}-{n}{ext}"
        n += 1
    taken.add(name)
    return name


def _content_name(old_fn: str, slug: str) -> str:
    provenance = next(
        (
            prefix
            for prefix in ("lazycreat-", "litellm-", "gen-")
            if old_fn.startswith(prefix)
        ),
        "",
    )
    return f"{provenance}{slug or 'image'}"


def cmd_rename_by_content() -> int:
    """Rename auto-named images (pexels-photo-* / gen-*) to a content slug via
    vision, storing feature tags. Concurrent. Idempotent (skips already-slugged)."""
    eng = _engine()
    to_rename = [i for i in eng.image_ids if i.startswith(_AUTO_PREFIXES)]
    if not to_rename:
        print("nothing to rename (all already content-named)")
        return 0
    taken = set(eng.image_ids)
    done = 0

    def work(old: str):
        try:
            return old, describe_image(str(LIBRARY_DIR / old), API_KEY)
        except Exception as ex:
            print(f"  ! {old}: {ex}", file=sys.stderr)
            return old, None

    with ThreadPoolExecutor(max_workers=5) as ex:
        for fut in as_completed([ex.submit(work, old) for old in to_rename]):
            old, d = fut.result()
            if d is None:
                continue
            new = _unique_name(
                _content_name(old, d.get("slug", "image")), Path(old).suffix, taken
            )
            os.rename(LIBRARY_DIR / old, LIBRARY_DIR / new)
            eng.rename_image(old, new, tags=d.get("tags", []))
            print(f"  {old} -> {new}")
            done += 1
    _save(eng)
    # re-apply current bg in case the shown file was renamed
    cur = _current_image_id()
    if cur and (LIBRARY_DIR / cur).exists():
        _apply(cur)
    else:
        nxt = eng.pick_next()
        if nxt:
            _apply(nxt)
    _git_commit_lib(f"rename-by-content: {done} images")
    print(f"renamed {done}/{len(to_rename)}")
    return 0


def cmd_dedupe(dry_run: bool = True, threshold: int = DEDUPE_THRESHOLD) -> int:
    """Find near-duplicate images by pHash and move them aside (not delete).

    Files are moved to LIBRARY_DIR/.dedupe-trash/ and marked excluded in
    state, so the rotation engine never picks them again. With --dry-run
    (default), only lists what would be moved. Keeps one per cluster — the
    non-excluded image with the highest score, or the first if no scores.

    Threading via ThreadPoolExecutor mirrors cmd_rename_by_content.
    """
    from wtbg.dedupe import find_duplicates

    files = scan_library(str(LIBRARY_DIR))
    if len(files) < 2:
        print("library has <2 images, nothing to dedupe")
        return 0

    # compute hashes concurrently
    hashes: dict[str, str] = {}

    def work(fn: str):
        try:
            return fn, phash(str(LIBRARY_DIR / fn))
        except Exception as ex:
            print(f"  ! hash {fn}: {ex}", file=sys.stderr)
            return fn, None

    with ThreadPoolExecutor(max_workers=5) as pool:
        futs = [pool.submit(work, f) for f in files]
        for fut in futs:
            fn, h = fut.result()
            if h is not None:
                hashes[fn] = h

    eng = _engine()
    state = eng.to_state()
    imgs = state.get("images", {})

    # keep the highest-score (most-shown/liked) image in each cluster — sort
    # highest-score-first so find_duplicates' keep_first retains the preferred one
    def score(fn: str) -> int:
        return imgs.get(fn, {}).get("score", 0)

    ordered = [(fn, hashes[fn]) for fn in sorted(hashes, key=score, reverse=True)]
    to_move = find_duplicates(ordered, threshold=threshold, keep_first=True)

    if not to_move:
        print(f"no near-duplicates found (threshold={threshold})")
        return 0

    trash = LIBRARY_DIR / ".dedupe-trash"
    verb = "would move" if dry_run else "moving"
    print(f"{verb} {len(to_move)} near-duplicate(s) (threshold={threshold}):")
    for fn in sorted(to_move):
        print(f"  {fn}")

    if dry_run:
        print("\n(dry-run; run with --apply to actually move)")
        return 0

    trash.mkdir(parents=True, exist_ok=True)
    moved = 0
    for fn in to_move:
        src = LIBRARY_DIR / fn
        if not src.exists():
            continue
        dst = trash / fn
        # avoid clobbering an existing trashed file
        i = 1
        while dst.exists():
            dst = trash / f"{Path(fn).stem}-{i}{Path(fn).suffix}"
            i += 1
        os.rename(src, dst)
        # mark excluded so rotation never picks it
        entry = imgs.setdefault(fn, {})
        entry["excluded"] = True
        moved += 1
    _persist(eng)
    _git_commit_lib(f"dedupe: moved {moved} near-duplicates aside")
    print(f"\nmoved {moved}/{len(to_move)} to {trash}")
    return 0


def cmd_install_palette() -> int:
    """Upsert the palette commands (wt背景切换 / wt背景加红心) in WT. Idempotent;
    also updates name/icon/commandline if the action already exists (for renames)."""
    p = Path(WT_SETTINGS_PATH)
    settings = json.loads(p.read_text(encoding="utf-8"))
    actions = settings.setdefault("actions", [])
    by_id = {a.get("id"): a for a in actions if isinstance(a, dict) and a.get("id")}
    changed = False
    for a in PALETTE_ACTIONS:
        if a["id"] in by_id:
            target = by_id[a["id"]]
            if (
                target.get("name") != a["name"]
                or target.get("icon") != a["icon"]
                or target.get("command") != a["command"]
            ):
                target.update(a)
                changed = True
        else:
            actions.append(dict(a))
            changed = True
    if not changed:
        print("palette actions up to date")
        return 0
    blob = json.dumps(settings, indent=2, ensure_ascii=False)
    tmp = p.with_suffix(p.suffix + ".tmp")
    tmp.write_text(blob, encoding="utf-8")
    os.replace(tmp, p)
    print(f"updated palette: {', '.join(a['name'] for a in PALETTE_ACTIONS)}")
    return 0


def cmd_like() -> int:
    """Heart the current background — +1 score (cap 4). No switch."""
    eng = _engine()
    cur = _current_image_id()
    if not cur or cur not in eng.image_ids:
        print("current bg not in library", file=sys.stderr)
        return 1
    eng.record_like(cur)
    _save(eng)
    print(f"liked {cur}")
    return 0


def cmd_set_opacity(opacity: int) -> int:
    """Set WT window transparency. opacity 0-100; useAcrylic=false (plain
    see-through, avoids the acrylic white-noise-on-dark gotcha). 100 = opaque."""
    opacity = max(0, min(100, opacity))
    p = Path(WT_SETTINGS_PATH)
    settings = json.loads(p.read_text(encoding="utf-8"))
    defaults = settings.setdefault("profiles", {}).setdefault("defaults", {})
    defaults["opacity"] = opacity
    defaults["useAcrylic"] = False
    blob = json.dumps(settings, indent=2, ensure_ascii=False)
    tmp = p.with_suffix(p.suffix + ".tmp")
    tmp.write_text(blob, encoding="utf-8")
    os.replace(tmp, p)
    print(
        f"opacity={opacity} useAcrylic=false ({'transparent' if opacity < 100 else 'opaque'})"
    )
    return 0


def cmd_set_mica(on: bool) -> int:
    """Toggle Win11 Mica on the WT title bar (transparent, wallpaper-blended).
    Edits the active theme's window.useMica."""
    p = Path(WT_SETTINGS_PATH)
    settings = json.loads(p.read_text(encoding="utf-8"))
    theme_name = settings.get("theme")
    themes = settings.get("themes", [])
    theme = next(
        (t for t in themes if isinstance(t, dict) and t.get("name") == theme_name), None
    )
    if theme is None:
        print(
            f"active theme '{theme_name}' has no custom object; can't set Mica",
            file=sys.stderr,
        )
        return 1
    theme.setdefault("window", {})["useMica"] = on
    blob = json.dumps(settings, indent=2, ensure_ascii=False)
    tmp = p.with_suffix(p.suffix + ".tmp")
    tmp.write_text(blob, encoding="utf-8")
    os.replace(tmp, p)
    print(f"window.useMica={on} ({'Mica transparent title bar' if on else 'off'})")
    return 0


def cmd_set_titlebar(mode: str) -> int:
    """Title bar appearance: mica (wallpaper-blended), transparent (see-through),
    or solid. Edits the active theme's window.useMica + tabRow.background."""
    p = Path(WT_SETTINGS_PATH)
    settings = json.loads(p.read_text(encoding="utf-8"))
    theme_name = settings.get("theme")
    themes = settings.get("themes", [])
    theme = next(
        (t for t in themes if isinstance(t, dict) and t.get("name") == theme_name), None
    )
    if theme is None:
        print(f"active theme '{theme_name}' has no custom object", file=sys.stderr)
        return 1
    win = theme.setdefault("window", {})
    tab = theme.setdefault("tabRow", {})
    if mode == "mica":
        win["useMica"] = True
        tab.pop("background", None)
    elif mode == "transparent":
        win["useMica"] = False
        tab["background"] = "#16191D00"  # alpha 00 = fully transparent title bar
    elif mode == "solid":
        win["useMica"] = False
        tab["background"] = "#16191DFF"
    else:
        print(f"unknown mode {mode}", file=sys.stderr)
        return 1
    blob = json.dumps(settings, indent=2, ensure_ascii=False)
    tmp = p.with_suffix(p.suffix + ".tmp")
    tmp.write_text(blob, encoding="utf-8")
    os.replace(tmp, p)
    print(f"titlebar={mode}")
    return 0


def main(argv: list[str] | None = None) -> int:
    p = argparse.ArgumentParser(prog="wt-bg")
    sub = p.add_subparsers(dest="cmd", required=True)
    sp = sub.add_parser("rotate")
    sp.add_argument(
        "--force", action="store_true", help="skip the auto-rotate gate (manual run)"
    )
    sub.add_parser("skip")
    sub.add_parser("panel")
    sub.add_parser("reshuffle")
    sub.add_parser("activate-new")
    sub.add_parser("like")
    sub.add_parser("reset-weights")
    sub.add_parser("simulate")
    sub.add_parser("install-palette")
    sub.add_parser("rename-by-content")
    sub.add_parser("backfill-tags")
    sp = sub.add_parser(
        "backfill-lowres", help="scan or stage replacements for images below 2000px"
    )
    sp.add_argument(
        "--scan-only",
        action="store_true",
        help="read-only scan; never touches library or state",
    )
    sp.add_argument(
        "--real",
        action="store_true",
        help="call providers and admit validated candidates",
    )
    sp.add_argument(
        "--quota", type=int, default=10, help="required accepted replacements"
    )
    sub.add_parser("taste")
    sp = sub.add_parser("dedupe")
    sp.add_argument(
        "--apply", action="store_true", help="actually move files (default: dry-run)"
    )
    sp.add_argument(
        "--threshold",
        type=int,
        default=DEDUPE_THRESHOLD,
        help="hamming distance threshold",
    )
    sp = sub.add_parser("set-opacity")
    sp.add_argument("opacity", type=int)
    sp = sub.add_parser("set-mica")
    sp.add_argument("on", choices=["on", "off"])
    sp = sub.add_parser("set-titlebar")
    sp.add_argument("mode", choices=["mica", "transparent", "solid"])
    sp = sub.add_parser("daily")
    sp.add_argument("--search", type=int, default=None)
    sp.add_argument("--gen", type=int, default=None)
    sp = sub.add_parser("import-seed")
    sp.add_argument("urls_file")
    args = p.parse_args(argv)
    if args.cmd == "rotate":
        return cmd_rotate(args.force)
    if args.cmd == "skip":
        return cmd_skip()
    if args.cmd == "panel":
        return cmd_panel()
    if args.cmd == "reshuffle":
        return cmd_reshuffle()
    if args.cmd == "activate-new":
        return cmd_activate_new()
    if args.cmd == "like":
        return cmd_like()
    if args.cmd == "reset-weights":
        return cmd_reset_weights()
    if args.cmd == "simulate":
        return cmd_simulate()
    if args.cmd == "install-palette":
        return cmd_install_palette()
    if args.cmd == "rename-by-content":
        return cmd_rename_by_content()
    if args.cmd == "taste":
        return cmd_taste()
    if args.cmd == "backfill-tags":
        return cmd_backfill_tags()
    if args.cmd == "backfill-lowres":
        return cmd_backfill_lowres(args.scan_only, args.real, args.quota)
    if args.cmd == "dedupe":
        return cmd_dedupe(dry_run=not args.apply, threshold=args.threshold)
    if args.cmd == "set-opacity":
        return cmd_set_opacity(args.opacity)
    if args.cmd == "set-mica":
        return cmd_set_mica(args.on == "on")
    if args.cmd == "set-titlebar":
        return cmd_set_titlebar(args.mode)
    if args.cmd == "daily":
        return cmd_daily(args.search, args.gen)
    if args.cmd == "import-seed":
        return cmd_import(args.urls_file)
    return 2


if __name__ == "__main__":
    sys.exit(main())
