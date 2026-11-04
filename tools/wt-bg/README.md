# wt-bg — Windows Terminal background rotator with preference learning

Rotates the WT background through an image library on a timer. The WT-scoped
Ctrl+Shift+B picker lets you choose a background; press `b` to set its heart score
to zero, move it to `excluded/`, remove it from the active list, and advance to
the next row. If the current background is blacklisted, WT switches immediately
to that next image. `Shift+D` still permanently deletes after confirmation.

## Layout

- `wtbg/engine.py` — pure rotation engine (pick/skip/exclude/new-batch). No I/O.
- `wtbg/store.py` — JSON state persistence (`state.json`).
- `wtbg/wt_settings.py` — edits `profiles.defaults.backgroundImage` in WT
  settings.json (atomic write; new filename → WT hot-reloads, sidesteps cache).
- `wtbg/library.py` — scan library dir, download by URL.
- `wtbg/generator.py` — LiteLLM image generation first; on failure delegates to lazycreat's platform API module (album 6202).
- `wtbg/cli.py` — subcommands: `import-seed`, `rotate`, `skip`, `panel`, `daily`.
- `wtbg/panel_tui.py` — split-pane image picker (`b` blacklist/archive; `Shift+D` delete).
- `wt-bg-skip.ahk` — Ctrl+Shift+B hotkey (WT-active only) → `panel`.
- `state.json` — runtime state (per-image score/shown/last_shown/excluded/is_new).
- Library: `C:\Users\cent\Pictures\WT\lib\`.

## CLI

Run with the venv python (any cwd — `cli.py` bootstraps its own sys.path):

```
C:\Pro\ExcelToolsAlbum\ExcelDna-Pro\NumDesTools\tools\wt-bg\.venv\Scripts\python.exe C:\Pro\ExcelToolsAlbum\ExcelDna-Pro\NumDesTools\tools\wt-bg\wtbg\cli.py <cmd>
  import-seed <urls.txt>   download favorite images (one-time; skips existing)
  rotate                   pick + apply next, record shown, save  (scheduler: 30 min)
  skip                     skip current, apply + record next     (CLI)
  panel                    browse in a split pane; b blacklist/archive,
                           Shift+D permanently deletes               (hotkey: Ctrl+Shift+B)
  daily                    generate the capacity-based batch via LiteLLM/lazycreat (03:07)
  dedupe                   find near-duplicates via pHash, list (dry-run). --apply moves
                           duplicates to .dedupe-trash/ and marks them excluded.
                           --threshold N (default 6) sets the Hamming-distance cutoff.
  taste                    recompute taste.json (search keywords + gen prompt driven by
                           the library's tags; prompts the LLM to AVOID duplicating
                           existing themes when deriving new directions)
  backfill-tags            fill missing image tags via vision; skips tagged images and
                           does not rename files or change scores
  backfill-lowres --scan-only
                           report every image whose maximum dimension is < 2000;
                           read-only for the production library and state
  backfill-lowres --real   explicitly run provider backfill; stages candidates outside
                           lib, admits only validated/deduped images with a dimension >=2000
```

Retry a failed two-image AI batch without repeating Pexels search:

```powershell
C:\Pro\ExcelToolsAlbum\ExcelDna-Pro\NumDesTools\tools\wt-bg\.venv\Scripts\python.exe C:\Pro\ExcelToolsAlbum\ExcelDna-Pro\NumDesTools\tools\wt-bg\wtbg\cli.py daily --search 0 --gen 2
```


### Dedupe & diversity

Two mechanisms keep the library from filling with near-duplicates:

- **`dedupe` command** — pHash (DCT-based perceptual hash) clusters images within
  `DEDUPE_THRESHOLD` bits; each cluster keeps the highest-score image and the rest
  move to `.dedupe-trash/` (file stays on disk, just marked `excluded` so rotation
  skips it). Run `dedupe` (dry-run) first to preview, then `dedupe --apply`.
- **search/gen-time rejection** — `daily` computes a pHash for every web-downloaded
  and AI-generated image and rejects any within `DEDUPE_THRESHOLD` of an existing
  library image (deletes the just-downloaded file, doesn't count toward the batch).
  The `taste` LLM prompt is also rewritten to derive directions DISTINCT from the
  library's existing tags, so searches and generations target new themes.

## Scheduled (Task Scheduler)

- `WT-BG-Rotate` — every 30 min.
- `WT-BG-Daily` — daily 03:07.
- `wt-bg-skip.lnk` in Startup — launches the AHK hotkey at logon.

List: `schtasks /query /tn WT-BG-*`. Delete: `schtasks /delete /tn WT-BG-Rotate /f`.

## Behavior

- Selection: unshown "new" (daily batch) first, then least-recently-shown.
- Scores start at 2 (`♥♥`), manual likes add one up to 4, and skips subtract one.
- A skip/blacklist reaching score 0 sets `excluded: true`; the CLI moves the image to
  `lib/excluded/` and removes it from the active rotation. The panel's `b` action
  applies this immediately and selects the next list row.
- Daily batch: `is_new: true` until first showing, then merges into normal rotation.

## Tunables

- Rotate interval: recreate `WT-BG-Rotate` with a different `/mo` (minutes).
- Panel key: edit `^+b` in `wt-bg-skip.ahk` (don't use `^+p` — that's WT's palette).
- Generation prompt: `GEN_PROMPT` in `wtbg/cli.py`.
- Gateway key: `LITELLM_KEY` or existing `LITELLM_API_KEY` env var; optional comma-separated fallback keys use
  `WT_BG_FALLBACK_KEYS`.
- If LiteLLM image generation fails, wt-bg calls `lazycreat.platform_image` using Nano Banana Pro (`gemini-3-pro-image`) and album ID `6202`; platform-token setup is documented in `tools/lazycreat/README.md`.
- Pexels key: `PEXELS_API_KEY` env var.
- Library dir / state path: constants at the top of `wtbg/cli.py`.

## Tests

`uv run pytest` — full suite (engine, store, settings, library, generator, picker and CLI).
