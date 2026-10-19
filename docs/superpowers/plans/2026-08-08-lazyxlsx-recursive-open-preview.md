# lazyxlsx 递归打开与表格预览实施计划

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** 将 `Ctrl+O` 改为当前目录递归 xlsx 文件选择器并加入模糊搜索，同时把 `--dump` 改为 Yazi 可读的纯文本表格预览。

**Architecture:** 新增纯逻辑 `file_picker` 模块负责扫描和筛选；App 只持有选择器状态并产生打开请求；TUI 负责列表渲染和事件映射。`dump` 独立输出固定窗口的 Unicode 宽度感知文本表格，Yazi 插件只调用命令，不复用全屏 TUI。

**Tech Stack:** Rust 2021、现有 `ratatui 0.26`、`crossterm 0.27`、`calamine 0.26`、`unicode-width`；不新增 fuzzy 依赖。

## Global Constraints

- 只修改隔离 worktree 的 `tools/lazyxlsx` 和用户 Yazi 配置；不改 WPF 项目和旧工具。
- 扫描递归但不跟随符号链接目录；单个目录错误不阻断扫描。
- `--dump` 不启用 raw mode、alternate screen 或 ANSI 控制序列。
- 保留现有保存、公式单元格拒绝编辑和 dirty 确认逻辑。
- 每步运行 `cargo fmt`、相关 `cargo test` 和 `cargo clippy -D warnings`。

## Task 1: 文件扫描与模糊匹配

**Files:**
- Create: `tools/lazyxlsx/src/file_picker.rs`
- Create: `tools/lazyxlsx/tests/file_picker_tests.rs`
- Modify: `tools/lazyxlsx/src/lib.rs`

**Interfaces:**
- `pub struct CandidateFile { pub relative_path: PathBuf, pub absolute_path: PathBuf }`.
- `pub fn scan_xlsx_files(root: &Path) -> Result<Vec<CandidateFile>, PickerError>`.
- `pub fn filter_candidates<'a>(items: &'a [CandidateFile], query: &str) -> Vec<&'a CandidateFile>`.
- `pub fn is_subsequence(query: &str, text: &str) -> bool`.

- [ ] Write failing tests for recursive discovery, extension case-insensitivity, ignored non-files, stable relative sorting, empty query, and subsequence matching.
- [ ] Implement `scan_xlsx_files` with `std::fs::read_dir` recursion, canonical root-relative paths, symlink-directory skip, per-directory error skip, and deterministic sort.
- [ ] Implement ASCII-case-insensitive Unicode char subsequence matching over filename and relative path.
- [ ] Run `cargo test --manifest-path tools/lazyxlsx/Cargo.toml file_picker` and clippy.

## Task 2: OpenPicker App 状态

**Files:**
- Modify: `tools/lazyxlsx/src/app.rs`
- Modify: `tools/lazyxlsx/src/app/actions.rs`
- Modify: `tools/lazyxlsx/tests/app_tests.rs`

**Interfaces:**
- Add `Mode::OpenPicker` while retaining `OpenConfirm`.
- Add `AppAction`: `BeginOpenPicker`, `PickerChar(char)`, `PickerBackspace`, `PickerMove(isize)`, `PickerSubmit`, `PickerCancel`.
- Add picker query, candidates, selected index, and pending open path fields.
- Add `App::begin_open_picker(root: &Path, candidates: Vec<CandidateFile>)` and `App::filtered_candidates()`.

- [ ] Write failing tests for entering picker, filtering, selection bounds, Enter request, Esc cancel, and dirty save/discard/cancel.
- [ ] Implement state transitions without filesystem calls in `apply_action`.
- [ ] Preserve old workbook when open request later fails.
- [ ] Run app tests and clippy.

## Task 3: Input and picker rendering

**Files:**
- Modify: `tools/lazyxlsx/src/input.rs`
- Modify: `tools/lazyxlsx/src/tui/view.rs`
- Modify: `tools/lazyxlsx/tests/input_tests.rs`

- [ ] Add key mapping tests for typing, Backspace, Up/Down, Enter and Esc in OpenPicker; ensure Ctrl+O remains Normal-only.
- [ ] Map mouse clicks and wheel events inside picker bounds to selection actions; leave grid mapping unchanged outside picker.
- [ ] Render search line, relative paths, selected row, scrollbar-friendly visible window, empty/error state, and dirty confirmation overlay.
- [ ] Keep display width calculations through `unicode-width`.
- [ ] Run format/tests/clippy.

## Task 4: Wire recursive picker into runtime

**Files:**
- Modify: `tools/lazyxlsx/src/tui.rs`
- Modify: `tools/lazyxlsx/src/main.rs`
- Modify: `tools/lazyxlsx/README.md`

- [ ] On `Ctrl+O`, scan `current_workbook_path.parent()` recursively and enter picker; if scan fails, show status without replacing workbook.
- [ ] On picker selection, reuse existing dirty confirmation and `try_open` path flow.
- [ ] Make no-argument mode use the existing open prompt only when no current file exists; normal opened files use recursive picker.
- [ ] Update README key behavior and recursive search rules.
- [ ] Run release build and an executable smoke test.

## Task 5: Table dump and Yazi preview

**Files:**
- Modify: `tools/lazyxlsx/src/main.rs` or extract `tools/lazyxlsx/src/dump.rs`
- Create/Modify: `tools/lazyxlsx/tests/dump_tests.rs`
- Modify: `%APPDATA%\yazi\config\plugins\xlsx.yazi\main.lua`

- [ ] Write failing tests for sheet headings, row/column headers, CJK width, long-cell truncation, empty cells, and bounded preview rows.
- [ ] Implement plain-text table rendering with fixed columns, row numbers, Unicode-width truncation, and a `skip`/offset parameter for Yazi preview windows.
- [ ] Keep `lazyxlsx --dump <path>` stdout-only and non-interactive; preserve nonzero failure behavior.
- [ ] Update Yazi Lua colorization to recognize `Sheet:`/`Workbook:` and table separators while retaining `peek`/`seek`.
- [ ] Verify `lazyxlsx --dump Item.xlsx` manually and ensure no ANSI control sequence appears in stdout.

## Task 6: Integration verification

**Files:**
- No source changes unless verification exposes a defect.

- [ ] Run `cargo fmt --all -- --check`.
- [ ] Run `cargo test --manifest-path tools/lazyxlsx/Cargo.toml`.
- [ ] Run `cargo clippy --manifest-path tools/lazyxlsx/Cargo.toml --all-targets --all-features -- -D warnings`.
- [ ] Run `cargo build --manifest-path tools/lazyxlsx/Cargo.toml --release` and reinstall with `cargo install --path tools/lazyxlsx --force --locked`.
- [ ] In a disposable directory tree, verify Ctrl+O lists nested `.xlsx`, fuzzy filtering and Enter open.
- [ ] In Yazi, verify xlsx Enter opens `lazyxlsx`, q returns cleanly, and preview is a table; verify CSV/JSON/duckdb preview remains unchanged.