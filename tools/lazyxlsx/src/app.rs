use crate::file_picker::{filter_candidates, CandidateFile};
use crate::health::{check_sheet_with, HealthReport, Issue};
use crate::model::{CellAddress, CellChange, CellChangeBatch, WorkbookModel};
use crate::settings::{SettingsStore, WorkbookSettings, DEFAULT_FROZEN_COLS, DEFAULT_FROZEN_ROWS};
use std::path::PathBuf;
use thiserror::Error;

mod actions;

pub use actions::{apply_action, apply_action_with_clipboard, find_literal, goto_target};

pub const MOVEMENT_TRAIL_TICKS: u8 = 3;
pub const JUMP_ANIMATION_TICKS: u8 = 2;
pub const CARET_BLINK_TICKS: u8 = 6;

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct MovementTrail {
    pub cell: CellAddress,
    pub ticks_remaining: u8,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct JumpAnimation {
    pub from: CellAddress,
    pub to: CellAddress,
    pub ticks_remaining: u8,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Mode {
    Normal,
    /// 连续录入：方向键/Tab 移格，直接敲字覆盖当前格
    Entry,
    Insert,
    Search,
    Filter,
    Command,
    Sheets,
    Help,
    QuitConfirm,
    OpenPath,
    Address,
    OpenPicker,
    OpenConfirm,
    Health,
    Blame,
}

/// 确认弹窗里的一个选项。选项表与渲染、键盘共用同一份，避免「画的和按的不一致」。
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum ConfirmChoice {
    /// 1 / s：时间戳另存并退出（非破坏）
    QuitSaveAs,
    /// 2 / S：原地覆盖并退出
    QuitOverwrite,
    /// 3 / y：放弃改动并退出
    QuitDiscard,
    /// 1 / s：时间戳另存并打开
    OpenSaveAs,
    /// 2 / y：放弃改动并打开
    OpenDiscard,
    /// 4 / n / Esc：返回
    Cancel,
}

/// 弹窗选项表：`(选项, 显示文案)`。（渲染顺序 = ↑↓ 选择顺序）
pub fn confirm_options(mode: Mode) -> &'static [(ConfirmChoice, &'static str)] {
    match mode {
        Mode::QuitConfirm => &[
            (
                ConfirmChoice::QuitSaveAs,
                "1 / s   另存为并退出（同目录原名_时间戳.xlsx，原文件不动）",
            ),
            (
                ConfirmChoice::QuitOverwrite,
                "2 / S   覆盖原文件并退出（危险）",
            ),
            (ConfirmChoice::QuitDiscard, "3 / y   放弃改动并退出"),
            (ConfirmChoice::Cancel, "4 / n   返回，不退出"),
        ],
        Mode::OpenConfirm => &[
            (
                ConfirmChoice::OpenSaveAs,
                "1 / s   另存为后打开（同目录原名_时间戳.xlsx，原文件不动）",
            ),
            (ConfirmChoice::OpenDiscard, "2 / y   放弃改动并打开"),
            (ConfirmChoice::Cancel, "3 / n   返回，不打开"),
        ],
        _ => &[],
    }
}

/// 把确认框选项翻译成对应动作（键盘 Enter 与字母键走同一条路）。
pub fn confirm_action(mode: Mode, choice: ConfirmChoice) -> AppAction {
    match choice {
        ConfirmChoice::QuitSaveAs => AppAction::ConfirmQuitSave,
        ConfirmChoice::QuitOverwrite => AppAction::ConfirmQuitSaveInPlace,
        ConfirmChoice::QuitDiscard => AppAction::ConfirmQuit(true),
        ConfirmChoice::OpenSaveAs => AppAction::ConfirmOpenSave,
        ConfirmChoice::OpenDiscard => AppAction::ConfirmOpen(true),
        ConfirmChoice::Cancel if mode == Mode::OpenConfirm => AppAction::ConfirmOpen(false),
        ConfirmChoice::Cancel => AppAction::ConfirmQuit(false),
    }
}

/// 「谁的锅」面板状态。
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum BlameState {
    /// 后台线程正在追溯
    Loading,
    /// 追溯完成
    Ready(Box<crate::blame::BlameReport>),
    /// 追溯失败（不在 git 仓、行键为空、列名带 # 等）
    Failed(String),
}

/// 气泡里一行 = 若干分片。
pub type BlameParts = Vec<(String, BlamePart)>;
/// 气泡里的一行：`(是否选中, 分片)`。
pub type BlameRow = (bool, BlameParts);

/// 气泡里一个文本片段的语义（视图据此上色）。
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum BlamePart {
    Sha,
    Date,
    Author,
    Branch,
    Field,
    Before,
    Arrow,
    After,
    Count,
    Dim,
}

/// 把带换行/制表符的文本摊平成一行（提交信息、单元格值里都可能有）。
pub fn one_line(text: &str) -> String {
    text.split_whitespace().collect::<Vec<_>>().join(" ")
}

/// 短提交号（面板显示用）。
fn short8(sha: &str) -> String {
    sha.get(..8).unwrap_or(sha).to_string()
}

/// 「谁的锅」面板的视角：单列 / 整行。
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum BlameScope {
    /// 只看光标所在列（默认）
    Column,
    /// 这一行所有被改动过的字段（`a` 切换）
    Row,
}

/// 「谁的锅」面板（模态，`B` 打开）。
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct BlamePanel {
    pub sheet_name: String,
    pub cell: CellAddress,
    /// 目标列名（第 2 行字段名；加载完成后由追溯结果回填）
    pub column_name: String,
    pub state: BlameState,
    /// 当前高亮的变更条目下标（列视角）
    pub selected: usize,
    /// 视角：列 / 整行
    pub scope: BlameScope,
    /// 当前高亮的提交下标（整行视角）
    pub row_selected: usize,
    /// 气泡内容的水平偏移（←/→ 左右平移，看被截断的部分）
    pub h_scroll: usize,
}

/// 交给 TUI 层去后台线程执行的追溯请求（App 不自己开线程，便于测试注入）。
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct BlameRequest {
    pub path: PathBuf,
    pub sheet: String,
    pub row: usize,
    pub col: usize,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub enum AppAction {
    /// 「谁的锅」：追溯光标所在格的值变化链
    StartBlame,
    BlameMove(isize),
    BlameScrollH(isize),
    BlameToggleScope,
    BlameClose,
    BlameOpenVersion,
    Move {
        row_delta: isize,
        col_delta: isize,
    },
    JumpTo(CellAddress),
    JumpToAddress(String),
    Page {
        row_delta: isize,
    },
    HalfPage {
        row_delta: isize,
    },
    FullPage {
        row_delta: isize,
    },
    FirstRow,
    LastRow,
    FirstCell,
    LastCell,
    RowStart,
    RowEnd,
    JumpNonEmpty {
        forward: bool,
    },
    AdjustColumnWidth {
        delta: isize,
    },
    ResetColumnWidth,
    BeginColumnDrag {
        col: usize,
        x: u16,
    },
    ColumnDragTo {
        x: u16,
    },
    EndColumnDrag,
    DetectHeader,
    ApplyHeaderFreeze,
    GroupCurrentColumn,
    HideColumn,
    ShowColumns,
    MoveColumn {
        delta: isize,
    },
    BeginSheetPicker,
    SheetPickerMove(isize),
    SheetPickerSubmit,
    SheetPickerCancel,
    BeginAddress,
    AddressChar(char),
    AddressBackspace,
    AddressSubmit,
    AddressCancel,
    SheetNext,
    SheetPrevious,
    BeginEdit,
    BeginEntry,
    ExitEntry,
    EntryChar(char),
    EntryClear,
    CommitEditMove {
        row_delta: isize,
        col_delta: isize,
    },
    EditChar(char),
    EditLeft,
    EditRight,
    EditHome,
    EditEnd,
    EditWordLeft,
    EditWordRight,
    EditKillToStart,
    Backspace,
    Delete,
    CommitEdit,
    CancelEdit,
    Save,
    SaveAs,
    BeginOpenPicker,
    PickerChar(char),
    PickerBackspace,
    PickerMove(isize),
    PickerSubmit,
    PickerCancel,
    OpenPath,
    OpenPathChar(char),
    OpenPathBackspace,
    OpenPathSubmit,
    OpenPathCancel,
    ConfirmOpen(bool),
    ConfirmOpenSave,
    Quit,
    ConfirmQuit(bool),
    ConfirmQuitSave,
    /// 确认框里选择「原地覆盖并退出」（T4.6）
    ConfirmQuitSaveInPlace,
    /// 确认框：上/下移动高亮（+1 下移、-1 上移，循环）
    ConfirmMove {
        delta: isize,
    },
    /// 确认框：确认当前高亮项（Enter）
    ConfirmActivate,
    /// T3.6 表体检
    RunHealthCheck,
    HealthMove(isize),
    HealthJump,
    HealthCopy,
    HealthClose,
    ToggleHelp,
    ToggleSpotlight,
    ToggleFreeze,
    ClearFreeze,
    SortColumn {
        ascending: bool,
    },
    ClearSort,
    ClearView,
    FilterBegin,
    FilterChar(char),
    FilterBackspace,
    FilterSubmit,
    FilterCancel,
    CommandBegin,
    CommandChar(char),
    CommandBackspace,
    CommandSubmit,
    CommandCancel,
    SearchBegin,
    SearchNext,
    SearchPrev,
    ToggleSearchAllSheets,
    SearchChar(char),
    SearchBackspace,
    SearchSubmit,
    SearchCancel,
    Undo,
    Redo,
    CopyCell,
    PasteCell,
    Paste {
        text: String,
    },
    ExportView,
    EditInsertText(String),
}

#[derive(Debug, Error)]
pub enum AppError {
    #[error("没有已加载的工作表")]
    NoSheets,
    #[error("工作表下标越界：{0}")]
    InvalidSheet(usize),
    #[error("剪贴板错误：{0}")]
    Clipboard(#[from] crate::clipboard::ClipboardError),
    #[error("粘贴区域超出范围")]
    PasteOutOfBounds,
    #[error("切换工作表失败：{0}")]
    SheetSwitch(String),
}

/// 单元格值类型（来自表头类型行）。
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ValueType {
    Int,
    Float,
    Bool,
    Text,
}

/// 手动列宽允许范围（下限与自适应一致，上限放宽到 80 显示格）。
pub const MIN_MANUAL_COL_WIDTH: u16 = 4;
pub const MAX_MANUAL_COL_WIDTH: u16 = 80;

/// 列宽拖拽会话：记录起始鼠标位置与起始宽度，拖拽时按位移换算新宽度。
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct ColumnDrag {
    pub col: usize,
    pub start_x: u16,
    pub start_width: u16,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum SortDirection {
    Ascending,
    Descending,
}

/// 视图态变换（排序 + 列筛选）：只影响渲染/移动顺序，不改动 `cells` 数据本身。
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct ViewState {
    /// 排序列与方向
    pub sort: Option<(usize, SortDirection)>,
    /// 列筛选：列号 + 不区分大小写的正则
    pub filter: Option<(usize, String)>,
    /// 当前可见（未被筛掉）的行数
    pub visible_rows: usize,
    /// 可视行 -> 数据行
    pub order: Vec<usize>,
    /// 数据行 -> 可视行（`usize::MAX` 表示被筛掉）
    pub rank: Vec<usize>,
    /// 隐藏的列（数据列号）
    pub hidden_cols: std::collections::BTreeSet<usize>,
    /// 可见列顺序（可视序号 -> 数据列）；空 = 恒等
    pub col_order: Vec<usize>,
}

/// 与 `tui/view.rs` 排版一致的表格外框开销（行号列宽 6 + 左右边框）。
/// 横向滚动判断必须和渲染用同一份预算，否则光标列到了也露不出来。
const GRID_CHROME_WIDTH: usize = 8;

/// 右滚上限：最多滚到「最后一个有数据的列」再往右 10 列。
/// 不然 Excel 那种 dimension 到 16384 列的空区会一路滚进虚空。
const COL_SCROLL_EXTRA: usize = 10;

#[derive(Debug, Clone)]
pub struct App {
    pub workbook: WorkbookModel,
    pub sheet_index: usize,
    pub cursor: CellAddress,
    pub row_offset: usize,
    pub col_offset: usize,
    /// 最后一个有数据的列（懒加载时随行数据增量更新），用于限制右滚范围
    pub max_data_col: Option<usize>,
    pub mode: Mode,
    pub edit_buffer: String,
    pub edit_caret: usize,
    /// 当前编辑由录入模式发起：提交/取消后回到录入模式
    pub entry_origin: bool,
    pub dirty: bool,
    pub status: String,
    pub changes: Vec<CellChange>,
    pub undo_stack: Vec<CellChangeBatch>,
    pub redo_stack: Vec<CellChangeBatch>,
    baseline: WorkbookModel,
    pub save_requested: bool,
    /// 本次保存是否原地覆盖（默认 false = 时间戳另存，T4.6）
    pub save_in_place: bool,
    pub save_as_requested: bool,
    pub quit_requested: bool,
    pub quit_after_save: bool,
    pub viewport_rows: usize,
    pub viewport_cols: usize,
    pub open_path_buffer: String,
    pub open_picker_requested: bool,
    pub open_picker_root: Option<PathBuf>,
    pub open_picker_candidates: Vec<CandidateFile>,
    pub open_picker_query: String,
    pub open_picker_selected: usize,
    pub open_requested: Option<PathBuf>,
    /// 确认弹窗当前高亮的选项下标（↑/↓ 移动，Enter 确认）
    pub confirm_selected: usize,
    pub open_confirm_path: Option<PathBuf>,
    pub open_after_save: Option<PathBuf>,
    pub spotlight_enabled: bool,
    pub freeze_enabled: bool,
    pub frozen_rows: usize,
    pub frozen_cols: usize,
    /// 最近一次表头检测结果
    pub header_detection: Option<crate::header::HeaderDetection>,
    /// 分组结果临时表在工作簿中的下标（只读，不写回文件）
    pub temp_sheet_index: Option<usize>,
    /// 当前表里含公式的单元格（懒加载时由后台线程回填）
    pub formula_cells: std::collections::HashSet<(usize, usize)>,
    /// `formula_cells` 属于哪张表
    pub formula_sheet: Option<usize>,
    /// 按 numFmt 改写显示的单元格：((行, 列), 显示文本)，只影响渲染与导出
    pub display_overrides: std::collections::HashMap<(usize, usize), String>,
    /// `display_overrides` 属于哪张表
    pub display_sheet: Option<usize>,
    /// 最近一次表体检报告（T3.6）
    pub health_report: Option<HealthReport>,
    /// 体检面板里选中的问题序号
    pub health_selected: usize,
    /// 延迟执行的 `--find`（懒加载表要等行加载完才能搜，T4.2）
    pub pending_find: Option<String>,
    /// 「谁的锅」面板（B）
    pub blame_panel: Option<BlamePanel>,
    /// 待 TUI 层起后台线程的追溯请求
    pub blame_request: Option<BlameRequest>,
    /// 光标行预热开关（后台把光标所在行的 lua 索引先算好，按 B 时秒开）
    pub prefetch_enabled: bool,
    /// 预热前要求光标稳定多久（测试可缩短）
    prefetch_idle: std::time::Duration,
    prefetch_since: std::time::Instant,
    prefetch_cursor: (usize, usize, usize),
    prefetch_done_for: Option<(usize, usize)>,
    /// 打开临时表前所在的工作表（关闭时回到这里）
    pub temp_sheet_origin: Option<usize>,
    /// sheet 列表浮层的选中项
    pub sheet_picker_selected: usize,
    /// 视图态变换（排序 / 筛选）
    pub view: ViewState,
    /// 手动列宽覆盖：(sheet, col) -> 显示宽度
    pub col_width_overrides: std::collections::BTreeMap<(usize, usize), u16>,
    /// 正在进行的列宽拖拽
    pub col_drag: Option<ColumnDrag>,
    pub movement_trail: Option<MovementTrail>,
    pub jump_animation: Option<JumpAnimation>,
    pub address_buffer: String,
    pub search_buffer: String,
    /// 已提交的搜索关键字（用于高亮与 n/N 循环）
    pub search_query: String,
    /// 搜索是否跨 sheet
    pub search_all_sheets: bool,
    /// 已提交搜索的命中数（状态栏显示用；避免每帧重扫）
    pub search_hit_count: usize,
    pub filter_buffer: String,
    /// `:` 命令模式输入缓冲
    pub command_buffer: String,
    pub search_match_index: Option<usize>,
    pub caret_visible: bool,
    caret_ticks: u8,
    workbook_path: Option<PathBuf>,
    /// git 历史版本的原文件路径（T4.3）
    git_origin: Option<PathBuf>,
    settings_store: SettingsStore,
}

impl App {
    pub fn new(workbook: WorkbookModel) -> Result<Self, AppError> {
        Self::new_with_settings(workbook, SettingsStore::default_path())
    }

    pub fn new_with_settings(
        workbook: WorkbookModel,
        settings_path: Option<PathBuf>,
    ) -> Result<Self, AppError> {
        if workbook.sheets.is_empty() {
            return Err(AppError::NoSheets);
        }
        let sheet_index = workbook.active_sheet_index.min(workbook.sheets.len() - 1);
        let baseline = workbook.clone();
        let mut app = Self {
            workbook,
            sheet_index,
            cursor: CellAddress { row: 0, col: 0 },
            row_offset: 0,
            col_offset: 0,
            max_data_col: None,
            mode: Mode::Normal,
            edit_buffer: String::new(),
            edit_caret: 0,
            entry_origin: false,
            dirty: false,
            status: String::from("就绪"),
            changes: Vec::new(),
            undo_stack: Vec::new(),
            redo_stack: Vec::new(),
            baseline,
            save_requested: false,
            save_in_place: false,
            save_as_requested: false,
            quit_requested: false,
            quit_after_save: false,
            viewport_rows: 20,
            viewport_cols: 8,
            open_path_buffer: String::new(),
            open_picker_requested: false,
            open_picker_root: None,
            open_picker_candidates: Vec::new(),
            open_picker_query: String::new(),
            open_picker_selected: 0,
            open_requested: None,
            confirm_selected: 0,
            open_confirm_path: None,
            open_after_save: None,
            spotlight_enabled: true,
            freeze_enabled: true,
            frozen_rows: DEFAULT_FROZEN_ROWS,
            frozen_cols: DEFAULT_FROZEN_COLS,
            header_detection: None,
            temp_sheet_index: None,
            formula_cells: std::collections::HashSet::new(),
            formula_sheet: None,
            display_overrides: std::collections::HashMap::new(),
            display_sheet: None,
            health_report: None,
            health_selected: 0,
            pending_find: None,
            blame_panel: None,
            blame_request: None,
            prefetch_enabled: true,
            prefetch_idle: std::time::Duration::from_millis(2500),
            prefetch_since: std::time::Instant::now(),
            prefetch_cursor: (usize::MAX, usize::MAX, usize::MAX),
            prefetch_done_for: None,
            temp_sheet_origin: None,
            sheet_picker_selected: 0,
            view: ViewState::default(),
            col_width_overrides: std::collections::BTreeMap::new(),
            col_drag: None,
            movement_trail: None,
            jump_animation: None,
            address_buffer: String::new(),
            search_buffer: String::new(),
            search_query: String::new(),
            search_all_sheets: false,
            search_hit_count: 0,
            filter_buffer: String::new(),
            command_buffer: String::new(),
            search_match_index: None,
            caret_visible: true,
            caret_ticks: 0,
            workbook_path: None,
            git_origin: None,
            settings_store: settings_path
                .map(SettingsStore::from_path)
                .unwrap_or_else(SettingsStore::disabled),
        };
        app.apply_sheet_view();
        app.recompute_data_extent();
        Ok(app)
    }

    pub fn current_sheet_rows_cols(&self) -> Result<(usize, usize), AppError> {
        let sheet = self
            .workbook
            .sheet(self.sheet_index)
            .ok_or(AppError::InvalidSheet(self.sheet_index))?;
        Ok((sheet.rows.max(1), sheet.cols.max(1)))
    }

    /// 懒加载：把后台读到的行追加到指定 sheet。
    ///
    /// 重新扫描当前表，算出「最后一个有数据的列」。
    /// 行还没到（懒加载）或整表没有数据 → `None`：不知道边界就不限制右滚。
    pub fn recompute_data_extent(&mut self) {
        let sheet = &self.workbook.sheets[self.sheet_index];
        if sheet.loaded_rows() == 0 {
            self.max_data_col = None;
            return;
        }
        let mut extent: Option<usize> = None;
        for row in &sheet.cells {
            for (col, value) in row.iter().enumerate() {
                if !value.trim().is_empty() {
                    extent = Some(extent.map_or(col, |max| max.max(col)));
                }
            }
        }
        self.max_data_col = extent;
    }

    /// 右滚上限（列下标）：最多到「最后一个有数据的列 + 10 列」；不知道边界则不限制。
    pub fn col_scroll_limit(&self) -> usize {
        let cols = self
            .workbook
            .sheet(self.sheet_index)
            .map_or(1, |sheet| sheet.cols.max(1));
        match self.max_data_col {
            Some(max) => (max + COL_SCROLL_EXTRA).min(cols.saturating_sub(1)),
            None => cols.saturating_sub(1),
        }
    }

    /// **baseline 必须同步补**：baseline 代表「文件里的原始内容」，编辑时的
    /// 「Before/Current」对比和改动判定都读它。只补 workbook 会导致懒加载表
    /// （大表）编辑时看不到改动前后——真机反馈的问题。
    /// 把后台加载到的行追加进模型（并同步 baseline）。
    pub fn apply_loaded_rows(&mut self, sheet_index: usize, rows: Vec<Vec<String>>) {
        let loaded_before = self
            .workbook
            .sheet(sheet_index)
            .map_or(0, crate::model::SheetModel::loaded_rows);
        if let Some(sheet) = self.workbook.sheet_mut(sheet_index) {
            sheet.push_rows(rows.clone());
        }
        for row in &rows {
            for (col, value) in row.iter().enumerate() {
                if !value.trim().is_empty() {
                    self.max_data_col = Some(self.max_data_col.map_or(col, |max| max.max(col)));
                }
            }
        }
        if let Some(sheet) = self.baseline.sheet_mut(sheet_index) {
            // 只补「baseline 落后于 workbook」的部分：另存/重载后 baseline 已经
            // 包含部分新行时，避免重复追加造成行错位
            let baseline_loaded = sheet.loaded_rows();
            let skip = baseline_loaded
                .saturating_sub(loaded_before)
                .min(rows.len());
            if skip < rows.len() {
                sheet.push_rows(rows[skip..].to_vec());
            }
        }
    }

    /// 指定 sheet 的总行数（懒加载时来自 dimension）。
    pub fn sheet_rows(&self, sheet_index: usize) -> Option<usize> {
        self.workbook.sheet(sheet_index).map(|sheet| sheet.rows)
    }

    /// 指定 sheet 已物化的行数。
    pub fn sheet_loaded_rows(&self, sheet_index: usize) -> Option<usize> {
        self.workbook
            .sheet(sheet_index)
            .map(|sheet| sheet.loaded_rows())
    }

    /// 当前视图下可见的行数（无视图变换时 = 已加载行数）。
    pub fn visible_row_count(&self) -> usize {
        if self.view.order.is_empty() {
            self.sheet_loaded_rows(self.sheet_index).unwrap_or(0)
        } else {
            self.view.visible_rows
        }
    }

    /// 状态栏常显的视图态标记（排序/筛选激活时非空）。
    /// 横向滚动的常驻提示（冻结列右侧还有被滚出屏幕的列时给出）。
    ///
    /// 冻结列钉在左边、滚动区从 `col_offset` 开始：横滚之后表头会从冻结列直接跳到
    /// 中间某一列（真实案例：文件存了活动单元格 E63437，打开即滚到 E → 表头看着是
    /// `A B E F`，用户以为「少列」）。这里把被滚出去的列名列出来。
    pub fn col_scroll_note(&self) -> Option<String> {
        let frozen = self.effective_frozen_cols();
        if self.col_offset <= frozen {
            return None;
        }
        let scrolled: Vec<String> = (frozen..self.col_offset)
            .filter_map(|visual| self.data_col_at(visual))
            .map(column_label)
            .collect();
        if scrolled.is_empty() {
            return None;
        }
        if scrolled.len() <= 4 {
            Some(format!(
                "⚠ 视图右移：{} 列在左侧（Home 回左端）",
                scrolled.join(",")
            ))
        } else {
            Some(format!(
                "⚠ 视图右移：已滚过 {} 列（Home 回左端）",
                scrolled.len()
            ))
        }
    }

    /// 隐藏列的常驻提示（没有隐藏列时返回 None）。
    ///
    /// 列隐藏是纯视图态，按 `h` 之后如果不给常驻提示，用户会以为「表少了几列」——
    /// 这里把隐藏的列名直接写进状态行，配合 `U` 一键恢复。
    pub fn hidden_cols_note(&self) -> Option<String> {
        let hidden = &self.view.hidden_cols;
        if hidden.is_empty() {
            return None;
        }
        if hidden.len() <= 4 {
            let names = hidden
                .iter()
                .map(|col| column_label(*col))
                .collect::<Vec<_>>()
                .join(",");
            Some(format!("⚠ 已隐藏 {names} 列（U 恢复）"))
        } else {
            Some(format!("⚠ 已隐藏 {} 列（U 恢复）", hidden.len()))
        }
    }

    pub fn view_badge(&self) -> String {
        let mut parts: Vec<String> = Vec::new();
        if let Some((col, direction)) = self.view.sort {
            let arrow = if direction == SortDirection::Ascending {
                "↑"
            } else {
                "↓"
            };
            parts.push(format!("排序 {}列{arrow}", column_label(col)));
        }
        if let Some((col, pattern)) = &self.view.filter {
            parts.push(format!("筛选 {}列~/{pattern}/", column_label(*col)));
        }
        if !self.search_query.is_empty() {
            parts.push(format!(
                "搜索 /{}/ {} 命中",
                self.search_query, self.search_hit_count
            ));
        }
        if !self.view.col_order.is_empty() {
            parts.push(String::from("列序已调整"));
        }
        if parts.is_empty() {
            String::new()
        } else {
            format!(
                "[{} · 可见 {} 行] ",
                parts.join(" "),
                self.view.visible_rows
            )
        }
    }

    /// 是否处于排序视图。
    pub fn sort_active(&self) -> bool {
        self.view.sort.is_some()
    }

    /// 是否处于任何视图态变换（排序或筛选）。
    pub fn view_active(&self) -> bool {
        self.view.sort.is_some() || self.view.filter.is_some()
    }

    /// 可视行 -> 数据行（无变换时恒等映射）。
    pub fn data_row_at(&self, visual_row: usize) -> usize {
        if self.view.order.is_empty() {
            return visual_row;
        }
        self.view
            .order
            .get(visual_row)
            .copied()
            .unwrap_or(visual_row)
    }

    /// 数据行 -> 可视行（无变换时恒等映射；被筛掉的行回落到 0）。
    pub fn visual_row_of(&self, data_row: usize) -> usize {
        if self.view.order.is_empty() {
            return data_row;
        }
        match self.view.rank.get(data_row) {
            Some(&rank) if rank != usize::MAX => rank,
            _ => 0,
        }
    }

    /// 该数据行是否被筛选隐藏。
    pub fn row_hidden(&self, data_row: usize) -> bool {
        self.view
            .rank
            .get(data_row)
            .is_some_and(|rank| *rank == usize::MAX)
    }

    /// 重建视图：先筛选，再排序；两者都只作用于「已加载的行」。
    fn rebuild_view(&mut self) {
        if self.workbook.sheet(self.sheet_index).is_none() {
            self.view = ViewState::default();
            return;
        }
        let (rows, mut kept) = {
            let Some(sheet) = self.workbook.sheet(self.sheet_index) else {
                return;
            };
            let rows = sheet.loaded_rows();
            let kept: Vec<usize> = match &self.view.filter {
                Some((col, pattern)) => {
                    match regex::RegexBuilder::new(pattern)
                        .case_insensitive(true)
                        .build()
                    {
                        Ok(re) => (0..rows)
                            .filter(|row| {
                                re.is_match(
                                    sheet
                                        .get(CellAddress {
                                            row: *row,
                                            col: *col,
                                        })
                                        .unwrap_or(""),
                                )
                            })
                            .collect(),
                        Err(_) => Vec::new(),
                    }
                }
                None => (0..rows).collect(),
            };
            (rows, kept)
        };

        if let Some((col, direction)) = self.view.sort {
            if let Some(sheet) = self.workbook.sheet(self.sheet_index) {
                kept.sort_by(|&a, &b| {
                    let left = sheet.get(CellAddress { row: a, col }).unwrap_or("");
                    let right = sheet.get(CellAddress { row: b, col }).unwrap_or("");
                    compare_cells(left, right, direction).then(a.cmp(&b))
                });
            }
        }

        let mut rank = vec![usize::MAX; rows];
        for (visual, &data) in kept.iter().enumerate() {
            rank[data] = visual;
        }
        self.view.visible_rows = kept.len();
        self.view.order = kept;
        self.view.rank = rank;
    }

    /// 应用/更新排序（保留已激活的筛选）。
    pub fn apply_sort(&mut self, col: usize, direction: SortDirection) {
        self.view.sort = Some((col, direction));
        self.rebuild_view();
        let label = if direction == SortDirection::Ascending {
            "升序"
        } else {
            "降序"
        };
        self.status = format!(
            "已按 {} 列{label}排序（{} 行）",
            column_label(col),
            self.view.visible_rows
        );
        self.set_viewport(self.viewport_rows, self.viewport_cols);
    }

    /// 应用列筛选（不区分大小写的正则）。返回命中行数；正则非法时返回错误信息。
    pub fn apply_filter(&mut self, col: usize, pattern: &str) -> Result<usize, String> {
        let trimmed = pattern.trim();
        if trimmed.is_empty() {
            self.clear_filter();
            return Ok(self.view.visible_rows);
        }
        regex::RegexBuilder::new(trimmed)
            .case_insensitive(true)
            .build()
            .map_err(|err| err.to_string())?;
        self.view.filter = Some((col, trimmed.to_string()));
        self.rebuild_view();
        let matches = self.view.visible_rows;
        self.status = format!("筛选 {} 列 ~/{trimmed}/ → {matches} 行", column_label(col));
        self.set_viewport(self.viewport_rows, self.viewport_cols);
        Ok(matches)
    }

    /// 清除筛选（保留排序）。
    pub fn clear_filter(&mut self) {
        if self.view.filter.take().is_some() {
            self.rebuild_view();
            self.status = String::from("已清除筛选");
            self.set_viewport(self.viewport_rows, self.viewport_cols);
        }
    }

    /// 清除全部视图态变换（排序 + 筛选 + 搜索高亮）。
    pub fn clear_view(&mut self) {
        let had_search = !self.search_query.is_empty();
        if !self.view_active() && !had_search {
            return;
        }
        self.view.sort = None;
        self.view.filter = None;
        self.clear_search_highlight();
        self.rebuild_view();
        self.status = String::from("已清除视图变换（排序 / 筛选 / 搜索高亮）");
        self.set_viewport(self.viewport_rows, self.viewport_cols);
    }

    /// 只清除排序（保留筛选）。
    pub fn clear_sort(&mut self) {
        if self.view.sort.take().is_some() {
            self.rebuild_view();
            self.status = String::from("已清除排序（回到数据顺序）");
            self.set_viewport(self.viewport_rows, self.viewport_cols);
        }
    }

    /// 在「可见行」范围内按可视顺序步进；返回目标数据行。
    pub fn step_visual_row(&self, from_data: usize, delta: isize) -> usize {
        let visible = if self.view.order.is_empty() {
            self.sheet_loaded_rows(self.sheet_index).unwrap_or(0)
        } else {
            self.view.visible_rows
        };
        if visible == 0 {
            return from_data;
        }
        let current = self.visual_row_of(from_data) as isize;
        let target = (current + delta).clamp(0, visible as isize - 1) as usize;
        self.data_row_at(target)
    }

    pub fn set_viewport(&mut self, rows: usize, cols: usize) {
        self.viewport_rows = rows.max(1);
        self.viewport_cols = cols.max(1);
        self.ensure_cursor_visible();
    }

    fn ensure_cursor_visible(&mut self) {
        let effective_frozen = self.effective_frozen_rows();
        let data_rows = self.data_viewport_rows();
        let cursor_visual = self.visual_row_of(self.cursor.row);
        self.row_offset = if self.frozen_rows == 0 {
            cursor_visual
        } else {
            self.row_offset.max(effective_frozen)
        };
        if self.frozen_rows > 0 && cursor_visual >= effective_frozen {
            if cursor_visual < self.row_offset {
                self.row_offset = cursor_visual.max(effective_frozen);
            }
            if cursor_visual >= self.row_offset + data_rows {
                self.row_offset = cursor_visual + 1 - data_rows;
            }
        }
        // 列方向：col_offset 与冻结列都在「可见列序列」空间里。
        // 必须按**列宽**（字符）判断一屏能放几列：真实表列宽 2~45 字符，按列数算
        // （viewport_cols - frozen_cols ≈ 98 列）会让宽表永远不右滚 —— 光标移到 H 列时
        // 画面仍停在 A..F，用户报「看不到最后两列」。
        let frozen_cols = self.effective_frozen_cols();
        let cursor_visual_col = self.visual_col_of(self.cursor.col).unwrap_or(0);
        let limit = self.col_scroll_limit();
        // 只夹上限（打开时可能带着文件存档的偏移），不强行抬高：
        // col_offset < frozen_cols 由渲染/命中侧的 max(frozen) 兼容成「没滚动」
        self.col_offset = self.col_offset.min(limit);
        if cursor_visual_col < self.col_offset {
            self.col_offset = cursor_visual_col.max(frozen_cols);
        }
        if cursor_visual_col >= frozen_cols {
            let widths = crate::tui::view::column_widths(&self.workbook.sheets[self.sheet_index]);
            let width_at = |visual: usize| -> u16 {
                let data_col = self.data_col_at(visual).unwrap_or(visual);
                widths.get(data_col).copied().unwrap_or(4)
            };
            let available = self.viewport_cols.saturating_sub(GRID_CHROME_WIDTH) as u16;
            // 冻结列先占位，再把光标列往左尽量多吃几列（必须保证光标列露出来）
            let mut used: u16 = (0..frozen_cols).map(width_at).sum();
            used = used.saturating_add(width_at(cursor_visual_col));
            let mut offset = cursor_visual_col;
            while offset > frozen_cols && used.saturating_add(width_at(offset - 1)) <= available {
                used = used.saturating_add(width_at(offset - 1));
                offset -= 1;
            }
            self.col_offset = offset.max(frozen_cols).min(limit);
        }
    }

    pub fn tick(&mut self) {
        if let Some(animation) = &mut self.jump_animation {
            animation.ticks_remaining = animation.ticks_remaining.saturating_sub(1);
            if animation.ticks_remaining == 0 {
                self.jump_animation = None;
            }
        }
        if self.mode == Mode::Insert
            || self.mode == Mode::Search
            || self.mode == Mode::Filter
            || self.mode == Mode::Command
        {
            self.caret_ticks = self.caret_ticks.saturating_add(1);
            if self.caret_ticks >= CARET_BLINK_TICKS {
                self.caret_ticks = 0;
                self.caret_visible = !self.caret_visible;
            }
        } else {
            self.caret_visible = false;
            self.caret_ticks = 0;
        }
        let Some(trail) = &mut self.movement_trail else {
            return;
        };
        trail.ticks_remaining = trail.ticks_remaining.saturating_sub(1);
        if trail.ticks_remaining == 0 {
            self.movement_trail = None;
        }
    }

    pub const fn jump_animation_duration_ticks(&self) -> u8 {
        JUMP_ANIMATION_TICKS
    }

    pub fn start_jump_animation(&mut self, from: CellAddress) {
        if from != self.cursor {
            self.jump_animation = Some(JumpAnimation {
                from,
                to: self.cursor,
                ticks_remaining: JUMP_ANIMATION_TICKS,
            });
        }
    }

    pub fn replace_movement_trail(&mut self, cell: CellAddress) {
        self.movement_trail = Some(MovementTrail {
            cell,
            ticks_remaining: MOVEMENT_TRAIL_TICKS,
        });
    }

    pub fn effective_frozen_rows(&self) -> usize {
        self.effective_frozen_rows_for(self.viewport_rows)
    }

    pub fn effective_frozen_rows_for(&self, viewport_rows: usize) -> usize {
        self.frozen_rows.min(viewport_rows)
    }

    pub fn effective_frozen_cols(&self) -> usize {
        self.effective_frozen_cols_for(self.viewport_cols)
    }

    pub fn effective_frozen_cols_for(&self, viewport_cols: usize) -> usize {
        self.frozen_cols.min(viewport_cols)
    }

    pub fn data_viewport_rows(&self) -> usize {
        self.data_viewport_rows_for(self.viewport_rows)
    }

    pub fn data_viewport_rows_for(&self, viewport_rows: usize) -> usize {
        viewport_rows
            .saturating_sub(self.effective_frozen_rows_for(viewport_rows))
            .max(1)
    }

    pub fn data_viewport_cols_for(&self, viewport_cols: usize) -> usize {
        viewport_cols
            .saturating_sub(self.effective_frozen_cols_for(viewport_cols))
            .max(1)
    }

    /// 表尾最后一个非空单元格（只扫描已加载的行）。
    pub fn last_non_empty_cell(&self) -> Option<CellAddress> {
        let sheet = self.workbook.sheet(self.sheet_index)?;
        for row in (0..sheet.loaded_rows()).rev() {
            let Some(cells) = sheet.cells.get(row) else {
                continue;
            };
            if let Some(col) = cells.iter().rposition(|cell| !cell.is_empty()) {
                return Some(CellAddress { row, col });
            }
        }
        None
    }

    /// 当前行内最后一个非空列（整行为空则返回 0）。
    pub fn row_last_non_empty_col(&self, row: usize) -> usize {
        let Some(sheet) = self.workbook.sheet(self.sheet_index) else {
            return 0;
        };
        sheet
            .cells
            .get(row)
            .and_then(|cells| cells.iter().rposition(|cell| !cell.is_empty()))
            .unwrap_or(0)
    }

    /// 同一行内向前/向后找下一个非空单元格的列（跳过连续空单元格）。
    pub fn next_non_empty_col(&self, row: usize, from: usize, forward: bool) -> Option<usize> {
        let sheet = self.workbook.sheet(self.sheet_index)?;
        let cells = sheet.cells.get(row)?;
        if forward {
            ((from + 1)..cells.len()).find(|&col| !cells[col].is_empty())
        } else {
            (0..from).rev().find(|&col| !cells[col].is_empty())
        }
    }

    /// 在指定 sheet 上按小写关键字查找命中（不区分大小写子串匹配）。
    pub fn matches_in_sheet(&self, sheet_index: usize, query_lower: &str) -> Vec<CellAddress> {
        if query_lower.is_empty() {
            return Vec::new();
        }
        let Some(sheet) = self.workbook.sheet(sheet_index) else {
            return Vec::new();
        };
        let mut matches = Vec::new();
        for (row_idx, row) in sheet.cells.iter().enumerate() {
            for (col_idx, cell) in row.iter().enumerate() {
                if cell.to_lowercase().contains(query_lower) {
                    matches.push(CellAddress {
                        row: row_idx,
                        col: col_idx,
                    });
                }
            }
        }
        matches
    }

    /// 已提交搜索的命中（当前 sheet，或开启跨表时的全部 sheet）。
    pub fn committed_matches(&self) -> Vec<(usize, CellAddress)> {
        let query = self.search_query.to_lowercase();
        if query.is_empty() {
            return Vec::new();
        }
        if !self.search_all_sheets {
            return self
                .matches_in_sheet(self.sheet_index, &query)
                .into_iter()
                .map(|address| (self.sheet_index, address))
                .collect();
        }
        let mut hits = Vec::new();
        for sheet_index in 0..self.workbook.sheets.len() {
            for address in self.matches_in_sheet(sheet_index, &query) {
                hits.push((sheet_index, address));
            }
        }
        hits
    }

    /// 该文本是否命中当前高亮关键字（渲染时逐可见单元格调用，只做子串判断）。
    pub fn cell_highlighted(&self, text: &str) -> bool {
        !self.search_query.is_empty()
            && text
                .to_lowercase()
                .contains(&self.search_query.to_lowercase())
    }

    /// 提交搜索：记录关键字与命中数。
    pub fn commit_search(&mut self, query: &str) {
        self.search_query = query.to_string();
        self.search_hit_count = self.committed_matches().len();
    }

    /// 清除已提交的搜索高亮。
    pub fn clear_search_highlight(&mut self) {
        self.search_query.clear();
        self.search_hit_count = 0;
    }

    pub fn search_matches(&self) -> Vec<CellAddress> {
        let Some(sheet) = self.workbook.sheet(self.sheet_index) else {
            return Vec::new();
        };
        let query = self.search_buffer.to_lowercase();
        if query.is_empty() {
            return Vec::new();
        }
        let mut matches = Vec::new();
        for (row_idx, row) in sheet.cells.iter().enumerate() {
            for (col_idx, cell) in row.iter().enumerate() {
                if cell.to_lowercase().contains(&query) {
                    matches.push(CellAddress {
                        row: row_idx,
                        col: col_idx,
                    });
                }
            }
        }
        matches
    }

    pub fn clear_save_request(&mut self) {
        self.save_requested = false;
        self.save_in_place = false;
        self.save_as_requested = false;
    }

    /// 本次保存要用的模式（`:w!` / 确认框覆盖键 → 原地覆盖；其余一律安全另存）。
    pub fn requested_save_mode(&self) -> crate::save::SaveMode {
        if self.save_in_place {
            crate::save::SaveMode::InPlace
        } else if self.save_as_requested {
            crate::save::SaveMode::TimestampedEvenNoChanges
        } else {
            crate::save::SaveMode::Timestamped
        }
    }

    pub fn clear_dirty_and_changes(&mut self) {
        self.dirty = false;
        self.changes.clear();
        self.undo_stack.clear();
        self.redo_stack.clear();
        self.baseline = self.workbook.clone();
    }

    pub fn take_open_request(&mut self) -> Option<PathBuf> {
        self.open_requested.take()
    }

    pub fn take_open_picker_request(&mut self) -> bool {
        std::mem::take(&mut self.open_picker_requested)
    }

    pub fn pending_open_after_save(&self) -> Option<&PathBuf> {
        self.open_after_save.as_ref()
    }

    pub fn take_open_after_save(&mut self) -> Option<PathBuf> {
        self.open_after_save.take()
    }

    pub fn clear_open_after_save(&mut self) {
        self.open_after_save = None;
        self.movement_trail = None;
    }

    pub fn begin_open_picker(&mut self, root: &std::path::Path, candidates: Vec<CandidateFile>) {
        self.mode = Mode::OpenPicker;
        self.open_picker_root = Some(root.to_path_buf());
        self.open_picker_candidates = candidates;
        self.open_picker_query.clear();
        self.open_picker_selected = 0;
        self.status = String::from("选择工作簿（Enter 打开，Esc 取消）");
    }

    pub fn filtered_candidates(&self) -> Vec<&CandidateFile> {
        filter_candidates(&self.open_picker_candidates, &self.open_picker_query)
    }

    pub fn replace_workbook(&mut self, workbook: WorkbookModel) -> Result<(), AppError> {
        if workbook.sheets.is_empty() {
            return Err(AppError::NoSheets);
        }
        self.workbook = workbook;
        self.sheet_index = self
            .workbook
            .active_sheet_index
            .min(self.workbook.sheets.len() - 1);
        self.cursor = self.workbook.sheets[self.sheet_index]
            .active_cell
            .unwrap_or(CellAddress { row: 0, col: 0 });
        let top_left = self.workbook.sheets[self.sheet_index].top_left_cell;
        self.row_offset = top_left.map_or(0, |cell| cell.row);
        self.col_offset = top_left.map_or(0, |cell| cell.col);
        self.mode = Mode::Normal;
        self.edit_buffer.clear();
        self.edit_caret = 0;
        self.dirty = false;
        self.changes.clear();
        self.undo_stack.clear();
        self.redo_stack.clear();
        self.baseline = self.workbook.clone();
        self.clamp_cursor_to_current_sheet();
        self.apply_sheet_view();
        self.save_requested = false;
        self.quit_requested = false;
        self.quit_after_save = false;
        self.open_path_buffer.clear();
        self.open_picker_requested = false;
        self.open_picker_root = None;
        self.open_picker_candidates.clear();
        self.open_picker_query.clear();
        self.open_picker_selected = 0;
        self.open_requested = None;
        self.open_confirm_path = None;
        self.open_after_save = None;
        self.address_buffer.clear();
        self.search_buffer.clear();
        self.search_match_index = None;
        self.caret_visible = false;
        self.jump_animation = None;
        Ok(())
    }

    fn clamp_cursor_to_current_sheet(&mut self) {
        if let Some(sheet) = self.workbook.sheet(self.sheet_index) {
            self.cursor.row = self.cursor.row.min(sheet.rows.max(1) - 1);
            // 列方向夹到「数据右边界 + 10 列」：Excel 那种 16384 列空区不该能走进去
            self.cursor.col = self.cursor.col.min(self.col_scroll_limit());
        }
    }

    fn apply_sheet_view(&mut self) {
        self.recompute_data_extent();
        let sheet = &self.workbook.sheets[self.sheet_index];
        self.cursor = sheet.active_cell.unwrap_or(CellAddress { row: 0, col: 0 });
        let top_left = sheet.top_left_cell;
        self.row_offset = top_left.map_or(0, |cell| cell.row);
        self.col_offset = top_left.map_or(0, |cell| cell.col);
        self.clamp_cursor_to_current_sheet();
        self.ensure_cursor_visible();
    }

    /// 可见列数量（隐藏/重排后）。
    pub fn visible_col_count(&self) -> usize {
        if self.view.col_order.is_empty() {
            self.workbook
                .sheet(self.sheet_index)
                .map(|sheet| sheet.cols)
                .unwrap_or(0)
        } else {
            self.view.col_order.len()
        }
    }

    /// 可视列序号 -> 数据列（越界返回 None；无变换时恒等）。
    pub fn data_col_at(&self, visual: usize) -> Option<usize> {
        if self.view.col_order.is_empty() {
            let cols = self.workbook.sheet(self.sheet_index)?.cols;
            return (visual < cols).then_some(visual);
        }
        self.view.col_order.get(visual).copied()
    }

    /// 数据列 -> 可视列序号（无变换时恒等；被隐藏返回 None）。
    pub fn visual_col_of(&self, data_col: usize) -> Option<usize> {
        if self.view.col_order.is_empty() {
            return Some(data_col);
        }
        self.view.col_order.iter().position(|col| *col == data_col)
    }

    /// 重建可见列序列：以当前顺序为基准，过滤掉隐藏列。
    fn rebuild_col_order(&mut self) {
        let Some(sheet) = self.workbook.sheet(self.sheet_index) else {
            self.view.col_order.clear();
            return;
        };
        let cols = sheet.cols;
        let mut order: Vec<usize> = if self.view.col_order.is_empty() {
            (0..cols).collect()
        } else {
            self.view
                .col_order
                .iter()
                .copied()
                .filter(|col| *col < cols)
                .collect()
        };
        order.retain(|col| !self.view.hidden_cols.contains(col));
        for col in 0..cols {
            if !order.contains(&col) && !self.view.hidden_cols.contains(&col) {
                order.push(col);
            }
        }
        // 无变化时回到「恒等」表示，避免无谓的映射开销
        let identity = order.len() == cols && order.iter().enumerate().all(|(i, col)| i == *col);
        if identity {
            self.view.col_order.clear();
        } else {
            self.view.col_order = order;
        }
    }

    /// 记录某张表的 numFmt 显示覆盖（懒加载回填）。
    pub fn apply_display_overrides(
        &mut self,
        sheet_index: usize,
        entries: Vec<((usize, usize), String)>,
    ) {
        if self.display_sheet != Some(sheet_index) {
            self.display_overrides.clear();
            self.display_sheet = Some(sheet_index);
        }
        self.display_overrides.extend(entries);
    }

    /// 单元格显示文本：有 numFmt 覆盖时用覆盖值（日期/百分比），否则用原始值。
    /// 只用于渲染与导出；编辑种子与写回始终走原始值。
    pub fn display_text(&self, row: usize, col: usize, raw: &str) -> String {
        if self.display_sheet == Some(self.sheet_index) {
            if let Some(text) = self.display_overrides.get(&(row, col)) {
                return text.clone();
            }
        }
        raw.to_string()
    }

    /// 当前表的显示覆盖数量（状态栏提示用）。
    pub fn display_override_count(&self) -> usize {
        if self.display_sheet == Some(self.sheet_index) {
            self.display_overrides.len()
        } else {
            0
        }
    }

    /// 体检当前工作表（T3.6）：表头行数取冻结行数；没有冻结时用 F9 同一套启发式检测，
    /// 检测不到明确表头就只跑表头无关的规则（不刷一堆误报）。
    pub fn run_health_check(&mut self) -> HealthReport {
        let (header_rows, confident) = if self.frozen_rows > 0 {
            (self.frozen_rows, true)
        } else {
            let detection = self.detect_header();
            let rows = detection.rows;
            self.header_detection = Some(detection);
            if rows > 0 {
                (rows, true)
            } else {
                (1, false)
            }
        };
        let report = self
            .workbook
            .sheet(self.sheet_index)
            .map(|sheet| check_sheet_with(sheet, header_rows, confident))
            .unwrap_or_default();
        self.health_selected = 0;
        self.status = report.summary();
        if report.is_clean() {
            self.health_report = Some(report.clone());
            self.mode = Mode::Normal;
        } else {
            self.health_report = Some(report.clone());
            self.mode = Mode::Health;
        }
        report
    }

    /// 体检面板的展示行。
    pub fn health_lines(&self) -> Vec<String> {
        let Some(report) = &self.health_report else {
            return Vec::new();
        };
        if report.issues.is_empty() {
            return vec![String::from("未发现问题")];
        }
        report
            .issues
            .iter()
            .map(|issue| {
                format!(
                    "[{}] {} {}：{}",
                    issue.kind.severity().label(),
                    issue.kind.label(),
                    issue.location(),
                    issue.message
                )
            })
            .collect()
    }

    pub fn health_move(&mut self, delta: isize) {
        let Some(report) = &self.health_report else {
            return;
        };
        let len = report.issues.len() as isize;
        if len == 0 {
            return;
        }
        let next = (self.health_selected as isize + delta).clamp(0, len - 1);
        self.health_selected = next as usize;
    }

    /// 选中问题对应的单元格（用于 Enter 跳转）。
    pub fn health_target(&self) -> Option<Issue> {
        self.health_report
            .as_ref()
            .and_then(|report| report.issues.get(self.health_selected))
            .cloned()
    }

    /// 体检报告文本（`y` 复制到剪贴板）。
    pub fn health_copy_text(&self) -> Option<String> {
        self.health_report.as_ref().map(HealthReport::to_text)
    }

    pub fn close_health(&mut self) {
        self.mode = Mode::Normal;
    }

    // ---- 「谁的锅」（B）：某格的 git 值变化链 ----

    /// 打开「谁的锅」面板：校验当前格，把面板置为 Loading，并把后台请求交给 TUI 层。
    /// 返回 Err 时调用方把消息写进状态栏（不打开面板）。
    pub fn start_blame(&mut self) -> Result<(), String> {
        if self.temp_sheet_index == Some(self.sheet_index) {
            return Err(String::from("临时表是派生结果，不能追溯来源"));
        }
        let row = self.cursor.row + 1;
        let col = self.cursor.col + 1;
        if row < crate::blame::ROW_DATA_START {
            return Err(format!(
                "「谁的锅」从第 {} 行起才有意义（第 1–{} 行是表头/字段名）",
                crate::blame::ROW_DATA_START,
                crate::blame::ROW_FIELD_NAMES
            ));
        }
        let Some(sheet) = self.workbook.sheet(self.sheet_index) else {
            return Err(String::from("当前工作表不存在"));
        };
        let sheet_name = sheet.name.clone();
        // 第 2 行的字段名（懒加载时可能还没落到模型里，取不到就留空，真值由追溯结果回填）
        let column_name = sheet
            .get(CellAddress {
                row: crate::blame::ROW_FIELD_NAMES - 1,
                col: self.cursor.col,
            })
            .unwrap_or_default()
            .to_string();
        let some_path = self
            .git_origin()
            .or_else(|| self.workbook_path())
            .map(std::path::Path::to_path_buf);
        let Some(path) = some_path else {
            return Err(String::from("这个工作簿没有磁盘路径，无法追溯 git 历史"));
        };
        self.blame_panel = Some(BlamePanel {
            sheet_name: sheet_name.clone(),
            cell: self.cursor,
            column_name,
            state: BlameState::Loading,
            selected: 0,
            scope: BlameScope::Column,
            row_selected: 0,
            h_scroll: 0,
        });
        self.blame_request = Some(BlameRequest {
            path,
            sheet: sheet_name,
            row,
            col,
        });
        self.mode = Mode::Blame;
        self.status = String::from("正在追溯 git 历史…（大表可能要几秒，Esc 可关掉）");
        Ok(())
    }

    /// TUI 层取走后台请求（取走后自行 spawn 线程）。
    pub fn take_blame_request(&mut self) -> Option<BlameRequest> {
        self.blame_request.take()
    }

    /// 测试用：缩短预热等待。
    pub fn set_prefetch_idle(&mut self, idle: std::time::Duration) {
        self.prefetch_idle = idle;
    }

    /// 光标行预热：光标在同一行稳定 `prefetch_idle` 后，给出一次「只算 lua 索引」的请求，
    /// 由 TUI 层丢到后台跑（结果只进缓存，不动界面）。同一行只预热一次。
    pub fn poll_prefetch(&mut self) -> Option<BlameRequest> {
        self.poll_prefetch_at(std::time::Instant::now())
    }

    pub fn poll_prefetch_at(&mut self, now: std::time::Instant) -> Option<BlameRequest> {
        if !self.prefetch_enabled || self.mode != Mode::Normal || self.blame_panel.is_some() {
            return None;
        }
        let cursor = (self.sheet_index, self.cursor.row, self.cursor.col);
        if cursor != self.prefetch_cursor {
            self.prefetch_cursor = cursor;
            self.prefetch_since = now;
            return None;
        }
        if now.duration_since(self.prefetch_since) < self.prefetch_idle {
            return None;
        }
        let row_target = (self.sheet_index, self.cursor.row);
        if self.prefetch_done_for == Some(row_target) {
            return None;
        }
        // 懒加载表要等这一行真的落下来（否则行键读不到）
        if self
            .sheet_loaded_rows(self.sheet_index)
            .map(|loaded| loaded <= self.cursor.row)
            .unwrap_or(true)
        {
            return None;
        }
        if self.temp_sheet_index == Some(self.sheet_index) {
            return None;
        }
        let some_path = self
            .git_origin()
            .or_else(|| self.workbook_path())
            .map(std::path::Path::to_path_buf);
        let path = some_path?;
        let sheet = self.workbook.sheet(self.sheet_index)?;
        self.prefetch_done_for = Some(row_target);
        Some(BlameRequest {
            path,
            sheet: sheet.name.clone(),
            row: self.cursor.row + 1,
            col: self.cursor.col + 1,
        })
    }

    /// 第一段（lua 索引）到达：立刻显示，选中项按 sha 保留。
    pub fn apply_blame_partial(&mut self, report: crate::blame::BlameReport) {
        let selected_sha = self.blame_selected().map(|entry| entry.sha.clone());
        let count = report.changes.len();
        let row_commits = report.row_commits;
        let source = report.source.clone();
        let selected = selected_sha
            .and_then(|sha| report.changes.iter().position(|entry| entry.sha == sha))
            .unwrap_or(0);
        if let Some(panel) = self.blame_panel.as_mut() {
            panel.column_name = report.column_name.clone();
            panel.selected = selected;
            panel.state = BlameState::Ready(Box::new(report));
        }
        self.mode = Mode::Blame;
        self.status = format!(
            "「谁的锅」：{source} 索引 {count} 条（这一行被改过 {row_commits} 次），正在补扫最近提交…"
        );
    }

    /// 后台追溯完成：回填面板与状态栏。
    pub fn apply_blame(&mut self, result: Result<crate::blame::BlameReport, String>) {
        let selected_sha = self.blame_selected().map(|entry| entry.sha.clone());
        let Some(panel) = self.blame_panel.as_mut() else {
            return;
        };
        match result {
            Ok(report) => {
                let count = report.changes.len();
                panel.column_name = report.column_name.clone();
                panel.selected = selected_sha
                    .and_then(|sha| report.changes.iter().position(|entry| entry.sha == sha))
                    .unwrap_or(0);
                self.status = if count == 0 {
                    if report.row_commits > 0 {
                        format!(
                            "「谁的锅」：这列没改过，但这一行在 {} 个提交里被改过（改的是别的列）",
                            report.row_commits
                        )
                    } else {
                        format!(
                            "「谁的锅」：扫了 {} 个提交，这格没有被改过{}",
                            report.commits_scanned,
                            if report.truncated {
                                "（更早的历史未扫）"
                            } else {
                                ""
                            }
                        )
                    }
                } else {
                    format!("「谁的锅」：{} 条变更（来源 {}）", count, report.source)
                };
                panel.state = BlameState::Ready(Box::new(report));
            }
            Err(message) => {
                self.status = format!("追溯失败：{message}");
                panel.state = BlameState::Failed(message);
            }
        }
    }

    /// 面板里可选的变更条数。
    pub fn blame_len(&self) -> usize {
        match self.blame_panel.as_ref().map(|panel| &panel.state) {
            Some(BlameState::Ready(report)) => report.changes.len(),
            _ => 0,
        }
    }

    /// 切换视角（列 ↔ 整行）。
    pub fn blame_toggle_scope(&mut self) {
        let Some(panel) = self.blame_panel.as_mut() else {
            return;
        };
        panel.scope = match panel.scope {
            BlameScope::Column => BlameScope::Row,
            BlameScope::Row => BlameScope::Column,
        };
        panel.h_scroll = 0;
        self.status = match panel.scope {
            BlameScope::Column => format!("「谁的锅」：单列视角（{}）", panel.column_name),
            BlameScope::Row => String::from("「谁的锅」：整行视角（这一行被改过的字段）"),
        };
    }

    /// 气泡内容水平平移（←/→）。夹在 [0, 内容宽度] 内，视图再按内宽截断。
    pub fn blame_scroll_h(&mut self, delta: isize) {
        let content = self.blame_content_width() as isize;
        if let Some(panel) = self.blame_panel.as_mut() {
            panel.h_scroll = (panel.h_scroll as isize + delta).clamp(0, content.max(0)) as usize;
        }
    }

    /// 气泡内容的显示宽度（最长一行的显示宽度），用于水平平移的边界。
    pub fn blame_content_width(&self) -> usize {
        self.blame_lines()
            .iter()
            .map(|(_, parts)| {
                parts
                    .iter()
                    .map(|(text, _)| unicode_width::UnicodeWidthStr::width(text.as_str()))
                    .sum::<usize>()
            })
            .max()
            .unwrap_or(0)
    }

    /// 气泡要显示的所有行：`(是否选中, 分片)`。列/整行两种视角都在这里出，
    /// 视图只负责上色与平移；测试取纯文本 —— 文案只有这一份。
    pub fn blame_lines(&self) -> Vec<BlameRow> {
        let Some(BlameState::Ready(report)) = self.blame_panel.as_ref().map(|panel| &panel.state)
        else {
            return Vec::new();
        };
        let panel = self.blame_panel.as_ref().expect("panel");
        let mut out: Vec<BlameRow> = Vec::new();
        match panel.scope {
            BlameScope::Column => {
                if report.changes.is_empty() {
                    out.push((
                        false,
                        vec![(
                            if report.row_commits > 0 {
                                format!(
                                    "这列没改过；这一行改过 {} 次 —— 按 a 看整行",
                                    report.row_commits
                                )
                            } else {
                                String::from("这一段历史里这格没被改过")
                            },
                            BlamePart::Dim,
                        )],
                    ));
                }
                for (index, entry) in report.changes.iter().enumerate() {
                    let is_selected = index == panel.selected;
                    let mut parts = vec![
                        (
                            if is_selected {
                                String::from("▸")
                            } else {
                                String::from(" ")
                            },
                            BlamePart::Sha,
                        ),
                        (entry.short.clone(), BlamePart::Sha),
                        (String::from(" "), BlamePart::Dim),
                        (
                            entry.date.get(..10).unwrap_or(&entry.date).to_string(),
                            BlamePart::Date,
                        ),
                        (String::from(" "), BlamePart::Dim),
                        (entry.author.clone(), BlamePart::Author),
                    ];
                    if entry.sha == "worktree" {
                        parts.push((String::from("(未提交)"), BlamePart::Count));
                    } else if !entry.branch.is_empty() {
                        parts.push((String::from(" "), BlamePart::Dim));
                        parts.push((format!("@{}", entry.branch), BlamePart::Branch));
                    }
                    parts.push((String::from(" "), BlamePart::Dim));
                    parts.push((
                        one_line(entry.before.as_deref().unwrap_or("(还没这行)")),
                        BlamePart::Before,
                    ));
                    parts.push((String::from(" → "), BlamePart::Arrow));
                    parts.push((
                        one_line(entry.after.as_deref().unwrap_or("(删掉了)")),
                        BlamePart::After,
                    ));
                    out.push((is_selected, parts));
                    out.push((
                        false,
                        vec![(format!("  {}", one_line(&entry.subject)), BlamePart::Dim)],
                    ));
                }
            }
            BlameScope::Row => {
                if report.row_view.is_empty() {
                    out.push((
                        false,
                        vec![(
                            String::from("整行视角需要导出产物（lua）索引"),
                            BlamePart::Dim,
                        )],
                    ));
                }
                for (index, commit) in report.row_view.iter().enumerate() {
                    let is_selected = index == panel.row_selected;
                    let mut head = vec![
                        (short8(&commit.sha), BlamePart::Sha),
                        (String::from(" "), BlamePart::Dim),
                        (
                            commit.date.get(..10).unwrap_or(&commit.date).to_string(),
                            BlamePart::Date,
                        ),
                        (String::from(" "), BlamePart::Dim),
                        (commit.author.clone(), BlamePart::Author),
                    ];
                    if !commit.branch.is_empty() {
                        head.push((String::from(" "), BlamePart::Dim));
                        head.push((format!("@{}", commit.branch), BlamePart::Branch));
                    }
                    head.push((String::from(" | 改了 "), BlamePart::Dim));
                    head.push((commit.fields.len().to_string(), BlamePart::Count));
                    head.push((String::from(" 个字段"), BlamePart::Dim));
                    out.push((is_selected, head));
                    const FIELD_ROWS: usize = 6;
                    for change in commit.fields.iter().take(FIELD_ROWS) {
                        out.push((
                            false,
                            vec![
                                (format!("    {}: ", change.field), BlamePart::Field),
                                (
                                    one_line(change.before.as_deref().unwrap_or("(无)")),
                                    BlamePart::Before,
                                ),
                                (String::from(" → "), BlamePart::Arrow),
                                (
                                    one_line(change.after.as_deref().unwrap_or("(删除)")),
                                    BlamePart::After,
                                ),
                            ],
                        ));
                    }
                    if commit.fields.len() > FIELD_ROWS {
                        out.push((
                            false,
                            vec![(
                                format!(
                                    "    …还有 {} 个字段（查具体列用单列视角）",
                                    commit.fields.len() - FIELD_ROWS
                                ),
                                BlamePart::Dim,
                            )],
                        ));
                    }
                }
            }
        }
        out
    }

    pub fn blame_row_len(&self) -> usize {
        match self.blame_panel.as_ref().map(|panel| &panel.state) {
            Some(BlameState::Ready(report)) => report.row_view.len(),
            _ => 0,
        }
    }

    pub fn blame_row_move(&mut self, delta: isize) {
        let len = self.blame_row_len() as isize;
        if len == 0 {
            return;
        }
        if let Some(panel) = self.blame_panel.as_mut() {
            panel.row_selected = (panel.row_selected as isize + delta).clamp(0, len - 1) as usize;
            panel.h_scroll = 0;
        }
    }

    /// 整行视角里选中的那条提交（Enter 打开它）。
    pub fn blame_row_selected(&self) -> Option<&crate::blame_lua::RowCommit> {
        let selected = self.blame_panel.as_ref().map(|panel| panel.row_selected)?;
        match self.blame_panel.as_ref().map(|panel| &panel.state) {
            Some(BlameState::Ready(report)) => report.row_view.get(selected),
            _ => None,
        }
    }

    pub fn blame_move(&mut self, delta: isize) {
        let len = self.blame_len() as isize;
        if len == 0 {
            return;
        }
        if let Some(panel) = self.blame_panel.as_mut() {
            panel.selected = (panel.selected as isize + delta).clamp(0, len - 1) as usize;
        }
    }

    pub fn blame_selected(&self) -> Option<&crate::blame::BlameEntry> {
        match self.blame_panel.as_ref().map(|panel| &panel.state) {
            Some(BlameState::Ready(report)) => report.changes.get(
                self.blame_panel
                    .as_ref()
                    .map(|panel| panel.selected)
                    .unwrap_or(0),
            ),
            _ => None,
        }
    }

    pub fn close_blame(&mut self) {
        self.mode = Mode::Normal;
        self.blame_panel = None;
        self.blame_request = None;
    }

    /// 面板里 Enter：把选中的那一版解析成缓存副本，交给既有的打开流程。
    pub fn blame_open_selected(&mut self) -> Result<(), String> {
        // 整行视角下选中的是「提交」，同样能打开那一版
        let row_scope = self
            .blame_panel
            .as_ref()
            .map(|panel| panel.scope == BlameScope::Row)
            .unwrap_or(false);
        let entry = if row_scope {
            let Some(commit) = self.blame_row_selected().cloned() else {
                return Err(String::from("没有可打开的版本"));
            };
            let short = short8(&commit.sha);
            crate::blame::BlameEntry {
                sha: commit.sha,
                short,
                author: commit.author,
                date: commit.date,
                subject: commit.subject,
                branch: commit.branch,
                before: None,
                after: None,
                source: String::from("lua"),
            }
        } else {
            let Some(entry) = self.blame_selected().cloned() else {
                return Err(String::from("没有可打开的版本"));
            };
            entry
        };
        if entry.sha == "worktree" {
            return Err(String::from("这是工作区还没提交的改动，没有对应版本可打开"));
        }
        let some_origin = self
            .git_origin()
            .or_else(|| self.workbook_path())
            .map(std::path::Path::to_path_buf);
        let Some(origin) = some_origin else {
            return Err(String::from("这个工作簿没有磁盘路径，无法解析历史版本"));
        };
        match crate::git_version::resolve(&origin, &entry.short) {
            Ok(version) => {
                self.set_git_origin(&version.repo_root.join(&version.relative_path));
                self.status = version.describe();
                self.open_requested = Some(version.temp_path);
                self.close_blame();
                Ok(())
            }
            Err(err) => Err(format!("{err}")),
        }
    }

    /// 延迟的 `--find`：懒加载表要等行加载完再搜（TUI 主循环在加载完成后调用）。
    /// 返回 true 表示这次已经执行过（pending 已清空）。
    pub fn run_pending_find(&mut self, rows_loaded: bool) -> bool {
        if !rows_loaded {
            return false;
        }
        let Some(text) = self.pending_find.take() else {
            return false;
        };
        match crate::app::find_literal(self, &text) {
            Ok(0) => {
                self.status = format!(
                    "未找到「{text}」（只搜索了已加载的工作表；可等加载完再按 n 或 / 重新搜索）"
                );
            }
            Ok(_) => {}
            Err(err) => self.status = err,
        }
        true
    }

    /// 记录某张表的公式单元格（懒加载回填）。
    pub fn apply_formula_cells(&mut self, sheet_index: usize, cells: Vec<(usize, usize)>) {
        if self.formula_sheet != Some(sheet_index) {
            self.formula_cells.clear();
            self.formula_sheet = Some(sheet_index);
        }
        self.formula_cells.extend(cells);
    }

    /// 当前单元格是否是公式单元格。
    pub fn is_formula_cell(&self, row: usize, col: usize) -> bool {
        self.formula_sheet == Some(self.sheet_index) && self.formula_cells.contains(&(row, col))
    }

    /// 当前光标所在单元格是否是公式。
    pub fn cursor_is_formula(&self) -> bool {
        self.is_formula_cell(self.cursor.row, self.cursor.col)
    }

    /// 详情栏文本：`地址  类型[·公式]  完整内容`。不受列宽限制，渲染层只负责按终端宽度收尾。
    pub fn detail_line(&self) -> String {
        let raw = self
            .workbook
            .sheet(self.sheet_index)
            .and_then(|sheet| sheet.get(self.cursor))
            .unwrap_or("");
        let shown = self.display_text(self.cursor.row, self.cursor.col, raw);
        let content = if shown.is_empty() {
            String::from("（空）")
        } else {
            shown
                .replace("\r\n", "↵")
                .replace(['\n', '\r'], "↵")
                .replace('\t', "→")
        };
        let kind = match self.column_type_hint(self.cursor.col) {
            Some(ValueType::Int) => "int",
            Some(ValueType::Float) => "float",
            Some(ValueType::Bool) => "bool",
            Some(ValueType::Text) => "string",
            None => "-",
        };
        let formula = if self.cursor_is_formula() {
            "·公式"
        } else {
            ""
        };
        format!(
            "{}{}  {kind}{formula}  {content}",
            column_label(self.cursor.col),
            self.cursor.row + 1
        )
    }

    /// 该列的类型提示：读前几行里的类型 token（int/string/...）。
    pub fn column_type_hint(&self, col: usize) -> Option<ValueType> {
        let sheet = self.workbook.sheet(self.sheet_index)?;
        let scan = sheet.loaded_rows().clamp(1, crate::header::MAX_HEADER_ROWS);
        for row in 0..scan {
            let Some(text) = sheet.get(CellAddress { row, col }) else {
                continue;
            };
            let token = text.trim().to_ascii_lowercase();
            if token.is_empty() || token == "#" {
                continue;
            }
            match token.as_str() {
                "int" | "int8" | "int16" | "int32" | "int64" | "uint" | "byte" | "short"
                | "long" => return Some(ValueType::Int),
                "float" | "double" | "number" | "num" => return Some(ValueType::Float),
                "bool" | "boolean" => return Some(ValueType::Bool),
                "string" | "str" | "text" => return Some(ValueType::Text),
                _ => continue,
            }
        }
        None
    }

    /// 按列类型校验输入；空值（清空单元格）与无类型提示时一律放行。
    pub fn validate_value_for_column(&self, col: usize, value: &str) -> Result<(), String> {
        if value.trim().is_empty() {
            return Ok(());
        }
        let Some(kind) = self.column_type_hint(col) else {
            return Ok(());
        };
        let label = column_label(col);
        match kind {
            ValueType::Int => value
                .trim()
                .parse::<i64>()
                .map(|_| ())
                .map_err(|_| format!("{label} 列类型为 int，请输入整数（Esc 取消编辑）")),
            ValueType::Float => value
                .trim()
                .parse::<f64>()
                .map(|_| ())
                .map_err(|_| format!("{label} 列类型为 float，请输入数字（Esc 取消编辑）")),
            ValueType::Bool => {
                let normalized = value.trim().to_ascii_lowercase();
                if ["true", "false", "0", "1", "是", "否"].contains(&normalized.as_str()) {
                    Ok(())
                } else {
                    Err(format!("{label} 列类型为 bool，请输入 true/false/0/1"))
                }
            }
            ValueType::Text => Ok(()),
        }
    }

    /// 从当前单元格向下填充 n 行（同值），作为一次可撤销的批量编辑。
    pub fn fill_down(&mut self, count: usize) -> Result<usize, String> {
        if self.is_temp_sheet() {
            return Err(String::from("临时表只读，不能填充"));
        }
        if count == 0 {
            return Err(String::from(":filldown 需要行数，例如 :filldown 10"));
        }
        let (rows, value, changes) = {
            let sheet = self
                .workbook
                .sheet(self.sheet_index)
                .ok_or_else(|| String::from("没有打开的工作表"))?;
            let rows = sheet.loaded_rows();
            let start = self.cursor.row;
            if start + 1 >= rows {
                return Err(String::from("已经是最后一行，下面没有可填充的行"));
            }
            let value = sheet.get(self.cursor).unwrap_or("").to_string();
            let end = (start + count).min(rows - 1);
            let mut changes = Vec::new();
            for row in (start + 1)..=end {
                let address = CellAddress {
                    row,
                    col: self.cursor.col,
                };
                let before = sheet.get(address).unwrap_or("").to_string();
                if before == value {
                    continue;
                }
                changes.push(CellChange {
                    sheet_index: self.sheet_index,
                    address,
                    before,
                    value: value.clone(),
                });
            }
            (rows, value, changes)
        };
        let _ = (rows, &value);
        if changes.is_empty() {
            return Err(String::from("下面的行已经是同一个值，无需填充"));
        }
        let applied = changes.len();
        if let Some(sheet) = self.workbook.sheet_mut(self.sheet_index) {
            for change in &changes {
                sheet.set(change.address, change.value.clone());
            }
        }
        for change in &changes {
            self.refresh_change(change.address);
        }
        self.undo_stack.push(CellChangeBatch {
            changes,
            appended_rows: 0,
        });
        self.redo_stack.clear();
        self.status = format!(
            "已向下填充 {applied} 行（{} 列 = {}）",
            column_label(self.cursor.col),
            value
        );
        Ok(applied)
    }

    /// 隐藏当前列（视图态，不写回文件）。
    pub fn hide_current_column(&mut self) -> Result<String, String> {
        let visible = self.visible_col_count();
        if visible <= 1 {
            return Err(String::from("只剩一列可见，不能再隐藏"));
        }
        let col = self.cursor.col;
        if self.visual_col_of(col).is_none() {
            return Err(format!("{} 列已经隐藏", column_label(col)));
        }
        self.view.hidden_cols.insert(col);
        self.rebuild_col_order();
        // 光标落到最近的可见列
        let visual = self.visual_col_of(col).unwrap_or(0);
        let target_visual = visual.min(self.visible_col_count().saturating_sub(1));
        if let Some(data_col) = self.data_col_at(target_visual) {
            self.cursor.col = data_col;
        }
        self.col_offset = self
            .col_offset
            .min(self.visible_col_count().saturating_sub(1));
        self.set_viewport(self.viewport_rows, self.viewport_cols);
        Ok(format!(
            "已隐藏 {} 列（视图态；U 取消全部隐藏）",
            column_label(col)
        ))
    }

    /// 取消全部列隐藏。
    pub fn show_all_columns(&mut self) -> String {
        if self.view.hidden_cols.is_empty() {
            return String::from("当前没有隐藏的列");
        }
        let count = self.view.hidden_cols.len();
        self.view.hidden_cols.clear();
        self.rebuild_col_order();
        self.set_viewport(self.viewport_rows, self.viewport_cols);
        format!("已取消隐藏 {count} 列")
    }

    /// 左右移动当前列（视图态；`delta` 为可见序列中的偏移）。
    pub fn move_current_column(&mut self, delta: isize) -> Result<String, String> {
        let col = self.cursor.col;
        let Some(from) = self.visual_col_of(col) else {
            return Err(format!("{} 列已隐藏，无法移动", column_label(col)));
        };
        let total = self.visible_col_count();
        if total <= 1 {
            return Err(String::from("只有一列，无法移动"));
        }
        let to = (from as isize + delta).clamp(0, total as isize - 1) as usize;
        if to == from {
            return Err(String::from(if delta < 0 {
                "已经在最左"
            } else {
                "已经在最右"
            }));
        }
        if self.view.col_order.is_empty() {
            self.view.col_order = (0..total).collect();
        }
        let moved = self.view.col_order.remove(from);
        self.view.col_order.insert(to, moved);
        // 重新按「恒等」判断归一化
        let cols = self
            .workbook
            .sheet(self.sheet_index)
            .map(|sheet| sheet.cols)
            .unwrap_or(total);
        let identity = self.view.col_order.len() == cols
            && self.view.col_order.iter().enumerate().all(|(i, c)| i == *c);
        if identity {
            self.view.col_order.clear();
        }
        self.set_viewport(self.viewport_rows, self.viewport_cols);
        Ok(format!("{} 列已移到第 {} 位", column_label(col), to + 1))
    }

    /// 清除排序/筛选（切表时调用；搜索高亮保留，便于跨表搜索）。
    pub fn reset_view_transforms(&mut self) {
        let had_columns = !self.view.hidden_cols.is_empty() || !self.view.col_order.is_empty();
        if self.view_active() || had_columns {
            self.view.sort = None;
            self.view.filter = None;
            self.view.hidden_cols.clear();
            self.view.col_order.clear();
            self.col_offset = 0;
            self.rebuild_view();
        }
    }

    /// 切换到指定工作表（0 基），并复位视图变换。
    pub fn goto_sheet(&mut self, index: usize) -> Result<(), String> {
        let count = self.workbook.sheets.len();
        if index >= count {
            return Err(format!("工作表下标越界（共 {count} 张）"));
        }
        self.sheet_index = index;
        self.reset_view_transforms();
        let Ok((rows, cols)) = self.current_sheet_rows_cols() else {
            return Err(String::from("工作表没有可用数据"));
        };
        self.cursor.row = self.cursor.row.min(rows.saturating_sub(1));
        self.cursor.col = self.cursor.col.min(cols.saturating_sub(1));
        self.set_viewport(self.viewport_rows, self.viewport_cols);
        Ok(())
    }

    /// 打开 sheet 列表浮层。
    pub fn begin_sheet_picker(&mut self) {
        self.mode = Mode::Sheets;
        self.sheet_picker_selected = self
            .sheet_index
            .min(self.workbook.sheets.len().saturating_sub(1));
        self.status = format!(
            "工作表 {} 张（↑/↓ 或 j/k 选择，Enter 切换，Esc 取消）",
            self.workbook.sheets.len()
        );
    }

    /// 在 sheet 列表里移动选中项。
    pub fn move_sheet_picker(&mut self, delta: isize) {
        let count = self.workbook.sheets.len();
        if count == 0 {
            return;
        }
        let current = self.sheet_picker_selected as isize;
        self.sheet_picker_selected = (current + delta).clamp(0, count as isize - 1) as usize;
    }

    /// 确认切换。
    pub fn submit_sheet_picker(&mut self) {
        let target = self.sheet_picker_selected;
        self.mode = Mode::Normal;
        match self.goto_sheet(target) {
            Ok(()) => {
                let name = self
                    .workbook
                    .sheets
                    .get(target)
                    .map(|sheet| sheet.name.clone())
                    .unwrap_or_else(|| target.to_string());
                let rows = self.sheet_rows(target).unwrap_or(0);
                self.status = format!(
                    "已切换到 {}/{} · {name}（{rows} 行）",
                    target + 1,
                    self.workbook.sheets.len()
                );
            }
            Err(err) => self.status = err,
        }
    }

    pub fn cancel_sheet_picker(&mut self) {
        self.mode = Mode::Normal;
        self.status = String::from("已取消切表");
    }

    /// sheet 列表浮层的一行文本（含当前标记与临时表标记）。
    pub fn sheet_list_lines(&self) -> Vec<String> {
        self.workbook
            .sheets
            .iter()
            .enumerate()
            .map(|(index, sheet)| {
                let mut line = format!(
                    "{}. {}  {}×{}",
                    index + 1,
                    sheet.name,
                    sheet.rows,
                    sheet.cols
                );
                if index == self.sheet_index {
                    line.push_str("  ← 当前");
                }
                if self.temp_sheet_index == Some(index) {
                    line.push_str("  [临时视图]");
                }
                line
            })
            .collect()
    }

    /// 按「1 基序号」或表名前缀/包含切换工作表。
    pub fn switch_sheet_by_token(&mut self, token: &str) -> Result<String, String> {
        let trimmed = token.trim();
        if trimmed.is_empty() {
            return Err(String::from(
                ":sheet 需要序号或表名，例如 :sheet 2 或 :sheet Sheet1",
            ));
        }
        if let Ok(number) = trimmed.parse::<usize>() {
            if number == 0 || number > self.workbook.sheets.len() {
                return Err(format!(
                    "序号 {number} 越界（1..{}）",
                    self.workbook.sheets.len()
                ));
            }
            let index = number - 1;
            self.goto_sheet(index)?;
            let name = self.workbook.sheets[index].name.clone();
            return Ok(format!("已切换到第 {number} 张：{name}"));
        }
        let needle = trimmed.to_lowercase();
        let exact = self
            .workbook
            .sheets
            .iter()
            .position(|sheet| sheet.name.to_lowercase() == needle);
        let matches: Vec<usize> = match exact {
            Some(index) => vec![index],
            None => self
                .workbook
                .sheets
                .iter()
                .enumerate()
                .filter(|(_, sheet)| sheet.name.to_lowercase().contains(&needle))
                .map(|(index, _)| index)
                .collect(),
        };
        match matches.as_slice() {
            [] => Err(format!("没有匹配「{trimmed}」的工作表")),
            [index] => {
                let index = *index;
                let name = self.workbook.sheets[index].name.clone();
                self.goto_sheet(index)?;
                Ok(format!("已切换到第 {} 张：{name}", index + 1))
            }
            many => {
                let names = many
                    .iter()
                    .map(|index| self.workbook.sheets[*index].name.clone())
                    .collect::<Vec<_>>()
                    .join(" | ");
                Err(format!("「{trimmed}」匹配多张表，请指定序号: {names}"))
            }
        }
    }

    /// 关闭当前临时表（分组视图）；源文件工作表不能删除。
    pub fn close_current_sheet(&mut self) -> Result<String, String> {
        if self.is_temp_sheet() {
            self.close_temp_sheet();
            Ok(String::from("已关闭临时视图表"))
        } else {
            Err(String::from(
                "源文件的工作表不能删除（只支持关闭分组等临时视图表）",
            ))
        }
    }

    /// 当前是否停在分组结果临时表上（只读）。
    pub fn is_temp_sheet(&self) -> bool {
        self.temp_sheet_index == Some(self.sheet_index)
    }

    /// 取该列的表头名（扫描前几行里第一个非空文本），拿不到时回落到列字母。
    pub fn column_header_label(&self, col: usize) -> String {
        if let Some(sheet) = self.workbook.sheet(self.sheet_index) {
            for row in 0..sheet.loaded_rows().min(4) {
                if let Some(value) = sheet.get(CellAddress { row, col }) {
                    let trimmed = value.trim();
                    if !trimmed.is_empty() && trimmed != "#" {
                        return trimmed.to_string();
                    }
                }
            }
        }
        column_label(col)
    }

    /// 关闭分组结果临时表（若有），并回到打开它之前的工作表。
    pub fn close_temp_sheet(&mut self) -> bool {
        let Some(index) = self.temp_sheet_index else {
            return false;
        };
        let origin = self.temp_sheet_origin.take();
        self.temp_sheet_index = None;
        if index >= self.workbook.sheets.len() {
            return false;
        }
        self.workbook.sheets.remove(index);
        self.sheet_index = match origin {
            Some(sheet) if sheet < self.workbook.sheets.len() => sheet,
            _ => self
                .sheet_index
                .min(self.workbook.sheets.len().saturating_sub(1)),
        };
        self.view = ViewState::default();
        self.set_viewport(self.viewport_rows, self.viewport_cols);
        true
    }

    /// 按当前列分组，结果作为只读临时表打开（不写回文件）。
    pub fn open_group_view(
        &mut self,
        agg: crate::group::AggKind,
        value_col: Option<usize>,
    ) -> Result<usize, String> {
        let Some(sheet) = self.workbook.sheet(self.sheet_index) else {
            return Err(String::from("没有打开的工作表"));
        };
        if self.is_temp_sheet() {
            return Err(String::from("请先切回数据表（:group close 关闭分组视图）"));
        }
        let key_col = self.cursor.col;
        let cols = sheet.cols;
        if key_col >= cols {
            return Err(format!(
                "键列 {} 超出范围（共 {cols} 列）",
                column_label(key_col)
            ));
        }
        if agg.needs_value_column() {
            let Some(col) = value_col else {
                return Err(format!(
                    "{} 需要值列，例如 :group {} {}",
                    agg.label(),
                    agg.label(),
                    column_label(key_col)
                ));
            };
            if col >= cols {
                return Err(format!(
                    "值列 {} 超出范围（共 {cols} 列）",
                    column_label(col)
                ));
            }
        }
        let key_label = self.column_header_label(key_col);
        let result = crate::group::group_by(sheet, key_col, agg, value_col);
        if result.rows.is_empty() {
            return Err(String::from("当前没有可分组的数据行"));
        }
        let groups = result.rows.len();
        let skipped = result.skipped_non_numeric;
        let truncated = result.truncated;
        let origin = self.sheet_index;

        self.close_temp_sheet();
        let temp = crate::group::result_sheet(&result, &key_label);
        let index = self.workbook.sheets.len();
        self.workbook.sheets.push(temp);
        self.temp_sheet_index = Some(index);
        self.temp_sheet_origin = Some(origin);
        self.sheet_index = index;
        self.cursor = CellAddress { row: 0, col: 0 };
        self.view = ViewState::default();
        self.mode = Mode::Normal;
        self.set_viewport(self.viewport_rows, self.viewport_cols);

        let mut status = format!(
            "分组 {key_label} 列 · {} → {groups} 组（临时只读表，Ctrl+E 导出，:group close 关闭）",
            agg.label()
        );
        if skipped > 0 {
            status.push_str(&format!("；跳过 {skipped} 个非数值单元格"));
        }
        if truncated {
            status.push_str(&format!("；已达 {} 组上限截断", crate::group::MAX_GROUPS));
        }
        self.status = status;
        Ok(groups)
    }

    /// 检测当前工作表的表头行数（只扫描已加载的行）。
    pub fn detect_header(&self) -> crate::header::HeaderDetection {
        match self.workbook.sheet(self.sheet_index) {
            Some(sheet) => crate::header::detect_header(sheet),
            None => crate::header::HeaderDetection {
                rows: 0,
                confidence: 0.0,
            },
        }
    }

    /// 指定列手动列宽（无覆盖时为 None）。
    pub fn column_width_override(&self, col: usize) -> Option<u16> {
        self.col_width_overrides
            .get(&(self.sheet_index, col))
            .copied()
    }

    /// 当前生效的列宽：手动覆盖优先，否则用内容自适应宽度。
    pub fn effective_column_width(&self, col: usize) -> u16 {
        if let Some(width) = self.column_width_override(col) {
            return width;
        }
        let Some(sheet) = self.workbook.sheet(self.sheet_index) else {
            return MIN_MANUAL_COL_WIDTH;
        };
        crate::tui::view::column_widths(sheet)
            .get(col)
            .copied()
            .unwrap_or(MIN_MANUAL_COL_WIDTH)
    }

    /// 设置手动列宽（钳制到允许范围），并写入按文件的设置。
    pub fn set_column_width(&mut self, col: usize, width: u16) -> u16 {
        let width = width.clamp(MIN_MANUAL_COL_WIDTH, MAX_MANUAL_COL_WIDTH);
        self.col_width_overrides
            .insert((self.sheet_index, col), width);
        self.save_settings();
        width
    }

    /// 加宽/收窄当前列（`delta` 为显示宽度增量）。
    pub fn adjust_column_width(&mut self, col: usize, delta: isize) -> u16 {
        let current = self.effective_column_width(col) as isize;
        let target = (current + delta)
            .clamp(MIN_MANUAL_COL_WIDTH as isize, MAX_MANUAL_COL_WIDTH as isize)
            as u16;
        self.set_column_width(col, target)
    }

    /// 清除当前列的手动宽度（回到内容自适应）。
    pub fn reset_column_width(&mut self, col: usize) -> bool {
        let removed = self
            .col_width_overrides
            .remove(&(self.sheet_index, col))
            .is_some();
        if removed {
            self.save_settings();
        }
        removed
    }

    /// 当前工作簿的来源路径（保存、导出默认目录都用它）。
    pub fn workbook_path(&self) -> Option<&std::path::Path> {
        self.workbook_path.as_deref()
    }

    /// 当前打开的是 git 历史版本时，记下原文件路径（`:git` 用它重新解析版本）。
    pub fn set_git_origin(&mut self, path: &std::path::Path) {
        self.git_origin = Some(path.to_path_buf());
    }

    /// `:git` 的解析起点：优先原文件，其次当前工作簿。
    pub fn git_origin(&self) -> Option<&std::path::Path> {
        self.git_origin.as_deref()
    }

    pub fn set_workbook_path(&mut self, path: &std::path::Path) {
        self.workbook_path = Some(path.to_path_buf());
        self.apply_settings(self.settings_store.load(path));
    }

    pub fn replace_workbook_at(
        &mut self,
        workbook: WorkbookModel,
        path: &std::path::Path,
    ) -> Result<(), AppError> {
        self.replace_workbook(workbook)?;
        self.set_workbook_path(path);
        Ok(())
    }

    fn apply_settings(&mut self, settings: WorkbookSettings) {
        self.spotlight_enabled = settings.spotlight_enabled;
        self.freeze_enabled = settings.freeze_enabled;
        self.frozen_rows = if settings.freeze_enabled {
            settings.frozen_rows
        } else {
            0
        };
        self.frozen_cols = if settings.freeze_enabled {
            settings.frozen_cols
        } else {
            0
        };
        self.col_width_overrides = settings
            .col_widths
            .iter()
            .filter_map(|(key, width)| {
                crate::settings::parse_column_width_key(key).map(|parsed| (parsed, *width))
            })
            .collect();
        self.ensure_cursor_visible();
    }

    pub fn save_settings(&mut self) {
        let Some(path) = &self.workbook_path else {
            return;
        };
        let settings = WorkbookSettings {
            spotlight_enabled: self.spotlight_enabled,
            frozen_rows: self.frozen_rows,
            frozen_cols: self.frozen_cols,
            freeze_enabled: self.freeze_enabled,
            col_widths: self
                .col_width_overrides
                .iter()
                .map(|((sheet, col), width)| {
                    (crate::settings::column_width_key(*sheet, *col), *width)
                })
                .collect(),
        };
        let _ = self.settings_store.save(path, settings);
    }

    pub fn record_change(&mut self, change: CellChange) {
        if let Some(existing) = self
            .changes
            .iter_mut()
            .find(|item| item.sheet_index == change.sheet_index && item.address == change.address)
        {
            existing.value = change.value;
            return;
        }
        self.changes.push(change);
    }

    pub fn refresh_change(&mut self, address: CellAddress) {
        self.refresh_change_at(self.sheet_index, address);
    }

    pub(crate) fn refresh_change_at(&mut self, sheet_index: usize, address: CellAddress) {
        let current = self
            .workbook
            .sheet(sheet_index)
            .and_then(|sheet| sheet.get(address))
            .map_or_else(String::new, str::to_owned);
        let before = self
            .baseline
            .sheet(sheet_index)
            .and_then(|sheet| sheet.get(address))
            .map_or_else(String::new, str::to_owned);
        self.changes
            .retain(|change| change.sheet_index != sheet_index || change.address != address);
        if current != before {
            self.changes.push(CellChange {
                sheet_index,
                address,
                before,
                value: current,
            });
        }
        self.dirty = !self.changes.is_empty();
    }

    pub fn comparison(&self) -> Option<(&str, &str)> {
        let address = self.cursor;
        let current = self.workbook.sheet(self.sheet_index)?.get(address)?;
        let change = self
            .changes
            .iter()
            .find(|change| change.sheet_index == self.sheet_index && change.address == address)?;
        Some((&change.before, current))
    }

    pub fn edit_comparison(&self) -> Option<(&str, &str)> {
        let before = self.baseline.sheet(self.sheet_index)?.get(self.cursor)?;
        Some((before, self.edit_buffer.as_str()))
    }

    pub fn edit_status_line(&self) -> String {
        self.edit_comparison()
            .map_or_else(String::new, |(before, current)| {
                format!("原值：{before} ｜ 现值：{current}")
            })
    }

    pub fn undo(&mut self) -> Result<(), AppError> {
        let Some(batch) = self.undo_stack.pop() else {
            return Ok(());
        };
        for change in &batch.changes {
            self.workbook
                .sheet_mut(change.sheet_index)
                .ok_or(AppError::InvalidSheet(change.sheet_index))?
                .set(change.address, change.before.clone());
        }
        if batch.appended_rows > 0 {
            if let Some(change) = batch.changes.first() {
                if let Some(sheet) = self.workbook.sheet_mut(change.sheet_index) {
                    sheet.truncate_tail_rows(batch.appended_rows);
                }
            }
        }
        if let Some(change) = batch.changes.first() {
            self.sheet_index = change.sheet_index;
            self.cursor = change.address;
        }
        for change in &batch.changes {
            self.refresh_change_at(change.sheet_index, change.address);
        }
        self.redo_stack.push(batch);
        self.set_viewport(self.viewport_rows, self.viewport_cols);
        Ok(())
    }

    pub fn redo(&mut self) -> Result<(), AppError> {
        let Some(batch) = self.redo_stack.pop() else {
            return Ok(());
        };
        if batch.appended_rows > 0 {
            if let Some(change) = batch.changes.first() {
                if let Some(sheet) = self.workbook.sheet_mut(change.sheet_index) {
                    sheet.append_blank_rows(batch.appended_rows);
                }
            }
        }
        for change in &batch.changes {
            self.workbook
                .sheet_mut(change.sheet_index)
                .ok_or(AppError::InvalidSheet(change.sheet_index))?
                .set(change.address, change.value.clone());
        }
        if let Some(change) = batch.changes.first() {
            self.sheet_index = change.sheet_index;
            self.cursor = change.address;
        }
        for change in &batch.changes {
            self.refresh_change_at(change.sheet_index, change.address);
        }
        self.undo_stack.push(batch);
        self.set_viewport(self.viewport_rows, self.viewport_cols);
        Ok(())
    }
}

/// 数值感知比较：两侧都能解析为数字时按数值比，否则按忽略大小写的文本比；
/// 空值恒排最后（不受升降序影响）。
fn compare_cells(left: &str, right: &str, direction: SortDirection) -> std::cmp::Ordering {
    use std::cmp::Ordering;
    let left = left.trim();
    let right = right.trim();
    if left.is_empty() && right.is_empty() {
        return Ordering::Equal;
    }
    if left.is_empty() {
        return Ordering::Greater;
    }
    if right.is_empty() {
        return Ordering::Less;
    }
    match (left.parse::<f64>(), right.parse::<f64>()) {
        // 数值组内按数值比，并按方向反转
        (Ok(a), Ok(b)) => {
            let ord = a.partial_cmp(&b).unwrap_or(Ordering::Equal);
            match direction {
                SortDirection::Ascending => ord,
                SortDirection::Descending => ord.reverse(),
            }
        }
        // 文本组内按忽略大小写比较，同样按方向反转
        (Err(_), Err(_)) => {
            let ord = left.to_lowercase().cmp(&right.to_lowercase());
            match direction {
                SortDirection::Ascending => ord,
                SortDirection::Descending => ord.reverse(),
            }
        }
        // 类型分组恒定：数值在文本之前（不随升降序翻转），空值已在上方处理
        (Ok(_), Err(_)) => Ordering::Less,
        (Err(_), Ok(_)) => Ordering::Greater,
    }
}

/// 列号 -> 列名（如 0 -> "A"）。
pub fn column_label(col: usize) -> String {
    let a1 = CellAddress { row: 0, col }.to_a1();
    a1.chars().take_while(|c| c.is_ascii_alphabetic()).collect()
}

/// 列名 -> 列号（如 "A" -> 0、"ab" -> 27）；非法输入返回 None。
pub fn column_index_from_label(label: &str) -> Option<usize> {
    let trimmed = label.trim();
    if trimmed.is_empty() || !trimmed.chars().all(|c| c.is_ascii_alphabetic()) {
        return None;
    }
    let mut index = 0usize;
    for ch in trimmed.chars() {
        let value = ch.to_ascii_uppercase() as u8 - b'A' + 1;
        index = index * 26 + value as usize;
    }
    Some(index - 1)
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::model::WorkbookModel;

    fn test_app() -> App {
        let wb = WorkbookModel {
            sheets: vec![crate::model::SheetModel {
                name: "Sheet1".into(),
                rows: 50,
                cols: 10,
                cells: vec![vec![String::new(); 10]; 50],
                active_cell: None,
                top_left_cell: None,
            }],
            active_sheet_index: 0,
        };
        App::new(wb).unwrap()
    }

    fn assert_cursor_in_visible_range(app: &App, label: &str) {
        let effective_frozen = app.frozen_rows.min(app.viewport_rows);
        if app.cursor.row < effective_frozen {
            // Cursor in frozen zone — always visible
            return;
        }
        let data_rows = app.viewport_rows.saturating_sub(effective_frozen).max(1);
        assert!(
            app.cursor.row >= app.row_offset,
            "{label}: cursor row {} < row_offset {}",
            app.cursor.row,
            app.row_offset
        );
        assert!(
            app.cursor.row < app.row_offset + data_rows,
            "{label}: cursor row {} >= row_offset {} + data_rows {}",
            app.cursor.row,
            app.row_offset,
            data_rows
        );
    }

    #[test]
    fn row_offset_after_freeze_toggle_prevents_overlap() {
        // Bug: when freeze is OFF then ON with cursor in the frozen zone,
        // row_offset was not adjusted, causing data rows to overlap frozen rows.
        let mut app = test_app();
        // Move cursor to a data row (row 5)
        app.cursor = CellAddress { row: 5, col: 0 };
        app.set_viewport(20, 8);
        // row_offset should be >= 4
        assert!(app.row_offset >= 4, "initial row_offset >= 4");
        // Toggle freeze OFF: row_offset = cursor.row = 5
        app.frozen_rows = 0;
        app.set_viewport(20, 8);
        assert_eq!(app.row_offset, 5, "freeze off row_offset = cursor.row");
        // Move cursor to frozen zone (row 0)
        app.cursor = CellAddress { row: 0, col: 0 };
        app.set_viewport(20, 8);
        assert_eq!(app.row_offset, 0, "cursor at 0, row_offset = 0");
        // Toggle freeze ON: row_offset should be >= 4
        app.frozen_rows = 4;
        app.set_viewport(20, 8);
        assert!(
            app.row_offset >= 4,
            "after freeze re-enable, row_offset {} >= 4",
            app.row_offset
        );
        assert_cursor_in_visible_range(&app, "freeze re-enable");
    }

    #[test]
    fn cursor_visible_after_page_down_with_frozen_rows() {
        // PageDown should move cursor by (viewport_rows - frozen_rows) data rows,
        // and the cursor must always land in the visible rendered range.
        let mut app = test_app();
        // Default: frozen_rows=4, viewport_rows=20, cursor at (0,0)
        let old_row = app.cursor.row;
        apply_action(&mut app, AppAction::Page { row_delta: 1 }).expect("page down");
        assert_eq!(
            app.cursor.row,
            old_row + app.viewport_rows - app.frozen_rows,
            "page down moved by data rows, not viewport rows"
        );
        assert_cursor_in_visible_range(&app, "page down 1");

        // Second page down
        let old_row = app.cursor.row;
        apply_action(&mut app, AppAction::Page { row_delta: 1 }).expect("page down 2");
        assert_eq!(
            app.cursor.row,
            old_row + app.viewport_rows - app.frozen_rows,
            "page down 2 moved by data rows"
        );
        assert_cursor_in_visible_range(&app, "page down 2");
    }

    #[test]
    fn cursor_visible_after_page_up_with_frozen_rows() {
        let mut app = test_app();
        // Move cursor well past frozen zone
        app.cursor = CellAddress { row: 30, col: 0 };
        app.set_viewport(20, 8);
        assert_cursor_in_visible_range(&app, "after jump to 30");

        // PageUp should move back by data rows and stay visible
        apply_action(&mut app, AppAction::Page { row_delta: -1 }).expect("page up");
        assert_cursor_in_visible_range(&app, "page up 1");

        // PageUp again into frozen zone
        apply_action(&mut app, AppAction::Page { row_delta: -1 }).expect("page up 2");
        assert_cursor_in_visible_range(&app, "page up 2");

        // PageUp again — cursor should stop at 0 and row_offset >= frozen_rows
        apply_action(&mut app, AppAction::Page { row_delta: -1 }).expect("page up 3");
        assert_cursor_in_visible_range(&app, "page up 3");
        assert!(
            app.row_offset >= app.frozen_rows,
            "row_offset {} >= frozen_rows {} after page up to frozen zone",
            app.row_offset,
            app.frozen_rows
        );
    }

    fn test_multi_sheet_app() -> App {
        let wb = WorkbookModel {
            sheets: vec![
                crate::model::SheetModel {
                    name: "Large".into(),
                    rows: 200,
                    cols: 50,
                    cells: vec![vec![String::new(); 50]; 200],
                    active_cell: None,
                    top_left_cell: None,
                },
                crate::model::SheetModel {
                    name: "Small".into(),
                    rows: 5,
                    cols: 3,
                    cells: vec![vec![String::new(); 3]; 5],
                    active_cell: None,
                    top_left_cell: None,
                },
            ],
            active_sheet_index: 0,
        };
        App::new(wb).unwrap()
    }

    fn assert_cursor_within_sheet(app: &App, label: &str) {
        let (rows, cols) = app.current_sheet_rows_cols().expect("sheet exists");
        assert!(
            app.cursor.row < rows,
            "{label}: cursor row {} >= rows {}",
            app.cursor.row,
            rows
        );
        assert!(
            app.cursor.col < cols,
            "{label}: cursor col {} >= cols {}",
            app.cursor.col,
            cols
        );
        assert!(
            app.row_offset < rows,
            "{label}: row_offset {} >= rows {}",
            app.row_offset,
            rows
        );
        assert!(
            app.col_offset < cols,
            "{label}: col_offset {} >= cols {}",
            app.col_offset,
            cols
        );
    }

    fn put(app: &mut App, row: usize, col: usize, text: &str) {
        app.workbook
            .sheet_mut(app.sheet_index)
            .unwrap()
            .set(CellAddress { row, col }, text.to_string());
    }

    // 详情栏：不受列宽限制，长中文要能完整看到；地址、类型、公式标记一并给出
    #[test]
    fn detail_line_shows_full_text_address_and_type() {
        let mut app = test_app();
        put(&mut app, 2, 1, "int");
        let long = "指定场景类型入口显示参数，超过列宽也必须完整可见";
        put(&mut app, 10, 1, long);
        app.cursor = CellAddress { row: 10, col: 1 };

        let line = app.detail_line();
        assert!(line.starts_with("B11"), "应以地址开头: {line}");
        assert!(line.contains("int"), "应含列类型: {line}");
        assert!(line.contains(long), "长内容不能被截断: {line}");
    }

    #[test]
    fn detail_line_marks_empty_cell_and_formula() {
        let mut app = test_app();
        app.cursor = CellAddress { row: 5, col: 0 };
        assert!(
            app.detail_line().contains("（空）"),
            "{}",
            app.detail_line()
        );

        put(&mut app, 6, 0, "42");
        app.formula_sheet = Some(app.sheet_index);
        app.formula_cells.insert((6, 0));
        app.cursor = CellAddress { row: 6, col: 0 };
        assert!(app.detail_line().contains("公式"), "{}", app.detail_line());
    }

    #[test]
    fn detail_line_flattens_newlines_into_one_line() {
        let mut app = test_app();
        put(&mut app, 4, 0, "第一行\n第二行\t尾");
        app.cursor = CellAddress { row: 4, col: 0 };
        let line = app.detail_line();
        assert!(!line.contains('\n') && !line.contains('\t'), "{line:?}");
        assert!(line.contains("第一行") && line.contains("第二行"), "{line}");
    }

    // 宽表横向滚动后进入/取消编辑：视口不应该被改动（GUI 里敲字不会让表格自己滚走）
    #[test]
    fn begin_and_cancel_edit_keep_horizontal_scroll() {
        let mut app = test_multi_sheet_app();
        app.set_viewport(20, 8);
        app.cursor = CellAddress { row: 10, col: 30 };
        app.ensure_cursor_visible();
        let (row_off, col_off) = (app.row_offset, app.col_offset);
        assert!(
            col_off > 0,
            "前提：光标在第 30 列时应已横向滚动，实际 {col_off}"
        );

        apply_action(&mut app, AppAction::BeginEdit).expect("begin edit");
        assert_eq!(app.mode, Mode::Insert);
        assert_eq!(app.col_offset, col_off, "进入编辑不应改横向偏移");
        assert_eq!(app.row_offset, row_off, "进入编辑不应改纵向偏移");

        apply_action(&mut app, AppAction::CancelEdit).expect("cancel edit");
        assert_eq!(app.mode, Mode::Normal);
        assert_eq!(app.col_offset, col_off, "取消编辑不应改横向偏移");
        assert_eq!(app.row_offset, row_off, "取消编辑不应改纵向偏移");
        assert_eq!(app.cursor, CellAddress { row: 10, col: 30 });
    }

    #[test]
    fn sheet_switch_clamps_cursor_from_large_to_small_without_freeze() {
        let mut app = test_multi_sheet_app();
        // Disable freeze so offsets follow cursor directly
        app.frozen_rows = 0;
        app.frozen_cols = 0;
        // Position cursor far into the large sheet
        app.cursor = CellAddress { row: 150, col: 30 };
        app.set_viewport(20, 8);
        // Switch to small sheet (5 rows, 3 cols)
        apply_action(&mut app, AppAction::SheetNext).expect("switch to small sheet");
        assert_eq!(app.sheet_index, 1, "on small sheet");
        assert_cursor_within_sheet(&app, "large->small no freeze");
        assert_cursor_in_visible_range(&app, "large->small no freeze");
        assert!(app.cursor.row <= 4, "cursor.row {} <= 4", app.cursor.row);
        assert!(app.cursor.col <= 2, "cursor.col {} <= 2", app.cursor.col);
        assert!(app.row_offset <= 4, "row_offset {} <= 4", app.row_offset);
        assert!(app.col_offset <= 2, "col_offset {} <= 2", app.col_offset);
    }

    #[test]
    fn sheet_switch_clamps_cursor_from_large_to_small_with_freeze() {
        let mut app = test_multi_sheet_app();
        // Freeze enabled (default frozen_rows=4, frozen_cols=2)
        app.frozen_rows = 4;
        app.frozen_cols = 2;
        // Position cursor far into the large sheet
        app.cursor = CellAddress { row: 150, col: 30 };
        app.set_viewport(20, 8);
        // Switch to small sheet (5 rows, 3 cols)
        apply_action(&mut app, AppAction::SheetNext).expect("switch to small sheet");
        assert_eq!(app.sheet_index, 1, "on small sheet");
        assert_cursor_within_sheet(&app, "large->small with freeze");
        assert_cursor_in_visible_range(&app, "large->small with freeze");
        // cursor should be clamped to small sheet bounds
        assert!(app.cursor.row <= 4, "cursor.row {} <= 4", app.cursor.row);
        assert!(app.cursor.col <= 2, "cursor.col {} <= 2", app.cursor.col);
        // row_offset must be >= frozen_rows and <= 4
        assert!(
            app.row_offset >= app.frozen_rows.min(4),
            "row_offset {} >= {}",
            app.row_offset,
            app.frozen_rows.min(4)
        );
        assert!(app.row_offset <= 4, "row_offset {} <= 4", app.row_offset);
    }

    #[test]
    fn sheet_switch_from_small_to_large_preserves_valid_cursor() {
        let mut app = test_multi_sheet_app();
        // Start on small sheet (index 1)
        app.sheet_index = 1;
        app.cursor = CellAddress { row: 2, col: 1 };
        app.set_viewport(20, 8);
        // Switch to large sheet (index 0)
        apply_action(&mut app, AppAction::SheetPrevious).expect("switch to large sheet");
        assert_eq!(app.sheet_index, 0, "on large sheet");
        // Cursor (2, 1) is valid on large sheet — should be preserved
        assert_eq!(app.cursor.row, 2, "cursor row preserved");
        assert_eq!(app.cursor.col, 1, "cursor col preserved");
        assert_cursor_within_sheet(&app, "small->large");
        assert_cursor_in_visible_range(&app, "small->large");
    }

    #[test]
    fn sheet_switch_round_trip_cursor_always_visible() {
        let mut app = test_multi_sheet_app();
        // Large sheet, cursor deep
        app.cursor = CellAddress { row: 100, col: 20 };
        app.set_viewport(20, 8);
        // Switch to small sheet
        apply_action(&mut app, AppAction::SheetNext).expect("switch to small");
        assert_cursor_within_sheet(&app, "round 1: small");
        assert_cursor_in_visible_range(&app, "round 1: small");
        // Switch back to large sheet
        apply_action(&mut app, AppAction::SheetPrevious).expect("switch to large");
        assert_cursor_within_sheet(&app, "round 1: large");
        assert_cursor_in_visible_range(&app, "round 1: large");
        // Small to large again
        apply_action(&mut app, AppAction::SheetNext).expect("switch to small 2");
        assert_cursor_within_sheet(&app, "round 2: small");
        assert_cursor_in_visible_range(&app, "round 2: small");
    }

    #[test]
    fn sheet_switch_previous_clamps_from_large_to_small() {
        let mut app = test_multi_sheet_app();
        // Start on sheet 1 (small), go to sheet 0 (large), position deep, go back
        // Move to large sheet
        app.sheet_index = 1;
        app.cursor = CellAddress { row: 0, col: 0 };
        app.set_viewport(20, 8);
        // Switch to large (SheetPrevious from index 1 wraps to index 0)
        apply_action(&mut app, AppAction::SheetPrevious).expect("small to large");
        // Now on large, position cursor deep
        app.cursor = CellAddress { row: 180, col: 40 };
        app.set_viewport(20, 8);
        // Switch back to small (SheetPrevious from index 0 wraps to index 1)
        apply_action(&mut app, AppAction::SheetPrevious).expect("large to small");
        assert_eq!(app.sheet_index, 1, "back on small sheet");
        assert_cursor_within_sheet(&app, "prev: large->small");
        assert_cursor_in_visible_range(&app, "prev: large->small");
        assert!(app.cursor.row <= 4, "cursor.row {} <= 4", app.cursor.row);
        assert!(app.cursor.col <= 2, "cursor.col {} <= 2", app.cursor.col);
    }

    #[test]
    fn cursor_visible_after_move_down_and_up_with_frozen_rows() {
        let mut app = test_app();
        // Move down from frozen zone into data rows
        for _ in 0..6 {
            apply_action(
                &mut app,
                AppAction::Move {
                    row_delta: 1,
                    col_delta: 0,
                },
            )
            .expect("move down");
            assert_cursor_in_visible_range(&app, "move down");
        }
        assert_eq!(app.cursor.row, 6, "moved 6 steps down");
        assert!(
            app.row_offset >= app.frozen_rows,
            "row_offset >= frozen_rows after moving into data"
        );

        // Move up back into frozen zone
        for _ in 0..6 {
            apply_action(
                &mut app,
                AppAction::Move {
                    row_delta: -1,
                    col_delta: 0,
                },
            )
            .expect("move up");
            assert_cursor_in_visible_range(&app, "move up");
        }
        assert_eq!(app.cursor.row, 0, "moved back to row 0");
        assert!(
            app.row_offset >= app.frozen_rows,
            "row_offset {} >= frozen_rows {} after moving into frozen zone",
            app.row_offset,
            app.frozen_rows
        );
    }
}
