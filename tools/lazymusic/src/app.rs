//! 界面状态（纯数据，方便测）。

use crate::backend::Song;
use crate::layout::Tier;
use ratatui::widgets::{ListState, TableState};
use std::collections::HashSet;
use std::time::Duration;
use std::time::Instant;

#[derive(PartialEq, Clone, Copy, Debug)]
pub enum Focus {
    Sources,
    Songs,
}

/// 顶层视图（数字键 1/2/3 切换，跟 ncspot 的多面板一致）
#[derive(PartialEq, Clone, Copy, Debug)]
pub enum View {
    /// 主视图：来源 + 歌曲表
    Main,
    /// 待播队列
    Queue,
    /// 全屏歌词
    Lyrics,
    /// 播放模式：转着的黑胶 + 歌词 + 歌曲信息
    Playback,
}

/// 节点类型：folder 还能点进去，songs 直接是歌（对齐 QQ 库的层级）
#[derive(PartialEq, Clone, Copy, Debug)]
pub enum Kind {
    Folder,
    Songs,
}

pub struct MenuItem {
    pub id: String,
    pub name: String,
    pub kind: Kind,
    /// QQ 自己的分区名（推荐 / 我的音乐 / 排行榜 …）；同分区的排在一起
    pub group: Option<String>,
    /// QQ 给的曲目数（没有就不显示）
    pub count: Option<u32>,
}

/// 菜单的一层（二级界面就是 levels 栈：根 → 我的音乐 → 自建歌单 → 歌）
pub struct Level {
    pub title: String,
    pub items: Vec<MenuItem>,
    pub state: ListState,
    /// 显示行 → 菜单项下标（None = 分区标题行，不可选中）
    pub rows: Vec<Option<usize>>,
}

impl Level {
    pub fn new(title: impl Into<String>, items: Vec<MenuItem>) -> Level {
        let mut lv = Level {
            title: title.into(),
            items,
            state: ListState::default(),
            rows: Vec::new(),
        };
        lv.rebuild_rows();
        lv.state.select(Some(0));
        lv.skip_to_selectable(1);
        lv
    }

    pub fn rebuild_rows(&mut self) {
        let mut rows: Vec<Option<usize>> = Vec::new();
        let mut last: Option<String> = None;
        for (i, it) in self.items.iter().enumerate() {
            if it.group != last {
                if it.group.is_some() {
                    rows.push(None);
                }
                last = it.group.clone();
            }
            rows.push(Some(i));
        }
        self.rows = rows;
    }

    /// 在显示行之间移动，跳过分区标题（回绕）
    pub fn move_cursor(&mut self, delta: isize) {
        let n = self.rows.len();
        if n == 0 {
            return;
        }
        let mut i = self.state.selected().unwrap_or(0) as isize;
        for _ in 0..n {
            i = (i + delta).rem_euclid(n as isize);
            if self.rows[i as usize].is_some() {
                break;
            }
        }
        self.state.select(Some(i as usize));
    }

    /// 若当前停在标题行，就往给定方向挪到真实项
    fn skip_to_selectable(&mut self, delta: isize) {
        let row = self.state.selected().unwrap_or(0);
        if self.rows.get(row).map(|r| r.is_none()).unwrap_or(true) {
            self.move_cursor(delta);
        }
    }

    /// 当前选中项在 items 里的下标
    pub fn index(&self) -> usize {
        let row = self.state.selected().unwrap_or(0);
        self.rows
            .get(row)
            .and_then(|r| *r)
            .unwrap_or_else(|| self.rows.iter().find_map(|r| *r).unwrap_or(0))
    }

    pub fn cur(&self) -> Option<&MenuItem> {
        self.items.get(self.index())
    }
}

/// 各面板在屏幕上的位置（每帧由 ui 写入，供鼠标命中判断）
#[derive(Default, Clone, Copy)]
pub struct HitAreas {
    pub sources: ratatui::layout::Rect,
    pub songs: ratatui::layout::Rect,
    pub queue: ratatui::layout::Rect,
    pub player: ratatui::layout::Rect,
}

impl HitAreas {
    /// 点到了某个区域里的第几行（0 = 第一行内容；边框/表头已扣掉）
    pub fn row_in(
        &self,
        area: ratatui::layout::Rect,
        x: u16,
        y: u16,
        skip_top: u16,
    ) -> Option<usize> {
        if x < area.x || x >= area.x + area.width || y < area.y || y >= area.y + area.height {
            return None;
        }
        let top = area.y + skip_top;
        if y < top {
            return None;
        }
        Some((y - top) as usize)
    }
}

/// 封面数据：歌 mid + 渲染好的半块字符行 + 主色 + 降采样图片
pub struct CoverData {
    pub mid: String,
    pub lines: Vec<ratatui::text::Line<'static>>,
    pub accent: Option<(u8, u8, u8)>,
    pub img: Option<image::RgbImage>,
}

pub struct App {
    /// 菜单层级栈（根在最前；二级界面就是往里 push）
    pub levels: Vec<Level>,
    pub songs: Vec<Song>,
    pub song_state: TableState,
    pub focus: Focus,
    pub status: String,
    pub now: Option<Song>,
    /// 实际播放歌曲所属来源；与来源栏当前选中项独立。
    pub playback_source_id: String,
    pub quality: String,
    pub pos: f64,
    pub dur: f64,
    pub paused: bool,
    pub lyric: String,
    pub input: Option<String>,
    pub logged_in: bool,
    pub quit: bool,
    pub help: bool,
    /// 登录二维码内容（Some 时终端内弹窗显示）
    pub qr_data: Option<String>,
    /// 歌词视图的手动滚动偏移（相对"当前行"）
    pub lyric_offset: i32,
    /// 播放模式
    pub mode: PlayMode,
    /// 音量（0~130，跟 mpv 同步）
    pub volume: i64,
    /// 已经加载过歌曲的来源 id（用于"左栏一换、右栏自动刷新"）
    pub loaded_source_id: String,
    /// 右栏里实际装的是哪个节点的歌（文件夹里标题别显示成文件夹名）
    pub loaded_source_name: String,
    /// 待播队列 + 当前播放位置
    pub queue: Vec<Song>,
    pub queue_pos: usize,
    /// 队列视图里的游标
    pub queue_state: TableState,
    /// 当前顶层视图
    pub view: View,
    /// 已登录账号昵称（没有就空）
    pub account: String,
    /// 是不是 SVIP（界面上标出来）
    pub svip: bool,
    /// 二维码登录完成后的短暂提示（登录成功要看得见）
    pub login_done: bool,
    /// 二维码剩余有效秒数（画在弹窗标题上）
    pub qr_remaining: Option<u64>,
    /// 已加红心的歌（mid），用于显示 ♥ 与判断是"加"还是"取消"
    pub liked: HashSet<String>,
    /// 刚发出的红心操作意图 (mid, 期望是否红心)，等核对结果回来看服务端到底认没认
    pub like_intent: Option<(String, bool)>,
    /// 动画时间原点（播放中的点点动画按它算相位，保证每次重绘是连续的）
    pub anim_start: Instant,
    /// 频谱柱值（0.0~1.0，由 WASAPI 环回 + FFT 每帧更新）
    pub viz: Vec<f32>,
    /// 频谱的显示值（每帧向 viz 目标插值，动画才连续）
    pub viz_disp: Vec<f32>,
    /// 当前列表的过滤词（本地过滤，不走网络）
    pub filter: Option<String>,
    /// 过滤后可见行的原始下标（空 = 不过滤，全部可见）
    pub filtered: Vec<usize>,
    /// 输入框当前是"本地过滤"还是"在线搜索"
    pub input_filter: bool,
    /// 猜你喜欢这一批（切换来源后回来要复用，绝不重新取一批、更不能打断播放）
    pub guess_cache: Vec<Song>,
    /// 节拍脉冲（0~1，每帧衰减；低频突然变强时置 1）
    pub beat: f32,
    /// 上一帧的 RMS，用来做节拍检测
    pub last_rms: f32,
    /// 是否用封面主色当主题色（i 切换）
    pub cover_theme: bool,
    /// 当前封面：歌 mid + 渲染好的行 + 主色 + 图片
    pub cover: Option<CoverData>,
    /// 终端字符格的高/宽比（唱片按它算列数才画得圆）
    pub disc_aspect: f32,
    /// 正在载入什么（None = 空闲）；界面用它显示转圈
    pub loading: Option<String>,
    /// 面板位置（鼠标用）
    pub hit: HitAreas,
    /// 唱片当前转角（弧度）；暂停时停止累加
    pub disc_angle: f64,
    /// 歌词滚动的当前位置（浮点，做平滑滚动）
    pub lyric_scroll: f32,
    /// 上一帧的响应式档位（滞回用）
    pub tier: Option<Tier>,
}

impl Default for App {
    fn default() -> Self {
        Self::new()
    }
}

impl App {
    /// 把显示值往最新频谱目标推进一步（起音快、落音慢；时间常数与帧率无关）
    pub fn tick_viz(&mut self, dt: f32) {
        if self.viz.is_empty() {
            return;
        }
        // 暂停/没歌时目标恒为 0：环回在系统静音时不出数据包，采集端会停在最后一帧
        if self.paused || self.now.is_none() {
            self.viz.iter_mut().for_each(|v| *v = 0.0);
        }
        if self.viz_disp.len() != self.viz.len() {
            self.viz_disp = self.viz.clone();
            return;
        }
        let dt = dt.clamp(0.001, 0.25);
        // 上升时间常数 45ms（跟得快），下降 170ms（落得柔）
        let up = 1.0 - (-dt / 0.045).exp();
        let down = 1.0 - (-dt / 0.17).exp();
        for (d, t) in self.viz_disp.iter_mut().zip(self.viz.iter()) {
            let k = if *t > *d { up } else { down };
            *d += (*t - *d) * k;
        }
    }

    /// 每帧更新节拍脉冲：RMS 突然抬高就当作一次鼓点
    pub fn tick_beat(&mut self, rms: f32) {
        let jump = rms - self.last_rms;
        if rms > 0.12 && jump > 0.05 {
            self.beat = 1.0;
        } else {
            self.beat = (self.beat - 0.08).max(0.0);
        }
        self.last_rms = rms;
    }

    /// 当前该用的强调色：开了封面主题且拿到了主色就用它
    pub fn accent_override(&self) -> Option<(u8, u8, u8)> {
        if !self.cover_theme {
            return None;
        }
        self.cover.as_ref().and_then(|c| c.accent)
    }

    pub fn new() -> App {
        let levels = vec![Level::new(
            "来源",
            vec![
                MenuItem {
                    id: "songs:guess".into(),
                    name: "猜你喜欢".into(),
                    kind: Kind::Songs,
                    group: Some("推荐".into()),
                    count: None,
                },
                MenuItem {
                    id: "songs:daily".into(),
                    name: "每日30首".into(),
                    kind: Kind::Songs,
                    group: Some("推荐".into()),
                    count: None,
                },
            ],
        )];
        let mut song_state = TableState::default();
        song_state.select(Some(0));
        App {
            levels,
            songs: Vec::new(),
            song_state,
            focus: Focus::Sources,
            status: "启动中…".into(),
            now: None,
            playback_source_id: String::new(),
            quality: String::new(),
            pos: 0.0,
            dur: 0.0,
            paused: false,
            lyric: String::new(),
            input: None,
            logged_in: false,
            quit: false,
            help: false,
            qr_data: None,
            lyric_offset: 0,
            mode: PlayMode::LoopAll,
            volume: 100,
            loaded_source_id: String::new(),
            loaded_source_name: String::new(),
            queue: Vec::new(),
            queue_pos: 0,
            queue_state: TableState::default(),
            view: View::Main,
            account: String::new(),
            svip: false,
            login_done: false,
            qr_remaining: None,
            liked: HashSet::new(),
            like_intent: None,
            anim_start: Instant::now(),
            viz: Vec::new(),
            viz_disp: Vec::new(),
            filter: None,
            filtered: Vec::new(),
            input_filter: false,
            guess_cache: Vec::new(),
            beat: 0.0,
            last_rms: 0.0,
            cover_theme: false,
            cover: None,
            disc_aspect: 2.2,
            loading: None,
            hit: HitAreas::default(),
            disc_angle: 0.0,
            lyric_scroll: 0.0,
            tier: None,
        }
    }

    /// 当前层（栈顶）
    pub fn level(&self) -> Option<&Level> {
        self.levels.last()
    }

    pub fn level_mut(&mut self) -> Option<&mut Level> {
        self.levels.last_mut()
    }

    /// 替换栈顶这一层（首次加载 / 刷新根）
    pub fn set_level(&mut self, title: impl Into<String>, items: Vec<MenuItem>) {
        if self.levels.is_empty() {
            self.levels.push(Level::new(title, items));
        } else {
            let keep = self.cur_source_id();
            let lv = Level::new(title, items);
            let row = lv
                .rows
                .iter()
                .position(|r| {
                    *r == Some(
                        lv.items
                            .iter()
                            .position(|i| i.id == keep)
                            .unwrap_or(usize::MAX),
                    )
                })
                .or_else(|| lv.rows.iter().position(|r| r.is_some()));
            let mut lv = lv;
            if let Some(row) = row {
                lv.state.select(Some(row));
            }
            *self.levels.last_mut().expect("levels 非空") = lv;
        }
    }

    /// 进下一级
    pub fn push_level(&mut self, title: impl Into<String>, items: Vec<MenuItem>) {
        self.levels.push(Level::new(title, items));
    }

    /// 返回上一级（已在根则返回 false）
    pub fn pop_level(&mut self) -> bool {
        if self.levels.len() > 1 {
            self.levels.pop();
            true
        } else {
            false
        }
    }

    /// 面包屑（来源 › 我的音乐 › 自建歌单）
    pub fn breadcrumb(&self) -> String {
        self.levels
            .iter()
            .map(|l| l.title.clone())
            .collect::<Vec<_>>()
            .join(" › ")
    }

    /// 当前选中项
    pub fn cur_item(&self) -> Option<&MenuItem> {
        self.level().and_then(|l| l.cur())
    }

    /// 当前选中项的类型
    pub fn cur_kind(&self) -> Option<Kind> {
        self.cur_item().map(|i| i.kind)
    }

    /// 在栈顶这一层移动
    pub fn move_cursor(&mut self, delta: isize) {
        if let Some(l) = self.level_mut() {
            l.move_cursor(delta);
        }
    }

    /// 载入动画的一帧（braille 转圈）
    pub fn spinner(&self) -> char {
        const FRAMES: [char; 10] = ['⠋', '⠙', '⠹', '⠸', '⠼', '⠴', '⠦', '⠧', '⠇', '⠏'];
        let i = (self.anim_start.elapsed().as_millis() / 80) as usize % FRAMES.len();
        FRAMES[i]
    }

    /// 红心操作的目标歌：播放/歌词视图作用于正在播的那首，队列视图作用于选中的队列项
    pub fn like_target(&self) -> Option<Song> {
        match self.view {
            View::Queue => self
                .queue
                .get(self.queue_state.selected().unwrap_or(0))
                .cloned(),
            View::Playback | View::Lyrics => self.now.clone(),
            View::Main => self.songs.get(self.song_index()).cloned(),
        }
    }

    /// 用缓存恢复猜你喜欢列表：不动播放队列、不动正在播的歌
    pub fn restore_guess(&mut self) {
        if self.guess_cache.is_empty() {
            return;
        }
        self.songs = self.guess_cache.clone();
        self.loaded_source_id = "songs:guess".to_string();
        self.loaded_source_name = "猜你喜欢".to_string();
        self.filter = None;
        self.filtered.clear();
        // 选中正在播的那首（还在这一批里的话）
        let sel = self
            .now
            .as_ref()
            .and_then(|n| self.songs.iter().position(|s| s.mid == n.mid))
            .unwrap_or(0);
        self.song_state.select(Some(sel));
    }

    /// 可见行数（过滤时是过滤后的行数）
    pub fn vis_len(&self) -> usize {
        if self.filtered.is_empty() {
            self.songs.len()
        } else {
            self.filtered.len()
        }
    }

    /// 可见第 pos 行对应的原始下标
    pub fn vis_to_real(&self, pos: usize) -> usize {
        if self.filtered.is_empty() {
            pos
        } else {
            self.filtered.get(pos).copied().unwrap_or(0)
        }
    }

    /// 当前选中歌在 songs 里的真实下标
    pub fn song_index(&self) -> usize {
        self.vis_to_real(self.song_state.selected().unwrap_or(0))
    }

    /// 重新计算过滤结果（大小写不敏感，匹配歌名/歌手/专辑）
    pub fn reapply_filter(&mut self) {
        let Some(q) = self.filter.clone() else {
            self.filtered.clear();
            return;
        };
        let q = q.trim().to_lowercase();
        if q.is_empty() {
            self.filtered.clear();
            return;
        }
        self.filtered = self
            .songs
            .iter()
            .enumerate()
            .filter(|(_, s)| {
                s.name.to_lowercase().contains(&q)
                    || s.singer.to_lowercase().contains(&q)
                    || s.album.to_lowercase().contains(&q)
            })
            .map(|(i, _)| i)
            .collect();
        let n = self.filtered.len();
        self.song_state.select(Some(if n == 0 { 0 } else { n / 2 }));
    }

    pub fn cur_source_name(&self) -> String {
        self.cur_item().map(|s| s.name.clone()).unwrap_or_default()
    }

    pub fn cur_source_id(&self) -> String {
        self.cur_item().map(|s| s.id.clone()).unwrap_or_default()
    }

    /// 用一首歌建立队列（从它在列表里的位置开始播）
    pub fn queue_from(&mut self, songs: &[Song], at: usize) {
        self.queue = songs.to_vec();
        self.queue_pos = at.min(self.queue.len().saturating_sub(1));
        self.sync_queue_cursor();
    }

    /// 追加到队列末尾
    pub fn queue_push(&mut self, song: Song) {
        self.queue.push(song);
        self.sync_queue_cursor();
    }

    /// 从队列里移除游标处的一首（注意维护正在播放的位置）
    pub fn queue_remove(&mut self) -> Option<Song> {
        let i = self.queue_state.selected().unwrap_or(0);
        if i >= self.queue.len() {
            return None;
        }
        let removed = self.queue.remove(i);
        if i < self.queue_pos {
            self.queue_pos = self.queue_pos.saturating_sub(1);
        }
        self.queue_pos = self.queue_pos.min(self.queue.len().saturating_sub(1));
        self.queue_state
            .select(Some(i.min(self.queue.len().saturating_sub(1))));
        Some(removed)
    }

    /// 队列游标跟随正在播放的位置
    /// 队列里移动选中项（J/K），当前播放位置跟着走，不会错位
    pub fn queue_move(&mut self, delta: isize) -> bool {
        let i = self.queue_state.selected().unwrap_or(0);
        let n = self.queue.len();
        if n < 2 {
            return false;
        }
        let j = i as isize + delta;
        if j < 0 || j as usize >= n {
            return false;
        }
        let j = j as usize;
        self.queue.swap(i, j);
        if self.queue_pos == i {
            self.queue_pos = j;
        } else if self.queue_pos == j {
            self.queue_pos = i;
        }
        self.queue_state.select(Some(j));
        true
    }

    /// 把一首歌插到"下一首"（当前播放位置之后）
    pub fn queue_play_next(&mut self, song: Song) -> usize {
        let at = if self.queue.is_empty() {
            0
        } else {
            (self.queue_pos + 1).min(self.queue.len())
        };
        self.queue.insert(at, song);
        at
    }

    pub fn sync_queue_cursor(&mut self) {
        if !self.queue.is_empty() {
            self.queue_state
                .select(Some(self.queue_pos.min(self.queue.len() - 1)));
        }
    }

    /// 队列可用且非空时以队列为准（播放模式的推进都作用在队列上）
    pub fn playing_list(&self) -> (&[Song], usize) {
        if self.queue.is_empty() {
            (&self.songs, self.song_index())
        } else {
            (&self.queue, self.queue_pos)
        }
    }

    /// 当前实际播放的歌是否属于猜你喜欢流。
    /// 来源栏可以切到别处，但后台播放中的猜你喜欢批次仍要按流续批。
    fn playing_guess_stream(&self) -> bool {
        if !self.playback_source_id.is_empty() {
            return self.playback_source_id == "songs:guess";
        }
        self.now.as_ref().is_some_and(|now| {
            !now.mid.is_empty() && self.guess_cache.iter().any(|song| song.mid == now.mid)
        })
    }

    /// 猜你喜欢当前播放批次是否耗尽（按实际播放歌曲和队列游标，而非来源栏选中项）。
    pub fn guess_batch_exhausted(&self) -> bool {
        if !self.playing_guess_stream() {
            return false;
        }
        let (list, cur) = self.playing_list();
        !list.is_empty() && cur.saturating_add(1) >= list.len()
    }

    /// 预排下一首该排哪一首；None = 不该预排（猜你喜欢这批的最后一首要等新一批）
    pub fn upcoming(&self, rng: usize) -> Option<usize> {
        let (list, cur) = self.playing_list();
        if list.is_empty() {
            return None;
        }
        if self.playing_guess_stream() && cur + 1 >= list.len() {
            return None;
        }
        Some(next_index(self.mode, cur, list.len(), rng))
    }

    /// 队列是否已经有内容
    pub fn has_queue(&self) -> bool {
        !self.queue.is_empty()
    }

    /// 当前来源是否还没加载（左栏移动后要自动拉右侧列表）
    pub fn needs_reload(&self) -> bool {
        // 文件夹节点不拉歌（它的内容在下一层）
        self.cur_kind() == Some(Kind::Songs) && self.cur_source_id() != self.loaded_source_id
    }

    pub fn set_songs(&mut self, songs: Vec<Song>) {
        self.filter = None;
        self.filtered.clear();
        let keep = self.song_index();
        self.songs = songs;
        let n = self.songs.len();
        self.song_state
            .select(Some(if n == 0 { 0 } else { keep.min(n - 1) }));
    }

    /// ↑/k：在当前面板上移
    pub fn move_up(&mut self) {
        match self.focus {
            Focus::Sources => self.move_cursor(-1),
            Focus::Songs => {
                let i = self.song_index();
                if self.songs.is_empty() {
                    return;
                }
                let n = self.songs.len();
                self.song_state.select(Some((i + n - 1) % n));
            }
        }
    }

    /// ↓/j：在当前面板下移
    pub fn move_down(&mut self) {
        match self.focus {
            Focus::Sources => self.move_cursor(1),
            Focus::Songs => {
                let i = self.song_index();
                if self.songs.is_empty() {
                    return;
                }
                let n = self.songs.len();
                self.song_state.select(Some((i + 1) % n));
            }
        }
    }

    pub fn toggle_focus(&mut self) {
        self.focus = match self.focus {
            Focus::Sources => Focus::Songs,
            Focus::Songs => Focus::Sources,
        };
    }

    /// 播放中的"还在动"提示：点从小到大 → · → • → ● （每 300ms 一档，循环）
    pub fn dots(elapsed_ms: u64) -> &'static str {
        match (elapsed_ms / 300) % 3 {
            0 => "·",
            1 => "•",
            _ => "●",
        }
    }

    /// 用时钟直接取当前帧（给界面调用）
    pub fn dots_now(&self) -> &'static str {
        App::dots(self.anim_start.elapsed().as_millis() as u64)
    }

    /// 这首歌现在是不是已加红心
    pub fn is_liked(&self, mid: &str) -> bool {
        self.liked.contains(mid)
    }

    /// f 键该发什么请求：已红心 → 取消(on=0)；未红心 → 加(on=1)。返回 (on 参数, 操作后是否红心)
    pub fn like_request(liked_now: bool) -> (&'static str, bool) {
        if liked_now {
            ("0", false)
        } else {
            ("1", true)
        }
    }

    /// 刚换过歌的 2 秒内不要重复判定播完（mpv 换文件后 eof-reached 可能还是 true，
    /// 不设这个宽限会出现"连跳好几首"）。
    pub fn advance_allowed(since_last_load: Duration) -> bool {
        since_last_load >= Duration::from_secs(2)
    }

    /// 兜底的"播完了"判断：位置不再前进、且已经贴到结尾。
    /// 有些编码/网络流下 eof-reached 不可靠，靠这个也能续播。
    pub fn track_ended(&self, prev_pos: f64) -> bool {
        if self.paused || self.dur <= 0.0 || self.pos <= 0.0 {
            return false;
        }
        let stuck = (self.pos - prev_pos).abs() < 0.01;
        stuck && self.pos >= self.dur - 1.5
    }

    /// 进度比例 0.0~1.0
    pub fn progress(&self) -> f64 {
        if self.dur > 0.0 && self.pos > 0.0 {
            (self.pos / self.dur).clamp(0.0, 1.0)
        } else {
            0.0
        }
    }

    /// 解析歌词为 (秒, 文本) 列表
    pub fn lyric_lines(&self) -> Vec<(f64, String)> {
        let mut out = Vec::new();
        for line in self.lyric.lines() {
            let Some((ts, text)) = line.split_once(']') else {
                continue;
            };
            let ts = ts.trim_start_matches('[');
            let mut parts = ts.split(':');
            let (m, s) = (parts.next(), parts.next());
            let (Some(m), Some(s)) = (m, s) else { continue };
            let secs = m.parse::<f64>().unwrap_or(0.0) * 60.0 + s.parse::<f64>().unwrap_or(0.0);
            let t = text.trim();
            if !t.is_empty() {
                out.push((secs, t.to_string()));
            }
        }
        out
    }

    /// 当前歌词行（简单按时间轴挑最后一条已过的）
    pub fn current_lyric(&self) -> Option<String> {
        if self.lyric.is_empty() {
            return None;
        }
        let mut current = None;
        for line in self.lyric.lines() {
            let Some((ts, text)) = line.split_once(']') else {
                continue;
            };
            let ts = ts.trim_start_matches('[');
            let mut parts = ts.split(':');
            let (m, s) = (parts.next(), parts.next());
            let (Some(m), Some(s)) = (m, s) else { continue };
            let secs = m.parse::<f64>().unwrap_or(0.0) * 60.0 + s.parse::<f64>().unwrap_or(0.0);
            if secs <= self.pos && !text.trim().is_empty() {
                current = Some(text.trim().to_string());
            }
        }
        current
    }
}

/// 播放模式（沿用 QQ 音乐的口径）
#[derive(PartialEq, Clone, Copy, Debug)]
pub enum PlayMode {
    /// 连播：正向列表循环
    LoopAll,
    /// 反序连播：反向列表循环
    LoopAllReverse,
    /// 随机播放
    Shuffle,
    /// 单曲循环
    RepeatOne,
}

impl PlayMode {
    pub fn next(self) -> PlayMode {
        match self {
            PlayMode::LoopAll => PlayMode::LoopAllReverse,
            PlayMode::LoopAllReverse => PlayMode::Shuffle,
            PlayMode::Shuffle => PlayMode::RepeatOne,
            PlayMode::RepeatOne => PlayMode::LoopAll,
        }
    }

    /// 存盘用的稳定标识（别用中文标签）
    pub fn key(self) -> &'static str {
        match self {
            PlayMode::LoopAll => "loop_all",
            PlayMode::LoopAllReverse => "loop_all_reverse",
            PlayMode::Shuffle => "shuffle",
            PlayMode::RepeatOne => "repeat_one",
        }
    }

    pub fn from_key(s: &str) -> PlayMode {
        match s {
            "loop_all_reverse" => PlayMode::LoopAllReverse,
            "shuffle" => PlayMode::Shuffle,
            "repeat_one" => PlayMode::RepeatOne,
            _ => PlayMode::LoopAll,
        }
    }

    pub fn label(self) -> &'static str {
        match self {
            PlayMode::LoopAll => "连播",
            PlayMode::LoopAllReverse => "反序连播",
            PlayMode::Shuffle => "随机",
            PlayMode::RepeatOne => "单曲循环",
        }
    }
}

/// 下一首的下标（纯函数；随机源由调用方注入，方便测试）
pub fn next_index(mode: PlayMode, cur: usize, len: usize, rng: usize) -> usize {
    if len == 0 {
        return 0;
    }
    match mode {
        PlayMode::LoopAll => (cur + 1) % len,
        PlayMode::LoopAllReverse => (cur + len - 1) % len,
        PlayMode::Shuffle => {
            if len <= 1 {
                0
            } else {
                let mut n = rng % len;
                if n == cur {
                    n = (n + 1) % len;
                }
                n
            }
        }
        PlayMode::RepeatOne => cur.min(len - 1),
    }
}

/// 上一首的下标
pub fn prev_index(mode: PlayMode, cur: usize, len: usize, rng: usize) -> usize {
    if len == 0 {
        return 0;
    }
    match mode {
        PlayMode::LoopAll => (cur + len - 1) % len,
        PlayMode::LoopAllReverse => (cur + 1) % len,
        PlayMode::Shuffle => {
            if len <= 1 {
                0
            } else {
                let mut n = rng % len;
                if n == cur {
                    n = (n + len - 1) % len;
                }
                n
            }
        }
        PlayMode::RepeatOne => cur.min(len - 1),
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn spectrum_decays_to_zero_while_paused_even_if_capture_is_stuck() {
        let mut app = App::new();
        app.viz = vec![0.9; 8];
        app.viz_disp = vec![0.9; 8];
        app.now = Some(Song::default());
        app.paused = true;
        for _ in 0..60 {
            app.tick_viz(0.05);
        }
        assert!(app.viz_disp.iter().all(|v| *v < 0.01), "{:?}", app.viz_disp);
    }

    #[test]
    fn spectrum_keeps_following_target_while_playing() {
        let mut app = App::new();
        app.viz = vec![0.9; 8];
        app.viz_disp = vec![0.0; 8];
        app.now = Some(Song::default());
        app.paused = false;
        for _ in 0..20 {
            app.tick_viz(0.05);
        }
        assert!(app.viz_disp.iter().all(|v| *v > 0.8), "{:?}", app.viz_disp);
    }

    #[test]
    fn play_modes_advance_correctly() {
        let len = 4;
        assert_eq!(next_index(PlayMode::LoopAll, 0, len, 0), 1);
        assert_eq!(
            next_index(PlayMode::LoopAll, 3, len, 0),
            0,
            "连播应回到开头"
        );
        assert_eq!(
            next_index(PlayMode::LoopAllReverse, 0, len, 0),
            3,
            "反序应往前"
        );
        assert_eq!(prev_index(PlayMode::LoopAll, 0, len, 0), 3);
        assert_eq!(
            next_index(PlayMode::RepeatOne, 2, len, 0),
            2,
            "单曲循环原地"
        );
        for rng in 0..32 {
            let n = next_index(PlayMode::Shuffle, 1, len, rng);
            assert_ne!(n, 1, "随机不应原地重复");
            assert!(n < len);
        }
    }

    #[test]
    fn mode_cycles_through_all() {
        let mut m = PlayMode::LoopAll;
        let mut seen = vec![m];
        for _ in 0..3 {
            m = m.next();
            seen.push(m);
        }
        assert_eq!(seen.len(), 4);
        assert_eq!(m.next(), PlayMode::LoopAll, "应回到起点");
    }

    #[test]
    fn dots_grow_small_to_large() {
        assert_eq!(App::dots(0), "·");
        assert_eq!(App::dots(299), "·");
        assert_eq!(App::dots(300), "•");
        assert_eq!(App::dots(599), "•");
        assert_eq!(App::dots(600), "●");
        assert_eq!(App::dots(899), "●");
        assert_eq!(App::dots(900), "·", "最大的点之后回到最小的点");
    }

    #[test]
    fn like_request_toggles_both_ways() {
        // 未红心 → 发 on=1 并变红心
        assert_eq!(App::like_request(false), ("1", true));
        // 已红心 → 发 on=0 并取消
        assert_eq!(App::like_request(true), ("0", false));
        let mut app = App::new();
        assert!(!app.is_liked("m1"));
        app.liked.insert("m1".into());
        assert!(app.is_liked("m1"));
    }

    #[test]
    fn advance_has_grace_period_after_switch() {
        assert!(
            !App::advance_allowed(Duration::from_millis(300)),
            "刚换歌不能马上再判播完"
        );
        assert!(!App::advance_allowed(Duration::from_millis(1900)));
        assert!(
            App::advance_allowed(Duration::from_secs(2)),
            "过了宽限期才允许续播"
        );
    }

    #[test]
    fn track_ended_only_when_stuck_at_tail() {
        let mut app = App::new();
        app.paused = false;
        app.dur = 60.0;
        app.pos = 59.0;
        assert!(app.track_ended(59.0), "停在结尾不动 = 播完");
        assert!(!app.track_ended(58.0), "还在走就不算");
        app.pos = 10.0;
        assert!(!app.track_ended(10.0), "位置在中间不动是缓冲，不是播完");
        app.pos = 59.0;
        app.paused = true;
        assert!(!app.track_ended(59.0), "暂停时不算播完");
    }

    #[test]
    fn play_mode_key_round_trip() {
        for m in [
            PlayMode::LoopAll,
            PlayMode::LoopAllReverse,
            PlayMode::Shuffle,
            PlayMode::RepeatOne,
        ] {
            assert_eq!(PlayMode::from_key(m.key()), m, "存盘键名必须能还原");
        }
        assert_eq!(PlayMode::from_key("垃圾值"), PlayMode::LoopAll);
    }

    #[test]
    fn needs_reload_tracks_selected_source() {
        let mut app = App::new();
        assert!(app.needs_reload(), "一开始就该加载");
        app.loaded_source_id = app.cur_source_id();
        assert!(!app.needs_reload());
        app.set_level(
            "来源",
            vec![
                mk("songs:guess", "猜你喜欢", Kind::Songs, Some("推荐")),
                mk("songs:daily", "每日30首", Kind::Songs, Some("推荐")),
            ],
        );
        app.loaded_source_id = app.cur_source_id();
        assert!(!app.needs_reload());
        app.focus = Focus::Sources; // 默认焦点在歌曲栏，切来源得先把焦点放左栏
        app.move_down();
        assert!(app.needs_reload(), "换来源后必须重新加载");
    }

    fn mk(id: &str, name: &str, kind: Kind, group: Option<&str>) -> MenuItem {
        MenuItem {
            id: id.into(),
            name: name.into(),
            kind,
            group: group.map(|g| g.into()),
            count: None,
        }
    }

    #[test]
    fn level_groups_and_skips_headers() {
        let mut app = App::new();
        app.set_level(
            "来源",
            vec![
                mk("songs:guess", "猜你喜欢", Kind::Songs, Some("推荐")),
                mk("songs:daily", "每日30首", Kind::Songs, Some("推荐")),
                mk("folder:mylists", "自建歌单", Kind::Folder, Some("我的音乐")),
            ],
        );
        // 2 个分区标题 + 3 个菜单项
        let lv = app.level().unwrap();
        assert_eq!(lv.rows.len(), 5);
        assert_eq!(lv.rows.iter().filter(|r| r.is_none()).count(), 2);
        for _ in 0..6 {
            app.move_cursor(1);
            let lv = app.level().unwrap();
            assert!(
                lv.rows[lv.state.selected().unwrap()].is_some(),
                "不能停在分区标题"
            );
        }
        assert!(!app.cur_source_name().is_empty());
    }

    #[test]
    fn two_level_navigation_and_reload_rule() {
        let mut app = App::new();
        app.set_level(
            "来源",
            vec![
                mk("songs:guess", "猜你喜欢", Kind::Songs, Some("推荐")),
                mk("folder:mylists", "自建歌单", Kind::Folder, Some("我的音乐")),
            ],
        );
        // 把光标放到 folder 节点上
        {
            let lv = app.level_mut().unwrap();
            let row = lv.rows.iter().position(|r| *r == Some(1)).unwrap();
            lv.state.select(Some(row));
        }
        assert_eq!(app.cur_kind(), Some(Kind::Folder));
        assert!(!app.needs_reload(), "文件夹节点不去拉歌");
        // 进下一级 → 返回
        app.push_level(
            "自建歌单",
            vec![mk("pl:1", "RE-cent-Sound", Kind::Songs, None)],
        );
        assert_eq!(app.breadcrumb(), "来源 › 自建歌单");
        assert_eq!(app.cur_source_id(), "pl:1");
        assert!(app.needs_reload(), "歌曲节点才需要拉歌");
        assert!(app.pop_level());
        assert_eq!(app.breadcrumb(), "来源");
        assert!(!app.pop_level(), "根层不能再返回");
    }

    #[test]
    fn queue_ops_keep_pos_consistent() {
        let mut app = App::new();
        let songs: Vec<Song> = (0..3)
            .map(|i| Song {
                mid: format!("m{i}"),
                ..Song::default()
            })
            .collect();
        app.queue_from(&songs, 1);
        assert_eq!(app.queue.len(), 3);
        assert_eq!(app.queue_pos, 1);
        app.queue_push(Song {
            mid: "extra".into(),
            ..Song::default()
        });
        assert_eq!(app.queue.len(), 4);
        // 删掉游标处（第 1 首）→ 正在播放位置要跟着前移
        app.queue_state.select(Some(0));
        app.queue_remove();
        assert_eq!(app.queue.len(), 3);
        assert_eq!(app.queue_pos, 0, "删掉前面的歌后播放位置要前移");
        // 删到空也不能越界
        app.queue_state.select(Some(0));
        app.queue_remove();
        app.queue_state.select(Some(0));
        app.queue_remove();
        app.queue_state.select(Some(0));
        app.queue_remove();
        assert!(app.queue.is_empty());
        assert_eq!(app.queue_pos, 0);
    }

    #[test]
    fn queue_move_keeps_playing_position() {
        let mut app = App::new();
        app.queue = (0..3)
            .map(|i| Song {
                mid: format!("m{i}"),
                ..Song::default()
            })
            .collect();
        app.queue_pos = 1;
        app.queue_state.select(Some(1));
        assert!(app.queue_move(1));
        assert_eq!(app.queue_pos, 2, "正在播的那首要跟着挪");
        assert_eq!(app.queue[2].mid, "m1");
        // 再把正在播的那首往上挪：位置回到 1
        app.queue_state.select(Some(2));
        assert!(app.queue_move(-1));
        assert_eq!(app.queue_pos, 1);
        assert_eq!(app.queue[1].mid, "m1");
        // 边界：第一个再往上不动
        app.queue_state.select(Some(0));
        assert!(!app.queue_move(-1));
    }

    #[test]
    fn queue_play_next_inserts_right_after_current() {
        let mut app = App::new();
        app.queue = vec![
            Song {
                mid: "a".into(),
                ..Song::default()
            },
            Song {
                mid: "b".into(),
                ..Song::default()
            },
        ];
        app.queue_pos = 0;
        let at = app.queue_play_next(Song {
            mid: "x".into(),
            ..Song::default()
        });
        assert_eq!(at, 1);
        assert_eq!(app.queue[1].mid, "x", "应插在当前播放之后");
    }

    #[test]
    fn row_in_subtracts_borders_and_header() {
        let h = HitAreas::default();
        let area = ratatui::layout::Rect {
            x: 10,
            y: 5,
            width: 20,
            height: 10,
        };
        assert_eq!(h.row_in(area, 10, 5, 1), None, "边框行不算内容");
        assert_eq!(h.row_in(area, 10, 6, 1), Some(0), "列表首行");
        assert_eq!(h.row_in(area, 10, 7, 2), Some(0), "表头下面第一行");
        assert_eq!(h.row_in(area, 10, 9, 2), Some(2));
        assert_eq!(h.row_in(area, 9, 6, 1), None, "区域左侧外");
        assert_eq!(h.row_in(area, 35, 6, 1), None, "区域右侧外");
        assert_eq!(h.row_in(area, 10, 15, 1), None, "区域下边界外");
    }

    #[test]
    fn like_target_targets_now_in_playback() {
        let mut app = App::new();
        let playing = Song {
            mid: "now".into(),
            name: "正在播".into(),
            ..Song::default()
        };
        app.now = Some(playing.clone());
        app.set_songs(vec![Song {
            mid: "list".into(),
            name: "列表里的".into(),
            ..Song::default()
        }]);
        // 主视图：作用于列表选中项
        assert_eq!(app.like_target().map(|s| s.mid), Some("list".into()));
        // 播放模式 / 歌词：作用于正在播的那首
        app.view = View::Playback;
        assert_eq!(app.like_target().map(|s| s.mid), Some("now".into()));
        app.view = View::Lyrics;
        assert_eq!(app.like_target().map(|s| s.mid), Some("now".into()));
    }

    #[test]
    fn default_focus_is_sources() {
        assert_eq!(App::new().focus, Focus::Sources, "启动时焦点应在来源面板");
    }

    #[test]
    fn restore_guess_keeps_playback_and_queue() {
        let mut app = App::new();
        let batch: Vec<Song> = (0..5)
            .map(|i| Song {
                mid: format!("g{i}"),
                name: format!("歌{i}"),
                ..Song::default()
            })
            .collect();
        app.guess_cache = batch.clone();
        app.queue = batch.clone();
        app.queue_pos = 2;
        app.now = Some(batch[2].clone());
        // 中途切到别的来源，列表被别的歌单顶掉了
        app.set_songs(vec![Song {
            mid: "other".into(),
            ..Song::default()
        }]);
        app.restore_guess();
        assert_eq!(app.songs.len(), 5, "回来后应恢复这批 5 首");
        assert_eq!(app.queue.len(), 5, "播放队列不能被清掉");
        assert_eq!(app.queue_pos, 2, "队列位置不能动");
        assert_eq!(app.now.as_ref().unwrap().mid, "g2", "正在播的歌不能变");
        assert_eq!(app.song_index(), 2, "选中行应对准正在播的那首");
        assert_eq!(app.cur_source_id(), "songs:guess");
    }

    #[test]
    fn filter_maps_visible_rows_back_to_real_songs() {
        let mut app = App::new();
        app.set_songs(vec![
            Song {
                name: "晴天".into(),
                singer: "周杰伦".into(),
                ..Song::default()
            },
            Song {
                name: "稻香".into(),
                singer: "周杰伦".into(),
                ..Song::default()
            },
            Song {
                name: "Hotel California".into(),
                singer: "Eagles".into(),
                ..Song::default()
            },
        ]);
        assert_eq!(app.vis_len(), 3);
        app.filter = Some("周杰伦".into());
        app.reapply_filter();
        assert_eq!(app.vis_len(), 2, "按歌手过滤应有 2 首");
        // 可见第 1 行 → 原始下标 1
        assert_eq!(app.vis_to_real(1), 1);
        app.song_state.select(Some(1));
        assert_eq!(app.song_index(), 1);
        // 大小写不敏感
        app.filter = Some("HOTEL".into());
        app.reapply_filter();
        assert_eq!(app.vis_len(), 1);
        assert_eq!(app.vis_to_real(0), 2);
        // 清空过滤恢复全部
        app.filter = None;
        app.reapply_filter();
        assert_eq!(app.vis_len(), 3);
    }

    #[test]
    fn guess_batch_end_uses_playback_queue_not_stale_list_selection() {
        let mut app = App::new();
        let guess = app.levels[0]
            .items
            .iter()
            .position(|item| item.id == "songs:guess")
            .expect("猜你喜欢来源应存在");
        app.levels[0].state.select(Some(guess));
        app.loaded_source_id = "songs:guess".into();
        app.set_songs(
            (0..3)
                .map(|i| Song {
                    mid: format!("g{i}"),
                    ..Song::default()
                })
                .collect(),
        );
        app.guess_cache = app.songs.clone();
        app.playback_source_id = "songs:guess".into();
        app.queue_from(&app.songs.clone(), 2);
        app.now = Some(app.songs[2].clone());

        // 无缝自动切歌只推进播放队列，歌曲列表光标可能仍停在第一首；
        // 同时来源栏切到别处后，正在后台播放的猜你喜欢仍然要续批。
        app.song_state.select(Some(0));
        let daily = app.levels[0]
            .items
            .iter()
            .position(|item| item.id == "songs:daily")
            .expect("每日30首来源应存在");
        let daily_row = app.levels[0]
            .rows
            .iter()
            .position(|row| *row == Some(daily))
            .expect("每日30首应有可选行");
        app.levels[0].state.select(Some(daily_row));
        app.loaded_source_id = "songs:daily".into();
        assert_eq!(app.song_index(), 0);
        assert_eq!(app.cur_source_id(), "songs:daily");
        app.queue_pos = 1;
        app.now = Some(app.queue[1].clone());
        assert!(!app.guess_batch_exhausted(), "播放队列未到末尾时不应续批");
        assert_eq!(app.upcoming(0), Some(2), "后台播放中的非末首仍可预排");
        app.queue_pos = 2;
        app.now = Some(app.queue[2].clone());
        assert!(app.guess_batch_exhausted());
        assert_eq!(app.upcoming(0), None, "后台猜你喜欢末首应等待续批");
    }

    #[test]
    fn upcoming_follows_mode_and_stops_at_guess_batch_end() {
        let mut app = App::new();
        app.set_songs(
            (0..3)
                .map(|i| Song {
                    mid: format!("m{i}"),
                    ..Song::default()
                })
                .collect(),
        );
        app.now = Some(Song {
            mid: "f0".into(),
            ..Song::default()
        });
        app.loaded_source_id = "songs:favs".into();
        app.mode = PlayMode::LoopAll;
        assert_eq!(app.upcoming(0), Some(1), "连播应排下一首");
        // 猜你喜欢：这批最后一首之后不预排（要等新一批）
        app.guess_cache = app.songs.clone();
        app.loaded_source_id = "songs:guess".into();
        app.song_state.select(Some(2));
        app.now = Some(app.songs[2].clone());
        assert_eq!(app.upcoming(0), None);
        // 非最后一首照常预排
        app.song_state.select(Some(0));
        app.now = Some(app.songs[0].clone());
        assert_eq!(app.upcoming(0), Some(1));
        // 单曲循环：非猜你喜欢播放时预排自己
        app.guess_cache.clear();
        app.now = Some(Song {
            mid: "f0".into(),
            ..Song::default()
        });
        app.loaded_source_id = "songs:favs".into();
        app.mode = PlayMode::RepeatOne;
        assert_eq!(app.upcoming(0), Some(0));
    }

    #[test]
    fn playing_list_prefers_queue() {
        let mut app = App::new();
        app.set_songs(vec![Song::default(); 5]);
        assert_eq!(app.playing_list().0.len(), 5, "没队列时用歌曲列表");
        app.queue_from(&app.songs.clone(), 2);
        assert_eq!(app.playing_list().0.len(), 5);
        assert_eq!(app.playing_list().1, 2);
    }

    #[test]
    fn move_wraps_around() {
        let mut app = App::new();
        app.focus = Focus::Sources;
        app.move_up();
        let last = app.levels[0].items.len() - 1;
        assert_eq!(app.level().unwrap().index(), last);
        app.move_down();
        assert_eq!(app.level().unwrap().index(), 0);
    }

    #[test]
    fn progress_is_clamped() {
        let mut app = App::new();
        app.pos = 50.0;
        app.dur = 100.0;
        assert!((app.progress() - 0.5).abs() < 1e-6);
        app.pos = 500.0;
        assert!((app.progress() - 1.0).abs() < 1e-6);
    }

    #[test]
    fn lyric_line_picked_by_time() {
        let mut app = App::new();
        app.lyric = "[00:01.00]第一句\n[00:10.00]第二句\n".into();
        app.pos = 5.0;
        assert_eq!(app.current_lyric(), Some("第一句".to_string()));
        app.pos = 20.0;
        assert_eq!(app.current_lyric(), Some("第二句".to_string()));
    }

    #[test]
    fn set_songs_keeps_index_in_range() {
        let mut app = App::new();
        app.set_songs(vec![Song::default(); 3]);
        app.song_state.select(Some(2));
        app.set_songs(vec![Song::default()]);
        assert_eq!(app.song_index(), 0);
    }
}
