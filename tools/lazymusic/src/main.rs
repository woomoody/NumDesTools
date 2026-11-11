//! lazymusic —— 终端里的 QQ 音乐播放器（流式播放，不落盘）。

mod app;
mod backend;
mod input;
mod mpv;
mod theme;
mod ui;

use app::{App, Focus, View};
use crossterm::event::{
    self, DisableBracketedPaste, DisableMouseCapture, EnableBracketedPaste, EnableMouseCapture,
    Event, KeyCode, KeyEventKind, KeyModifiers,
};
use crossterm::execute;
use crossterm::terminal::{
    disable_raw_mode, enable_raw_mode, EnterAlternateScreen, LeaveAlternateScreen,
};
use ratatui::backend::CrosstermBackend;
use ratatui::Terminal;
use std::collections::HashMap;
use std::io::stdout;
use std::sync::mpsc;
mod config;
mod cover;
mod disc;
mod layout;
mod session;
mod state;
mod visualizer;
mod viz;
use std::time::{Duration, Instant};

const USAGE: &str = "\
lazymusic —— 终端里的 QQ 音乐播放器

用法:
  lazymusic [选项]

选项:
  -q, --quality <auto|sq|hq|std>  音质（默认 auto：SQ 优先，取不到退 320/128）
      --port <n>                  复用已在监听的后端端口（调试用）
  -h, --help                      显示帮助
  -V, --version                   显示版本

按键:
  ↑↓/jk 选择 · Enter 播放 · Space 暂停 · s 停止 · Tab 切面板
  / 搜索 · L 扫码登录 · r 刷新 · ? 帮助 · q 退出

说明:
  播放地址每次实时向后端索取，不缓存、不落盘；请求串行且有冷却。
  登录态与设备指纹存放在 %LOCALAPPDATA%\\lazymusic\\，不进仓库。
";

struct Ctl {
    be: backend::Backend,
    mpv: mpv::Mpv,
    quality: String,
    pending_lyric: Option<String>,
    login_pending: Option<Instant>,
    last_poll: Instant,
    last_login_poll: Instant,
    /// 左栏最后一次移动的时间（选来源后防抖 350ms 再拉右侧列表）
    moved_at: Instant,
    /// 后台加载：子线程 → 主循环
    load_tx: mpsc::Sender<LoadMsg>,
    load_rx: mpsc::Receiver<LoadMsg>,
    /// 正在加载的节点 id（防止重复发起）
    loading: Option<String>,
    /// 节点 → 歌曲缓存（避免来回切换时重复请求）
    cache: HashMap<String, (Vec<crate::backend::Song>, Instant)>,
    /// 断点续播：上次听到哪首的第几秒（只续一次）
    resume: Option<(String, f64)>,
    /// 上次写盘时间
    last_save: Instant,
    /// 登录成功提示的起始时间
    login_done_at: Option<Instant>,
    /// 上一次采样到的播放位置（兜底判断播完用）
    last_pos: f64,
    /// 上次换歌的时间（宽限期内不重复判定播完）
    last_load: Option<Instant>,
    /// 收藏后过几秒再核对一次红心集合（服务端有延迟）
    recheck_liked_at: Option<Instant>,
    /// 频谱（WASAPI 环回）；不可用时为 None，不影响播放
    viz: Option<visualizer::Visualizer>,
    /// 已预排进 mpv 播放列表的下一首（歌 + 逻辑位置）
    pending: Option<(crate::backend::Song, usize)>,
    /// 上一次看到的 mpv 播放列表位置（用来发现"自动切歌了"）
    last_pl_pos: i64,
    /// 因为"这批播完了"而请求的下一批：到货后应当自动起播
    guess_play_pending: bool,
    /// 猜你喜欢请求失败后的重试时间，避免 EOF 持续为真时每秒重试
    guess_retry_after: Option<Instant>,
    /// 已经在拉哪首歌的封面（避免重复下载）
    last_cover_mid: Option<String>,
    /// 上一帧渲染时刻（算频谱插值的 dt）
    last_viz_tick: Instant,
    /// mpv 是否真的装载过文件（false = 只恢复了界面状态，还没起播）
    file_loaded: bool,
}

/// 后台加载的结果
enum LoadMsg {
    /// 节点 id、节点名、歌曲
    Songs(String, String, Result<Vec<crate::backend::Song>, String>),
    /// 已加红心的歌（mid 列表）
    Liked(Vec<String>),
    /// 猜你喜欢请求结果（first=true 表示这是刚进这个来源的第一批）
    Guess(Result<Vec<crate::backend::Song>, String>, bool),
    /// 预排下一首：歌、它在播放列表里的位置、取到的地址
    Preload(crate::backend::Song, usize, String),
    /// 封面渲染好（行 + 主色 + 图片）
    Cover(app::CoverData),
    /// 节点 id、标题、子节点
    Menu(String, String, Result<Vec<app::MenuItem>, String>),
}

fn main() {
    let mut args = std::env::args().skip(1);
    let mut quality = "auto".to_string();
    let mut quality_from_cli = false;
    let mut dump = false;
    let mut viz_test = false;
    let mut cover_test: Option<String> = None;
    let mut spectrum_test = false;
    let mut disc_test = false;
    let mut disc_test_cover: Option<String> = None;
    let mut disc_png: Option<String> = None;
    let mut startup_check = false;
    let mut dump_node: Option<String> = None;
    while let Some(a) = args.next() {
        match a.as_str() {
            "--dump" => {
                dump = true;
                continue;
            }
            "--viz-test" => {
                viz_test = true;
                continue;
            }
            "--startup-check" => {
                startup_check = true;
                continue;
            }
            "--disc-test" => {
                disc_test = true;
                continue;
            }
            _ if a.starts_with("--disc-png=") => {
                disc_png = Some(a["--disc-png=".len()..].to_string());
                continue;
            }
            _ if a.starts_with("--disc-test=") => {
                disc_test = true;
                disc_test_cover = Some(a["--disc-test=".len()..].to_string());
                continue;
            }
            "--spectrum-test" => {
                spectrum_test = true;
                continue;
            }
            _ if a.starts_with("--cover-test=") => {
                cover_test = Some(a["--cover-test=".len()..].to_string());
                continue;
            }
            _ if a.starts_with("--node=") => {
                dump_node = Some(a["--node=".len()..].to_string());
                continue;
            }
            "-h" | "--help" => {
                println!("{USAGE}");
                return;
            }
            "-V" | "--version" => {
                println!("lazymusic {}", env!("CARGO_PKG_VERSION"));
                return;
            }
            big if big.starts_with("--quality=") => {
                quality = big["--quality=".len()..].to_string();
                quality_from_cli = true;
            }
            "-q" | "--quality" => {
                if let Some(v) = args.next() {
                    // 容忍有人写成 -q -sq / -q=sq
                    quality = v
                        .trim_start_matches('-')
                        .trim_start_matches('=')
                        .to_string();
                    quality_from_cli = true;
                }
            }
            "--port" => {
                if let Some(v) = args.next() {
                    std::env::set_var("LAZYMUSIC_PORT", v);
                }
            }
            other => {
                eprintln!("未知参数: {other}\n\n{USAGE}");
                std::process::exit(2);
            }
        }
    }
    if !matches!(quality.as_str(), "auto" | "sq" | "hq" | "std") {
        eprintln!(
            "音质取值不对: {quality:?}\n可选: auto（默认，SQ 优先）| sq（只要无损）| hq（320）| std（128）\n写法: -q sq  或  --quality=sq"
        );
        std::process::exit(2);
    }
    if let Some(spec) = disc_png {
        // 把渲染结果按"每格 2 个像素"导出成 PNG，肉眼验收
        // 格式： 路径[,封面地址]
        let (path, cover_url) = match spec.split_once(',') {
            Some((p, u)) => (p.to_string(), Some(u.to_string())),
            None => (spec, None),
        };
        let owned;
        let img = match &cover_url {
            Some(u) => match cover::render(u, 44, 22) {
                Ok(r) => {
                    owned = r.img;
                    owned.as_ref()
                }
                Err(e) => {
                    eprintln!("封面加载失败: {e}");
                    None
                }
            },
            None => None,
        };
        let (cols, rows) = (54usize, 27usize);
        let lines = disc::render(cols, rows, 0.9, img, (120, 200, 160));
        let mut out = image::RgbImage::new(cols as u32, (rows * 2) as u32);
        for (y, line) in lines.iter().enumerate() {
            for (x, sp) in line.spans.iter().enumerate() {
                let fg = match sp.style.fg {
                    Some(ratatui::style::Color::Rgb(r, g, b)) => Some([r, g, b]),
                    _ => None,
                };
                let bg = match sp.style.bg {
                    Some(ratatui::style::Color::Rgb(r, g, b)) => Some([r, g, b]),
                    _ => None,
                };
                // ▀ = 上半用前景、下半用背景；▄ = 只有下半
                let (top, bot) = if sp.content.starts_with('▄') {
                    (None, fg)
                } else {
                    (fg, bg)
                };
                if let Some(c) = top {
                    out.put_pixel(x as u32, (y * 2) as u32, image::Rgb(c));
                }
                if let Some(c) = bot {
                    out.put_pixel(x as u32, (y * 2 + 1) as u32, image::Rgb(c));
                }
            }
        }
        match out.save(&path) {
            Ok(_) => println!("已导出 {path}（{cols}x{} 像素）", rows * 2),
            Err(e) => eprintln!("写 PNG 失败: {e}"),
        }
        return;
    }

    if disc_test {
        // 无头看唱片形状：按亮度映射成字符，检查是圆、有没有沟槽和高光
        // 带封面地址时用真封面（验证标签里是不是封面像素）
        let owned;
        let img = match &disc_test_cover {
            Some(u) => match cover::render(u, 44, 22) {
                Ok(r) => {
                    owned = r.img;
                    owned.as_ref()
                }
                Err(e) => {
                    eprintln!("封面加载失败: {e}");
                    None
                }
            },
            None => None,
        };
        let lines = disc::render(44, 22, 0.9, img, (120, 200, 160));
        println!("唱片自检：44 列 × 22 行（亮度映射）");
        for line in lines {
            let s: String = line
                .spans
                .iter()
                .map(|sp| {
                    // 亮度分档：能看出环形沟槽和高光
                    let lum = match sp.style.fg {
                        Some(ratatui::style::Color::Rgb(r, g, b)) => {
                            (r as u32 + g as u32 + b as u32) / 3
                        }
                        _ => 0,
                    };
                    match lum {
                        0..=8 => ' ',
                        9..=15 => '.',
                        16..=21 => ':',
                        22..=27 => '-',
                        28..=34 => '=',
                        35..=42 => '+',
                        43..=52 => '*',
                        53..=64 => '#',
                        _ => '@',
                    }
                })
                .collect();
            println!("|{s}|");
        }
        return;
    }

    if spectrum_test {
        // 无头把一帧频谱画成纯文本（不带颜色），用来检查柱子的形状/间距
        let w = 80usize;
        let h = 6usize;
        let bands: Vec<f32> = (0..64)
            .map(|i| {
                let t = i as f32 / 63.0;
                (0.35 + 0.6 * (t * 6.0).sin().abs()) * (1.0 - 0.5 * t)
            })
            .collect();
        println!("频谱自检：{w} 列 × {h} 行（柱 + 空隙）");
        for line in viz::spectrum(w, h, &bands, (120, 200, 160)) {
            let text: String = line
                .spans
                .iter()
                .map(|s| s.content.chars().next().unwrap_or(' '))
                .collect();
            println!("|{text}|");
        }
        return;
    }

    if let Some(url) = cover_test {
        // 无头自检封面：真下载 + 真解码 + 真渲染，打印尺寸/主色/亮度预览
        match cover::render(&url, 40, 20) {
            Ok(r) => {
                let lines = r.lines;
                let accent = r.accent;
                println!("封面渲染成功：{} 行 × 40 列", lines.len());
                println!("封面主色: {:?}", accent);
                for line in lines.iter().take(6) {
                    let s: String = line
                        .spans
                        .iter()
                        .map(|sp| {
                            let bg = sp.style.bg.unwrap_or(ratatui::style::Color::Reset);
                            match bg {
                                ratatui::style::Color::Rgb(r, g, b) => {
                                    let lum = (r as u32 + g as u32 + b as u32) / 3;
                                    match lum {
                                        0..=50 => ' ',
                                        51..=100 => '.',
                                        101..=150 => '+',
                                        151..=210 => '#',
                                        _ => '@',
                                    }
                                }
                                _ => ' ',
                            }
                        })
                        .collect();
                    println!("|{s}|");
                }
            }
            Err(e) => {
                eprintln!("封面自检失败: {e}");
                std::process::exit(1);
            }
        }
        return;
    }

    if viz_test {
        // 无头验证频谱：环回能开就有输出（静音时全是 0.0），开不了会报错
        match visualizer::Visualizer::start() {
            Ok(v) => {
                println!("频谱已启动（WASAPI 环回）。静音时值为 0.0 属正常；放点声音应有起伏。");
                for i in 0..8 {
                    std::thread::sleep(std::time::Duration::from_millis(400));
                    let b = v.snapshot();
                    let peak = b.iter().cloned().fold(0.0f32, f32::max);
                    let avg: f32 = b.iter().sum::<f32>() / b.len().max(1) as f32;
                    println!(
                        "  第{}帧: {} 段 | 峰值 {:.3} | 均值 {:.3}",
                        i + 1,
                        b.len(),
                        peak,
                        avg
                    );
                }
            }
            Err(e) => {
                eprintln!("频谱启动失败: {e}");
                std::process::exit(1);
            }
        }
        return;
    }
    // 配置：首次运行写示例，然后生效（命令行 -q 优先于配置）
    config::ensure_sample();
    let cfg = config::load();
    theme::set_theme(cfg.accent);
    let quality = if !quality_from_cli {
        cfg.quality.clone().unwrap_or(quality)
    } else {
        quality
    };

    if dump {
        // 无头验收：不起 TUI、不接管终端，结果直接打 stdout
        if let Err(e) = run_dump(dump_node) {
            eprintln!("lazymusic: {e}");
            std::process::exit(1);
        }
        return;
    }
    if let Err(e) = run(quality, cfg, startup_check) {
        eprintln!("lazymusic: {e}");
        std::process::exit(1);
    }
}

/// 无头模式：打印来源树；给了 --node=<id> 就打印该节点的内容（folder 打子项，songs 打歌曲）
fn run_dump(node: Option<String>) -> Result<(), String> {
    let be = backend::Backend::start()?;
    let tree = be.get_json("/tree")?;
    let items = parse_items(&tree);
    println!("来源树（{} 项）", items.len());
    for it in &items {
        let kind = if it.kind == app::Kind::Folder {
            "folder"
        } else {
            "songs "
        };
        let group = it.group.clone().unwrap_or_default();
        let count = it.count.map(|c| format!(" ({c})")).unwrap_or_default();
        println!("  [{kind}] {group:<8} {}{count}", it.name);
    }
    // 顺带把保存的播放状态打出来（无头核验用）
    let st = state::load();
    match (&st.song, st.pos) {
        (Some(song), pos) if pos > 1.0 => println!(
            "\n状态文件: 上次「{}」{} · 播放列表 {} 首 · 音量 {} · 模式 {}",
            song.name,
            backend::fmt_time(pos),
            st.queue.len(),
            st.volume,
            if st.mode.is_empty() {
                "loop_all"
            } else {
                &st.mode
            }
        ),
        _ => println!("\n状态文件: 无（还没播放过）"),
    }
    let Some(id) = node.or_else(|| {
        items
            .iter()
            .find(|i| i.kind == app::Kind::Songs)
            .map(|i| i.id.clone())
    }) else {
        return Ok(());
    };
    if id.starts_with("folder:") {
        let ch = be.get_json(&format!("/children?node={id}"))?;
        let kids = parse_items(&ch["items"]);
        println!("\n{id} → {} 项", kids.len());
        for (i, it) in kids.iter().enumerate() {
            println!(
                "  {:>3}. {}{}",
                i + 1,
                it.name,
                it.count.map(|c| format!(" ({c})")).unwrap_or_default()
            );
        }
    } else {
        let songs = backend::fetch_songs(be.port(), &format!("/list/{id}?limit=60"))?;
        println!("\n{id} → {} 首", songs.len());
        for (i, s) in songs.iter().enumerate() {
            println!(
                "  {:>3}. {} — {} [{}] {}",
                i + 1,
                s.name,
                s.singer,
                backend::fmt_time(s.duration as f64),
                s.mid
            );
        }
    }
    Ok(())
}

fn run(quality: String, cfg: config::Config, startup_check: bool) -> Result<(), String> {
    let be = backend::Backend::start()?;
    let mpv = mpv::Mpv::spawn()?;
    let (tx, rx) = mpsc::channel();
    let mut ctl = Ctl {
        be,
        mpv,
        quality,
        pending_lyric: None,
        login_pending: None,
        last_poll: Instant::now(),
        last_login_poll: Instant::now(),
        moved_at: Instant::now(),
        load_tx: tx,
        load_rx: rx,
        loading: None,
        cache: HashMap::new(),
        resume: None,
        last_save: Instant::now(),
        login_done_at: None,
        last_pos: 0.0,
        last_load: None,
        recheck_liked_at: None,
        viz: if cfg.viz == Some(false) {
            None
        } else {
            visualizer::Visualizer::start().ok()
        },
        pending: None,
        last_pl_pos: 0,
        guess_play_pending: false,
        guess_retry_after: None,
        last_cover_mid: None,
        last_viz_tick: Instant::now(),
        file_loaded: false,
    };

    if startup_check {
        // 无头跑一遍与正常启动完全相同的流程：账号 → 来源树 → 存档恢复
        let app = bootstrap(&mut ctl, &cfg);
        let log =
            std::fs::read_to_string(state::runtime_dir().join("startup.log")).unwrap_or_default();
        println!("=== startup.log ===");
        print!("{log}");
        println!("=== 恢复结果 ===");
        println!(
            "now = {:?}",
            app.now
                .as_ref()
                .map(|s| format!("{} - {}", s.name, s.singer))
        );
        println!("pos = {:.1} 秒 | paused = {}", app.pos, app.paused);
        println!(
            "列表 = {} 首 | 队列 = {} 首 | 队列位置 = {}",
            app.songs.len(),
            app.queue.len(),
            app.queue_pos
        );
        println!(
            "来源路径 = {:?}",
            app.levels
                .iter()
                .filter_map(|l| l.cur().map(|i| i.id.clone()))
                .collect::<Vec<_>>()
        );
        return Ok(());
    }

    // 终端接管（异常退出也要还原）
    enable_raw_mode().map_err(|e| e.to_string())?;
    let default_hook = std::panic::take_hook();
    std::panic::set_hook(Box::new(move |info| {
        restore_terminal();
        default_hook(info);
    }));
    let mut out = stdout();
    if let Err(error) = execute!(
        out,
        EnterAlternateScreen,
        EnableMouseCapture,
        EnableBracketedPaste
    ) {
        restore_terminal();
        return Err(error.to_string());
    }
    let mut terminal = match Terminal::new(CrosstermBackend::new(out)) {
        Ok(terminal) => terminal,
        Err(error) => {
            restore_terminal();
            return Err(error.to_string());
        }
    };
    let res = event_loop(&mut terminal, &mut ctl, cfg);
    restore_terminal();
    let _ = terminal.show_cursor();
    res
}

fn restore_terminal() {
    let _ = execute!(
        stdout(),
        DisableBracketedPaste,
        DisableMouseCapture,
        LeaveAlternateScreen
    );
    let _ = disable_raw_mode();
}

/// 启动流程：账号 + 来源树 + 存档恢复（终端接管之前跑，无头自检也调它）
fn bootstrap(ctl: &mut Ctl, cfg: &config::Config) -> App {
    let mut app = App::new();
    app.disc_aspect = cfg.disc_aspect.unwrap_or(2.2);

    // 初始音量
    app.volume = cfg
        .volume
        .unwrap_or_else(|| ctl.mpv.get_volume().round() as i64);
    if let Some(v) = cfg.volume {
        let _ = ctl.mpv.set_volume(v as f64);
    }

    // 启动诊断日志（每次启动覆盖写）：出问题看 startup.log
    diag_reset();

    // 后端刚起来时 /state 可能还没就绪，重试几次
    let mut state_ok = false;
    for attempt in 1..=3 {
        match ctl.be.get_json("/state") {
            Ok(_) => {
                state_ok = true;
                break;
            }
            Err(e) => {
                diag(&format!("/state 第 {attempt} 次失败: {e}"));
                std::thread::sleep(std::time::Duration::from_millis(300));
            }
        }
    }
    if state_ok {
        refresh_account(ctl, &mut app);
    }
    diag(&format!(
        "/state ok={state_ok} logged_in={} account={}",
        app.logged_in, app.account
    ));

    // 来源树和本地存档都不依赖登录态：不能因为一次 /state 失败就整块跳过
    load_root(ctl, &mut app);
    diag(&format!(
        "来源树 {} 项",
        app.level().map(|l| l.items.len()).unwrap_or(0)
    ));
    restore_state(ctl, &mut app);
    diag(&format!(
        "恢复：now={:?} pos={:.1} 列表={} 队列={} 路径={:?}",
        app.now.as_ref().map(|s| s.name.clone()),
        app.pos,
        app.songs.len(),
        app.queue.len(),
        app.levels
            .iter()
            .filter_map(|l| l.cur().map(|i| i.id.clone()))
            .collect::<Vec<_>>()
    ));

    if app.logged_in {
        app.status = format!("已登录 {} · 后端:{}", app.account, ctl.be.port());
        request_liked(ctl);
    } else if state_ok {
        app.status = "未登录：按 L 扫码登录".into();
    } else {
        app.status = "后端异常：看 startup.log".into();
    }
    app
}

fn event_loop(
    terminal: &mut Terminal<CrosstermBackend<std::io::Stdout>>,
    ctl: &mut Ctl,
    cfg: config::Config,
) -> Result<(), String> {
    let mut app = bootstrap(ctl, &cfg);
    let mut last_draw = Instant::now();
    let mut paste_guard = input::PasteGuard::default();

    while !app.quit {
        let mut inputs = Vec::new();
        if event::poll(Duration::from_millis(33)).map_err(|e| e.to_string())? {
            // Drain the ready batch before potentially slow lyric/network work.
            loop {
                let ev = event::read().map_err(|e| e.to_string())?;
                inputs.extend(paste_guard.push(ev, Instant::now()));
                if !event::poll(Duration::ZERO).map_err(|e| e.to_string())? {
                    break;
                }
            }
        } else {
            inputs.extend(paste_guard.flush_expired(Instant::now()));
        }
        for ev in inputs {
            if let Event::Paste(text) = ev {
                input::handle_paste(&mut app, &text);
                continue;
            }
            if let Event::Mouse(m) = ev {
                handle_mouse(ctl, &mut app, m);
                continue;
            }
            if let Event::Key(k) = ev {
                if k.kind == KeyEventKind::Press {
                    handle_key(ctl, &mut app, k.code, k.modifiers);
                }
            }
        }

        // 延迟取歌词，避免卡住 UI
        if let Some(mid) = ctl.pending_lyric.take() {
            match ctl.be.lyric(&mid) {
                Ok(t) => app.lyric = t,
                Err(e) => app.status = format!("歌词拉取失败: {e}"),
            }
        }

        // 频谱：取一帧最新柱值（顺便算节拍脉冲）
        if let Some(v) = ctl.viz.as_ref() {
            app.viz = v.snapshot();
        }
        // 频谱动画：按真实经过时间推进（起音快、落音柔），与帧率无关
        let now_v = Instant::now();
        let dt = now_v.duration_since(ctl.last_viz_tick).as_secs_f32();
        ctl.last_viz_tick = now_v;
        app.tick_viz(dt);
        // 唱片：播放中才转（暂停就是真停住），8 秒一圈
        if app.now.is_some() && !app.paused {
            app.disc_angle =
                (app.disc_angle + dt as f64 * std::f64::consts::TAU / 8.0) % std::f64::consts::TAU;
        }
        let rms = if app.viz.is_empty() {
            0.0
        } else {
            app.viz.iter().sum::<f32>() / app.viz.len() as f32
        };
        app.tick_beat(rms);

        // 收后台加载结果（非阻塞，界面不会因为取数据卡住）
        while let Ok(msg) = ctl.load_rx.try_recv() {
            match msg {
                LoadMsg::Songs(node, name, res) => {
                    if ctl.loading.as_deref() == Some(node.as_str()) {
                        ctl.loading = None;
                    }
                    app.loading = None;
                    match res {
                        Ok(songs) => {
                            ctl.cache
                                .insert(node.clone(), (songs.clone(), Instant::now()));
                            if app.cur_source_id() == node {
                                let n = songs.len();
                                app.loaded_source_id = node.clone();
                                app.loaded_source_name = name.clone();
                                app.set_songs(songs);
                                app.status = if n == 0 {
                                    format!("{}：这个来源暂时没有歌", app.cur_source_name())
                                } else {
                                    format!("{}：{n} 首", app.cur_source_name())
                                };
                            }
                        }
                        Err(e) => {
                            if app.cur_source_id() == node {
                                app.loaded_source_id = node.clone();
                                app.status = format!("加载失败: {e}");
                            }
                        }
                    }
                }
                LoadMsg::Guess(result, first) => {
                    if ctl.loading.as_deref() == Some("songs:guess") {
                        ctl.loading = None;
                    }
                    app.loading = None;
                    let batch = match result {
                        Ok(batch) if !batch.is_empty() => {
                            ctl.guess_retry_after = None;
                            batch
                        }
                        Ok(_) => {
                            ctl.guess_play_pending = false;
                            ctl.guess_retry_after = Some(Instant::now() + Duration::from_secs(5));
                            if app.cur_source_id() == "songs:guess" {
                                app.status = "猜你喜欢暂时没有新歌，5 秒后重试".into();
                            }
                            continue;
                        }
                        Err(e) => {
                            ctl.guess_play_pending = false;
                            ctl.guess_retry_after = Some(Instant::now() + Duration::from_secs(5));
                            if app.cur_source_id() == "songs:guess" {
                                let action = if first { "获取" } else { "续批" };
                                app.status = format!("猜你喜欢{action}失败：{e}（5 秒后重试）");
                            }
                            continue;
                        }
                    };
                    let Some(first_song) = batch.first().cloned() else {
                        continue;
                    };
                    let showing_guess = app.cur_source_id() == "songs:guess";
                    if first {
                        app.guess_cache = batch.clone();
                        let idle = app.now.is_none();
                        if showing_guess {
                            app.loaded_source_id = "songs:guess".to_string();
                            app.loaded_source_name = "猜你喜欢".to_string();
                            app.songs = batch.clone();
                            app.filter = None;
                            app.filtered.clear();
                            let sel = app
                                .now
                                .as_ref()
                                .and_then(|n| app.songs.iter().position(|s| s.mid == n.mid))
                                .unwrap_or(0);
                            app.song_state.select(Some(sel));
                            app.status =
                                format!("猜你喜欢：这批 {} 首，播完自动接下一批", app.songs.len());
                        }
                        // 已经有一首在播就别打断它（只有闲着才自动起播）
                        if !idle {
                            continue;
                        }
                        app.queue = batch.clone();
                        app.queue_pos = 0;
                    } else {
                        app.guess_cache.extend(batch.clone());
                        app.queue_pos = app.queue.len();
                        app.queue.extend(batch.clone());
                        app.sync_queue_cursor();
                        // 猜你喜欢在后台续批时不能把新歌混进当前显示的其他来源列表。
                        if showing_guess {
                            let base = app.songs.len();
                            app.songs.extend(batch);
                            app.song_state.select(Some(base));
                            app.status = format!(
                                "猜你喜欢：新一批 {} 首（共 {} 首）",
                                app.songs.len() - base,
                                app.songs.len()
                            );
                        }
                    }
                    // 只有"这批真播完了"才自动起播；否则到货只是追加，不打断当前播放
                    let should_play = first || ctl.guess_play_pending;
                    ctl.guess_play_pending = false;
                    if should_play {
                        if first {
                            app.playback_source_id = "songs:guess".into();
                        }
                        play_song(ctl, &mut app, first_song);
                    }
                }
                LoadMsg::Cover(data) => {
                    if app.now.as_ref().map(|s| s.mid.as_str()) != Some(data.mid.as_str()) {
                        continue; // 已经换歌了，丢弃旧封面
                    }
                    let accent = data.accent;
                    app.cover = Some(data);
                    let _ = accent;
                    theme::set_cover_accent(app.accent_override());
                }
                LoadMsg::Preload(song, idx, url) => {
                    // 期间用户可能手动跳歌了：只有"它仍是下一首"才接上
                    if app.upcoming(0) != Some(idx) || ctl.pending.is_some() {
                        continue;
                    }
                    if ctl.mpv.append(&url).is_ok() {
                        ctl.pending = Some((song, idx));
                    }
                }
                LoadMsg::Liked(mids) => {
                    app.liked = mids.into_iter().collect();
                    // 刚做过的红心操作，服务端认了吗？没认就如实说，别让界面骗人
                    if let Some((mid, want)) = app.like_intent.take() {
                        let got = app.liked.contains(&mid);
                        if got != want {
                            app.status = if want {
                                "服务端没接受这次加红心，可再按一次 f".into()
                            } else {
                                "服务端没接受这次取消红心，可再按一次 f".into()
                            };
                        }
                    }
                }
                LoadMsg::Menu(node, title, res) => {
                    if ctl.loading.as_deref() == Some(node.as_str()) {
                        ctl.loading = None;
                    }
                    app.loading = None;
                    match res {
                        Ok(items) => {
                            let n = items.len();
                            if n == 0 {
                                // 空文件夹也要"进去"，不然按 Enter 像没反应
                                app.push_level(
                                    title.clone(),
                                    vec![app::MenuItem {
                                        id: "__empty__".to_string(),
                                        name: "（这里还没有内容）".to_string(),
                                        kind: app::Kind::Songs,
                                        group: None,
                                        count: None,
                                    }],
                                );
                                app.status = format!("{title}：空的");
                            } else {
                                app.status = format!("{title}：{n} 项");
                                app.push_level(title, items);
                            }
                        }
                        Err(e) => app.status = format!("展开失败: {e}"),
                    }
                }
            }
        }

        // 光标停在文件夹上：清掉上一个来源的旧列表，并提示怎么进去
        if app.view == View::Main
            && app.focus == Focus::Sources
            && app.cur_kind() == Some(app::Kind::Folder)
            && !app.loaded_source_id.is_empty()
        {
            app.songs.clear();
            app.filtered.clear();
            app.filter = None;
            app.loaded_source_id.clear();
            app.loaded_source_name.clear();
            app.status = format!("「{}」是文件夹 · Enter 或点一下展开", app.cur_source_name());
        }

        // 左栏换来源 → 右栏自动加载（防抖 350ms；命中缓存立即出，不抢焦点）
        if app.logged_in
            && app.input.is_none()
            && !app.help
            && app.view == View::Main
            && app.focus == Focus::Sources
            && app.needs_reload()
            && ctl.loading.is_none()
            && ctl.moved_at.elapsed() >= Duration::from_millis(350)
        {
            request_songs(ctl, &mut app, false);
        }

        // 收藏后 3 秒核对一次红心集合（服务端有约 2 秒延迟）
        if let Some(t) = ctl.recheck_liked_at {
            if t.elapsed() >= Duration::from_secs(3) {
                ctl.recheck_liked_at = None;
                request_liked(ctl);
            }
        }

        // 登录成功提示 5 秒后自动收起
        if let Some(t) = ctl.login_done_at {
            if t.elapsed() >= Duration::from_secs(5) {
                ctl.login_done_at = None;
                app.login_done = false;
                app.qr_data = None;
            }
        }

        // 每 5 秒落一次盘（退出还会再存一次）
        if ctl.last_save.elapsed() >= Duration::from_secs(5) {
            ctl.last_save = Instant::now();
            let _ = state::save(&snapshot(&app, ctl));
        }

        // 每秒向 mpv 问一次进度 + 检查是否播完（自动连播）
        if ctl.last_poll.elapsed() >= Duration::from_secs(1) {
            ctl.last_poll = Instant::now();
            if app.now.is_some() {
                if let Some(p) = ctl.mpv.get_f64("time-pos") {
                    app.pos = p;
                }
                if let Some(d) = ctl.mpv.get_f64("duration") {
                    app.dur = d;
                }
                if ctl.file_loaded {
                    if let Some(paused) = ctl.mpv.get_bool("pause") {
                        app.paused = paused;
                    }
                }
                // mpv 播放列表自己往前走了 = 预排的那首已经无缝接上
                if let Some(pos) = ctl.mpv.get_i64("playlist-pos") {
                    if pos > ctl.last_pl_pos {
                        if let Some((song, idx)) = ctl.pending.take() {
                            app.now = Some(song.clone());
                            app.pos = 0.0;
                            app.dur = song.duration as f64;
                            app.lyric.clear();
                            app.paused = false;
                            ctl.pending_lyric = Some(song.mid.clone());
                            if app.has_queue() {
                                app.queue_pos = idx.min(app.queue.len().saturating_sub(1));
                                app.sync_queue_cursor();
                            }
                            ctl.last_pos = 0.0;
                            ctl.last_load = Some(Instant::now());
                            app.status = "播放中（无缝接上）".into();
                            preload_next(ctl, &app);
                        }
                    }
                    ctl.last_pl_pos = pos;
                }

                // 播完 → 按播放模式续播（连播/反序/随机/单曲；单曲由 next_index 原地重播）
                // 两个信号：mpv 的 eof-reached（keep-open 下可靠）+ 位置停住的兜底
                let ended = (ctl.mpv.eof_reached() || app.track_ended(ctl.last_pos))
                    && ctl
                        .last_load
                        .map(|t| app::App::advance_allowed(t.elapsed()))
                        .unwrap_or(true);
                if ended {
                    next_track(ctl, &mut app, true);
                }
                ctl.last_pos = app.pos;
            }
        }

        // 登录中：每 2 秒问一次状态
        if ctl.login_pending.is_some() && ctl.last_login_poll.elapsed() >= Duration::from_secs(2) {
            ctl.last_login_poll = Instant::now();
            match ctl.be.login_status() {
                Ok(v) => {
                    let st = v.get("status").and_then(|x| x.as_str()).unwrap_or("");
                    match st {
                        "done" => {
                            app.logged_in = true;
                            app.login_done = true; // 弹窗先变成"✓ 登录成功"，5 秒后再收
                            app.qr_remaining = None;
                            ctl.login_done_at = Some(Instant::now());
                            refresh_account(ctl, &mut app);
                            app.status = format!("登录成功 · {}", app.account);
                            ctl.login_pending = None;
                            load_root(ctl, &mut app);
                            restore_state(ctl, &mut app);
                        }
                        "expired" | "error" => {
                            app.qr_data = None;
                            app.qr_remaining = None;
                            let why = v.get("error").and_then(|x| x.as_str()).unwrap_or("");
                            app.status = if why.is_empty() {
                                format!("扫码登录失败/超时（{st}）：按 L 重试")
                            } else {
                                format!("扫码登录失败/超时（{st}：{why}）：按 L 重试")
                            };
                            ctl.login_pending = None;
                        }
                        _ => {
                            if let Some(t0) = ctl.login_pending {
                                let left = 300u64.saturating_sub(t0.elapsed().as_secs());
                                app.qr_remaining = Some(left);
                                app.status =
                                    format!("等待扫码…（二维码还剩 {} 秒，Esc 收起）", left);
                                if left == 0 {
                                    app.qr_data = None;
                                    app.qr_remaining = None;
                                    app.status = "二维码已过期：按 L 重新获取".into();
                                    ctl.login_pending = None;
                                }
                            }
                        }
                    }
                }
                Err(e) => app.status = format!("登录状态查询失败: {e}"),
            }
        }

        // 播放状态与后台结果先处理，再绘制；限频以减少失焦终端的输出背压。
        if !app.quit && last_draw.elapsed() >= Duration::from_millis(80) {
            terminal
                .draw(|f| ui::draw(f, &mut app))
                .map_err(|e| e.to_string())?;
            last_draw = Instant::now();
        }
    }
    // 退出前落一次盘（播放位置/播放列表/音量/模式/来源）
    let _ = state::save(&snapshot(&app, ctl));

    Ok(())
}

fn handle_key(ctl: &mut Ctl, app: &mut App, code: KeyCode, mods: KeyModifiers) {
    // 终端接管 Ctrl+V 时会发送 Paste；若终端转发原始 Ctrl+V，也不能把 v 当输入。
    if mods.contains(KeyModifiers::CONTROL) && matches!(code, KeyCode::Char('v' | 'V')) {
        return;
    }
    // 搜索输入模式
    if let Some(buf) = app.input.clone() {
        match code {
            KeyCode::Esc => {
                app.input = None;
                app.status = if app.input_filter {
                    "已取消过滤输入".into()
                } else {
                    "已取消搜索".into()
                };
            }
            KeyCode::Enter => {
                app.input = None;
                let q = buf.trim().to_string();
                if app.input_filter {
                    app.filter = if q.is_empty() { None } else { Some(q.clone()) };
                    app.reapply_filter();
                    let n = app.vis_len();
                    app.status = if q.is_empty() {
                        format!("已清除过滤（{} 首）", n)
                    } else {
                        format!("过滤「{q}」：{n} 首")
                    };
                    return;
                }
                if q.is_empty() {
                    return;
                }
                app.status = format!("搜索 {q}…");
                match ctl
                    .be
                    .songs(&format!("/search?q={}&limit=30", backend::pct(&q)))
                {
                    Ok(songs) => {
                        let n = songs.len();
                        app.set_songs(songs);
                        app.focus = Focus::Songs;
                        app.status = format!("搜索 \"{q}\"：{n} 首");
                    }
                    Err(e) => app.status = format!("搜索失败: {e}"),
                }
            }
            KeyCode::Backspace => {
                let mut b = buf;
                b.pop();
                app.input = Some(b.clone());
                if app.input_filter {
                    app.filter = if b.trim().is_empty() { None } else { Some(b) };
                    app.reapply_filter();
                }
            }
            KeyCode::Char(c) => {
                let mut b = buf;
                b.push(c);
                app.input = Some(b.clone());
                if app.input_filter {
                    // 即时过滤：敲一个字就缩一圈
                    app.filter = Some(b);
                    app.reapply_filter();
                }
            }
            _ => {}
        }
        return;
    }

    let shift = mods.contains(KeyModifiers::SHIFT);
    match code {
        KeyCode::Char('q') => app.quit = true,
        KeyCode::Char('c') if mods.contains(KeyModifiers::CONTROL) => app.quit = true,
        KeyCode::Up | KeyCode::Char('k') => {
            if app.view == View::Lyrics {
                app.lyric_offset -= 1;
            } else if app.view == View::Queue {
                let i = app.queue_state.selected().unwrap_or(0);
                let n = app.queue.len();
                if n > 0 {
                    app.queue_state.select(Some((i + n - 1) % n));
                }
            } else {
                app.move_up();
                if app.focus == Focus::Sources {
                    ctl.moved_at = Instant::now();
                }
            }
        }
        KeyCode::Down | KeyCode::Char('j') => {
            if app.view == View::Lyrics {
                app.lyric_offset += 1;
            } else if app.view == View::Queue {
                let i = app.queue_state.selected().unwrap_or(0);
                let n = app.queue.len();
                if n > 0 {
                    app.queue_state.select(Some((i + 1) % n));
                }
            } else {
                app.move_down();
                if app.focus == Focus::Sources {
                    ctl.moved_at = Instant::now();
                }
            }
        }
        KeyCode::Left => seek(ctl, app, if shift { -30.0 } else { -5.0 }),
        KeyCode::Right => seek(ctl, app, if shift { 30.0 } else { 5.0 }),
        KeyCode::Tab => app.toggle_focus(),
        KeyCode::Char('?') => app.help = !app.help,
        KeyCode::Esc => {
            match esc_action(app.levels.len(), app.help, app.qr_data.is_some(), app.view) {
                EscAction::Back => go_back(app),
                EscAction::CloseOverlay => {
                    app.help = false;
                    app.view = View::Main;
                    app.qr_data = None;
                }
                EscAction::ToMain => app.view = View::Main,
                EscAction::Ignore => {}
            }
        }
        KeyCode::Char('/') => {
            // 本地过滤：不跑网络，敲一个字母就缩一圈
            app.input = Some(String::new());
            app.input_filter = true;
            app.status = "过滤当前列表（Enter 应用 · 空回车=清除 · Esc 取消）".into();
        }
        KeyCode::Char('S') => {
            // 在线搜 QQ 音乐
            app.input = Some(String::new());
            app.input_filter = false;
            app.status = "在线搜索 QQ 音乐（Enter 执行 · Esc 取消）".into();
        }
        KeyCode::Char('r') => {
            load_root(ctl, app);
            let id = app.cur_source_id();
            ctl.cache.remove(&id);
            if app.cur_kind() == Some(app::Kind::Songs) {
                request_songs(ctl, app, false);
            }
        }
        KeyCode::Char('L') => start_login(ctl, app),
        KeyCode::Char('l') => {
            app.view = if app.view == View::Lyrics {
                View::Main
            } else {
                View::Lyrics
            };
            app.lyric_offset = 0;
        }
        KeyCode::Char('1') => app.view = View::Main,
        KeyCode::Char('2') => app.view = View::Queue,
        KeyCode::Char('3') => app.view = View::Lyrics,
        KeyCode::Char('4') => {
            app.view = View::Playback;
            app.status = "播放模式（Esc / 1 返回）".into();
        }
        KeyCode::Char('i') => {
            app.cover_theme = !app.cover_theme;
            let a = app.accent_override();
            theme::set_cover_accent(a);
            app.status = if app.cover_theme {
                "配色：跟随封面".into()
            } else {
                "配色：跟随配置".into()
            };
        }
        KeyCode::Char('a') => {
            // 把歌曲表里选中的歌加到队列末尾
            if let Some(song) = app.songs.get(app.song_index()).cloned() {
                let name = song.name.clone();
                app.queue_push(song);
                app.status = format!("已加入播放列表：{name}（共 {} 首）", app.queue.len());
            } else {
                app.status = "没有可加入的歌".into();
            }
        }
        KeyCode::Char('d') => {
            if app.view == View::Queue {
                match app.queue_remove() {
                    Some(s) => app.status = format!("已从播放列表移除：{}", s.name),
                    None => app.status = "播放列表是空的".into(),
                }
            } else {
                app.status = "d 只在播放列表视图（2）里生效".into();
            }
        }
        KeyCode::Char('f') => toggle_like(ctl, app),
        KeyCode::Char('J') => {
            if app.queue_move(1) {
                app.status = "播放列表：下移一首（J/K 可调顺序）".into();
            }
        }
        KeyCode::Char('K') => {
            if app.queue_move(-1) {
                app.status = "播放列表：上移一首（J/K 可调顺序）".into();
            }
        }
        KeyCode::Char('e') => {
            // 插到"下一首"：不动正在播的这首
            if let Some(song) = app.songs.get(app.song_index()).cloned() {
                let name = song.name.clone();
                let at = app.queue_play_next(song);
                app.sync_queue_cursor();
                app.status = format!("已插入到下一首（第 {} 位）：{name}", at + 1);
            } else {
                app.status = "没有选中的歌".into();
            }
        }
        KeyCode::Char('g') => {
            // 看这位歌手的歌：把搜索框预填成歌手名
            let who = app
                .now
                .as_ref()
                .map(|s| s.singer.clone())
                .or_else(|| app.songs.get(app.song_index()).map(|s| s.singer.clone()))
                .unwrap_or_default();
            if who.is_empty() {
                app.status = "拿不到歌手名".into();
            } else {
                app.input = Some(who.clone());
                app.status = format!("已填入「{who}」：按 Enter 搜这位歌手的歌，Esc 取消");
            }
        }
        KeyCode::Char('m') => {
            app.mode = app.mode.next();
            app.status = format!("播放模式：{}", app.mode.label());
        }
        KeyCode::Char('n') => next_track(ctl, app, true),
        KeyCode::Char('p') => next_track(ctl, app, false),
        KeyCode::Char(']') => {
            if app.view == View::Lyrics {
                app.lyric_offset = app.lyric_offset.saturating_add(5);
            } else {
                next_track(ctl, app, true);
            }
        }
        KeyCode::Char('[') => {
            if app.view == View::Lyrics {
                app.lyric_offset = app.lyric_offset.saturating_sub(5);
            } else {
                next_track(ctl, app, false);
            }
        }
        KeyCode::Char('+') | KeyCode::Char('=') => volume(ctl, app, 5.0),
        KeyCode::Char('-') | KeyCode::Char('_') => volume(ctl, app, -5.0),
        KeyCode::Char(' ') => {
            // 启动时恢复的只是界面状态（mpv 还没装载）：先按上次的位置起播
            if !ctl.file_loaded {
                if let Some(song) = app.now.clone() {
                    play_song(ctl, app, song);
                    return;
                }
            }
            match ctl.mpv.toggle_pause() {
                Ok(_) => app.status = "暂停/继续".into(),
                Err(e) => app.status = format!("播放控制失败: {e}"),
            }
        }
        KeyCode::Char('s') => {
            let _ = ctl.mpv.stop();
            app.now = None;
            app.lyric.clear();
            app.pos = 0.0;
            app.dur = 0.0;
            app.status = "已停止".into();
        }
        KeyCode::Enter => {
            if app.focus == Focus::Sources {
                enter_item(ctl, app);
            } else {
                play_selected(ctl, app);
            }
        }
        KeyCode::Backspace | KeyCode::Char('h') if app.levels.len() > 1 => go_back(app),
        _ => {}
    }
}

/// 鼠标：点选面板/条目、滚轮上下移动
fn handle_mouse(ctl: &mut Ctl, app: &mut App, m: crossterm::event::MouseEvent) {
    use crossterm::event::{MouseButton, MouseEventKind};
    let (x, y) = (m.column, m.row);

    // 滚轮：光标在哪个面板就移动哪个面板的选择
    if matches!(
        m.kind,
        MouseEventKind::ScrollUp | MouseEventKind::ScrollDown
    ) {
        let down = matches!(m.kind, MouseEventKind::ScrollDown);
        if app.view == View::Main {
            if app.hit.row_in(app.hit.sources, x, y, 1).is_some() {
                app.focus = Focus::Sources;
                if down {
                    app.move_down();
                } else {
                    app.move_up();
                }
                ctl.moved_at = Instant::now();
                return;
            }
            if app.hit.row_in(app.hit.songs, x, y, 2).is_some() {
                app.focus = Focus::Songs;
                if down {
                    app.move_down();
                } else {
                    app.move_up();
                }
                return;
            }
        } else if app.view == View::Queue && app.hit.row_in(app.hit.queue, x, y, 2).is_some() {
            let n = app.queue.len();
            if n > 0 {
                let i = app.queue_state.selected().unwrap_or(0);
                let next = if down { (i + 1) % n } else { (i + n - 1) % n };
                app.queue_state.select(Some(next));
            }
        }
        return;
    }

    if !matches!(m.kind, MouseEventKind::Down(MouseButton::Left)) {
        return;
    }

    match app.view {
        View::Main => {
            // 点来源：选中该项（分区标题行不可选）
            if let Some(row) = app.hit.row_in(app.hit.sources, x, y, 1) {
                app.focus = Focus::Sources;
                let mut hit_folder = false;
                if let Some(lv) = app.levels.last_mut() {
                    let idx = lv.state.offset() + row;
                    if lv.rows.get(idx).and_then(|r| *r).is_some() {
                        lv.state.select(Some(idx));
                        ctl.moved_at = Instant::now(); // 让右栏跟着刷新
                        hit_folder = lv
                            .cur()
                            .map(|i| i.kind == app::Kind::Folder)
                            .unwrap_or(false);
                    }
                }
                // 点文件夹就直接展开（内容在下一层，不展开的话右栏永远是空的）
                if hit_folder {
                    enter_item(ctl, app);
                }
                return;
            }
            // 点歌曲：选中该行（过滤状态下按可见行算）
            if let Some(row) = app.hit.row_in(app.hit.songs, x, y, 2) {
                app.focus = Focus::Songs;
                let n = app.vis_len();
                if n > 0 {
                    let vis = (app.song_state.offset() + row).min(n - 1);
                    app.song_state.select(Some(vis));
                }
                return;
            }
            // 点播放条：暂停/继续
            if app.hit.row_in(app.hit.player, x, y, 0).is_some() {
                let paused = app.paused;
                if let Err(e) = ctl.mpv.set_pause(!paused) {
                    app.status = format!("暂停失败: {e}");
                } else {
                    app.paused = !paused;
                }
            }
        }
        View::Queue => {
            if let Some(row) = app.hit.row_in(app.hit.queue, x, y, 2) {
                let n = app.queue.len();
                if n > 0 {
                    let idx = (app.queue_state.offset() + row).min(n - 1);
                    app.queue_state.select(Some(idx));
                }
            }
        }
        _ => {}
    }
}

/// 要歌：命中缓存就直接出，否则丢给后台线程（不阻塞、不抢焦点）
fn request_songs(ctl: &mut Ctl, app: &mut App, focus_songs: bool) {
    if app.cur_kind() != Some(app::Kind::Songs) {
        return; // 文件夹节点没有歌，内容在下一层
    }
    let id = app.cur_source_id();
    if id == "__empty__" {
        app.status = "这里还没有内容".to_string();
        return;
    }
    // 猜你喜欢是电台流：一次一批 5 首、播完续批，不循环旧批次
    if id == "songs:guess" {
        if focus_songs {
            app.focus = Focus::Songs;
        }
        // 这一批已经有了：直接复用，不重新取（来回切来源不该重取、更不该打断正在播的歌）
        if !app.guess_cache.is_empty() {
            app.restore_guess();
            app.status = format!("猜你喜欢：这批 {} 首（继续当前播放）", app.songs.len());
            return;
        }
        request_guess(ctl, app, true);
        return;
    }
    let ttl = if id == "songs:daily" {
        Duration::from_secs(60) // 每日30首每天变，别缓存太久
    } else {
        Duration::from_secs(600)
    };
    if let Some((songs, at)) = ctl.cache.get(&id) {
        if at.elapsed() < ttl {
            let songs = songs.clone();
            let n = songs.len();
            app.loaded_source_id = id;
            app.loaded_source_name = app.cur_source_name();
            app.set_songs(songs);
            app.status = format!("{}：{n} 首", app.cur_source_name());
            if focus_songs {
                app.focus = Focus::Songs;
            }
            return;
        }
    }
    let name = app.cur_source_name();
    app.loading = Some(name.clone());
    app.status = format!("加载 {name}…");
    app.loaded_source_name = name.clone();
    if focus_songs {
        app.focus = Focus::Songs;
    }
    ctl.loading = Some(id.clone());
    let tx = ctl.load_tx.clone();
    let port = ctl.be.port();
    let node_name = name.clone();
    let path = format!("/list/{id}?limit=50");
    std::thread::spawn(move || {
        let res = backend::fetch_songs(port, &path);
        let _ = tx.send(LoadMsg::Songs(id, node_name, res));
    });
}

/// 起播后后台拉封面（下载 + 解码 + 渲染成半块字符，不卡界面）
fn fetch_cover(ctl: &mut Ctl, song: &crate::backend::Song) {
    // 已经是这首的封面就不重拉
    if ctl.last_cover_mid.as_deref() == Some(song.mid.as_str()) {
        return;
    }
    ctl.last_cover_mid = Some(song.mid.clone());
    let url = song.cover.clone();
    if url.is_empty() {
        return;
    }
    let mid = song.mid.clone();
    let tx = ctl.load_tx.clone();
    // 终端尺寸给个常见值；界面会按实际空间裁
    std::thread::spawn(move || {
        if let Ok(r) = cover::render(&url, 44, 22) {
            let _ = tx.send(LoadMsg::Cover(app::CoverData {
                mid,
                lines: r.lines,
                accent: r.accent,
                img: r.img,
            }));
        }
    });
}

/// 预排下一首：后台把地址取好，主循环 append 进 mpv 播放列表（上一首放完自动接上，无缝）
fn preload_next(ctl: &mut Ctl, app: &App) {
    let Some(idx) = app.upcoming(rand_u64() as usize) else {
        return;
    };
    let song = {
        let (list, _) = app.playing_list();
        match list.get(idx) {
            Some(s) => s.clone(),
            None => return,
        }
    };
    let tx = ctl.load_tx.clone();
    let port = ctl.be.port();
    let quality = ctl.quality.clone();
    std::thread::spawn(move || {
        if let Ok((_, url, _)) = backend::play_url_on(port, &song.mid, &quality) {
            let _ = tx.send(LoadMsg::Preload(song, idx, url));
        }
    });
}

/// 猜你喜欢是否需要等待当前请求或失败后的重试冷却。
fn guess_request_blocked(
    loading: Option<&str>,
    retry_after: Option<Instant>,
    now: Instant,
) -> bool {
    loading == Some("songs:guess") || retry_after.is_some_and(|retry_at| now < retry_at)
}

/// 取下一批 5 首猜你喜欢（后台）；first=true 表示本次运行首次进入该来源。
fn request_guess(ctl: &mut Ctl, app: &mut App, first: bool) {
    // EOF 在请求完成前会持续为真；所有批次都必须标记 in-flight，避免并发消耗后端批次。
    if guess_request_blocked(
        ctl.loading.as_deref(),
        ctl.guess_retry_after,
        Instant::now(),
    ) {
        return;
    }
    ctl.guess_retry_after = None;
    if !first {
        ctl.guess_play_pending = true;
    }
    app.loading = Some("猜你喜欢".to_string());
    if first {
        app.status = "猜你喜欢：取歌中…".into();
    } else {
        app.status = "猜你喜欢：这一批听完了，再取 5 首…".into();
    }
    let seen = guess_seen(app);
    let tx = ctl.load_tx.clone();
    let port = ctl.be.port();
    ctl.loading = Some("songs:guess".to_string());
    std::thread::spawn(move || {
        let result = backend::fetch_next_guess(port, &seen, 5).and_then(|batch| {
            if batch.is_empty() {
                Err("后端没有返回新歌".to_string())
            } else {
                Ok(batch)
            }
        });
        let _ = tx.send(LoadMsg::Guess(result, first));
    });
}

/// 客户端已持有的猜你喜欢 mid（交给后端去重）
fn guess_seen(app: &App) -> String {
    session::guess_seen(app)
}

/// 拉「我喜欢」的 mid 集合（后台；用来显示 ♥ 和判断加/取消）
fn request_liked(ctl: &mut Ctl) {
    let tx = ctl.load_tx.clone();
    let port = ctl.be.port();
    std::thread::spawn(move || {
        let mids = backend::fetch_songs(port, "/list/songs:favs?limit=1000")
            .map(|v| v.into_iter().map(|s| s.mid).collect::<Vec<_>>())
            .unwrap_or_default();
        let _ = tx.send(LoadMsg::Liked(mids));
    });
}

/// 展开文件夹（同样走后台线程）
fn request_menu(ctl: &mut Ctl, app: &mut App, node: String, title: String) {
    app.loading = Some(title.clone());
    app.status = format!("展开 {title}…");
    ctl.loading = Some(node.clone());
    let tx = ctl.load_tx.clone();
    let port = ctl.be.port();
    std::thread::spawn(move || {
        let res = backend::fetch_json(port, &format!("/children?node={node}"))
            .map(|v| parse_items(&v["items"]));
        let _ = tx.send(LoadMsg::Menu(node, title, res));
    });
}

fn play_selected(ctl: &mut Ctl, app: &mut App) {
    play_at(ctl, app, app.song_index());
}

/// 真正取地址并交给 mpv（队列/列表都走这里）
fn play_song(ctl: &mut Ctl, app: &mut App, song: crate::backend::Song) {
    app.status = format!("取播放地址: {} …", song.name);
    let resume = ctl
        .resume
        .clone()
        .filter(|(mid, pos)| *mid == song.mid && *pos > 1.0);
    match ctl.be.play_url(&song.mid, &ctl.quality) {
        Ok((q, url, note)) => match ctl.mpv.load(&url) {
            Ok(_) => {
                // keep-open 会在结尾暂停；换文件后必须显式取消暂停，否则"跳了但不播"
                let _ = ctl.mpv.set_pause(false);
                app.paused = false;
                ctl.last_load = Some(Instant::now());
                app.quality = q;
                app.lyric.clear();
                app.pos = 0.0;
                app.dur = song.duration as f64;
                app.paused = false;
                app.now = Some(song.clone());
                ctl.file_loaded = true;
                ctl.pending_lyric = Some(song.mid.clone());
                fetch_cover(ctl, &song);
                if let Some((_, pos)) = resume {
                    let _ = ctl.mpv.seek_abs(pos); // mpv 会把定位排队执行
                    ctl.resume = None; // 只续一次，避免每次都跳
                    app.status = format!("从 {} 续播", backend::fmt_time(pos));
                } else {
                    ctl.last_pos = 0.0;
                    ctl.pending = None;
                    ctl.last_pl_pos = 0; // loadfile replace 后播放列表重置
                    preload_next(ctl, app);
                    app.status = match note {
                        Some(n) => n, // 档位降了要说清楚，但不拦着听
                        None => "播放中".into(),
                    };
                }
            }
            Err(e) => app.status = format!("播放失败: {e}"),
        },
        Err(e) => {
            let who = if app.logged_in {
                if app.account.is_empty() {
                    "账号已登录".to_string()
                } else {
                    format!("账号 {} 已登录", app.account)
                }
            } else {
                "未登录（按 L 扫码）".to_string()
            };
            app.status = if e.contains("没有可用播放地址") {
                format!("{e} · {who} · 可换音质(-q hq)或换一首")
            } else {
                format!("取地址失败: {e}")
            };
        }
    }
}

/// 收藏 / 取消收藏（f）
fn toggle_like(ctl: &mut Ctl, app: &mut App) {
    let song = app.like_target();
    let Some(song) = song else {
        app.status = "没有选中的歌".into();
        return;
    };
    // 已是红心 → 取消；否则加红心（进「我喜欢」）。跟 QQ 一样是切换，不是只能加。
    let liked_now = app.is_liked(&song.mid);
    let (on, after) = App::like_request(liked_now);
    match ctl.be.get_json(&format!(
        "/like?id={}&type={}&on={on}",
        song.id,
        song.song_type.max(1)
    )) {
        Ok(v) => {
            let ok = v.get("ok").and_then(|x| x.as_bool()).unwrap_or(false);
            if ok {
                if after {
                    app.liked.insert(song.mid.clone());
                } else {
                    app.liked.remove(&song.mid);
                }
                app.status = if after {
                    format!("已加红心 →「我喜欢」：{}", song.name)
                } else {
                    format!("已取消红心：{}", song.name)
                };
                app.like_intent = Some((song.mid.clone(), after)); // 稍后与服务端核对
                ctl.recheck_liked_at = Some(Instant::now());
                if app.cur_source_id() == "songs:favs" || app.cur_source_id() == "pl:3892963" {
                    let id = app.cur_source_id();
                    ctl.cache.remove(&id);
                    request_songs(ctl, app, false);
                }
            } else {
                app.status = format!("红心操作未成功：{}", song.name);
            }
        }
        Err(e) => app.status = format!("红心操作失败: {e}"),
    }
}

/// 播放列表里的第 idx 首
fn play_at(ctl: &mut Ctl, app: &mut App, idx: usize) {
    if app.songs.is_empty() {
        app.status = "列表是空的".into();
        return;
    }
    let idx = idx.min(app.songs.len() - 1);
    app.song_state.select(Some(idx));
    let Some(song) = app.songs.get(idx).cloned() else {
        return;
    };
    app.playback_source_id = app.cur_source_id();
    // 从列表里点播 = 用整个列表建队列，当前位置就是刚点的这首
    let songs = app.songs.clone();
    app.queue_from(&songs, idx);
    play_song(ctl, app, song);
}

/// 下一首 / 上一首（按播放模式）
fn next_track(ctl: &mut Ctl, app: &mut App, forward: bool) {
    // 猜你喜欢是流：这批听完了就取下一批（不回头重复），批内正常前进
    if forward && app.guess_batch_exhausted() {
        request_guess(ctl, app, false);
        return;
    }
    // 有队列就以队列为准（播放模式的推进作用在队列上）
    let (list, cur) = {
        let (l, c) = app.playing_list();
        (l.to_vec(), c)
    };
    if list.is_empty() {
        return;
    }
    let rng = rand_u64() as usize;
    let idx = if forward {
        app::next_index(app.mode, cur, list.len(), rng)
    } else {
        app::prev_index(app.mode, cur, list.len(), rng)
    };
    let song = list[idx].clone();
    if app.has_queue() {
        app.queue_pos = idx;
        app.sync_queue_cursor();
    }
    play_song(ctl, app, song);
}

/// 快进 / 快退（相对秒数）
fn seek(ctl: &mut Ctl, app: &mut App, secs: f64) {
    if app.now.is_none() {
        app.status = "当前没有在播放".into();
        return;
    }
    match ctl.mpv.seek(secs) {
        Ok(_) => {
            app.pos = (app.pos + secs).max(0.0);
            app.status = format!(
                "{} {} 秒",
                if secs >= 0.0 { "快进" } else { "快退" },
                secs.abs() as i64
            );
        }
        Err(e) => app.status = format!("跳转失败: {e}"),
    }
}

/// 音量 ±
fn volume(ctl: &mut Ctl, app: &mut App, delta: f64) {
    match ctl.mpv.add_volume(delta) {
        Ok(_) => {
            app.volume = ctl.mpv.get_volume().round() as i64;
            app.status = format!("音量 {}", app.volume);
        }
        Err(e) => app.status = format!("调音量失败: {e}"),
    }
}

/// 把后端返回的节点数组解析成菜单项
fn parse_items(v: &serde_json::Value) -> Vec<app::MenuItem> {
    v.as_array()
        .map(|arr| {
            arr.iter()
                .filter_map(|it| {
                    let id = it.get("id")?.as_str()?.to_string();
                    let name = it.get("name")?.as_str()?.to_string();
                    if name.is_empty() {
                        return None;
                    }
                    let kind = match it.get("kind").and_then(|k| k.as_str()) {
                        Some("folder") => app::Kind::Folder,
                        _ => app::Kind::Songs,
                    };
                    Some(app::MenuItem {
                        id,
                        name,
                        kind,
                        group: it
                            .get("group")
                            .and_then(|g| g.as_str())
                            .map(|g| g.to_string()),
                        count: it.get("count").and_then(|c| c.as_u64()).map(|c| c as u32),
                    })
                })
                .collect()
        })
        .unwrap_or_default()
}

/// 载入根（QQ 库结构：推荐 / 我的音乐 / 排行榜 / 歌单）
fn load_root(ctl: &Ctl, app: &mut App) {
    match ctl.be.get_json("/tree") {
        Ok(v) => app.set_level("来源", parse_items(&v)),
        Err(e) => app.status = format!("来源加载失败: {e}"),
    }
}

/// Enter：文件夹进下一级，歌曲节点拉歌
fn enter_item(ctl: &mut Ctl, app: &mut App) {
    let Some(item) = app.cur_item() else {
        return;
    };
    let (id, name, kind) = (item.id.clone(), item.name.clone(), item.kind);
    match kind {
        app::Kind::Folder => request_menu(ctl, app, id, name),
        app::Kind::Songs => request_songs(ctl, app, true),
    }
}

/// 返回上一级（Backspace / h）
/// 把当前状态整理成可存盘的结构
fn snapshot(app: &App, ctl: &Ctl) -> state::State {
    state::State {
        quality: ctl.quality.clone(), // 存"用户要的档位"，不是这次实际拿到的
        volume: app.volume,
        mode: app.mode.key().to_string(),
        song: app.now.clone(),
        playback_source_id: app.playback_source_id.clone(),
        pos: app.pos,
        queue: app.queue.clone(),
        queue_pos: app.queue_pos,
        node_ids: app
            .levels
            .iter()
            .filter_map(|l| l.cur().map(|i| i.id.clone()))
            .collect(),
    }
}

/// 启动时恢复：音量/模式/播放列表/来源路径/断点
/// 启动诊断日志（每次启动覆盖写）
fn diag_reset() {
    let p = state::runtime_dir().join("startup.log");
    let _ = std::fs::write(&p, "lazymusic 启动诊断\n");
}

fn diag(msg: &str) {
    use std::io::Write;
    let p = state::runtime_dir().join("startup.log");
    if let Ok(mut f) = std::fs::OpenOptions::new()
        .create(true)
        .append(true)
        .open(&p)
    {
        let _ = writeln!(f, "{msg}");
    }
}

fn restore_state(ctl: &mut Ctl, app: &mut App) {
    let st = state::load();
    if !st.quality.is_empty() {
        ctl.quality = st.quality.clone();
        app.quality = st.quality.clone();
    }
    if st.volume > 0 {
        app.volume = st.volume;
        let _ = ctl.mpv.set_volume(app.volume as f64);
    }
    if !st.node_ids.is_empty() {
        restore_path(ctl, app, &st.node_ids);
    }
    ctl.resume = session::restore_playback(app, &st);
    if let Some(song) = app.now.clone() {
        // 封面/歌词也补上，播放模式一进去就是完整的
        ctl.pending_lyric = Some(song.mid.clone());
        fetch_cover(ctl, &song);
    }

    // 同步载入当前节点的列表：启动首屏就该是完整的（异步拉会让首屏空白，还会和后续状态竞争）
    if app.songs.is_empty() && app.cur_kind() == Some(app::Kind::Songs) {
        if let Some(id) = app.level().and_then(|l| l.cur()).map(|i| i.id.clone()) {
            let name = app.cur_source_name();
            let t0 = Instant::now();
            let port = ctl.be.port();
            match session::load_initial_songs(app, |node, seen| {
                if node == "songs:guess" {
                    backend::fetch_next_guess(port, seen, 5)
                } else {
                    backend::fetch_songs(port, &format!("/list/{node}?limit=50"))
                }
            }) {
                Ok(songs) => {
                    let n = songs.len();
                    if id != "songs:guess" {
                        ctl.cache.insert(id, (songs, Instant::now()));
                    }
                    diag(&format!(
                        "同步载入「{name}」：{n} 首（{} ms）",
                        t0.elapsed().as_millis()
                    ));
                }
                Err(e) => diag(&format!("同步载入「{name}」失败: {e}")),
            }
        }
    }
}

/// 复位来源面板到上次的位置（ids[0] 是根层选中的节点，之后是要展开的 folder）
fn restore_path(ctl: &mut Ctl, app: &mut App, ids: &[String]) {
    for (i, id) in ids.iter().enumerate() {
        let row = {
            let Some(lv) = app.level() else { break };
            lv.rows
                .iter()
                .position(|r| r.map(|ix| lv.items[ix].id == *id).unwrap_or(false))
        };
        if let Some(row) = row {
            if let Some(lv) = app.level_mut() {
                lv.state.select(Some(row));
            }
        }
        if i + 1 < ids.len() {
            let title = app.cur_source_name();
            if let Ok(v) = ctl.be.get_json(&format!("/children?node={id}")) {
                let items = parse_items(&v["items"]);
                if !items.is_empty() {
                    app.push_level(title, items);
                }
            }
        }
    }
}

/// 拉一次账号信息（昵称/会员），界面上要常显
fn refresh_account(ctl: &Ctl, app: &mut App) {
    if let Ok(v) = ctl.be.get_json("/state") {
        app.logged_in = v
            .get("logged_in")
            .and_then(|x| x.as_bool())
            .unwrap_or(false);
        app.account = v
            .get("nick")
            .and_then(|x| x.as_str())
            .unwrap_or("")
            .to_string();
        if app.account.is_empty() {
            app.account = v
                .get("musicid")
                .map(|m| format!("musicid {m}"))
                .unwrap_or_default();
        }
        app.svip = v.get("svip").and_then(|x| x.as_u64()).unwrap_or(0) > 0;
    }
}

/// Esc 该干什么：有上级就先返回，其次关浮层，再其次回主视图
#[derive(Debug, PartialEq, Clone, Copy)]
enum EscAction {
    Back,
    CloseOverlay,
    ToMain,
    Ignore,
}

fn esc_action(levels: usize, help: bool, has_qr: bool, view: View) -> EscAction {
    if levels > 1 {
        EscAction::Back
    } else if help || has_qr {
        EscAction::CloseOverlay
    } else if view != View::Main {
        EscAction::ToMain
    } else {
        EscAction::Ignore
    }
}

fn go_back(app: &mut App) {
    if app.pop_level() {
        app.status = format!("返回：{}", app.breadcrumb());
    } else {
        app.status = "已在最外层".into();
    }
}

/// 便宜的伪随机（随机播放用，不引 rand 依赖）
fn rand_u64() -> u64 {
    use std::time::{SystemTime, UNIX_EPOCH};
    let nanos = SystemTime::now()
        .duration_since(UNIX_EPOCH)
        .map(|d| d.as_nanos() as u64)
        .unwrap_or(0);
    let mut x = nanos ^ 0x9E37_79B9_7F4A_7C15;
    x ^= x << 13;
    x ^= x >> 7;
    x ^= x << 17;
    x
}

fn start_login(ctl: &mut Ctl, app: &mut App) {
    app.status = "正在获取二维码…".into();
    app.login_done = false;
    app.qr_remaining = None;
    ctl.login_done_at = None;
    match ctl.be.login_qr() {
        Ok(v) => {
            // 二维码内容交给 TUI 直接画出来（不再让用户去开 PNG）
            app.qr_data = v
                .get("qr_text")
                .and_then(|x| x.as_str())
                .filter(|s| !s.is_empty())
                .map(|s| s.to_string());
            let png = v.get("qr_png").and_then(|x| x.as_str()).unwrap_or("");
            app.status = if app.qr_data.is_some() {
                "请用手机 QQ音乐 APP 扫下面的二维码".into()
            } else {
                format!("没拿到二维码内容，可用图片: {png}")
            };
            ctl.login_pending = Some(Instant::now());
            ctl.last_login_poll = Instant::now();
        }
        Err(e) => app.status = format!("获取二维码失败: {e}"),
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn terminal_setup_delimits_paste_before_shortcut_dispatch() {
        let source = include_str!("main.rs");
        let implementation = source.split("#[cfg(test)]").next().unwrap();
        assert!(
            implementation.contains("EnableBracketedPaste"),
            "Ctrl+V payloads must be bracketed instead of becoming individual shortcuts"
        );
        assert!(implementation.contains("DisableBracketedPaste"));
        assert!(implementation.contains("Event::Paste"));
    }

    #[test]
    fn guess_requests_are_blocked_while_in_flight_or_in_backoff() {
        let now = Instant::now();
        assert!(guess_request_blocked(Some("songs:guess"), None, now));
        assert!(!guess_request_blocked(Some("songs:daily"), None, now));
        assert!(guess_request_blocked(
            None,
            Some(now + Duration::from_secs(1)),
            now
        ));
        assert!(!guess_request_blocked(
            None,
            Some(now - Duration::from_secs(1)),
            now
        ));
    }

    #[test]
    fn esc_returns_from_sub_level_first() {
        assert_eq!(esc_action(3, false, false, View::Main), EscAction::Back);
        assert_eq!(
            esc_action(2, true, false, View::Queue),
            EscAction::Back,
            "有上级时优先返回"
        );
        assert_eq!(
            esc_action(1, true, false, View::Main),
            EscAction::CloseOverlay
        );
        assert_eq!(
            esc_action(1, false, true, View::Lyrics),
            EscAction::CloseOverlay
        );
        assert_eq!(esc_action(1, false, false, View::Queue), EscAction::ToMain);
        assert_eq!(esc_action(1, false, false, View::Main), EscAction::Ignore);
    }
}
