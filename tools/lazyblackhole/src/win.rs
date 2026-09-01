//! win — Windows 平台层：
//! 普通 WS_POPUP+TOPMOST 窗口 + SetWindowRgn 圆形裁剪 + D3D11 测地线渲染。
//!
//! 实时捕获架构（对齐 XboxNahida/ghostty-blackhole-main 的效果）：
//! - DXGI Desktop Duplication 实时抓取本显示器合成帧（GPU 纹理直通，无 CPU 拷贝）
//! - SetWindowDisplayAffinity(WDA_EXCLUDEFROMCAPTURE)：黑洞窗口自身不进捕获画面
//!   → shader 弯曲的是"没有黑洞的活桌面"，根治自反馈吞噬
//! - 捕获失败/ACCESS_LOST 自动回退启动快照（保证黑洞永远有画面）
//!
//! 布局：
//! - 窗口 = 以黑洞为中心的正方形（边长 2R，R = 4.8rs，clamp 到屏幕）
//! - SetWindowRgn 内切椭圆 → 窗口只显示圆形区域，圆外桌面正常交互
//! - shader 采样整个显示器纹理，坐标 = 窗口像素 + 窗口在屏幕上的偏移
//! - ESC 全局热键弹窗确认退出；右键点击窗口直接退出

use windows::{
    core::*,
    Win32::Foundation::*,
    Win32::Graphics::Direct3D11::ID3D11Texture2D,
    Win32::Graphics::Gdi::{
        MONITOR_DEFAULTTONEAREST,
        BitBlt, CreateCompatibleDC, CreateDIBSection, CreateEllipticRgn, DeleteDC, DeleteObject,
        EnumDisplayMonitors, GetDC, MonitorFromWindow, ReleaseDC, SelectObject, SetWindowRgn, BITMAPINFO,
        BITMAPINFOHEADER, BI_RGB, DIB_RGB_COLORS, HBITMAP, HDC, HGDIOBJ, HMONITOR, SRCCOPY,
    },
    Win32::System::LibraryLoader::*,
    Win32::UI::Input::KeyboardAndMouse::{RegisterHotKey, UnregisterHotKey, ReleaseCapture, SetCapture, HOT_KEY_MODIFIERS},
    Win32::UI::WindowsAndMessaging::{SetWindowDisplayAffinity, WDA_EXCLUDEFROMCAPTURE, *},
};

use crate::capture::DxgiCapture;
use crate::config::Config;
use crate::lens;

type Res<T> = std::result::Result<T, String>;

struct Frame {
    gpu: crate::gpu::GpuRenderer,
    /// 实时捕获的桌面纹理（输出到 shader t0）；None = 回退静态快照
    live_tex: Option<ID3D11Texture2D>,
    capture: Option<DxgiCapture>,
    /// DXGI 捕获的输出尺寸（= 显示器全尺寸）
    cap_w: u32,
    cap_h: u32,
    w: usize,
    h: usize,
    hwnd: HWND,
    /// 窗口当前左上角在显示器坐标系的位置（shader 全屏采样用）
    win_x: i32,
    win_y: i32,
    mon_w: i32,
    mon_h: i32,
    /// 所属显示器原点（跨屏切换时更新）
    mon_x: i32,
    mon_y: i32,
    /// 所属显示器索引（跨屏切换时更新）
    mon_idx: usize,
    /// 捕获重建冷却
    retry_at: std::time::Instant,
    /// visible 模式（掩码防自反馈，替代 WDA）
    visible: bool,
    /// 壁纸模式（挂 WorkerW，跳过 TOPMOST/窗口移动）
    wallpaper: bool,
    /// 点击穿透模式（RGN 阴影圆裁剪，黑洞锁定窗口中心）
    clickthrough: bool,
    /// 拖动冻结：进入拖动时的 t（drift 冻结在该时刻的偏移）
    frozen_t: f32,
    prev_dragging: bool,
}

pub fn run() -> Res<()> {
    let mut cfg = Config::load();
    // --screen N：显示器索引（0=主屏，1=第一副屏……）
    let args: Vec<String> = std::env::args().collect();
    let mut monitor_index = 0usize;
    for (i, a) in args.iter().enumerate() {
        if a == "--screen" {
            if let Some(v) = args.get(i + 1) {
                monitor_index = v.parse().unwrap_or(0);
            }
        }
    }
    cfg.monitor = Some(monitor_index);
    CURRENT_MON_INDEX.store(monitor_index as i32, std::sync::atomic::Ordering::Relaxed);
    // --visible：WDA 排除关闭 + 启动快照掩码防自反馈 → 黑洞对远程桌面/截屏可见
    let visible = args.iter().any(|a| a == "--visible");
    // --wallpaper：挂壁模式——窗口 SetParent 到 WorkerW 壁纸层，
    // 位于所有窗口/图标之下：机制上无"窗口边"（内容在壁纸之上直接合成），
    // 但会被普通窗口盖住。退出走 Ctrl+Alt+B。
    let wallpaper = args.iter().any(|a| a == "--wallpaper");
    // 点击穿透（默认开启，--no-clickthrough 关闭）：RGN 核心圆
    // 圆外穿透/圆内可拖可右键
    let clickthrough = !args.iter().any(|a| a == "--no-clickthrough") && cfg.clickthrough;

    unsafe {
        let hinstance = GetModuleHandleW(None).map_err(|e| e.to_string())?;

        let class_name = w!("LazyBlackholeWnd");

        let wc = WNDCLASSW {
            lpfnWndProc: Some(wnd_proc),
            hInstance: hinstance.into(),
            lpszClassName: class_name,
            ..Default::default()
        };
        let atom = RegisterClassW(&wc);
        if atom == 0 {
            return Err(format!("RegisterClassW 失败: {:?}", Error::from_win32()));
        }

        // 枚举显示器
        let mut monitors: Vec<RECT> = Vec::new();
        let _ = EnumDisplayMonitors(
            None,
            None,
            Some(monitor_enum_proc),
            LPARAM(&mut monitors as *mut _ as isize),
        );
        if monitors.is_empty() {
            return Err("未找到任何显示器".into());
        }
        let mon = monitors
            .get(cfg.monitor.unwrap_or(0))
            .copied()
            .unwrap_or(monitors[0]);
        let virtual_layout = if cfg.display_mode == 2 {
            Some(crate::desktop_layout::VirtualDesktopLayout::new(
                monitors
                    .iter()
                    .map(|r| crate::desktop_layout::DesktopRect::new(r.left, r.top, r.right, r.bottom))
                    .collect(),
            ))
        } else {
            None
        };
        let (mon_x, mon_y, mon_w, mon_h) = match cfg.display_mode {
            1 if monitors.len() > 1 => {
                let r = monitors[1];
                (r.left, r.top, (r.right - r.left) as usize, (r.bottom - r.top) as usize)
            }
            2 => {
                let layout = virtual_layout.as_ref().expect("virtual layout");
                let (x, y) = layout.origin();
                let (w, h) = layout.size();
                (x, y, w as usize, h as usize)
            }
            _ => (mon.left, mon.top, (mon.right - mon.left) as usize, (mon.bottom - mon.top) as usize),
        };

        // 方形小窗：边长 = 14rh（半径 7rh = 完整弯曲衰减窗，窗边处弯曲残余
        // exp(-7.84)≈0.04% → 内容与原样桌面逐像素一致，无边可见）。
        // 全分辨率 1:1 渲染（无拉伸糊化）；整窗可拖动；不挡屏幕其余区域。
        let rh = cfg.hole_radius * mon_h as f32; // 阴影半径（物理像素）
        let w = (((rh * 14.0) * cfg.win_scale) as usize)
            .min(mon_w)
            .min(mon_h)
            .max(160);
        let h = w;
        let init_x = mon_x + ((mon_w - w) / 2) as i32;
        let init_y = mon_y + ((mon_h - h) / 2) as i32;

        // 注意：不要加 WS_EX_TRANSPARENT —— 实测它会破坏 DWM 对 DX swapchain
        // 内容的合成（窗口显示为纯黑 backbuffer），鼠标穿透改由 RGN 圆外区域保证
        let (wp_x, wp_y, wp_w, wp_h, ex_style, style) = if wallpaper {
            // 挂壁：窗口 = 整个显示器，普通 popup（不 TOPMOST——要垫底）
            (mon_x, mon_y, mon_w as i32, mon_h as i32, WS_EX_TOOLWINDOW, WS_POPUP)
        } else {
            (init_x, init_y, w as i32, h as i32,
             WS_EX_NOACTIVATE | WS_EX_TOPMOST | WS_EX_TOOLWINDOW | WS_EX_TRANSPARENT,
             WS_POPUP)
        };
        let hwnd = CreateWindowExW(
            ex_style,
            class_name,
            w!("lazyblackhole"),
            style,
            wp_x,
            wp_y,
            wp_w,
            wp_h,
            None,
            None,
            hinstance,
            None,
        )
        .map_err(|e| format!("CreateWindowExW: {e}"))?;

        if wallpaper {
            match attach_wallpaper(hwnd) {
                Ok(parent) => eprintln!("[lazyblackhole] 壁纸模式挂载成功 parent={parent:?}"),
                Err(e) => eprintln!("[lazyblackhole] 壁纸挂载失败（继续普通模式）: {e}"),
            }
        }

        // 不用 RGN：方形窗口四边处弯曲已衰减到 0.2%（内容=原样桌面），
        // 窗口边不可见；RGN 圆边的 DWM AA 混合在动态桌面上会产生 1 帧延迟感
        // （这才是"整圆细线"的来源），矩形边无此问题

        if clickthrough {
            // GL 参考配方：TRANSPARENT 创建时带上（此时窗口隐藏无影响）；
            // 渲染首帧完成后再加 LAYERED + SLWA(255)——layered+TRANSPARENT
            // 组合=整窗鼠标穿透；SLWA 路径下窗口的 GDI 绘制内容正常合成
            // （D3D swapchain present 不走 layered 重定向，所以 clickthrough
            //   的呈现改为 readback + SetDIBitsToDevice，见 render_one）
            eprintln!("[lazyblackhole] clickthrough 模式：GL 配方（TRANSPARENT+LAYERED+SLWA+GDI 呈现）");
        }

        // 去掉 DWM 圆边描边（Win11 给 topmost RGN 窗口画的系统边框色——
        // 就是黑洞外围那条 5px 亮灰"分界线"）
        {
            use windows::Win32::Graphics::Dwm::{DwmSetWindowAttribute, DWMWA_BORDER_COLOR};
            let none_color: u32 = 0xFFFF_FFFE; // DWMWA_COLOR_NONE
            let _ = DwmSetWindowAttribute(
                hwnd,
                DWMWA_BORDER_COLOR,
                &none_color as *const u32 as *mut core::ffi::c_void,
                4,
            );
            // 同时关闭 Win11 圆角（RGN 已是圆，圆角叠加会二次裁剪）
            const DWMWA_WINDOW_CORNER_PREFERENCE: windows::Win32::Graphics::Dwm::DWMWINDOWATTRIBUTE =
                windows::Win32::Graphics::Dwm::DWMWINDOWATTRIBUTE(33);
            const DWMWCP_DONOTROUND: u32 = 1;
            let pref: u32 = DWMWCP_DONOTROUND;
            let _ = DwmSetWindowAttribute(
                hwnd,
                DWMWA_WINDOW_CORNER_PREFERENCE,
                &pref as *const u32 as *mut core::ffi::c_void,
                4,
            );
        }

        // visible 模式：窗口显示**前**拍干净桌面快照（掩码用，防自反馈）
        let vis_snapshot: Vec<u8> = if visible {
            take_initial_snapshot(mon_x, mon_y, mon_w, mon_h)
        } else {
            Vec::new()
        };

        // ESC 全局热键（穿透窗口收不到键盘）；失败不致命——右键窗口仍可退出
        const HOTKEY_ESC: i32 = 1;
const HOTKEY_QUIT: i32 = 2; // Ctrl+Alt+B
        let hotkey_ok = false; // ESC 全局热键已移除（右键菜单提供退出）
        // Ctrl+Alt+B 退出（鼠标全穿透后的备用退出方式，参考项目同款快捷键）
        let _ = RegisterHotKey(hwnd, HOTKEY_QUIT, HOT_KEY_MODIFIERS(0x2 | 0x1), 0x42u32); // 0x42 = B
        let _ = hotkey_ok;

        CURRENT_HMON.store(
            MonitorFromWindow(hwnd, MONITOR_DEFAULTTONEAREST).0 as isize,
            std::sync::atomic::Ordering::Relaxed,
        );
        MAIN_HWND.store(hwnd.0 as isize, std::sync::atomic::Ordering::Relaxed);
        let _ = ShowWindow(hwnd, SW_SHOW);
        let _ = SetWindowPos(
            hwnd,
            HWND_TOPMOST,
            0,
            0,
            0,
            0,
            SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE,
        );

        // 系统托盘图标：黑洞窗口本身不接收鼠标事件（整窗穿透），
        // 所有交互（右键菜单/暂停/预设/退出）挂在托盘图标上
        if !wallpaper {
            create_tray_icon(hwnd);
            // Ctrl+左键拖动钩子：唯一能移动黑洞的手势，普通点击继续穿透
            install_ctrl_drag_hook();
        }

        // GPU 渲染器
        let ss: u32 = 1; // 1:1 渲染
        let mut gpu = crate::gpu::GpuRenderer::new(hwnd, w as u32, h as u32)?; // 1:1 渲染（边缘无缝的关键）
        gpu.install_shaders(include_bytes!("vertex.hlsl"), include_bytes!("pixel.hlsl"))?;

        // 关键：把自己从捕获中排除 → DXGI 抓到的是"没有黑洞的桌面"（根治自反馈）
        // --visible 模式：不排除（远程/截屏可见），改用快照圆掩码防自反馈
        if !visible {
            let _ = SetWindowDisplayAffinity(hwnd, WDA_EXCLUDEFROMCAPTURE);
        }

        // 实时捕获：Desktop Duplication（GPU 直通）
        // 需要 GPU 纹理：捕获帧 CopyResource 进 live_tex，shader 直接采样
        let mut capture =
            DxgiCapture::new(&gpu.device, monitor_index, mon_w as u32, mon_h as u32)
                .map_err(|e| eprintln!("[lazyblackhole] DxgiCapture::new 失败: {e}")).ok();

        // 捕获目标纹理 = 显示器全尺寸（shader 用全屏 UV 采样）
        let live_tex = capture.as_ref().map(|_| {
            gpu.create_texture(mon_w as u32, mon_h as u32)
                .expect("创建捕获纹理失败")
        });
        eprintln!(
            "[lazyblackhole] capture geometry origin=({}, {}) size={}x{} mode={}",
            mon_x, mon_y, mon_w, mon_h, cfg.display_mode
        );

        // 先填一张初始快照（捕获第一帧到来之前不至于全黑）
        if let Some(tex) = &live_tex {
            let snapshot = take_initial_snapshot(mon_x, mon_y, mon_w, mon_h);
            gpu.upload_texture(tex, &snapshot, mon_w as u32, mon_h as u32);
        }
        // 同时把静态快照上传为初始 live_tex 内容（等价效果）
        gpu.set_capture_source(live_tex.clone());

        // visible 模式：掩码纹理 t1
        let mask_tex = if visible {
            let t = gpu
                .create_texture(mon_w as u32, mon_h as u32)
                .expect("创建掩码纹理失败");
            gpu.upload_texture(&t, &vis_snapshot, mon_w as u32, mon_h as u32);
            gpu.set_mask_source(Some(t.clone())).ok();
            Some(t)
        } else {
            None
        };

        let frame = Frame {
            gpu,
            live_tex,
            capture,
            cap_w: mon_w as u32,
            cap_h: mon_h as u32,
            w,
            h,
            hwnd,
            win_x: init_x,
            win_y: init_y,
            mon_w: mon_w as i32,
            mon_h: mon_h as i32,
            mon_x,
            mon_y,
            mon_idx: monitor_index,
            retry_at: std::time::Instant::now(),
            visible,
            wallpaper,
            clickthrough,
            frozen_t: 0.0,
            prev_dragging: false,
        };

        let frame_dur = std::time::Duration::from_millis((1000.0 / cfg.fps as f64).max(1.0) as u64);
        let mut msg = MSG::default();
        let start = std::time::Instant::now();
        let mut lifecycle = crate::lifecycle::Lifecycle::new(
            cfg.grow_enabled,
            cfg.initial_size * 0.5,
            cfg.life_seconds,
            cfg.maximum_size,
        );
        let mut last_lifecycle = std::time::Instant::now();
        let mut pause_mark: Option<std::time::Instant> = None;
    let mut pause_total = std::time::Duration::ZERO;
    let mut last_commit = std::time::Instant::now();
        let mut quit = false;

        let mut frame = frame;
        loop {
            while PeekMessageW(&mut msg, None, 0, 0, PM_REMOVE).as_bool() {
                match msg.message {
                    WM_QUIT => {
                        cleanup(&mut frame);
                        return Ok(());
                    }
                    WM_HOTKEY if msg.wParam.0 == HOTKEY_QUIT as usize => {
                        // Ctrl+Alt+B：立即退出（参考项目同款，穿透模式下的主退出方式）
                        quit = true;
                    }
                    _ => {
                        let _ = TranslateMessage(&msg);
                        DispatchMessageW(&msg);
                    }
                }
            }
            // 右键菜单命令处理（wnd_proc 的 TrackPopupMenu 返回值存到 MENU_CMD）
            let mcmd = MENU_CMD.load(std::sync::atomic::Ordering::Relaxed);
            if mcmd != 0 {
                MENU_CMD.store(0, std::sync::atomic::Ordering::Relaxed);
                match mcmd {
                    ID_MENU_PAUSE => {
                        let nv = !MENU_STATE_PAUSED.load(std::sync::atomic::Ordering::Relaxed);
                        MENU_STATE_PAUSED.store(nv, std::sync::atomic::Ordering::Relaxed);
                    }
                    2 => {
                        // 参数设置面板（非模态独立窗口）
                        let _ = crate::settings::open_settings(&mut cfg);
                    }
                    ID_MENU_QUIT => { quit = true; }
                    c if (ID_MENU_PRESET_BASE..ID_MENU_PRESET_BASE + crate::config::PRESETS.len() as i32).contains(&c) => {
                        let idx = (c - ID_MENU_PRESET_BASE) as usize;
                        MENU_STATE_PRESET.store(idx, std::sync::atomic::Ordering::Relaxed);
                        cfg.preset = crate::config::PRESETS[idx].0.to_string();
                    }
                    _ => {}
                }
                // 状态持久化（完整 Config 序列化回 exe 旁的 json）
                if let Ok(j) = serde_json::to_string_pretty(&cfg) {
                    if let Some(p) = std::env::current_exe().ok()
                        .and_then(|d| d.parent().map(|d| d.join("lazyblackhole.json")))
                    { let _ = std::fs::write(p, j); }
                }
            }
            // 窗口尺寸变化请求（设置面板"保存"后发出）
            let req = crate::settings::REQUEST_SIZE_FLAG.load(std::sync::atomic::Ordering::Relaxed);
            if req > 0 {
                crate::settings::REQUEST_SIZE_FLAG.store(0, std::sync::atomic::Ordering::Relaxed);
                let rh = cfg.hole_radius * frame.mon_h as f32;
                let new_w = (((rh * 14.0) * cfg.win_scale) as usize)
                    .min(frame.mon_w as usize)
                    .min(frame.mon_h as usize)
                    .max(160);
                unsafe {
                    let _ = SetWindowPos(
                        frame.hwnd,
                        HWND_TOPMOST,
                        0,
                        0,
                        new_w as i32,
                        new_w as i32,
                        SWP_NOMOVE | SWP_NOACTIVATE,
                    );
                }
                // 重建 GPU（swapchain 尺寸跟随窗口）——重建失败则退出更干净
                match rebuild_frame(&mut frame, &cfg) {
                    Ok(()) => eprintln!("[lazyblackhole] 窗口已调整为 {new_w}px"),
                    Err(e) => eprintln!("[lazyblackhole] 窗口调整失败: {e}"),
                }
            }
            // 持久化策略：仅「保存」按钮 / 菜单命令 / 另存自定义时写盘（settings::persist_config），
            // 面板拖动只做实时预览不落盘。
            // 菜单状态 ← cfg（半径等由 render 侧持续读取）
            MENU_STATE_RADIUS_M.store((cfg.hole_radius * 1000.0) as i32, std::sync::atomic::Ordering::Relaxed);
            MENU_STATE_PRESET.store(
                crate::config::PRESETS.iter().position(|(n, _)| n.eq_ignore_ascii_case(&cfg.preset)).unwrap_or(1),
                std::sync::atomic::Ordering::Relaxed,
            );
            if quit {
                
                cleanup(&mut frame);
                return Ok(());
            }

            // 跨屏请求处理（wnd_proc 拖动结束时发出）
            let want = WANT_MON_INDEX.load(std::sync::atomic::Ordering::Relaxed);
            if want >= 0 {
                WANT_MON_INDEX.store(-1, std::sync::atomic::Ordering::Relaxed);
                CURRENT_MON_INDEX.store(want, std::sync::atomic::Ordering::Relaxed);
                if let Err(e) = frame.switch_monitor(want as usize) {
                    eprintln!("[lazyblackhole] 跨屏切换失败: {e}");
                }
            }
            // 暂停漂移：冻结时间轴（恢复时平移 start，t 不回退）
            if MENU_STATE_PAUSED.load(std::sync::atomic::Ordering::Relaxed) {
                if pause_mark.is_none() { pause_mark = Some(std::time::Instant::now()); }
            } else if let Some(pm) = pause_mark.take() {
                pause_total += pm.elapsed();
            }
            if last_commit.elapsed() >= frame_dur {
                let dt = last_lifecycle.elapsed().as_secs_f32();
                last_lifecycle = std::time::Instant::now();
                let lifecycle_event = lifecycle.advance(dt);
                let lifecycle_size = lifecycle.size(0.0);
                if lifecycle_event == crate::lifecycle::LifecycleEvent::Respawn {
                    let seed = start.elapsed().as_nanos() as u64 ^ std::process::id() as u64;
                    let x = 0.15 + 0.70 * ((seed % 10_000) as f32 / 10_000.0);
                    let y = 0.15 + 0.70 * (((seed / 10_000) % 10_000) as f32 / 10_000.0);
                    eprintln!("[lazyblackhole] respawn position=({x:.3},{y:.3}) size={lifecycle_size:.3}");
                }
                let t = (start + pause_total).elapsed().as_secs_f32();
                let (rmx, rmy) = (frame.mon_x, frame.mon_y);
                if let Some(event) = match lifecycle_event {
                    crate::lifecycle::LifecycleEvent::BeginAnnihilation => Some("annihilation"),
                    crate::lifecycle::LifecycleEvent::Respawn => Some("respawn"),
                    _ => None,
                } {
                    eprintln!("[lazyblackhole] lifecycle={event} size={lifecycle_size:.3}");
                }
                if let Err(e) = render_one(&mut frame, &cfg, t, rmx, rmy, lifecycle_size) {
                    eprintln!("[lazyblackhole] 帧失败: {e}");
                }
                last_commit = std::time::Instant::now();
        // 首帧渲染完成后再启用 layered（GL 参考顺序：先渲染后分层，
        // 避免 SLWA 自动显示未渲染的空窗口）
        if clickthrough {
            let style = GetWindowLongW(hwnd, GWL_EXSTYLE);
            let layered = style | WS_EX_LAYERED.0 as i32;
            SetWindowLongW(hwnd, GWL_EXSTYLE, layered);
            let _ = SetLayeredWindowAttributes(hwnd, COLORREF(0), 255, LWA_ALPHA);
        }
            } else {
                std::thread::sleep(std::time::Duration::from_millis(1));
            }
        }
    }
}

unsafe fn cleanup(f: &mut Frame) {
    remove_tray_icon(f.hwnd);
    uninstall_ctrl_drag_hook();
    let _ = ShowWindow(f.hwnd, SW_HIDE);
}

/// 启动时 GDI 快照（捕获初始化失败/首帧前的兜底画面）
unsafe fn take_initial_snapshot(mon_x: i32, mon_y: i32, mon_w: usize, mon_h: usize) -> Vec<u8> {
    let screen_dc = GetDC(None);
    let v_dc = CreateCompatibleDC(screen_dc);
    let vx = GetSystemMetrics(SM_XVIRTUALSCREEN);
    let vy = GetSystemMetrics(SM_YVIRTUALSCREEN);
    let vw = GetSystemMetrics(SM_CXVIRTUALSCREEN).max(1);
    let vh = GetSystemMetrics(SM_CYVIRTUALSCREEN).max(1);
    let v_dib = match make_dib(&v_dc, vw as usize, vh as usize) {
        Ok(d) => d,
        Err(_) => {
            let _ = DeleteDC(v_dc);
            let _ = ReleaseDC(None, screen_dc);
            return vec![0u8; mon_w * mon_h * 4];
        }
    };
    BitBlt(v_dc, 0, 0, vw, vh, screen_dc, vx, vy, SRCCOPY);
    let sx = ((mon_x - vx) as usize).min(vw as usize - 1);
    let sy = ((mon_y - vy) as usize).min(vh as usize - 1);
    let vrow = vw as usize * 4;
    let vlen = vw as usize * vh as usize * 4;
    let vpx = std::slice::from_raw_parts(v_dib.bits, vlen);
    let mut pixels = vec![0u8; mon_w * mon_h * 4];
    let rows = mon_h.min(vh as usize - sy);
    let cols = mon_w.min(vw as usize - sx);
    for row in 0..rows {
        let src = (sy + row) * vrow + sx * 4;
        let dst = row * mon_w * 4;
        let len = cols * 4;
        pixels[dst..dst + len].copy_from_slice(&vpx[src..src + len]);
    }
    SelectObject(v_dc, v_dib.old);
    let v_bmp: HGDIOBJ = v_dib.bmp.into();
    let _ = DeleteObject(v_bmp);
    let _ = DeleteDC(v_dc);
    let _ = ReleaseDC(None, screen_dc);
    pixels
}

/// 参考 lissa()：2+2 个不可通约正弦，轨道永不重复
fn lissa(t: f32) -> (f32, f32) {
    (
        0.75 * (t * 0.37).sin() + 0.25 * (t * 0.83 + 1.0).sin(),
        0.70 * (t * 0.54 + 2.1).sin() + 0.30 * (t * 1.07).sin(),
    )
}


impl Frame {
    /// 跨屏切换：重建捕获链 + 更新显示器基准（拖动窗口到另一块屏后调用）
    fn switch_monitor(&mut self, new_idx: usize) -> Res<()> {
        unsafe {
            // 枚举目标屏（带 HMONITOR）
            unsafe extern "system" fn mon_proc(
                h: HMONITOR, _hd: HDC, rect: *mut RECT, lp: LPARAM,
            ) -> BOOL {
                let list = &mut *(lp.0 as *mut Vec<(HMONITOR, RECT)>);
                list.push((h, *rect));
                true.into()
            }
            let mut mons: Vec<(HMONITOR, RECT)> = Vec::new();
            let _ = EnumDisplayMonitors(
                None, None, Some(mon_proc),
                LPARAM(&mut mons as *mut _ as isize),
            );
            let (hmon, m) = mons.get(new_idx).copied().ok_or("目标显示器不存在")?;
            CURRENT_HMON.store(hmon.0 as isize, std::sync::atomic::Ordering::Relaxed);
            let nmx = m.left;
            let nmy = m.top;
            let nmw = (m.right - m.left).max(1) as usize;
            let nmh = (m.bottom - m.top).max(1) as usize;

            // 重建捕获器 + live_tex
            let cap = DxgiCapture::new(&self.gpu.device, new_idx, nmw as u32, nmh as u32)
                .map_err(|e| eprintln!("[lazyblackhole] 切屏重建捕获失败: {e}")).ok();
            let live_tex = cap.as_ref().map(|_| {
                self.gpu.create_texture(nmw as u32, nmh as u32)
                    .expect("切屏创建捕获纹理失败")
            });
            if let Some(tex) = &live_tex {
                let snap = take_initial_snapshot(nmx, nmy, nmw, nmh);
                self.gpu.upload_texture(tex, &snap, nmw as u32, nmh as u32);
            }
            self.gpu.set_capture_source(live_tex.clone());
            self.capture = cap;
            self.live_tex = live_tex;
            self.cap_w = nmw as u32;
            self.cap_h = nmh as u32;
            self.mon_x = nmx;
            self.mon_y = nmy;
            self.mon_idx = new_idx;
            self.mon_w = nmw as i32;
            self.mon_h = nmh as i32;
            self.win_x = 0;
            self.win_y = 0;
            self.retry_at = std::time::Instant::now();
            // 按新屏 mon_h 重算窗口尺寸与 rgn（rh 依赖 mon_h）
            let new_rh = crate::config::Config::load().hole_radius * nmh as f32;
            let new_w = (((new_rh * 14.0) as usize).min(nmw).min(nmh).max(160)) as i32;
            let _ = SetWindowPos(self.hwnd, HWND_TOPMOST, 0, 0, new_w, new_w,
                SWP_NOMOVE | SWP_NOACTIVATE);
            // clickthrough 模式用 layered+transparent 整窗穿透，不再需要 rgn
            // 裁剪（rgn 会切断窗口边缘的弯曲效果）；仅普通模式保留圆形命中区
            if !self.clickthrough {
                use windows::Win32::Graphics::Gdi::{CreateEllipticRgn, SetWindowRgn, HRGN};
                let rgn = CreateEllipticRgn(0, 0, new_w, new_w);
                let _ = SetWindowRgn(self.hwnd, HRGN(rgn.0), true);
            }
            self.w = new_w as usize;
            self.h = new_w as usize;
            eprintln!("[lazyblackhole] 已切换到显示器 {new_idx}: {nmw}x{nmh} @({nmx},{nmy}) 窗口={new_w}px clickthrough={}", self.clickthrough);
            Ok(())
        }
    }
}

/// 托盘图标消息 ID（WM_APP 之上，避开系统消息范围）
const WM_TRAYICON: u32 = 0x8000 + 1; // WM_APP + 1
const TRAY_ICON_ID: u32 = 1;

/// 创建系统托盘图标（右键弹出上下文菜单，承载全部黑洞交互）
unsafe fn create_tray_icon(hwnd: HWND) {
    use windows::Win32::UI::Shell::{Shell_NotifyIconW, NOTIFYICONDATAW, NIM_ADD, NIF_ICON, NIF_MESSAGE, NIF_TIP};
    use windows::Win32::UI::WindowsAndMessaging::{LoadIconW, IDI_APPLICATION};
    let mut nid = NOTIFYICONDATAW::default();
    nid.cbSize = std::mem::size_of::<NOTIFYICONDATAW>() as u32;
    nid.hWnd = hwnd;
    nid.uID = TRAY_ICON_ID;
    nid.uFlags = NIF_ICON | NIF_MESSAGE | NIF_TIP;
    nid.uCallbackMessage = WM_TRAYICON;
    nid.hIcon = LoadIconW(None, IDI_APPLICATION).unwrap_or_default();
    let tip = "lazyblackhole — 右键设置";
    let tip_w: Vec<u16> = tip.encode_utf16().chain(std::iter::once(0)).collect();
    let n = tip_w.len().min(nid.szTip.len());
    nid.szTip[..n].copy_from_slice(&tip_w[..n]);
    let ok = Shell_NotifyIconW(NIM_ADD, &nid);
    eprintln!("[lazyblackhole] 托盘图标创建: {}", ok.as_bool());
}

/// 移除系统托盘图标（退出清理）
unsafe fn remove_tray_icon(hwnd: HWND) {
    use windows::Win32::UI::Shell::{Shell_NotifyIconW, NOTIFYICONDATAW, NIM_DELETE};
    let mut nid = NOTIFYICONDATAW::default();
    nid.cbSize = std::mem::size_of::<NOTIFYICONDATAW>() as u32;
    nid.hWnd = hwnd;
    nid.uID = TRAY_ICON_ID;
    let _ = Shell_NotifyIconW(NIM_DELETE, &nid);
}

/// 壁纸挂载：Progman 发 0x052C 展开 WorkerW → 找到"含 SHELLDLL_DefView 的
/// WorkerW 的**下一个**兄弟 WorkerW（垫底层）→ SetParent 过去。
fn attach_wallpaper(hwnd: HWND) -> std::result::Result<HWND, String> {
    unsafe {
        use windows::Win32::UI::WindowsAndMessaging::{FindWindowW, SendMessageTimeoutW,
            EnumWindows, FindWindowExW, SetParent, SMTO_NORMAL};
        let progman = FindWindowW(w!("Progman"), None)
            .map_err(|e| format!("Progman not found: {e}"))?;
        // 0x052C：让 Explorer 在壁纸和图标间创建 WorkerW
        let _ = SendMessageTimeoutW(
            progman, 0x052C, WPARAM(0), LPARAM(0),
            SMTO_NORMAL, 1000, None,
        );
        // 枚举顶层窗口找目标 WorkerW
        struct Ctx { defview_parent: HWND, target: HWND }
        unsafe extern "system" fn cb(hwnd: HWND, lp: LPARAM) -> BOOL {
            let ctx = &mut *(lp.0 as *mut Ctx);
            // 找含 SHELLDLL_DefView 的窗口（WorkerW 或 Progman）
            let defview = FindWindowExW(hwnd, HWND::default(), w!("SHELLDLL_DefView"), None);
            if defview.is_ok() {
                ctx.defview_parent = hwnd;
                // 它的下一个兄弟 WorkerW 就是垫底层
                if let Ok(w0) = FindWindowExW(HWND::default(), hwnd, w!("WorkerW"), None) {
                    ctx.target = w0;
                }
            }
            true.into()
        }
        let mut ctx = Ctx { defview_parent: HWND::default(), target: HWND::default() };
        let _ = EnumWindows(Some(cb), LPARAM(&mut ctx as *mut _ as isize));
        let target = if !ctx.target.is_invalid() {
            ctx.target
        } else if !ctx.defview_parent.is_invalid() {
            // 某些系统版本：直接挂到 Progman 的兄弟……回退挂 Progman
            progman
        } else {
            return Err("WorkerW 层未找到".into());
        };
        // child 化样式：去掉 WS_POPUP，加 WS_CHILD（popup 做 child 行为未定义）
        use windows::Win32::UI::WindowsAndMessaging::{GetWindowLongPtrW, SetWindowLongPtrW, GWL_STYLE};
        let old_style = GetWindowLongPtrW(hwnd, GWL_STYLE) as u32;
        let new_style = ((old_style & !WS_POPUP.0) | WS_CHILD.0 | WS_VISIBLE.0) as isize;
        SetWindowLongPtrW(hwnd, GWL_STYLE, new_style);
        SetParent(hwnd, target).map_err(|e| format!("SetParent: {e}"))?;
        // child 坐标系 = 父窗口客户区；对齐到 (0,0) 并确保可见
        let _ = SetWindowPos(
            hwnd,
            HWND_BOTTOM,
            0,
            0,
            0,
            0,
            SWP_NOSIZE | SWP_NOACTIVATE | SWP_SHOWWINDOW,
        );
        Ok(target)
    }
}

/// 重建 GPU 渲染器（窗口尺寸变化后调用）：旧 renderer 整体 drop，新的
/// swapchain 尺寸跟随当前窗口 rect。
fn rebuild_frame(frame: &mut Frame, cfg: &Config) -> Res<()> {
    unsafe {
        let mut r = RECT::default();
        GetWindowRect(frame.hwnd, &mut r).map_err(|e| e.to_string())?;
        let nw = ((r.right - r.left).max(64)) as u32;
        let nh = ((r.bottom - r.top).max(64)) as u32;
        let mut gpu = crate::gpu::GpuRenderer::new(frame.hwnd, nw, nh)?;
        // live_tex/mask 重建（尺寸不变，但换设备了必须重建）
        let live_tex = gpu
            .create_texture(frame.cap_w, frame.cap_h)
            .expect("重建捕获纹理失败");
        let snap = take_initial_snapshot(frame.mon_x, frame.mon_y, frame.cap_w as usize, frame.cap_h as usize);
        gpu.upload_texture(&live_tex, &snap, frame.cap_w, frame.cap_h);
        gpu.set_capture_source(Some(live_tex.clone()));
        let mask_tex = if frame.visible {
            let t = gpu.create_texture(frame.cap_w, frame.cap_h).ok();
            if let Some(t) = &t {
                let snap_mask = take_initial_snapshot(frame.mon_x, frame.mon_y, frame.cap_w as usize, frame.cap_h as usize);
                gpu.upload_texture(t, &snap_mask, frame.cap_w, frame.cap_h);
                gpu.set_mask_source(Some(t.clone()));
            }
            t
        } else {
            None
        };
        let _ = mask_tex;
        // 捕获器绑定旧 device——重建
        let cap = DxgiCapture::new(&gpu.device, frame.mon_idx, frame.cap_w, frame.cap_h).ok();
        frame.gpu = gpu;
        frame.capture = cap;
        frame.live_tex = Some(live_tex);
        frame.w = frame.w; // 窗口尺寸已由 SetWindowPos 生效，f.w/f.h 从 rect 更新：
        frame.w = nw as usize;
        frame.h = nh as usize;
        Ok(())
    }
}

/// 单帧：捕获新帧 → 更新 uniform（含窗口屏幕偏移）→ GPU draw → Present
fn lifecycle_size_from_config(_cfg: &Config) -> f32 {
    1.0
}

fn render_one(
    f: &mut Frame,
    cfg: &Config,
    t: f32,
    mon_x: i32,
    mon_y: i32,
    lifecycle_size: f32,
) -> Res<()> {
    unsafe {
        let rh = cfg.hole_radius * f.mon_h as f32;
        // 实时捕获新帧（GPU→GPU）
        if let (Some(cap), Some(tex)) = (&mut f.capture, &f.live_tex) {
            if cap.lost && f.retry_at.elapsed().as_secs_f32() > 1.0 {
                // ACCESS_LOST：模式切换/分辨率变化，重建一次
                if let Ok(nc) =
                    DxgiCapture::new(&f.gpu.device, cfg.monitor.unwrap_or(0), f.cap_w, f.cap_h)
                {
                    *cap = nc;
                }
                f.retry_at = std::time::Instant::now();
            }
            let ctx = &f.gpu.context;
            let _got = cap.acquire(ctx, tex, 8); // 阻塞等待新帧 ≤8ms（低延迟捕获）

            if std::env::args().any(|a| a == "--dumplive") {
                static LN: std::sync::atomic::AtomicU32 = std::sync::atomic::AtomicU32::new(0);
                let n = LN.fetch_add(1, std::sync::atomic::Ordering::Relaxed);
                if n == 60 {
                    // staging 拷贝 live_tex → PPM
                    let mut desc = windows::Win32::Graphics::Direct3D11::D3D11_TEXTURE2D_DESC::default();
                    tex.GetDesc(&mut desc);
                    desc.Usage = windows::Win32::Graphics::Direct3D11::D3D11_USAGE_STAGING;
                    desc.BindFlags = 0;
                    desc.CPUAccessFlags = windows::Win32::Graphics::Direct3D11::D3D11_CPU_ACCESS_READ.0 as u32;
                    desc.MipLevels = 1;
                    let mut st_out: Option<windows::Win32::Graphics::Direct3D11::ID3D11Texture2D> = None;
                    if f.gpu.device.CreateTexture2D(&desc, None, Some(&mut st_out)).is_ok() {
                        if let Some(st) = st_out {
                            let ctx = &f.gpu.context;
                            ctx.CopyResource(&st, tex);
                            let mut mapped = windows::Win32::Graphics::Direct3D11::D3D11_MAPPED_SUBRESOURCE::default();
                            if ctx.Map(&st, 0, windows::Win32::Graphics::Direct3D11::D3D11_MAP_READ, 0, Some(&mut mapped)).is_ok() {
                                let ww = desc.Width as usize;
                                let hh = desc.Height as usize;
                                let row = mapped.RowPitch as usize;
                                let ptr = mapped.pData as *const u8;
                                let mut out = format!("P6\n{} {}\n255\n", ww, hh).into_bytes();
                                for yy in (0..hh).step_by(4) {
                                    for xx in (0..ww).step_by(4) {
                                        let o = yy * row + xx * 4;
                                        let px = std::slice::from_raw_parts(ptr.add(o), 4);
                                        out.push(px[2]); out.push(px[1]); out.push(px[0]);
                                    }
                                }
                                ctx.Unmap(&st, 0);
                                let _ = std::fs::write("live_dump.ppm", out);
                            }
                        }
                    }
                }
            }            if std::env::args().any(|a| a == "--dump") && !_got {
                eprintln!("[lazyblackhole] acquire 无新帧 (got=0)");
            }
        }

        // 窗口跟随漂移移动（锁定窗口左上角位置到 shader）；拖动中冻结漂移
        let dragging = DRAGGING.load(std::sync::atomic::Ordering::Relaxed);
        if dragging && !f.prev_dragging {
            f.frozen_t = t; // 进入拖动：记住当前时刻
        }
        f.prev_dragging = dragging;
        let drift_t = if dragging { f.frozen_t } else { t };
        let lis = lissa(drift_t * cfg.drift_speed.max(0.05));
        let drift = (lis.0 * cfg.drift_amp, lis.1 * cfg.drift_amp);
        let uox = USER_OFF_X.load(std::sync::atomic::Ordering::Relaxed) as f32;
        let uoy = USER_OFF_Y.load(std::sync::atomic::Ordering::Relaxed) as f32;
        let cx = f.mon_w as f32 * 0.5 + drift.0 + uox;
        let cy = f.mon_h as f32 * cfg.center_y_ratio.clamp(0.0, 1.0) + drift.1 + uoy;
        // 窗口跟随黑洞中心（拖动落点也结算到 cx/cy → 窗口跟着走）
        let nx = mon_x + cx as i32 - (f.w as i32) / 2;
        let ny = mon_y + cy as i32 - (f.h as i32) / 2;
        // 拖动中不拉窗口（否则与用户拖动拉锯，跨屏拖动会被拉回原屏）
        if !f.wallpaper && !dragging {
            let _ = SetWindowPos(f.hwnd, HWND_TOPMOST, nx, ny, 0, 0, SWP_NOSIZE | SWP_NOACTIVATE);
        }
        f.win_x = nx - mon_x;
        f.win_y = ny - mon_y;
        LAST_AUTO_CX.store(cx as i32, std::sync::atomic::Ordering::Relaxed);
        LAST_AUTO_CY.store(cy as i32, std::sync::atomic::Ordering::Relaxed);

        let look = cfg.look();
        let ss = 1.0f32; // 1:1 渲染（显示尺寸/渲染尺寸 = 1）
        let mut uniforms = crate::gpu::Uniforms {
            resolution: [f.gpu.width as f32, f.gpu.height as f32],
            time: t,
            radius_px: rh,
            center: [cx, cy],
            mon: [f.mon_w as f32, f.mon_h as f32],
            pad_xy: [f.win_x as f32, f.win_y as f32],
            _align: [0.0, 0.0],
            look0: [look.temp, look.incl, look.roll, look.inner],
            look1: [look.outer, look.opac, look.dopp, look.beam],
            look2: [look.gain, look.contr, look.wind, look.speed],
            look3: [look.expo, look.star, cfg.hole_radius, drift_t * cfg.drift_speed],
            misc: if f.visible {
                [1.0, rh * 1.05, ss, 0.0]
            } else {
                [0.0, 0.0, ss, 0.0]
            },
        };
        uniforms.radius_px = cfg.hole_radius * lifecycle_size;
        uniforms.look3[2] = if cfg.grow_enabled {
            cfg.hole_radius * lifecycle_size
        } else {
            cfg.hole_radius
        };
        // 纯净测试：正常 Present，不用 GDI 呈现
        f.gpu.draw_frame(&uniforms);
        Ok(())
    }
}

/// ULW 呈现：把渲染结果作为分层窗口位图上屏（窗口 WS_EX_LAYERED|
/// TRANSPARENT → 内容完整显示且整窗鼠标穿透）。
// ---- 低级鼠标钩子穿透 ----
static HOOK_HANDLE: std::sync::atomic::AtomicIsize = std::sync::atomic::AtomicIsize::new(0);
static MAIN_HWND: std::sync::atomic::AtomicIsize = std::sync::atomic::AtomicIsize::new(0);
static OUR_THREAD_ID: std::sync::atomic::AtomicU32 = std::sync::atomic::AtomicU32::new(0);

unsafe fn make_dib(dc: &HDC, w: usize, h: usize) -> Res<Dib> {
    let bmi = BITMAPINFO {
        bmiHeader: BITMAPINFOHEADER {
            biSize: std::mem::size_of::<BITMAPINFOHEADER>() as u32,
            biWidth: w as i32,
            biHeight: -(h as i32), // top-down
            biPlanes: 1,
            biBitCount: 32,
            biCompression: BI_RGB.0,
            biSizeImage: (w * h * 4) as u32,
            ..Default::default()
        },
        ..Default::default()
    };
    let mut bits: *mut core::ffi::c_void = std::ptr::null_mut();
    let bmp = CreateDIBSection(*dc, &bmi, DIB_RGB_COLORS, &mut bits, None, 0)
        .map_err(|e| format!("CreateDIBSection: {e}"))?;
    if bits.is_null() {
        return Err("CreateDIBSection 返回空内存".into());
    }
    let old: HGDIOBJ = SelectObject(*dc, HGDIOBJ(bmp.0));
    Ok(Dib {
        bmp,
        bits: bits as *mut u8,
        old,
    })
}

struct Dib {
    #[allow(dead_code)]
    bmp: HBITMAP,
    bits: *mut u8,
    old: HGDIOBJ,
}

unsafe extern "system" fn monitor_enum_proc(
    _hmonitor: HMONITOR,
    _hdc: HDC,
    _rect: *mut RECT,
    lparam: LPARAM,
) -> BOOL {
    let list = &mut *(lparam.0 as *mut Vec<RECT>);
    list.push(*_rect);
    true.into()
}

/// 拖动状态：拖动中冻结自动漂移（0=未拖动，1=拖动中）
static DRAGGING: std::sync::atomic::AtomicBool = std::sync::atomic::AtomicBool::new(false);
static DRAG_SX: std::sync::atomic::AtomicI32 = std::sync::atomic::AtomicI32::new(0);
static DRAG_SY: std::sync::atomic::AtomicI32 = std::sync::atomic::AtomicI32::new(0);
static DRAG_OX: std::sync::atomic::AtomicI32 = std::sync::atomic::AtomicI32::new(0);
static DRAG_OY: std::sync::atomic::AtomicI32 = std::sync::atomic::AtomicI32::new(0);
// 跨屏拖动：请求切换捕获显示器（-1=无请求；>=0=目标显示器索引）
static WANT_MON_INDEX: std::sync::atomic::AtomicI32 = std::sync::atomic::AtomicI32::new(-1);
static CURRENT_MON_INDEX: std::sync::atomic::AtomicI32 = std::sync::atomic::AtomicI32::new(0);
static CURRENT_HMON: std::sync::atomic::AtomicIsize = std::sync::atomic::AtomicIsize::new(0);

// ---- 右键菜单通信（wnd_proc → 渲染线程）----
static MENU_CMD: std::sync::atomic::AtomicI32 = std::sync::atomic::AtomicI32::new(0);
static MENU_STATE_PAUSED: std::sync::atomic::AtomicBool = std::sync::atomic::AtomicBool::new(false);
static MENU_STATE_PRESET: std::sync::atomic::AtomicUsize = std::sync::atomic::AtomicUsize::new(1); // Gargantua
static MENU_STATE_RADIUS_M: std::sync::atomic::AtomicI32 = std::sync::atomic::AtomicI32::new(25); // hole_radius×1000
const ID_MENU_PAUSE: i32 = 1;
const ID_MENU_SIZE_PLUS: i32 = 18;
const ID_MENU_SIZE_MINUS: i32 = 19;
const ID_MENU_QUIT: i32 = 20;
const ID_MENU_PRESET_BASE: i32 = 100;
// 设置面板请求的窗口新边长（0=无请求；>0=目标像素边长）→ 渲染线程调整窗口+重建GPU
static REQUEST_SIZE: std::sync::atomic::AtomicU32 = std::sync::atomic::AtomicU32::new(0); // 100..=115
/// 用户拖动累积偏移（显示器像素，wnd_proc 拖动结束时结算）
static USER_OFF_X: std::sync::atomic::AtomicI32 = std::sync::atomic::AtomicI32::new(0);
static USER_OFF_Y: std::sync::atomic::AtomicI32 = std::sync::atomic::AtomicI32::new(0);
/// 最近一帧自动计算的窗口中心（显示器坐标），供拖动结算差值
static LAST_AUTO_CX: std::sync::atomic::AtomicI32 = std::sync::atomic::AtomicI32::new(0);
static LAST_AUTO_CY: std::sync::atomic::AtomicI32 = std::sync::atomic::AtomicI32::new(0);

/// 拖动结束结算：判定跨屏 + 更新 USER_OFF（供 WM_EXITSIZEMOVE 与 Ctrl+拖动钩子共用）
unsafe fn settle_drag_position(hwnd: HWND) {
    let mut r = RECT::default();
    if GetWindowRect(hwnd, &mut r).is_err() { return; }
    let ccx = (r.left + r.right) / 2;
    let ccy = (r.top + r.bottom) / 2;
    let hmon = MonitorFromWindow(hwnd, MONITOR_DEFAULTTONEAREST);
    let cur_h = CURRENT_HMON.load(std::sync::atomic::Ordering::Relaxed);
    let changed = hmon.0 as isize != cur_h;
    let mut target: usize = 0;
    let mut mons: Vec<(HMONITOR, RECT)> = Vec::new();
    unsafe extern "system" fn mon_proc3(
        h: HMONITOR, _hd: HDC, rect: *mut RECT, lp: LPARAM,
    ) -> BOOL {
        let list = &mut *(lp.0 as *mut Vec<(HMONITOR, RECT)>);
        list.push((h, *rect));
        true.into()
    }
    let _ = EnumDisplayMonitors(
        None, None, Some(mon_proc3),
        LPARAM(&mut mons as *mut _ as isize),
    );
    for (idx, (hm, _r)) in mons.iter().enumerate() {
        if hm.0 == hmon.0 { target = idx; break; }
    }
    let cur = CURRENT_MON_INDEX.load(std::sync::atomic::Ordering::Relaxed);
    if changed && target as i32 != cur {
        let mw = (mons[target].1.right - mons[target].1.left).max(1);
        let mh = (mons[target].1.bottom - mons[target].1.top).max(1);
        USER_OFF_X.store(
            ccx - (mons[target].1.left + mw / 2),
            std::sync::atomic::Ordering::Relaxed,
        );
        USER_OFF_Y.store(
            ccy - (mons[target].1.top + mh / 2),
            std::sync::atomic::Ordering::Relaxed,
        );
        WANT_MON_INDEX.store(target as i32, std::sync::atomic::Ordering::Relaxed);
    } else {
        // ccx/ccy 是绝对屏幕坐标，LAST_AUTO_CX/CY 是显示器内相对坐标
        // （render_one 里 cx = mon_w*0.5 + drift + uox，不含 mon_x）——
        // 必须先减掉当前显示器原点才能与 acx/acy 对齐，否则副屏
        // （mon_x!=0）会把整个显示器原点值错误地叠加进 USER_OFF，
        // 导致下一帧窗口跳到离谱的位置
        let (mon_ox, mon_oy) = (mons[target].1.left, mons[target].1.top);
        let ccx_rel = ccx - mon_ox;
        let ccy_rel = ccy - mon_oy;
        let acx = LAST_AUTO_CX.load(std::sync::atomic::Ordering::Relaxed);
        let acy = LAST_AUTO_CY.load(std::sync::atomic::Ordering::Relaxed);
        USER_OFF_X.fetch_add(ccx_rel - acx, std::sync::atomic::Ordering::Relaxed);
        USER_OFF_Y.fetch_add(ccy_rel - acy, std::sync::atomic::Ordering::Relaxed);
    }
}

// ---- Ctrl+左键拖动钩子：普通点击穿透，仅 Ctrl+左键拖动接管黑洞位置 ----
static CTRL_DRAGGING: std::sync::atomic::AtomicBool = std::sync::atomic::AtomicBool::new(false);

unsafe extern "system" fn ctrl_drag_hook_proc(
    n_code: i32, wparam: WPARAM, lparam: LPARAM,
) -> LRESULT {
    use windows::Win32::UI::WindowsAndMessaging::{
        CallNextHookEx, MSLLHOOKSTRUCT, WM_LBUTTONDOWN, WM_LBUTTONUP, WM_MOUSEMOVE,
    };
    use windows::Win32::UI::Input::KeyboardAndMouse::{GetAsyncKeyState, VK_CONTROL};
    if n_code >= 0 {
        let ms = &*(lparam.0 as *const MSLLHOOKSTRUCT);
        let msg = (wparam.0 & 0xFFFF) as u32;
        let hwnd_val = MAIN_HWND.load(std::sync::atomic::Ordering::Relaxed);
        if hwnd_val != 0 {
            let hwnd = HWND(hwnd_val as *mut _);
            let ctrl_down = (GetAsyncKeyState(VK_CONTROL.0 as i32) as u32 & 0x8000) != 0;
            match msg {
                WM_LBUTTONDOWN if ctrl_down => {
                    // 记录起点：鼠标屏幕坐标 + 窗口当前左上角
                    let mut r = RECT::default();
                    if GetWindowRect(hwnd, &mut r).is_ok() {
                        DRAG_SX.store(ms.pt.x, std::sync::atomic::Ordering::Relaxed);
                        DRAG_SY.store(ms.pt.y, std::sync::atomic::Ordering::Relaxed);
                        DRAG_OX.store(r.left, std::sync::atomic::Ordering::Relaxed);
                        DRAG_OY.store(r.top, std::sync::atomic::Ordering::Relaxed);
                        CTRL_DRAGGING.store(true, std::sync::atomic::Ordering::Relaxed);
                        DRAGGING.store(true, std::sync::atomic::Ordering::Relaxed); // 冻结漂移
                    }
                    return LRESULT(1); // 吞掉，避免落到下层窗口触发选中/拖拽
                }
                WM_MOUSEMOVE if CTRL_DRAGGING.load(std::sync::atomic::Ordering::Relaxed) => {
                    let dx = ms.pt.x - DRAG_SX.load(std::sync::atomic::Ordering::Relaxed);
                    let dy = ms.pt.y - DRAG_SY.load(std::sync::atomic::Ordering::Relaxed);
                    let nx = DRAG_OX.load(std::sync::atomic::Ordering::Relaxed) + dx;
                    let ny = DRAG_OY.load(std::sync::atomic::Ordering::Relaxed) + dy;
                    let _ = SetWindowPos(hwnd, HWND_TOPMOST, nx, ny, 0, 0,
                        SWP_NOSIZE | SWP_NOACTIVATE);
                    return LRESULT(1);
                }
                WM_LBUTTONUP if CTRL_DRAGGING.load(std::sync::atomic::Ordering::Relaxed) => {
                    CTRL_DRAGGING.store(false, std::sync::atomic::Ordering::Relaxed);
                    DRAGGING.store(false, std::sync::atomic::Ordering::Relaxed);
                    settle_drag_position(hwnd);
                    return LRESULT(1);
                }
                _ => {}
            }
        }
    }
    CallNextHookEx(None, n_code, wparam, lparam)
}

/// 安装全局低级鼠标钩子（Ctrl+左键拖动黑洞）
unsafe fn install_ctrl_drag_hook() {
    use windows::Win32::UI::WindowsAndMessaging::{SetWindowsHookExW, WH_MOUSE_LL};
    let hmod = GetModuleHandleW(None).unwrap_or_default();
    let hinst = HINSTANCE(hmod.0);
    if let Ok(h) = SetWindowsHookExW(WH_MOUSE_LL, Some(ctrl_drag_hook_proc), hinst, 0) {
        HOOK_HANDLE.store(h.0 as isize, std::sync::atomic::Ordering::Relaxed);
        eprintln!("[lazyblackhole] Ctrl+左键拖动钩子已安装");
    } else {
        eprintln!("[lazyblackhole] 拖动钩子安装失败");
    }
}

/// 卸载钩子（退出清理）
unsafe fn uninstall_ctrl_drag_hook() {
    use windows::Win32::UI::WindowsAndMessaging::{UnhookWindowsHookEx, HHOOK};
    let h = HOOK_HANDLE.swap(0, std::sync::atomic::Ordering::Relaxed);
    if h != 0 {
        let _ = UnhookWindowsHookEx(HHOOK(h as *mut _));
    }
}

unsafe extern "system" fn wnd_proc(
    hwnd: HWND,
    msg: u32,
    wparam: WPARAM,
    lparam: LPARAM,
) -> LRESULT {
    match msg {
        WM_DESTROY => {
            PostQuitMessage(0);
            LRESULT(0)
        }
        WM_TRAYICON if lparam.0 as u32 == WM_RBUTTONUP => {
            // 托盘图标右键 → 上下文菜单（黑洞窗口本身不接收任何鼠标事件，
            // 菜单交互完全靠托盘图标承载，参考项目同款架构）
            unsafe {
                let mut pt = POINT::default();
                let _ = GetCursorPos(&mut pt);
                show_context_menu(hwnd, pt.x, pt.y);
            }
            LRESULT(0)
        }
        WM_NCHITTEST => {
            // 参考项目完整配方：仅 HTTRANSPARENT 不够，必须配合下面几个
            // case 一起阻止窗口被激活/抢前台，否则点击会让本窗口成为
            // 前台窗口而不是穿透给下层
            LRESULT(HTTRANSPARENT as isize)
        }
        WM_NCACTIVATE => LRESULT(0),
        WM_MOUSEACTIVATE => LRESULT(MA_NOACTIVATEANDEAT as isize),
        WM_NCCALCSIZE => LRESULT(0),
        WM_ERASEBKGND => LRESULT(1),
        // 拖动开始/结束：冻结/恢复自动漂移
        WM_ENTERSIZEMOVE => {
            DRAGGING.store(true, std::sync::atomic::Ordering::Relaxed);
            LRESULT(0)
        }
        WM_EXITSIZEMOVE => {
            DRAGGING.store(false, std::sync::atomic::Ordering::Relaxed);
            settle_drag_position(hwnd);
            LRESULT(0)
        }
        _ => DefWindowProcW(hwnd, msg, wparam, lparam),
    }
}

/// 上下文菜单（暂停/预设/参数设置/退出）——由托盘图标右键触发
unsafe fn show_context_menu(hwnd: HWND, x: i32, y: i32) {
    use windows::Win32::UI::WindowsAndMessaging::{
        CreatePopupMenu, AppendMenuW, TrackPopupMenu, DestroyMenu,
        TPM_RETURNCMD, TPM_RIGHTBUTTON, MF_STRING, MF_CHECKED, MF_POPUP,
        SetForegroundWindow, PostMessageW,
    };
    let menu = CreatePopupMenu().unwrap();
    let paused = MENU_STATE_PAUSED.load(std::sync::atomic::Ordering::Relaxed);
    let mut flags = MF_STRING;
    if paused { flags |= MF_CHECKED; }
    AppendMenuW(menu, flags, ID_MENU_PAUSE as usize, w!("暂停 / 继续漂移"));
    // 预设子菜单
    let sub = CreatePopupMenu().unwrap();
    let cur = MENU_STATE_PRESET.load(std::sync::atomic::Ordering::Relaxed);
    for (i, (name, _)) in crate::config::PRESETS.iter().enumerate() {
        let mut f = MF_STRING;
        if i == cur { f |= MF_CHECKED; }
        let hs = windows::core::HSTRING::from(*name);
        AppendMenuW(sub, f, (ID_MENU_PRESET_BASE + i as i32) as usize,
                    PCWSTR(hs.as_ptr()));
    }
    AppendMenuW(menu, MF_POPUP, sub.0 as usize, w!("预设"));
    AppendMenuW(menu, MF_STRING, 2usize, w!("参数设置…（滑条调节）"));
    AppendMenuW(menu, MF_STRING, ID_MENU_QUIT as usize, w!("退出黑洞"));
    // NOACTIVATE 窗口弹菜单前需置前台，否则菜单点击外部不消失
    let _ = SetForegroundWindow(hwnd);
    let cmd = TrackPopupMenu(
        menu,
        TPM_RETURNCMD | TPM_RIGHTBUTTON,
        x, y, 0, hwnd, None,
    ).0;
    PostMessageW(hwnd, 0x0000, WPARAM(0), LPARAM(0)); // WM_NULL 收尾
    let _ = DestroyMenu(menu);
    eprintln!("[lazyblackhole] TrackPopupMenu cmd={cmd}");
    if cmd != 0 {
        MENU_CMD.store(cmd as i32, std::sync::atomic::Ordering::Relaxed);
    }
}

// IDXGIResource 引用保留：capture.rs 里 cast 用
#[allow(unused_imports)]
use windows::Win32::Graphics::Dxgi::IDXGIResource as _IDXGIResourceAlias;
