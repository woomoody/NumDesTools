//! win — Windows 平台（ScreenMelter 架构）：
//! 普通 WS_POPUP+TOPMOST 窗口 + SetWindowRgn 圆形裁剪 + 窗口 DC 直绘。
//!
//! 为什么不用 WS_EX_LAYERED + UpdateLayeredWindow：
//! 实测 ULW 返回 Ok、位图内容正确（dump 验证），但屏幕上窗口不显示
//! （黄色整屏测试 0 黄像素），多层 alpha 合成路径在本机不可靠。
//! ScreenMelter（C++ 已验证可跑）用普通窗口 + 窗口 DC 直绘，照此实现。
//!
//! 布局：
//! - 窗口 = 以黑洞为中心的正方形（边长 2R，R = 4.8rs，clamp 到屏幕）
//! - SetWindowRgn 内切椭圆 → 窗口只显示圆形区域，圆外完全不存在
//!   （桌面正常可见、正常交互；视觉无缝无方形边）
//! - WM_CREATE 后（show 前）BitBlt 拍屏快照 → bg_frame（根治自反馈：
//!   BitBlt 拍自己会透镜自我吞噬变全黑）
//! - 每帧：bg_frame → 透镜渲染 → 内存 DC → BitBlt 到窗口 DC
//! - 窗口每帧 SetWindowPos 跟随漂移移动；快照内容随窗口走
//! - ESC 全局热键弹窗确认退出；右键点击窗口也退出

use windows::{
    core::*,
    Win32::Foundation::*,
    Win32::Graphics::Gdi::*,
    Win32::System::LibraryLoader::*,
    Win32::UI::Input::KeyboardAndMouse::{RegisterHotKey, UnregisterHotKey, HOT_KEY_MODIFIERS},
    Win32::UI::WindowsAndMessaging::*,
};

use crate::config::Config;
use crate::lens;
use crate::render;

type Res<T> = std::result::Result<T, String>;

/// DIB section：句柄 + CPU 可直接读写的内存指针
struct Dib {
    bmp: HBITMAP,
    bits: *mut u8,
    old: HGDIOBJ,
}

struct Frame {
    mem_dc: HDC,  // 内存 DC：渲染目标（选入 mem_dib）
    win_dc: HDC,  // 窗口 DC 的兼容 DC：BitBlt 到屏幕
    bg_dib: Dib,  // 启动时拍屏快照
    mem_dib: Dib, // 渲染输出
    w: usize,
    h: usize,
    hwnd: HWND,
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
        let mon_x = mon.left;
        let mon_y = mon.top;
        let mon_w = (mon.right - mon.left).max(1) as usize;
        let mon_h = (mon.bottom - mon.top).max(1) as usize;

        // 窗口边长：2 * 4.8rs，clamp 到屏幕
        let rs = cfg.radius_px as f32;
        let win_r = (rs * 4.8) as usize;
        let w = win_r.min(mon_w);
        let h = win_r.min(mon_h);
        // 窗口初始位置：屏幕中心
        let init_x = mon_x + ((mon_w - w) / 2) as i32;
        let init_y = mon_y + ((mon_h - h) / 2) as i32;

        let hwnd = CreateWindowExW(
            WS_EX_TOPMOST | WS_EX_TOOLWINDOW | WS_EX_TRANSPARENT,
            class_name,
            w!("lazyblackhole"),
            WS_POPUP,
            init_x,
            init_y,
            w as i32,
            h as i32,
            None,
            None,
            hinstance,
            None,
        )
        .map_err(|e| format!("CreateWindowExW: {e}"))?;

        let screen_dc = GetDC(None);
        if screen_dc.is_invalid() {
            return Err("GetDC(screen) 失败".into());
        }
        let mem_dc = CreateCompatibleDC(screen_dc);
        let win_dc = CreateCompatibleDC(screen_dc);

        // 窗口区域的 DIB
        let mut mem_dib = make_dib(&mem_dc, w, h)?;
        let _win_dummy = mem_dib.old; // mem_dib 常驻 mem_dc

        // 窗口尚未 show → 拍干净桌面。
        // 副屏可能有负坐标（在主屏上方），对默认 screen DC 直接负坐标 BitBlt
        // 会拍到未定义内容（实测下半变白）。改为拍整个虚拟屏一次再裁剪。
        let bg_dib = {
            let vx = GetSystemMetrics(SM_XVIRTUALSCREEN);
            let vy = GetSystemMetrics(SM_YVIRTUALSCREEN);
            let vw = GetSystemMetrics(SM_CXVIRTUALSCREEN).max(1);
            let vh = GetSystemMetrics(SM_CYVIRTUALSCREEN).max(1);
            let v_dc = CreateCompatibleDC(screen_dc);
            let v_dib = make_dib(&v_dc, vw as usize, vh as usize)?;
            BitBlt(v_dc, 0, 0, vw, vh, screen_dc, vx, vy, SRCCOPY);
            // 从虚拟屏位图裁出本显示器区域
            let sx = (mon_x - vx) as usize;
            let sy = (mon_y - vy) as usize;
            let vrow = vw as usize * 4;
            let vlen = vw as usize * vh as usize * 4;
            let vpx = std::slice::from_raw_parts(v_dib.bits, vlen);
            let mut pixels = vec![0u8; w * h * 4];
            let rows = h.min(vh as usize - sy);
            let cols = w.min(vw as usize - sx);
            for row in 0..rows {
                let src = (sy + row) * vrow + sx * 4;
                let dst = row * w * 4;
                let len = cols * 4;
                pixels[dst..dst + len].copy_from_slice(&vpx[src..src + len]);
            }
            SelectObject(v_dc, v_dib.old);
            let v_bmp: HGDIOBJ = v_dib.bmp.into();
            let _ = DeleteObject(v_bmp);
            let _ = DeleteDC(v_dc);
            Dib {
                bmp: HBITMAP(std::ptr::null_mut()),
                bits: Box::leak(pixels.into_boxed_slice()).as_mut_ptr(),
                old: HGDIOBJ(std::ptr::null_mut()),
            }
        };

        // 圆形区域：内切椭圆（相对窗口客户区）
        let rgn = CreateEllipticRgn(0, 0, w as i32, h as i32);
        SetWindowRgn(hwnd, rgn, true);

        // ESC 全局热键（穿透窗口收不到键盘）
        const HOTKEY_ESC: i32 = 1;
        RegisterHotKey(hwnd, HOTKEY_ESC, HOT_KEY_MODIFIERS(0), 0x1Bu32) // VK_ESCAPE
            .map_err(|_| "注册 ESC 热键失败（可能被其他程序占用）".to_string())?;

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

        let frame = Frame {
            mem_dc,
            win_dc,
            bg_dib,
            mem_dib,
            w,
            h,
            hwnd,
        };

        let frame_dur = std::time::Duration::from_millis((1000.0 / cfg.fps as f64).max(1.0) as u64);
        let start = std::time::Instant::now();
        let mut msg = MSG::default();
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
                    WM_HOTKEY if msg.wParam.0 == HOTKEY_ESC as usize => {
                        let answer = MessageBoxW(
                            hwnd,
                            w!("确定要退出黑洞桌面吗？"),
                            w!("lazyblackhole"),
                            MB_YESNO | MB_ICONQUESTION | MB_SETFOREGROUND | MB_TOPMOST,
                        );
                        if answer == IDYES {
                            quit = true;
                        }
                    }
                    // 右键点击窗口 → 退出
                    WM_RBUTTONUP => {
                        quit = true;
                    }
                    _ => {
                        let _ = TranslateMessage(&msg);
                        DispatchMessageW(&msg);
                    }
                }
            }
            if quit {
                let _ = UnregisterHotKey(hwnd, HOTKEY_ESC);
                cleanup(&mut frame);
                return Ok(());
            }

            if last_commit.elapsed() >= frame_dur {
                let t = start.elapsed().as_secs_f32();
                if let Err(e) = render_one(&mut frame, &cfg, t, mon_x, mon_y) {
                    eprintln!("[lazyblackhole] 帧失败: {e}");
                }
                last_commit = std::time::Instant::now();
            } else {
                std::thread::sleep(std::time::Duration::from_millis(2));
            }
        }
    }
}

unsafe fn cleanup(f: &mut Frame) {
    let _ = ShowWindow(f.hwnd, SW_HIDE);
    SelectObject(f.mem_dc, f.mem_dib.old);
    let mem_bmp: HGDIOBJ = f.mem_dib.bmp.into();
    let _ = DeleteObject(mem_bmp);
    let _ = DeleteDC(f.mem_dc);
    let _ = DeleteDC(f.win_dc);
    ReleaseDC(None, HDC(std::ptr::null_mut()));
    // bg_frame 堆内存
    let _ = Vec::from_raw_parts(f.bg_dib.bits, f.w * f.h * 4, f.w * f.h * 4);
}

/// 单帧：快照+透镜渲染 → 内存 DC → BitBlt 到窗口；窗口跟随漂移
fn render_one(f: &mut Frame, cfg: &Config, t: f32, mon_x: i32, mon_y: i32) -> Res<()> {
    unsafe {
        // 渲染：bg_frame（堆内存）→ render_frame → mem_dib
        let cap_len = f.w * f.h * 4;
        let bg_pixels = std::slice::from_raw_parts(f.bg_dib.bits, cap_len).to_vec();

        let cx = f.w as f32 * 0.5;
        let cy = f.h as f32 * 0.5;
        let pixels = render::render_frame(&bg_pixels, f.w, f.h, f.w, f.h, (cx, cy), cfg, t);

        // 写入 mem_dib
        let out_len = f.w * f.h * 4;
        let out = std::slice::from_raw_parts_mut(f.mem_dib.bits, out_len);
        out.copy_from_slice(&pixels);

        // 窗口跟随漂移移动
        let drift = lens::drift_offset(t, cfg.drift_amp);
        let nx = (f.w as f32 * 0.5 + drift.0) as i32 - (f.w as i32) / 2 + mon_x;
        let ny = (f.h as f32 * 0.5 + drift.1) as i32 - (f.h as i32) / 2 + mon_y;
        let _ = SetWindowPos(
            f.hwnd,
            HWND_TOPMOST,
            nx,
            ny,
            0,
            0,
            SWP_NOSIZE | SWP_NOACTIVATE,
        );

        // BitBlt 到窗口
        let win_dc_real = GetDC(f.hwnd);
        BitBlt(
            win_dc_real,
            0,
            0,
            f.w as i32,
            f.h as i32,
            f.mem_dc,
            0,
            0,
            SRCCOPY,
        );
        ReleaseDC(f.hwnd, win_dc_real);
        Ok(())
    }
}

/// 创建 32bpp top-down DIB section，选入 DC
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
        _ => DefWindowProcW(hwnd, msg, wparam, lparam),
    }
}
