//! win — Windows 平台：屏幕采集（GDI BitBlt）+ 分层窗口合成（UpdateLayeredWindow）。
//!
//! v1 取舍：
//! - 采集：GDI `BitBlt` 拷屏（屏保 30fps 够用，DXGI Duplication 后续可换）。
//! - 合成：`UpdateLayeredWindow` + premultiplied alpha（per-pixel，非色键）。
//! - 窗口：WS_EX_LAYERED|TRANSPARENT|TOPMOST|TOOLWINDOW，全屏大小；
//!   位图除黑洞区外全透明 → 视觉上只有黑洞；整窗鼠标穿透。
//! - 已知取舍：拍屏会拍到上一帧的黑洞（自反馈），v1 接受半帧滞后的自照。

use windows::{
    core::*, Win32::Foundation::*, Win32::Graphics::Gdi::*, Win32::System::LibraryLoader::*,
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
    screen_dc: HDC,
    mem_dc: HDC,
    ulw_dc: HDC,
    capture: Dib,
    ulw: Dib,
    screen_w: usize,
    screen_h: usize,
    hwnd: HWND,
}

pub fn run() -> Res<()> {
    let cfg = Config::load();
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

        let screen_w = GetSystemMetrics(SM_CXSCREEN).max(1) as usize;
        let screen_h = GetSystemMetrics(SM_CYSCREEN).max(1) as usize;

        let ex_style = WS_EX_LAYERED | WS_EX_TRANSPARENT | WS_EX_TOPMOST | WS_EX_TOOLWINDOW;
        let hwnd = CreateWindowExW(
            ex_style,
            class_name,
            w!("lazyblackhole"),
            WS_POPUP,
            0,
            0,
            screen_w as i32,
            screen_h as i32,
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
        let ulw_dc = CreateCompatibleDC(screen_dc);

        let capture = make_dib(&mem_dc, screen_w, screen_h)?;
        let ulw = make_dib(&ulw_dc, screen_w, screen_h)?;

        let _ = SetWindowPos(
            hwnd,
            HWND_TOPMOST,
            0,
            0,
            0,
            0,
            SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE,
        );
        let _ = ShowWindow(hwnd, SW_SHOW);

        let mut frame = Frame {
            screen_dc,
            mem_dc,
            ulw_dc,
            capture,
            ulw,
            screen_w,
            screen_h,
            hwnd,
        };

        let frame_dur = std::time::Duration::from_millis((1000.0 / cfg.fps as f64).max(1.0) as u64);
        let start = std::time::Instant::now();
        let mut msg = MSG::default();
        let mut last_commit = std::time::Instant::now();

        loop {
            while PeekMessageW(&mut msg, None, 0, 0, PM_REMOVE).as_bool() {
                if msg.message == WM_QUIT {
                    cleanup(&mut frame);
                    return Ok(());
                }
                let _ = TranslateMessage(&msg);
                DispatchMessageW(&msg);
            }

            if last_commit.elapsed() >= frame_dur {
                let t = start.elapsed().as_secs_f32();
                if let Err(e) = render_one(&mut frame, &cfg, t) {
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
    SelectObject(f.mem_dc, f.capture.old);
    SelectObject(f.ulw_dc, f.ulw.old);
    let cap_bmp: HGDIOBJ = f.capture.bmp.into();
    let ulw_bmp: HGDIOBJ = f.ulw.bmp.into();
    let _ = DeleteObject(cap_bmp);
    let _ = DeleteObject(ulw_bmp);
    let _ = DeleteDC(f.mem_dc);
    let _ = DeleteDC(f.ulw_dc);
    ReleaseDC(None, f.screen_dc);
}

/// 单帧：拍屏 → 读回 → 渲染 → 写 ULW 位图 → ULW 提交
fn render_one(f: &mut Frame, cfg: &Config, t: f32) -> Res<()> {
    unsafe {
        // 1. 拍屏
        BitBlt(
            f.mem_dc,
            0,
            0,
            f.screen_w as i32,
            f.screen_h as i32,
            f.screen_dc,
            0,
            0,
            SRCCOPY,
        )
        .map_err(|e| format!("BitBlt: {e}"))?;

        // 2. 拷一份采集像素（避免与渲染借用冲突）
        let cap_len = f.screen_w * f.screen_h * 4;
        let cap_pixels = std::slice::from_raw_parts(f.capture.bits, cap_len).to_vec();

        // 3. 黑洞中心 = 屏幕中心 + 漂移
        let drift = lens::drift_offset(t, cfg.drift_amp);
        let center = (
            f.screen_w as f32 * 0.5 + drift.0,
            f.screen_h as f32 * 0.5 + drift.1,
        );

        // 4. 只渲染黑洞周边区域
        let rs = cfg.radius_px as f32;
        let win_r = rs * 8.0;
        let bx0 = (center.0 - win_r).max(0.0) as usize;
        let by0 = (center.1 - win_r).max(0.0) as usize;
        let bx1 = ((center.0 + win_r) as usize).min(f.screen_w);
        let by1 = ((center.1 + win_r) as usize).min(f.screen_h);
        let bw = bx1.saturating_sub(bx0);
        let bh = by1.saturating_sub(by0);
        if bw == 0 || bh == 0 {
            return Ok(());
        }

        let pixels = render::render_frame(
            &cap_pixels,
            f.screen_w,
            f.screen_h,
            bw,
            bh,
            (center.0 - bx0 as f32, center.1 - by0 as f32),
            cfg,
            t,
        );

        // 5. 写 ULW 位图：整屏清零（alpha=0 → 透明），再局部覆盖
        let ulw_len = f.screen_w * f.screen_h * 4;
        let ulw_slice = std::slice::from_raw_parts_mut(f.ulw.bits, ulw_len);
        ulw_slice.fill(0);
        for row in 0..bh {
            let dst = ((by0 + row) * f.screen_w + bx0) * 4;
            let src = row * bw * 4;
            ulw_slice[dst..dst + bw * 4].copy_from_slice(&pixels[src..src + bw * 4]);
        }

        // 6. ULW 提交
        let blend = BLENDFUNCTION {
            BlendOp: AC_SRC_OVER as u8,
            SourceConstantAlpha: 255,
            AlphaFormat: AC_SRC_ALPHA as u8,
            ..Default::default()
        };
        let size = SIZE {
            cx: f.screen_w as i32,
            cy: f.screen_h as i32,
        };
        let pt_dst = POINT { x: 0, y: 0 };
        UpdateLayeredWindow(
            f.hwnd,
            None,
            None,
            Some(&size),
            f.ulw_dc,
            Some(&pt_dst),
            COLORREF(0),
            Some(&blend),
            ULW_ALPHA,
        )
        .map_err(|e| format!("UpdateLayeredWindow: {e}"))?;
        Ok(())
    }
}

/// 创建 32bpp top-down DIB section，选入 DC，返回句柄+内存指针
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
