//! main — 入口。GUI 子系统（无控制台窗口）。
//!
//! Per-Monitor V2 DPI aware：必须最先设置。
//! 原因：DXGI Desktop Duplication 输出的是物理像素（如副屏 4K 竖屏 = 2160x3840），
//! 若进程不声明 DPI aware，GDI 坐标被虚拟化成逻辑像素（1234x2194 @175%），
//! 捕获帧与窗口/坐标系的尺寸对不上 → 永远拷不进纹理。
//! 声明 aware 后 GDI/DXGI 全部物理像素，管线自洽。

#![windows_subsystem = "windows"]

fn main() {
    #[cfg(windows)]
    unsafe {
        use windows::Win32::UI::HiDpi::{
            SetProcessDpiAwareness, SetProcessDpiAwarenessContext,
            DPI_AWARENESS_CONTEXT_PER_MONITOR_AWARE_V2, PROCESS_PER_MONITOR_DPI_AWARE,
        };
        let v2 = SetProcessDpiAwarenessContext(DPI_AWARENESS_CONTEXT_PER_MONITOR_AWARE_V2);
        let _ = if v2.is_err() {
            SetProcessDpiAwareness(PROCESS_PER_MONITOR_DPI_AWARE)
        } else {
            Ok(())
        };
    }

    let args: Vec<String> = std::env::args().collect();
    let _ = std::fs::write("lbh_args.log", format!("{args:?}"));
    if let Err(e) = lazyblackhole::win::run() {
        // GUI 子系统看不到 stderr，弹 MessageBox 兜底
        #[cfg(windows)]
        {
            use windows::core::*;
            use windows::Win32::UI::WindowsAndMessaging::{MessageBoxW, MB_ICONERROR, MB_OK};
            unsafe {
                let wide: Vec<u16> = format!("lazyblackhole\r\n{e}").encode_utf16().collect();
                MessageBoxW(
                    None,
                    PCWSTR::from_raw(wide.as_ptr()),
                    w!("lazyblackhole 错误"),
                    MB_OK | MB_ICONERROR,
                );
            }
        }
        #[cfg(not(windows))]
        eprintln!("[lazyblackhole] 致命错误: {e}");
        std::process::exit(1);
    }
}
