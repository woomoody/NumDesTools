//! main — 入口。GUI 子系统（无控制台窗口）。

#![windows_subsystem = "windows"]

fn main() {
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
