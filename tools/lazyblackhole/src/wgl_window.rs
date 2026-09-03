#![cfg(windows)]

use std::ffi::{c_void, CString};
use std::mem::size_of;
use windows::core::{PCSTR, PCWSTR};
use windows::Win32::Foundation::{GetLastError, HWND, LPARAM, LRESULT, WPARAM};
use windows::Win32::Graphics::Gdi::{GetDC, ReleaseDC};
use windows::Win32::Graphics::OpenGL::{
    wglCreateContext, wglDeleteContext, wglGetProcAddress, wglMakeCurrent, ChoosePixelFormat,
    SetPixelFormat, SwapBuffers, HGLRC, PFD_DOUBLEBUFFER, PFD_DRAW_TO_WINDOW, PFD_MAIN_PLANE,
    PFD_PIXEL_TYPE, PFD_SUPPORT_OPENGL, PFD_TYPE_RGBA, PIXELFORMATDESCRIPTOR,
};
use windows::Win32::System::LibraryLoader::{GetModuleHandleW, GetProcAddress};
use windows::Win32::UI::WindowsAndMessaging::*;

const CLASS_NAME: PCWSTR = windows::core::w!("LazyBlackholeRustWgl");
const WGL_CONTEXT_MAJOR_VERSION_ARB: i32 = 0x2091;
const WGL_CONTEXT_MINOR_VERSION_ARB: i32 = 0x2092;
const WGL_CONTEXT_PROFILE_MASK_ARB: i32 = 0x9126;
const WGL_CONTEXT_COMPATIBILITY_PROFILE_BIT_ARB: i32 = 0x00000002;

type WglCreateContextAttribs = unsafe extern "system" fn(HDC, HGLRC, *const i32) -> HGLRC;
use windows::Win32::Graphics::Gdi::HDC;

pub struct WglWindow {
    pub hwnd: HWND,
    hdc: HDC,
    hglrc: HGLRC,
    pub width: i32,
    pub height: i32,
}

unsafe extern "system" fn window_proc(hwnd: HWND, msg: u32, wp: WPARAM, lp: LPARAM) -> LRESULT {
    match msg {
        WM_NCHITTEST => LRESULT(HTTRANSPARENT as isize),
        WM_NCACTIVATE => LRESULT(0),
        WM_MOUSEACTIVATE => LRESULT(MA_NOACTIVATEANDEAT as isize),
        WM_NCCALCSIZE => LRESULT(0),
        WM_ERASEBKGND => LRESULT(1),
        WM_CLOSE => {
            let _ = DestroyWindow(hwnd);
            LRESULT(0)
        }
        WM_DESTROY => {
            PostQuitMessage(0);
            LRESULT(0)
        }
        _ => DefWindowProcW(hwnd, msg, wp, lp),
    }
}

pub unsafe fn create(
    title: &str,
    _x: i32,
    _y: i32,
    width: i32,
    height: i32,
) -> Result<WglWindow, String> {
    let instance = GetModuleHandleW(None).map_err(|e| e.to_string())?;
    let class = WNDCLASSEXW {
        cbSize: size_of::<WNDCLASSEXW>() as u32,
        style: CS_OWNDC,
        lpfnWndProc: Some(window_proc),
        hInstance: instance.into(),
        lpszClassName: CLASS_NAME,
        ..Default::default()
    };
    if RegisterClassExW(&class) == 0 && GetLastError().0 != 1410 {
        return Err(format!("RegisterClassExW failed: {}", GetLastError().0));
    }
    let title_w: Vec<u16> = title.encode_utf16().chain(std::iter::once(0)).collect();
    let hwnd = CreateWindowExW(
        WS_EX_NOACTIVATE | WS_EX_TOPMOST | WS_EX_TOOLWINDOW | WS_EX_TRANSPARENT,
        CLASS_NAME,
        PCWSTR(title_w.as_ptr()),
        WS_POPUP,
        -32000,
        -32000,
        width,
        height,
        None,
        None,
        instance,
        None,
    )
    .map_err(|e| e.to_string())?;
    let hdc = GetDC(hwnd);
    if hdc.is_invalid() {
        return Err("GetDC failed".into());
    }
    let pfd = PIXELFORMATDESCRIPTOR {
        nSize: size_of::<PIXELFORMATDESCRIPTOR>() as u16,
        nVersion: 1,
        dwFlags: PFD_DRAW_TO_WINDOW | PFD_SUPPORT_OPENGL | PFD_DOUBLEBUFFER,
        iPixelType: PFD_PIXEL_TYPE(PFD_TYPE_RGBA.0),
        cColorBits: 32,
        cDepthBits: 24,
        cStencilBits: 8,
        iLayerType: PFD_MAIN_PLANE.0 as u8,
        ..Default::default()
    };
    let format = ChoosePixelFormat(hdc, &pfd);
    if format == 0 {
        return Err("ChoosePixelFormat failed".into());
    }
    SetPixelFormat(hdc, format, &pfd).map_err(|e| e.to_string())?;
    let dummy = wglCreateContext(hdc).map_err(|e| e.to_string())?;
    wglMakeCurrent(hdc, dummy).map_err(|e| e.to_string())?;
    let modern = proc_address("wglCreateContextAttribsARB")
        .map(|ptr| std::mem::transmute::<*const c_void, WglCreateContextAttribs>(ptr))
        .map(|create| {
            let attribs = [
                WGL_CONTEXT_MAJOR_VERSION_ARB,
                3,
                WGL_CONTEXT_MINOR_VERSION_ARB,
                3,
                WGL_CONTEXT_PROFILE_MASK_ARB,
                WGL_CONTEXT_COMPATIBILITY_PROFILE_BIT_ARB,
                0,
            ];
            create(hdc, HGLRC::default(), attribs.as_ptr())
        })
        .filter(|ctx| !ctx.is_invalid());
    let hglrc = modern.unwrap_or(dummy);
    if hglrc != dummy {
        wglMakeCurrent(None, None).map_err(|e| e.to_string())?;
        wglDeleteContext(dummy).map_err(|e| e.to_string())?;
    }
    wglMakeCurrent(hdc, hglrc).map_err(|e| e.to_string())?;
    Ok(WglWindow {
        hwnd,
        hdc,
        hglrc,
        width,
        height,
    })
}

pub unsafe fn show(window: &WglWindow, x: i32, y: i32) {
    let _ = SetWindowPos(
        window.hwnd,
        HWND_TOPMOST,
        x,
        y,
        window.width,
        window.height,
        SWP_NOACTIVATE | SWP_SHOWWINDOW,
    );
    let _ = ShowWindow(window.hwnd, SW_SHOWNOACTIVATE);
}

pub unsafe fn swap(window: &WglWindow) {
    let _ = SwapBuffers(window.hdc);
}

pub unsafe fn destroy(window: WglWindow) {
    let _ = wglMakeCurrent(None, None);
    let _ = wglDeleteContext(window.hglrc);
    let _ = ReleaseDC(window.hwnd, window.hdc);
    let _ = DestroyWindow(window.hwnd);
}

pub unsafe fn poll() -> bool {
    let mut msg = MSG::default();
    let mut running = true;
    while PeekMessageW(&mut msg, None, 0, 0, PM_REMOVE).as_bool() {
        if msg.message == WM_QUIT {
            running = false;
        }
        let _ = TranslateMessage(&msg);
        DispatchMessageW(&msg);
    }
    running
}

pub unsafe fn proc_address(name: &str) -> Option<*const c_void> {
    let c = CString::new(name).ok()?;
    let wgl_value = wglGetProcAddress(PCSTR(c.as_ptr() as *const u8));
    if let Some(value) = wgl_value {
        let address = value as usize;
        if address > 3 && address != usize::MAX {
            return Some(address as *const c_void);
        }
    }
    let module = GetModuleHandleW(windows::core::w!("opengl32.dll")).ok()?;
    GetProcAddress(module, PCSTR(c.as_ptr() as *const u8)).map(|p| p as *const c_void)
}
