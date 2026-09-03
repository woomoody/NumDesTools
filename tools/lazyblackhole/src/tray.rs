#![cfg(windows)]

use std::sync::atomic::{AtomicBool, AtomicI32, Ordering};
use std::sync::mpsc::sync_channel;
use std::sync::{Arc, OnceLock};
use std::thread::{self, JoinHandle};
use windows::core::{w, PCWSTR};
use windows::Win32::Foundation::{HWND, LPARAM, LRESULT, POINT, WPARAM};
use windows::Win32::UI::Shell::{
    Shell_NotifyIconW, NIF_ICON, NIF_MESSAGE, NIF_TIP, NIM_ADD, NIM_DELETE, NOTIFYICONDATAW,
};
use windows::Win32::UI::WindowsAndMessaging::{
    AppendMenuW, CreatePopupMenu, CreateWindowExW, DefWindowProcW, DestroyMenu, DestroyWindow,
    GetCursorPos, GetMessageW, LoadIconW, PostThreadMessageW, RegisterClassW, SetForegroundWindow,
    TrackPopupMenu, CS_HREDRAW, CS_VREDRAW, HMENU, HWND_MESSAGE, MF_POPUP, MF_STRING,
    TPM_BOTTOMALIGN, TPM_RETURNCMD, TPM_RIGHTBUTTON, WM_APP, WM_CONTEXTMENU, WM_DESTROY,
    WM_RBUTTONUP, WM_USER, WNDCLASSW,
};

pub const TRAY_MESSAGE: u32 = WM_APP + 41;
const CMD_PAUSE: usize = 1001;
const CMD_EXIT: usize = 1002;
const CMD_SETTINGS: usize = 1003;
const CMD_PRESET_BASE: usize = 1100;
const CMD_PLAY_MODE_BASE: usize = 1200;
const CMD_QUIT_THREAD: u32 = WM_USER + 1;
const PRESET_NAMES: [&str; 16] = [
    "Inferno",
    "Gargantua",
    "M87* Donut",
    "Face-on Ember",
    "Quasar",
    "Blazar",
    "Pure Lens",
    "Inferno 2",
    "Crimson Vortex",
    "Azure Spiral",
    "Ruby Ring",
    "Ghost Halo",
    "Top-down Galaxy",
    "White Dwarf Beam",
    "Solar Forge",
    "Obsidian Eye",
];

#[derive(Clone)]
pub struct TrayState {
    paused: Arc<AtomicBool>,
    exit: Arc<AtomicBool>,
    preset: Arc<AtomicI32>,
    play_mode: Arc<AtomicI32>,
    settings: Arc<AtomicBool>,
}

pub struct Tray {
    state: TrayState,
    thread_id: u32,
    thread: Option<JoinHandle<()>>,
}

static ACTIVE: OnceLock<TrayState> = OnceLock::new();

fn utf16(value: &str) -> Vec<u16> {
    value.encode_utf16().chain(std::iter::once(0)).collect()
}

unsafe extern "system" fn tray_proc(hwnd: HWND, msg: u32, wp: WPARAM, lp: LPARAM) -> LRESULT {
    if msg == TRAY_MESSAGE && (lp.0 as u32 == WM_RBUTTONUP || lp.0 as u32 == WM_CONTEXTMENU) {
        show_menu(hwnd);
        return LRESULT(0);
    }
    if msg == CMD_QUIT_THREAD {
        windows::Win32::UI::WindowsAndMessaging::PostQuitMessage(0);
        return LRESULT(0);
    }
    if msg == WM_DESTROY {
        return LRESULT(0);
    }
    DefWindowProcW(hwnd, msg, wp, lp)
}

unsafe fn show_menu(hwnd: HWND) {
    let Some(state) = ACTIVE.get() else { return };
    let Ok(menu) = CreatePopupMenu() else { return };
    let pause_text = if state.paused.load(Ordering::Relaxed) {
        w!("继续")
    } else {
        w!("暂停")
    };
    let _ = AppendMenuW(menu, MF_STRING, CMD_PAUSE, pause_text);
    let Ok(presets) = CreatePopupMenu() else {
        return;
    };
    for (index, name) in PRESET_NAMES.iter().enumerate() {
        let text = utf16(name);
        let _ = AppendMenuW(
            presets,
            MF_STRING,
            CMD_PRESET_BASE + index,
            PCWSTR(text.as_ptr()),
        );
    }
    let _ = AppendMenuW(menu, MF_POPUP, presets.0 as usize, w!("预设"));
    let Ok(modes) = CreatePopupMenu() else { return };
    for (index, label) in ["湮灭后正序", "湮灭后倒序", "湮灭后随机"]
        .iter()
        .enumerate()
    {
        let text = utf16(label);
        let _ = AppendMenuW(
            modes,
            MF_STRING,
            CMD_PLAY_MODE_BASE + index,
            PCWSTR(text.as_ptr()),
        );
    }
    let _ = AppendMenuW(menu, MF_POPUP, modes.0 as usize, w!("切换顺序"));
    let _ = AppendMenuW(menu, MF_STRING, CMD_SETTINGS, w!("参数设置..."));
    let _ = AppendMenuW(menu, MF_STRING, CMD_EXIT, w!("退出黑洞"));
    let mut point = POINT::default();
    let _ = GetCursorPos(&mut point);
    let _ = SetForegroundWindow(hwnd);
    let command = TrackPopupMenu(
        menu,
        TPM_RETURNCMD | TPM_RIGHTBUTTON | TPM_BOTTOMALIGN,
        point.x,
        point.y,
        0,
        hwnd,
        None,
    )
    .0 as usize;
    match command {
        CMD_PAUSE => {
            state.paused.fetch_xor(true, Ordering::Relaxed);
        }
        CMD_EXIT => {
            state.exit.store(true, Ordering::Relaxed);
        }
        CMD_SETTINGS => {
            state.settings.store(true, Ordering::Relaxed);
        }
        command if (CMD_PRESET_BASE..CMD_PRESET_BASE + PRESET_NAMES.len()).contains(&command) => {
            state
                .preset
                .store((command - CMD_PRESET_BASE) as i32, Ordering::Relaxed);
        }
        command if (CMD_PLAY_MODE_BASE..CMD_PLAY_MODE_BASE + 3).contains(&command) => {
            state
                .play_mode
                .store((command - CMD_PLAY_MODE_BASE) as i32, Ordering::Relaxed);
        }
        _ => {}
    }
    let _ = DestroyMenu(menu);
}

impl Tray {
    pub fn start() -> Self {
        let state = TrayState {
            paused: Arc::new(AtomicBool::new(false)),
            exit: Arc::new(AtomicBool::new(false)),
            preset: Arc::new(AtomicI32::new(-1)),
            play_mode: Arc::new(AtomicI32::new(-1)),
            settings: Arc::new(AtomicBool::new(false)),
        };
        let _ = ACTIVE.set(state.clone());
        let thread_state = state.clone();
        let (sender, receiver) = sync_channel(1);
        let thread = thread::spawn(move || unsafe {
            let class = WNDCLASSW {
                style: CS_HREDRAW | CS_VREDRAW,
                lpfnWndProc: Some(tray_proc),
                lpszClassName: w!("LazyBlackholeRustTray"),
                ..Default::default()
            };
            let _ = RegisterClassW(&class);
            let hwnd = match CreateWindowExW(
                Default::default(),
                class.lpszClassName,
                w!(""),
                Default::default(),
                0,
                0,
                0,
                0,
                HWND_MESSAGE,
                HMENU::default(),
                None,
                None,
            ) {
                Ok(hwnd) => hwnd,
                Err(_) => {
                    let _ = sender.send(0);
                    return;
                }
            };
            let mut tip = [0u16; 128];
            let text = utf16("Lazy Black Hole");
            tip[..text.len()].copy_from_slice(&text);
            let mut nid = NOTIFYICONDATAW {
                cbSize: std::mem::size_of::<NOTIFYICONDATAW>() as u32,
                hWnd: hwnd,
                uID: 1,
                uFlags: NIF_ICON | NIF_MESSAGE | NIF_TIP,
                uCallbackMessage: TRAY_MESSAGE,
                szTip: tip,
                ..Default::default()
            };
            nid.hIcon = LoadIconW(
                None,
                windows::Win32::UI::WindowsAndMessaging::IDI_APPLICATION,
            )
            .unwrap_or_default();
            if Shell_NotifyIconW(NIM_ADD, &nid).as_bool() {
                let thread_id = windows::Win32::System::Threading::GetCurrentThreadId();
                let _ = sender.send(thread_id);
                let mut message = windows::Win32::UI::WindowsAndMessaging::MSG::default();
                while GetMessageW(&mut message, None, 0, 0).into() {
                    let _ = windows::Win32::UI::WindowsAndMessaging::TranslateMessage(&message);
                    windows::Win32::UI::WindowsAndMessaging::DispatchMessageW(&message);
                    if thread_state.exit.load(Ordering::Relaxed) {
                        break;
                    }
                }
                let _ = Shell_NotifyIconW(NIM_DELETE, &nid);
            } else {
                let _ = sender.send(0);
            }
            let _ = DestroyWindow(hwnd);
        });
        let thread_id = receiver.recv().unwrap_or(0);
        Self {
            state,
            thread_id,
            thread: Some(thread),
        }
    }

    pub fn paused(&self) -> bool {
        self.state.paused.load(Ordering::Relaxed)
    }
    pub fn take_exit(&self) -> bool {
        self.state.exit.swap(false, Ordering::Relaxed)
    }
    pub fn take_preset(&self) -> i32 {
        self.state.preset.swap(-1, Ordering::Relaxed)
    }
    pub fn take_play_mode(&self) -> i32 {
        self.state.play_mode.swap(-1, Ordering::Relaxed)
    }
    pub fn take_settings(&self) -> bool {
        self.state.settings.swap(false, Ordering::Relaxed)
    }
}

impl Drop for Tray {
    fn drop(&mut self) {
        if self.thread.is_some() && self.thread_id != 0 {
            unsafe {
                let _ = PostThreadMessageW(self.thread_id, CMD_QUIT_THREAD, WPARAM(0), LPARAM(0));
            }
        }
        if let Some(thread) = self.thread.take() {
            let _ = thread.join();
        }
    }
}
