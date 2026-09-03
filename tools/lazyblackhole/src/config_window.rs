#![cfg(windows)]

use crate::config::{load_runtime_config, RuntimeConfig};
use windows::core::{w, PCWSTR};
use windows::Win32::Foundation::{HWND, LPARAM, LRESULT, WPARAM};
use windows::Win32::System::LibraryLoader::GetModuleHandleW;
use windows::Win32::UI::WindowsAndMessaging::*;

const ID_HOLE: i32 = 101;
const ID_GAIN: i32 = 102;
const ID_TEMP: i32 = 103;
const ID_EXPOSURE: i32 = 104;
const ID_SPEED: i32 = 105;
const ID_STAR: i32 = 106;
const ID_INCL: i32 = 107;
const ID_DISTORTION: i32 = 108;
const ID_INITIAL_SIZE: i32 = 109;
const ID_PLAY_MODE: i32 = 110;
const ID_LIGHTING: i32 = 111;
const ID_GROW: i32 = 112;
const ID_SAVE: usize = 200;
const ID_CANCEL: usize = 201;
const CHECKED: usize = 1;

const LABELS: [&str; 12] = [
    "holeRadius",
    "diskGain",
    "diskTemp",
    "exposure",
    "spd",
    "starGain",
    "diskIncl",
    "distortion",
    "initialSize",
    "playMode (0/1/2)",
    "lightingEffect (0/1)",
    "growEnabled (0/1)",
];

fn utf16(value: &str) -> Vec<u16> {
    value.encode_utf16().chain(std::iter::once(0)).collect()
}

unsafe fn create_child(
    class_name: PCWSTR,
    text: PCWSTR,
    style: WINDOW_STYLE,
    x: i32,
    y: i32,
    width: i32,
    height: i32,
    parent: HWND,
    id: usize,
) -> HWND {
    CreateWindowExW(
        WINDOW_EX_STYLE(0),
        class_name,
        text,
        style,
        x,
        y,
        width,
        height,
        parent,
        HMENU(id as *mut std::ffi::c_void),
        GetModuleHandleW(None).unwrap(),
        None,
    )
    .unwrap_or_default()
}

unsafe fn get_edit(parent: HWND, id: i32, fallback: f32) -> f32 {
    let mut buffer = [0u16; 64];
    let hwnd = GetDlgItem(parent, id).unwrap_or_default();
    let length = GetWindowTextW(hwnd, &mut buffer);
    String::from_utf16_lossy(&buffer[..length.max(0) as usize])
        .trim()
        .parse()
        .unwrap_or(fallback)
}

unsafe fn checked(parent: HWND, id: i32) -> bool {
    SendMessageW(
        GetDlgItem(parent, id).unwrap_or_default(),
        BM_GETCHECK,
        WPARAM(0),
        LPARAM(0),
    )
    .0 == CHECKED as isize
}

unsafe fn save_from_window(hwnd: HWND) {
    let config = RuntimeConfig {
        hole_radius: get_edit(hwnd, ID_HOLE, -1.0),
        disk_gain: get_edit(hwnd, ID_GAIN, -1.0),
        disk_temp: get_edit(hwnd, ID_TEMP, -1.0),
        exposure: get_edit(hwnd, ID_EXPOSURE, -1.0),
        speed: get_edit(hwnd, ID_SPEED, -1.0),
        star_gain: get_edit(hwnd, ID_STAR, -1.0),
        disk_incl: get_edit(hwnd, ID_INCL, -1.0),
        play_mode: get_edit(hwnd, ID_PLAY_MODE, 0.0) as i32,
        lighting_effect: checked(hwnd, ID_LIGHTING),
        distortion: get_edit(hwnd, ID_DISTORTION, 1.0).max(0.0),
        grow_enabled: checked(hwnd, ID_GROW),
        initial_size: get_edit(hwnd, ID_INITIAL_SIZE, 0.3).clamp(0.01, 1.0),
    };
    let _ = crate::config::save_runtime_config("blackhole_advanced.txt", &config);
}

unsafe extern "system" fn window_proc(hwnd: HWND, msg: u32, wp: WPARAM, lp: LPARAM) -> LRESULT {
    match msg {
        WM_CREATE => {
            let config = load_runtime_config("blackhole_advanced.txt");
            let values = [
                config.hole_radius,
                config.disk_gain,
                config.disk_temp,
                config.exposure,
                config.speed,
                config.star_gain,
                config.disk_incl,
                config.distortion,
                config.initial_size,
                config.play_mode as f32,
            ];
            for (index, label) in LABELS.iter().enumerate() {
                let label_text = utf16(label);
                create_child(
                    w!("STATIC"),
                    PCWSTR(label_text.as_ptr()),
                    WS_CHILD | WS_VISIBLE,
                    18,
                    18 + index as i32 * 30,
                    170,
                    24,
                    hwnd,
                    1000 + index,
                );
                if index < 10 {
                    let value = utf16(&format!("{:.4}", values[index]));
                    create_child(
                        w!("EDIT"),
                        PCWSTR(value.as_ptr()),
                        WS_CHILD | WS_VISIBLE | WINDOW_STYLE(ES_AUTOHSCROLL as u32),
                        195,
                        15 + index as i32 * 30,
                        150,
                        24,
                        hwnd,
                        (ID_HOLE + index as i32) as usize,
                    );
                }
            }
            let lighting = utf16("lightingEffect");
            let lighting_hwnd = create_child(
                w!("BUTTON"),
                PCWSTR(lighting.as_ptr()),
                WS_CHILD | WS_VISIBLE | WINDOW_STYLE(BS_AUTOCHECKBOX as u32),
                18,
                318,
                220,
                24,
                hwnd,
                ID_LIGHTING as usize,
            );
            if config.lighting_effect {
                SendMessageW(lighting_hwnd, BM_SETCHECK, WPARAM(CHECKED), LPARAM(0));
            }
            let grow = utf16("growEnabled");
            let grow_hwnd = create_child(
                w!("BUTTON"),
                PCWSTR(grow.as_ptr()),
                WS_CHILD | WS_VISIBLE | WINDOW_STYLE(BS_AUTOCHECKBOX as u32),
                18,
                348,
                220,
                24,
                hwnd,
                ID_GROW as usize,
            );
            if config.grow_enabled {
                SendMessageW(grow_hwnd, BM_SETCHECK, WPARAM(CHECKED), LPARAM(0));
            }
            let save = utf16("保存并关闭");
            let cancel = utf16("取消");
            create_child(
                w!("BUTTON"),
                PCWSTR(save.as_ptr()),
                WS_CHILD | WS_VISIBLE | WINDOW_STYLE(BS_DEFPUSHBUTTON as u32),
                205,
                395,
                120,
                30,
                hwnd,
                ID_SAVE,
            );
            create_child(
                w!("BUTTON"),
                PCWSTR(cancel.as_ptr()),
                WS_CHILD | WS_VISIBLE | WINDOW_STYLE(BS_PUSHBUTTON as u32),
                335,
                395,
                80,
                30,
                hwnd,
                ID_CANCEL,
            );
            LRESULT(0)
        }
        WM_COMMAND => {
            match (wp.0 & 0xffff) as usize {
                ID_SAVE => {
                    save_from_window(hwnd);
                    DestroyWindow(hwnd).ok();
                }
                ID_CANCEL => {
                    DestroyWindow(hwnd).ok();
                }
                _ => {}
            }
            LRESULT(0)
        }
        WM_CLOSE => {
            DestroyWindow(hwnd).ok();
            LRESULT(0)
        }
        WM_DESTROY => {
            PostQuitMessage(0);
            LRESULT(0)
        }
        _ => DefWindowProcW(hwnd, msg, wp, lp),
    }
}

pub fn show_blocking() {
    unsafe {
        let instance = GetModuleHandleW(None).unwrap();
        let class_name = w!("LazyBlackholeRustConfig");
        let class = WNDCLASSW {
            lpfnWndProc: Some(window_proc),
            hInstance: instance.into(),
            lpszClassName: class_name,
            ..Default::default()
        };
        RegisterClassW(&class);
        let title = utf16("Lazy Black Hole 参数设置");
        let hwnd = CreateWindowExW(
            WS_EX_APPWINDOW,
            class_name,
            PCWSTR(title.as_ptr()),
            WS_OVERLAPPEDWINDOW | WS_VISIBLE,
            300,
            180,
            460,
            480,
            None,
            None,
            instance,
            None,
        )
        .unwrap_or_default();
        if hwnd.0.is_null() {
            return;
        }
        let mut msg = MSG::default();
        while GetMessageW(&mut msg, None, 0, 0).into() {
            let _ = TranslateMessage(&msg);
            DispatchMessageW(&msg);
        }
    }
}

pub fn show() {
    std::thread::spawn(show_blocking);
}
