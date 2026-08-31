//! 设置面板：原生 Win32 TRACKBAR 滑条，实时调节黑洞参数。
//! 打开方式：右键菜单 → "参数设置…"。所有滑条改动立即写回 cfg（渲染循环
//! 每帧读取），定时持久化线程自动落盘。

#![allow(non_snake_case)]

use windows::core::{w, PCWSTR};
use windows::Win32::Foundation::*;
use windows::Win32::Graphics::Gdi::{BeginPaint, EndPaint, FillRect, PAINTSTRUCT};
use windows::Win32::System::LibraryLoader::GetModuleHandleW;
use windows::Win32::Graphics::Gdi::InvalidateRect;
use windows::Win32::UI::Controls::{
    InitCommonControlsEx, ICC_BAR_CLASSES, INITCOMMONCONTROLSEX,
    TRACKBAR_CLASSW, TBS_HORZ, TBS_TOOLTIPS, TBM_SETRANGE, TBM_SETPOS,
};
// 0.58 未导出 TBM_GETPOS（= WM_USER）
const TBM_GETPOS: u32 = 0x0400;
use windows::Win32::UI::Input::KeyboardAndMouse::SetFocus;
use windows::Win32::UI::WindowsAndMessaging::*;

use crate::config::{Config, DiskLook};

/// 滑条条目定义
struct SliderDef {
    label: &'static str,
    min: f32,
    max: f32,
    /// 取值格式（小数位）
    digits: u32,
}

const SLIDERS: [SliderDef; 18] = [
    SliderDef { label: "阴影半径", min: 0.005, max: 0.100, digits: 3 }, // hole_radius
    SliderDef { label: "温度 K", min: 2000.0, max: 12000.0, digits: 0 }, // temp
    SliderDef { label: "倾角", min: 0.0, max: 3.14, digits: 2 },         // incl
    SliderDef { label: "滚转", min: -1.0, max: 1.0, digits: 2 },         // roll
    SliderDef { label: "盘内缘 rs", min: 1.2, max: 4.0, digits: 2 },     // inner
    SliderDef { label: "盘外缘 rs", min: 4.0, max: 14.0, digits: 2 },    // outer
    SliderDef { label: "不透明度", min: 0.0, max: 1.0, digits: 2 },      // opac
    SliderDef { label: "多普勒", min: 0.0, max: 1.0, digits: 2 },        // dopp
    SliderDef { label: "束流", min: 0.0, max: 4.0, digits: 2 },          // beam
    SliderDef { label: "亮度", min: 0.0, max: 4.0, digits: 2 },          // gain
    SliderDef { label: "对比", min: 0.0, max: 3.0, digits: 2 },          // contr
    SliderDef { label: "风噪", min: 0.0, max: 15.0, digits: 1 },         // wind
    SliderDef { label: "流速", min: 0.0, max: 12.0, digits: 1 },         // speed
    SliderDef { label: "曝光", min: 0.2, max: 3.0, digits: 2 },          // expo
    SliderDef { label: "星点", min: 0.0, max: 1.0, digits: 2 },          // star
    SliderDef { label: "漂移速度", min: 0.0, max: 3.0, digits: 2 },      // drift_speed
    SliderDef { label: "帧率", min: 15.0, max: 144.0, digits: 0 },       // fps
    SliderDef { label: "窗口大小×", min: 0.4, max: 3.0, digits: 2 },     // win_scale
];

const ROW_H: i32 = 34;
const MARGIN: i32 = 12;
const LABEL_W: i32 = 90;
const TRACK_W: i32 = 240;
const VALUE_W: i32 = 80;

// 控件 ID（trackbar = 1000+idx，value label = 2000+idx）
fn trk_id(i: usize) -> isize {
    1000 + i as isize
}
fn val_id(i: usize) -> isize {
    2000 + i as isize
}
const ID_SAVE: isize = 3000;
const ID_SAVE_CUSTOM: isize = 3003;
const ID_RESET: isize = 3001;
const ID_CLOSE: isize = 3002;

/// 全局：设置面板持有的 cfg 指针（同一进程单实例面板；主循环线程创建）
static mut SETTINGS_CFG: *mut Config = std::ptr::null_mut();
static mut SETTINGS_DIRTY: bool = false;

/// 从 cfg 读第 i 个参数当前值
fn get_value(i: usize) -> f32 {
    unsafe {
        let c = &*SETTINGS_CFG;
        match i {
            0 => c.hole_radius,
            1 => c.look().temp,
            2 => c.look().incl,
            3 => c.look().roll,
            4 => c.look().inner,
            5 => c.look().outer,
            6 => c.look().opac,
            7 => c.look().dopp,
            8 => c.look().beam,
            9 => c.look().gain,
            10 => c.look().contr,
            11 => c.look().wind,
            12 => c.look().speed,
            13 => c.look().expo,
            14 => c.look().star,
            15 => c.drift_speed,
            16 => c.fps as f32,
            _ => c.win_scale,
        }
    }
}

/// 把第 i 个参数新值写回 cfg
fn set_value(i: usize, v: f32) {
    unsafe {
        let c = &mut *SETTINGS_CFG;
        match i {
            0 => c.hole_radius = v,
            1 => c.temp = Some(v),
            2 => c.incl = Some(v),
            3 => {
                // roll 不在 Config 覆盖层里——写进自定义 DiskLook 的 temp 系列之外，
                // 这里临时存到 incl 无法表达；roll 走 custom 字段
                c.custom_roll = Some(v);
            }
            4 => c.custom_inner = Some(v),
            5 => c.custom_outer = Some(v),
            6 => c.custom_opac = Some(v),
            7 => c.custom_dopp = Some(v),
            8 => c.custom_beam = Some(v),
            9 => c.gain = Some(v),
            10 => c.custom_contr = Some(v),
            11 => c.custom_wind = Some(v),
            12 => c.custom_speed = Some(v),
            13 => c.expo = Some(v),
            14 => c.custom_star = Some(v),
            15 => c.drift_speed = v,
            16 => c.fps = v.round().clamp(15.0, 144.0) as u32,
            _ => c.win_scale = v,
        }
        SETTINGS_DIRTY = true;
    }
}

fn fmt_value(i: usize, v: f32) -> String {
    let d = SLIDERS[i].digits as usize;
    format!("{:.*}", d, v)
}

/// 打开设置面板（在主线程调用；返回是否成功）
pub fn open_settings(cfg: &mut Config) -> bool {
    unsafe {
        SETTINGS_CFG = cfg as *mut Config;

        // 初始化公共控件（trackbar）
        let icc = INITCOMMONCONTROLSEX {
            dwSize: std::mem::size_of::<INITCOMMONCONTROLSEX>() as u32,
            dwICC: ICC_BAR_CLASSES,
        };
        let _ = InitCommonControlsEx(&icc);

        let hinst = GetModuleHandleW(None).unwrap();
        let class = w!("LBHSettings");
        let wc = WNDCLASSW {
            lpfnWndProc: Some(settings_proc),
            hInstance: hinst.into(),
            lpszClassName: class,
            hCursor: windows::Win32::UI::WindowsAndMessaging::LoadCursorW(
                None,
                windows::Win32::UI::WindowsAndMessaging::IDC_ARROW,
            )
            .unwrap_or_default(),
            ..Default::default()
        };
        let _ = RegisterClassW(&wc);

        let n = SLIDERS.len() as i32;
        let client_w = MARGIN + LABEL_W + TRACK_W + VALUE_W + MARGIN;
        let client_h = n * ROW_H + 64;
        let (win_w, win_h) = client_to_window_size(client_w, client_h);

        let hwnd = CreateWindowExW(
            WS_EX_TOOLWINDOW | WS_EX_TOPMOST,
            class,
            w!("lazyblackhole 参数设置"),
            WS_OVERLAPPED | WS_CAPTION | WS_SYSMENU,
            CW_USEDEFAULT,
            CW_USEDEFAULT,
            win_w,
            win_h,
            None,
            None,
            hinst,
            None,
        );
        let hwnd = match hwnd {
            Ok(h) => h,
            Err(_) => return false,
        };

        // 布局控件
        for (i, def) in SLIDERS.iter().enumerate() {
            let y = MARGIN + i as i32 * ROW_H;
            // label
            let _ = CreateWindowExW(
                WINDOW_EX_STYLE(0),
                w!("STATIC"),
                PCWSTR(windows::core::HSTRING::from(def.label).as_ptr()),
                WS_CHILD | WS_VISIBLE,
                MARGIN,
                y + 6,
                LABEL_W,
                20,
                hwnd,
                None,
                hinst,
                None,
            );
            // trackbar
            let htrk = CreateWindowExW(
                WINDOW_EX_STYLE(0),
                TRACKBAR_CLASSW,
                w!(""),
                WS_CHILD | WS_VISIBLE | WINDOW_STYLE((TBS_HORZ | TBS_TOOLTIPS) as u32),
                MARGIN + LABEL_W,
                y,
                TRACK_W,
                28,
                hwnd,
                HMENU(trk_id(i) as *mut _),
                hinst,
                None,
            );
            if let Ok(t) = htrk {
                let _ = SendMessageW(t, TBM_SETRANGE, WPARAM(1), LPARAM(makelparam_range(0, 1000)));
                let cur = get_value(i);
                let pos = ((cur - def.min) / (def.max - def.min) * 1000.0).round().clamp(0.0, 1000.0) as i32;
                let _ = SendMessageW(t, TBM_SETPOS, WPARAM(1), LPARAM(pos as _));
            }
            // value label
            let _ = CreateWindowExW(
                WINDOW_EX_STYLE(0),
                w!("STATIC"),
                PCWSTR(windows::core::HSTRING::from(fmt_value(i, get_value(i))).as_ptr()),
                WS_CHILD | WS_VISIBLE,
                MARGIN + LABEL_W + TRACK_W + 8,
                y + 6,
                VALUE_W,
                20,
                hwnd,
                HMENU(val_id(i) as *mut _),
                hinst,
                None,
            );
        }

        // 底部按钮
        let by = MARGIN + n * ROW_H + 6;
        for (id, text, x) in [
            (ID_SAVE, "保存", MARGIN),
            (ID_SAVE_CUSTOM, "另存为自定义方案", MARGIN + 90),
            (ID_RESET, "重置(方案默认)", MARGIN + 240),
            (ID_CLOSE, "关闭", MARGIN + 380),
        ] {
            let _ = CreateWindowExW(
                WINDOW_EX_STYLE(0),
                w!("BUTTON"),
                PCWSTR(windows::core::HSTRING::from(text).as_ptr()),
                WS_CHILD | WS_VISIBLE | WINDOW_STYLE(BS_PUSHBUTTON as u32),
                x,
                by,
                140,
                28,
                hwnd,
                HMENU(id as *mut _),
                hinst,
                None,
            );
        }

        let _ = ShowWindow(hwnd, SW_SHOW);
        let _ = SetFocus(hwnd);
        true
    }
}

fn makelparam_range(lo: i32, hi: i32) -> isize {
    (((hi & 0xFFFF) << 16) | (lo & 0xFFFF)) as isize
}

fn client_to_window_size(cw: i32, ch: i32) -> (i32, i32) {
    unsafe {
        let mut rect = RECT { left: 0, top: 0, right: cw, bottom: ch };
        let _ = AdjustWindowRectEx(
            &mut rect,
            WS_OVERLAPPED | WS_CAPTION | WS_SYSMENU,
            false,
            WS_EX_TOOLWINDOW,
        );
        (rect.right - rect.left, rect.bottom - rect.top)
    }
}

unsafe extern "system" fn settings_proc(
    hwnd: HWND,
    msg: u32,
    wparam: WPARAM,
    lparam: LPARAM,
) -> LRESULT {
    match msg {
        WM_HSCROLL => {
            // 找出发出滚动的 trackbar（lparam = 控件句柄）
            let ctl = HWND(lparam.0 as *mut _);
            if !ctl.is_invalid() {
                let id = GetDlgCtrlID(ctl);
                if id >= 1000 && id < 1000 + SLIDERS.len() as i32 {
                    let i = (id - 1000) as usize;
                    let pos = SendMessageW(ctl, TBM_GETPOS, WPARAM(0), LPARAM(0)).0 as f32;
                    let def = &SLIDERS[i];
                    let v = def.min + pos / 1000.0 * (def.max - def.min);
                    set_value(i, v);
                    // 更新 value label
                    if let Ok(hwnd_val) = GetDlgItem(hwnd, val_id(i) as i32) {
                        let _ = SetWindowTextW(
                            hwnd_val,
                            PCWSTR(windows::core::HSTRING::from(fmt_value(i, v)).as_ptr()),
                        );
                    }
                }
            }
            LRESULT(0)
        }
        WM_COMMAND => {
            let id = (wparam.0 & 0xFFFF) as isize;
            match id {
                ID_CLOSE => {
                    let _ = DestroyWindow(hwnd);
                }
                ID_RESET => {
                    unsafe {
                        // 恢复当前方案的出厂默认：清自定义覆盖 + 全局参数回默认
                        if !SETTINGS_CFG.is_null() {
                            let c = &mut *SETTINGS_CFG;
                            c.temp = None;
                            c.incl = None;
                            c.gain = None;
                            c.expo = None;
                            c.custom_name = None;
                            c.custom_look = None;
                            c.custom_roll = None;
                            c.custom_inner = None;
                            c.custom_outer = None;
                            c.custom_opac = None;
                            c.custom_dopp = None;
                            c.custom_beam = None;
                            c.custom_contr = None;
                            c.custom_wind = None;
                            c.custom_speed = None;
                            c.custom_star = None;
                            c.hole_radius = 0.04;
                            c.win_scale = 1.0;
                            c.fps = 120;
                            c.drift_speed = 1.0;
                            SETTINGS_DIRTY = true;
                        }
                        // 刷新所有滑条到新值
                        for (i, def) in SLIDERS.iter().enumerate() {
                            let htrk = GetDlgItem(hwnd, trk_id(i) as i32);
                            if let Ok(t) = htrk {
                                let cur = get_value(i);
                                let pos = ((cur - def.min) / (def.max - def.min) * 1000.0)
                                    .round()
                                    .clamp(0.0, 1000.0) as i32;
                                let _ = SendMessageW(t, TBM_SETPOS, WPARAM(1), LPARAM(pos as _));
                            }
                            let hwnd_val = GetDlgItem(hwnd, val_id(i) as i32);
                            if let Ok(hv) = hwnd_val {
                                let _ = SetWindowTextW(
                                    hv,
                                    PCWSTR(windows::core::HSTRING::from(fmt_value(i, get_value(i))).as_ptr()),
                                );
                            }
                        }
                    }
                    let _ = MessageBoxW(
                        hwnd,
                        w!("已恢复为当前方案的默认参数（未写盘——点「保存」生效）"),
                        w!("lazyblackhole"),
                        MB_OK | MB_ICONINFORMATION,
                    );
                }
                ID_SAVE => {
                    unsafe {
                        // 写 json + 若 win_scale 变化请求窗口重建
                        if !SETTINGS_CFG.is_null() {
                            let c = &mut *SETTINGS_CFG;
                            let cur_rh = c.hole_radius;
                            let ws = c.win_scale;
                            let rh = cur_rh * 1.0; // rh 由渲染侧算，这里传倍率基准
                            // 目标窗口边长 = 14 * hole_radius * mon_h * win_scale
                            // 渲染线程自己算 mon_h，这里传"需要重建"信号量：
                            let _ = rh;
                            crate::settings::request_window_resize(c);
                            let _ = ws;
                        }
                        persist_config();
                    }
                    let _ = MessageBoxW(
                        hwnd,
                        w!("已保存。窗口大小变化将在瞬间应用。"),
                        w!("lazyblackhole"),
                        MB_OK | MB_ICONINFORMATION,
                    );
                }
                ID_SAVE_CUSTOM => {
                    unsafe {
                        if !SETTINGS_CFG.is_null() {
                            let c = &mut *SETTINGS_CFG;
                            c.custom_name = Some("自定义方案".to_string());
                            c.custom_look = Some(DiskLook {
                                temp: get_value(1),
                                incl: get_value(2),
                                roll: get_value(3),
                                inner: get_value(4),
                                outer: get_value(5),
                                opac: get_value(6),
                                dopp: get_value(7),
                                beam: get_value(8),
                                gain: get_value(9),
                                contr: get_value(10),
                                wind: get_value(11),
                                speed: get_value(12),
                                expo: get_value(13),
                                star: get_value(14),
                            });
                            SETTINGS_DIRTY = true;
                        }
                        persist_config();
                    }
                    let _ = MessageBoxW(
                        hwnd,
                        w!("已保存为「自定义方案」——右键菜单的预设子菜单里选择"),
                        w!("lazyblackhole"),
                        MB_OK | MB_ICONINFORMATION,
                    );
                }
                _ => {}
            }
            LRESULT(0)
        }
        WM_ERASEBKGND => {
            // 白底
            unsafe {
                let mut ps = PAINTSTRUCT::default();
                let hdc = BeginPaint(hwnd, &mut ps);
                let _ = FillRect(
                    hdc,
                    &ps.rcPaint,
                    windows::Win32::Graphics::Gdi::HBRUSH(
                        (windows::Win32::Graphics::Gdi::COLOR_WINDOW.0 + 1) as *mut _,
                    ),
                );
                let _ = EndPaint(hwnd, &ps);
            }
            LRESULT(1)
        }
        WM_CLOSE => {
            unsafe {
                let _ = DestroyWindow(hwnd);
            }
            LRESULT(0)
        }
        WM_DESTROY => LRESULT(0),
        _ => DefWindowProcW(hwnd, msg, wparam, lparam),
    }
}

/// 设置面板是否改过参数（供持久化判断）
pub fn take_dirty() -> bool {
    unsafe {
        let d = SETTINGS_DIRTY;
        SETTINGS_DIRTY = false;
        d
    }
}

/// 让面板滑条刷新（cfg 外部变化时调用；简化：暂不实现反向同步）
pub fn refresh(hwnd_main: HWND) {
    unsafe {
        // 遍历顶层窗口找设置面板
        unsafe extern "system" fn cb(hwnd: HWND, _lp: LPARAM) -> BOOL {
            let mut name = [0u16; 64];
            let n = GetClassNameW(hwnd, &mut name);
            let s = String::from_utf16_lossy(&name[..n as usize]);
            if s == "LBHSettings" {
                let _ = InvalidateRect(hwnd, None, true);
            }
            true.into()
        }
        let _ = EnumWindows(Some(cb), LPARAM(0));
    }
}


/// 保存按钮：请求渲染线程按 win_scale 调整窗口尺寸并重建 GPU
pub fn request_window_resize(cfg: &Config) {
    unsafe {
        if !SETTINGS_CFG.is_null() {
            let c = &*SETTINGS_CFG;
            // 渲染线程用 mon_h 计算：这里发 win_scale 相对的"重建"信号——
            // 传 1（表示需要重建），渲染线程读 cfg.win_scale 自行算尺寸
            REQUEST_SIZE_FLAG.store(1, std::sync::atomic::Ordering::Relaxed);
        }
    }
}

pub static REQUEST_SIZE_FLAG: std::sync::atomic::AtomicU32 = std::sync::atomic::AtomicU32::new(0);

/// 写 json（exe 旁）
pub fn persist_config() {
    unsafe {
        if !SETTINGS_CFG.is_null() {
            let c = &*SETTINGS_CFG;
            if let Ok(j) = serde_json::to_string_pretty(c) {
                if let Some(p) = std::env::current_exe()
                    .ok()
                    .and_then(|d| d.parent().map(|d| d.join("lazyblackhole.json")))
                {
                    let _ = std::fs::write(p, j);
                }
            }
        }
    }
}
