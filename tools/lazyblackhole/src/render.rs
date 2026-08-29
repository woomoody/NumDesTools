//! render — CPU 软件渲染一帧 BGRA（premultiplied alpha）。
//! 输入：桌面像素（BGRA8）+ 视界半径 + 透镜参数 + 相位。
//! 视觉：引力透镜（桌面扭曲）→ 光子环 → 吸积盘（程序化，双频 fbm 近似）
//!       → 多普勒不对称（接近侧亮）→ 视界纯黑。
//! 纯确定性函数（除噪声相位），便于回归。

use crate::config::Config;
use crate::lens;

/// 渲染一帧。bg: 桌面 BGRA 像素（宽 sw 高 sh，行序），
/// 返回 (w,h) 尺寸的 BGRA premultiplied 帧。
/// center: 黑洞中心在【输出区域坐标系】中的坐标（= 桌面坐标 - 输出区域左上角）。
#[allow(clippy::too_many_arguments)]
pub fn render_frame(
    bg: &[u8],
    sw: usize,
    sh: usize,
    out_w: usize,
    out_h: usize,
    center: (f32, f32),
    cfg: &Config,
    time: f32,
) -> Vec<u8> {
    let rs = cfg.radius_px as f32;
    let win = rs * 8.0;
    let mut out = vec![0u8; out_w * out_h * 4];

    for y in 0..out_h {
        for x in 0..out_w {
            // 相对黑洞中心的偏移
            let px = x as f32 - center.0;
            let py = y as f32 - center.1;
            let d = px.hypot(py);
            if d >= win {
                continue; // 窗口外 alpha=0（vec 已是 0）
            }
            let a = lens::alpha_profile(d, rs, win);
            if a <= 0.002 {
                continue;
            }
            let (rgb, a_eff) = shade(px, py, d, rs, win, bg, sw, sh, center, cfg, time);
            let ai = (a_eff * a * 255.0).round().clamp(0.0, 255.0) as u32;
            let i = (y * out_w + x) * 4;
            // premultiplied alpha（rgb 0..1 × ai → 0..255，先乘再取整）
            let f = |c: f32| ((c * ai as f32).round().clamp(0.0, 255.0)) as u8;
            out[i] = f(rgb.2);
            out[i + 1] = f(rgb.1);
            out[i + 2] = f(rgb.0);
            out[i + 3] = ai as u8;
        }
    }
    out
}

/// 单像素着色。返回 (rgb 0..1, 输出 alpha 0..1)。
#[allow(clippy::too_many_arguments)]
fn shade(
    px: f32,
    py: f32,
    d: f32,
    rs: f32,
    win: f32,
    bg: &[u8],
    sw: usize,
    sh: usize,
    center: (f32, f32),
    cfg: &Config,
    time: f32,
) -> ((f32, f32, f32), f32) {
    // ---- 1. 视界内：纯黑（引力完全捕获）----
    if d <= rs * 2.6 {
        // 光子环：2.35rs~2.6rs 亮环（质子环视觉近似：紧贴阴影边缘细亮环）
        if d >= rs * 2.35 {
            let t = (d - rs * 2.35) / (rs * 0.25);
            let ring = (1.0 - t * 0.55) * (0.85 + 0.15 * (time * 2.0).sin());
            // 环色：白热偏橙
            let rgb = (1.35 * ring, 1.1 * ring, 0.85 * ring);
            return (rgb, 1.0);
        }
        return ((0.0, 0.0, 0.0), 1.0);
    }

    // ---- 2. 透镜区：采样扭曲后的桌面 ----
    let off = lens::deflection_px((px, py), rs, cfg.deflection_k);
    let sample_d = d + off.0.hypot(off.1);
    let lensed = if sample_d <= rs * 2.6 {
        // 采样点落进视界 → 黑（影子被放大，符合真实透镜）
        None
    } else {
        // 采样桌面：输出坐标 + 偏移 = 桌面坐标
        // （输出区域原点对齐桌面，center 只用于定黑洞位置）
        let sx = px + off.0;
        let sy = py + off.1;
        // 输出坐标系平移回桌面坐标系（输出区域中心 = 黑洞中心在桌面的投影）
        Some(sample_bg(bg, sw, sh, sx + center.0, sy + center.1))
    };

    // ---- 3. 吸积盘（含透镜像）----
    // 盘面在屏幕上的投影：以中心为圆心的环带 2.6rs~5.2rs，
    // 上方拱 = 背面盘透镜像，下方 U = 底面透镜像。
    // 用角度+半径的程序化噪声近似盘面纹理。
    let disk = disk_color(px, py, d, rs, time, cfg);

    match (lensed, disk) {
        (Some(desktop), Some(dcol)) => {
            // 盘叠加在透镜桌面之上（盘 alpha 较高）
            let da = disk_alpha(d, rs);
            let rgb = mix(desktop, dcol, da);
            (rgb, 1.0)
        }
        (Some(desktop), None) => {
            // 纯透镜桌面：透镜扭曲可见区 alpha 从 1（近阴影）平滑降到 0（远处）
            let t = ((d - rs * 2.6) / (win - rs * 2.6)).clamp(0.0, 1.0);
            let a = 1.0 - t * t; // 二次衰减
            (desktop, a.max(0.0))
        }
        (None, Some(dcol)) => (dcol, 1.0),
        (None, None) => ((0.0, 0.0, 0.0), 1.0),
    }
}

/// 吸积盘颜色（含多普勒不对称），返回 None 表示不在盘上。
fn disk_color(
    px: f32,
    py: f32,
    d: f32,
    rs: f32,
    time: f32,
    cfg: &Config,
) -> Option<(f32, f32, f32)> {
    if d < rs * 2.6 || d > rs * 4.4 {
        return None;
    }
    // 盘投影带内再细分：真实盘是赤道面上的环，透镜像占上下拱。
    // 视觉近似：按角度把环带分成"正面盘"（左右两侧较薄）与"上下拱"（透镜像较厚）。
    let ang = py.atan2(px); // -PI..PI
    let r_norm = (d - rs * 2.6) / (rs * 1.8); // 0..1

    // 盘面纹理：双频正弦近似 fbm（确定性，CPU 便宜）
    let n = 0.5
        + 0.28 * (ang * 6.0 + r_norm * 9.0 - time * 1.4).sin()
        + 0.22 * (ang * 13.0 - r_norm * 5.0 + time * 0.7).sin();

    // 径向亮度：内缘最亮
    let radial = 1.0 - r_norm * 0.55;

    // 多普勒：左侧（朝观察者运动）增亮，右侧减暗。
    // 盘旋转方向：ang 增大方向。接近侧 = ang ≈ +PI/2 或 -PI/2 之一，取左半 x<0。
    let doppler = if px < 0.0 { 1.35 } else { 0.7 };

    // 温度色：内白热 → 外橙红
    let (cr, cg, cb) = if r_norm < 0.3 {
        (1.30, 1.12, 0.92)
    } else if r_norm < 0.65 {
        (1.05, 0.62, 0.25)
    } else {
        (0.55, 0.18, 0.06)
    };

    let b = n.max(0.0) * radial * doppler * cfg.disk_brightness;
    Some((cr * b, cg * b, cb * b))
}

/// 盘区合成 alpha（盘基本不透明，向外略减）
fn disk_alpha(d: f32, rs: f32) -> f32 {
    let t = (d - rs * 2.6) / (rs * 1.8);
    (1.0 - t * 0.35).clamp(0.0, 1.0)
}

/// 桌面采样（最近邻 + 边缘钳制），BGRA → (b,g,r,a) 归一化 rgb
fn sample_bg(bg: &[u8], sw: usize, sh: usize, x: f32, y: f32) -> (f32, f32, f32) {
    if sw == 0 || sh == 0 || bg.is_empty() {
        return (0.02, 0.02, 0.03); // 无桌面时深空底色
    }
    let xi = x.round().clamp(0.0, (sw - 1) as f32) as usize;
    let yi = y.round().clamp(0.0, (sh - 1) as f32) as usize;
    let i = (yi * sw + xi) * 4;
    if i + 2 >= bg.len() {
        return (0.02, 0.02, 0.03);
    }
    // BGRA 存储 → 返回 rgb
    (
        bg[i + 2] as f32 / 255.0,
        bg[i + 1] as f32 / 255.0,
        bg[i] as f32 / 255.0,
    )
}

/// 颜色混合
fn mix(a: (f32, f32, f32), b: (f32, f32, f32), t: f32) -> (f32, f32, f32) {
    (
        a.0 + (b.0 - a.0) * t,
        a.1 + (b.1 - a.1) * t,
        a.2 + (b.2 - a.2) * t,
    )
}
