//! render — CPU 软件渲染一帧 BGRA（premultiplied alpha）。
//! v2：椭圆吸积盘（斜视角 + 近端盘遮挡阴影下缘 = 立体感）
//!     + 螺旋坠入视界的星点（"吸"的动态）
//!     + 强透镜（lens.rs v2）。

use crate::config::Config;
use crate::lens;

/// 螺旋坠落的星点
#[derive(Debug, Clone, Copy)]
pub struct Star {
    /// 半径（rs 倍数）
    pub r: f32,
    /// 角度（弧度）
    pub ang: f32,
    /// 亮度倍率（重生时 >1 闪光）
    pub bright: f32,
    /// 坠落速度倍率
    pub speed: f32,
}

/// 星点场：确定性种子，星点螺旋坠入视界后在外圈重生
pub struct StarField {
    stars: Vec<Star>,
    rng: u64,
    rs: f32,
}

impl StarField {
    pub fn new(count: usize, rs: f32, seed: u64) -> Self {
        let mut f = Self {
            stars: Vec::with_capacity(count),
            rng: seed | 1,
            rs,
        };
        for _ in 0..count {
            let r = 2.8 + Self::rand(&mut f.rng) * 6.0; // 2.8~8.8 rs
            f.stars.push(Star {
                r: r * rs,
                ang: Self::rand(&mut f.rng) * std::f32::consts::TAU,
                bright: 0.7 + Self::rand(&mut f.rng) * 0.6,
                speed: 0.6 + Self::rand(&mut f.rng) * 0.8,
            });
        }
        f
    }

    fn rand(rng: &mut u64) -> f32 {
        *rng ^= *rng << 13;
        *rng ^= *rng >> 7;
        *rng ^= *rng << 17;
        (*rng >> 11) as f32 / (1u64 << 53) as f32
    }

    /// 推进 dt 秒。开普勒式：r 越小角速度越快，半径缓慢收缩；入视界重生。
    pub fn update(&mut self, dt: f32, rs: f32) {
        self.rs = rs;
        for s in &mut self.stars {
            let omega = 0.75 * (rs * 3.0 / s.r).powf(1.5);
            s.ang += omega * dt * s.speed;
            let fall = 1.2 * (rs * 3.0 / s.r).powf(1.5) * rs;
            s.r -= fall * dt * s.speed;
            if s.r <= rs * 2.35 {
                s.r = rs * (7.0 + Self::rand(&mut self.rng) * 2.0);
                s.ang = Self::rand(&mut self.rng) * std::f32::consts::TAU;
                s.bright = 1.4 + Self::rand(&mut self.rng) * 0.8;
                s.speed = 0.6 + Self::rand(&mut self.rng) * 0.8;
            }
            // 闪光指数衰减（min() 版本会一步暴跌）
            s.bright += (1.0 - s.bright) * (dt * 0.4).min(1.0);
        }
    }

    pub fn stars(&self) -> &[Star] {
        &self.stars
    }
}

/// 渲染一帧。bg: 桌面 BGRA 像素（宽 sw 高 sh，行序）。
/// center: 黑洞中心在【输出区域坐标系】中的坐标。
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

    // 星点场（确定性：由 cfg.rs 播种不现实，用固定种子 + time 无关；
    // 星点动画需要跨帧状态 —— v2 用 time 参数推导伪随机相位，星点随时间螺旋）
    let stars = make_stars(time, rs, cfg);

    for y in 0..out_h {
        for x in 0..out_w {
            let px = x as f32 - center.0;
            let py = y as f32 - center.1;
            let d = px.hypot(py);
            if d >= win {
                continue;
            }
            let a = lens::alpha_profile(d, rs, win);
            if a <= 0.002 {
                continue;
            }
            let (rgb, a_eff) = shade(px, py, d, rs, win, bg, sw, sh, center, cfg, time, &stars);
            let ai = (a_eff * a * 255.0).round().clamp(0.0, 255.0) as u32;
            let i = (y * out_w + x) * 4;
            let f = |c: f32| ((c * ai as f32).round().clamp(0.0, 255.0)) as u8;
            out[i] = f(rgb.2);
            out[i + 1] = f(rgb.1);
            out[i + 2] = f(rgb.0);
            out[i + 3] = ai as u8;
        }
    }
    out
}

/// 由时间推导的确定性星点（无跨帧状态，纯函数便于测试/回归）
fn rand(rng: &mut u64) -> f32 {
    *rng ^= *rng << 13;
    *rng ^= *rng >> 7;
    *rng ^= *rng << 17;
    (*rng >> 11) as f32 / (1u64 << 53) as f32
}

fn make_stars(time: f32, rs: f32, cfg: &Config) -> Vec<Star> {
    let mut stars = Vec::with_capacity(24);
    let mut seed = 0x9E3779B97F4A7C15u64;
    for _ in 0..24 {
        let ang0 = rand(&mut seed) * std::f32::consts::TAU;
        let speed = 0.6 + rand(&mut seed) * 0.8;
        let phase = rand(&mut seed) * 40.0;
        let bright0 = 0.7 + rand(&mut seed) * 0.6;
        let cycle = 14.0 / speed;
        let t = ((time + phase) % cycle) / cycle;
        let r = rs * (8.8 - 6.45 * t);
        let omega_avg = 0.75 * (3.0 / (r / rs).max(2.4)).powf(1.5);
        let ang = ang0 + omega_avg * (time + phase) * speed;
        let bright = if t < 0.04 { 1.6 } else { bright0 };
        stars.push(Star {
            r,
            ang,
            bright,
            speed,
        });
    }
    let _ = cfg;
    stars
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
    stars: &[Star],
) -> ((f32, f32, f32), f32) {
    // ---- 1. 星点（螺旋坠入，最优先：可叠在盘上）----
    let mut star_glow = 0.0f32;
    for s in stars {
        let sx = s.ang.cos() * s.r;
        let sy = s.ang.sin() * s.r * 0.85; // 与盘同视角压扁
        let dxs = px - sx;
        if dxs.abs() > rs * 0.06 {
            continue; // 粗剔除：x 距离超星点半径直接跳过
        }
        let dist = (dxs).hypot(py - sy);
        if dist < rs * 0.06 {
            let t = 1.0 - dist / (rs * 0.06);
            star_glow += t * t * s.bright;
        }
    }
    if star_glow > 0.0 {
        let glow = star_glow.min(1.3);
        // 亮白星点
        let rgb = (glow * 1.1, glow * 1.05, glow * 0.95);
        return (rgb, 1.0);
    }

    // ---- 2. 椭圆吸积盘（斜视角，先于阴影判断：近端盘遮住阴影下缘）----
    // 盘坐标系：y 压缩 0.35（视角 ~20°），近端（y>0）在阴影前面
    let dy = py / 0.35; // 椭圆坐标
    let dd = px.hypot(dy);
    let disk = disk_color(px, py, dd, d, rs, time, cfg);

    // ---- 3. 视界 + 光子环 ----
    if d <= rs * 2.6 {
        // 近端盘（dd 在盘带内且 y>0）画在阴影之上 → 立体遮挡
        if let Some(dcol) = disk {
            if py > 0.0 {
                return (dcol, 1.0);
            }
        }
        // 光子环：椭圆化（跟随盘视角），只在盘平面附近亮
        if d >= rs * 2.35 {
            let ring_dd = px.hypot(py / 0.55);
            if ring_dd >= rs * 2.3 && ring_dd <= rs * 2.75 {
                let t = ((ring_dd - rs * 2.3) / (rs * 0.45)).clamp(0.0, 1.0);
                let ring = (1.0 - t * 0.6) * (0.9 + 0.1 * (time * 2.2).sin());
                let rgb = (1.5 * ring, 1.25 * ring, 1.0 * ring);
                return (rgb, 1.0);
            }
        }
        return ((0.0, 0.0, 0.0), 1.0);
    }

    // ---- 4. 远端（y<0）盘画在阴影外（背面盘被透镜掰到上方拱起）----
    // ---- 5. 透镜桌面采样 ----
    let off = lens::deflection_px((px, py), rs, 5.0);
    let sample = (px + off.0, py + off.1);
    let sd = sample.0.hypot(sample.1);
    let lensed = if sd <= rs * 2.4 {
        None // 采样点落进阴影区 → 黑（影子放大）
    } else {
        Some(sample_bg(
            bg,
            sw,
            sh,
            sample.0 + center.0,
            sample.1 + center.1,
        ))
    };

    match (lensed, disk) {
        (Some(desktop), Some(dcol)) => {
            let da = disk_alpha(dd, rs);
            let rgb = mix(desktop, dcol, da);
            (rgb, 1.0)
        }
        (Some(desktop), None) => {
            let t = ((d - rs * 2.6) / (win - rs * 2.6)).clamp(0.0, 1.0);
            let a = 1.0 - t * t;
            (desktop, a.max(0.0))
        }
        (None, Some(dcol)) => (dcol, 1.0),
        (None, None) => ((0.0, 0.0, 0.0), 1.0),
    }
}

/// 椭圆盘颜色。dd: 椭圆坐标半径；d: 真实半径（判断远近端）。
#[allow(clippy::too_many_arguments)]
fn disk_color(
    px: f32,
    py: f32,
    dd: f32,
    d: f32,
    rs: f32,
    time: f32,
    cfg: &Config,
) -> Option<(f32, f32, f32)> {
    if dd < rs * 2.7 || dd > rs * 5.4 {
        return None;
    }
    let ang = py.atan2(px);
    let r_norm = (dd - rs * 2.7) / (rs * 2.7); // 0..1

    // 盘面纹理：双频 + 时间流动（物质旋转）
    let n = 0.5
        + 0.30 * (ang * 5.0 + r_norm * 10.0 - time * 2.2).sin()
        + 0.20 * (ang * 11.0 - r_norm * 6.0 + time * 1.1).sin();

    // 径向亮度 + 内缘热
    let radial = 1.0 - r_norm * 0.5;

    // 多普勒：左侧接近增亮
    let doppler = if px < 0.0 { 1.18 } else { 0.78 };

    // 温度色
    let (cr, cg, cb) = if r_norm < 0.3 {
        (1.15, 0.95, 0.75)
    } else if r_norm < 0.65 {
        (1.0, 0.58, 0.22)
    } else {
        (0.55, 0.18, 0.06)
    };

    let b = n.max(0.0) * radial * doppler * cfg.disk_brightness;
    let _ = d;
    Some((cr * b, cg * b, cb * b))
}

/// 盘区合成 alpha（随椭圆半径衰减）
fn disk_alpha(dd: f32, rs: f32) -> f32 {
    let t = (dd - rs * 2.7) / (rs * 2.7);
    (1.0 - t * 0.4).clamp(0.0, 1.0)
}

/// 桌面采样（最近邻 + 边缘钳制）
fn sample_bg(bg: &[u8], sw: usize, sh: usize, x: f32, y: f32) -> (f32, f32, f32) {
    if sw == 0 || sh == 0 || bg.is_empty() {
        return (0.02, 0.02, 0.03);
    }
    let xi = x.round().clamp(0.0, (sw - 1) as f32) as usize;
    let yi = y.round().clamp(0.0, (sh - 1) as f32) as usize;
    let i = (yi * sw + xi) * 4;
    if i + 2 >= bg.len() {
        return (0.02, 0.02, 0.03);
    }
    (
        bg[i + 2] as f32 / 255.0,
        bg[i + 1] as f32 / 255.0,
        bg[i] as f32 / 255.0,
    )
}

fn mix(a: (f32, f32, f32), b: (f32, f32, f32), t: f32) -> (f32, f32, f32) {
    (
        a.0 + (b.0 - a.0) * t,
        a.1 + (b.1 - a.1) * t,
        a.2 + (b.2 - a.2) * t,
    )
}
