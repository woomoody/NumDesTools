//! 可视化预设：频谱柱 / 等离子 / metaball / ASCII 地形。
//!
//! 参考 kew 的做法（它 spawn 外部程序 chroma 做 shader 可视化）。这里直接内置：
//! 逐格算颜色，用真彩色 + 半块字符画，Windows Terminal 就能跑，不需要 sixel。
//!
//! 音频特征全部来自 `visualizer` 采到的频段：低/中/高三段能量 + RMS + 节拍脉冲。

use ratatui::style::{Color, Style as TStyle};
use ratatui::text::{Line, Span};

#[derive(PartialEq, Clone, Copy, Debug)]
pub enum Style {
    /// 频谱柱（原来的样子）
    Spectrum,
    /// 等离子场：整屏彩色流体
    Plasma,
    /// Metaball：圆环随低频胀缩
    Metaballs,
    /// ASCII 密度地形
    Terrain,
}

impl Style {
    pub const ALL: [Style; 4] = [
        Style::Spectrum,
        Style::Plasma,
        Style::Metaballs,
        Style::Terrain,
    ];

    pub fn name(self) -> &'static str {
        match self {
            Style::Spectrum => "频谱柱",
            Style::Plasma => "等离子",
            Style::Metaballs => "Metaball",
            Style::Terrain => "地形",
        }
    }

    pub fn next(self) -> Style {
        let i = Style::ALL.iter().position(|x| *x == self).unwrap_or(0);
        Style::ALL[(i + 1) % Style::ALL.len()]
    }
}

/// 从频段推出的音频特征
#[derive(Clone, Copy, Default, Debug)]
pub struct Levels {
    pub bass: f32,
    pub mid: f32,
    pub treble: f32,
    pub rms: f32,
}

pub fn levels(bands: &[f32]) -> Levels {
    if bands.is_empty() {
        return Levels::default();
    }
    let n = bands.len();
    let avg = |a: usize, b: usize| -> f32 {
        let (a, b) = (a.min(n), b.min(n));
        if b <= a {
            return 0.0;
        }
        bands[a..b].iter().sum::<f32>() / (b - a) as f32
    };
    Levels {
        bass: avg(0, (n / 3).max(1)),
        mid: avg(n / 3, (n * 2 / 3).max(1)),
        treble: avg(n * 2 / 3, n),
        rms: bands.iter().sum::<f32>() / n as f32,
    }
}

/// 主题色相 → 调色板（保持和界面主色同一路色系，避免花得像玩具）
fn palette(x: f32, base: (u8, u8, u8), boost: f32) -> Color {
    let x = x.rem_euclid(1.0);
    // 在主色色相附近来回摆动，并做明暗起伏
    let (r, g, b) = (
        base.0 as f32 / 255.0,
        base.1 as f32 / 255.0,
        base.2 as f32 / 255.0,
    );
    let mix = 0.55 + 0.45 * (x * std::f32::consts::TAU).sin();
    let bright = (0.45 + 0.85 * mix) * (0.75 + 0.5 * boost);
    let hue_shift = (x - 0.5) * 0.45;
    let (rr, gg, bb) = rotate_hue(r, g, b, hue_shift);
    Color::Rgb(
        (rr * bright * 255.0).clamp(0.0, 255.0) as u8,
        (gg * bright * 255.0).clamp(0.0, 255.0) as u8,
        (bb * bright * 255.0).clamp(0.0, 255.0) as u8,
    )
}

/// 色相旋转（简化版 HSV 旋转，够用）
fn rotate_hue(r: f32, g: f32, b: f32, shift: f32) -> (f32, f32, f32) {
    let (h, s, v) = rgb_to_hsv(r, g, b);
    let h = (h + shift).rem_euclid(1.0);
    hsv_to_rgb(h, s, v)
}

fn rgb_to_hsv(r: f32, g: f32, b: f32) -> (f32, f32, f32) {
    let max = r.max(g).max(b);
    let min = r.min(g).min(b);
    let d = max - min;
    let h = if d < 1e-6 {
        0.0
    } else if max == r {
        ((g - b) / d).rem_euclid(6.0) / 6.0
    } else if max == g {
        ((b - r) / d + 2.0) / 6.0
    } else {
        ((r - g) / d + 4.0) / 6.0
    };
    let s = if max <= 0.0 { 0.0 } else { d / max };
    (h, s, max)
}

fn hsv_to_rgb(h: f32, s: f32, v: f32) -> (f32, f32, f32) {
    let i = (h * 6.0).floor();
    let f = h * 6.0 - i;
    let p = v * (1.0 - s);
    let q = v * (1.0 - f * s);
    let t = v * (1.0 - (1.0 - f) * s);
    match (i as i32).rem_euclid(6) {
        0 => (v, t, p),
        1 => (q, v, p),
        2 => (p, v, t),
        3 => (p, q, v),
        4 => (t, p, v),
        _ => (v, p, q),
    }
}

/// 画一帧：返回 area.height 行
pub fn render(
    style: Style,
    width: usize,
    height: usize,
    bands: &[f32],
    t: f64,
    beat: f32,
    base: (u8, u8, u8),
) -> Vec<Line<'static>> {
    match style {
        Style::Spectrum => spectrum(width, height, bands, base),
        Style::Plasma => field(
            width,
            height,
            t,
            beat,
            levels(bands),
            base,
            FieldKind::Plasma,
        ),
        Style::Metaballs => field(
            width,
            height,
            t,
            beat,
            levels(bands),
            base,
            FieldKind::Metaballs,
        ),
        Style::Terrain => terrain(width, height, t, beat, levels(bands), base),
    }
}

/// 频谱柱（保留原来的形态）
fn spectrum(width: usize, height: usize, bands: &[f32], base: (u8, u8, u8)) -> Vec<Line<'static>> {
    const LV: [char; 9] = [' ', '▁', '▂', '▃', '▄', '▅', '▆', '▇', '█'];
    if bands.is_empty() || height == 0 || width == 0 {
        return Vec::new();
    }
    let per = (width / bands.len()).max(1);
    let mut lines = Vec::with_capacity(height);
    for row in 0..height {
        let from_bottom = height - 1 - row;
        let mut spans: Vec<Span<'static>> = Vec::with_capacity(bands.len() + 1);
        for v in bands.iter() {
            let units = (*v).clamp(0.0, 1.0) * 8.0 * height as f32;
            let here = (units - from_bottom as f32 * 8.0).clamp(0.0, 8.0);
            let ch = if here >= 8.0 {
                '█'
            } else {
                LV[here.floor() as usize]
            };
            let frac = (from_bottom as f32 + here / 8.0) / height as f32;
            spans.push(Span::styled(
                std::iter::repeat_n(ch, per).collect::<String>(),
                TStyle::default().fg(palette(frac * 0.6, base, frac)),
            ));
        }
        if per * bands.len() < width {
            spans.push(Span::raw(" ".repeat(width - per * bands.len())));
        }
        lines.push(Line::from(spans));
    }
    lines
}

#[derive(Clone, Copy)]
enum FieldKind {
    Plasma,
    Metaballs,
}

/// 等离子 / metaball：每格两个纵向像素，`▀` 上半前景、下半背景
fn field(
    width: usize,
    height: usize,
    t: f64,
    beat: f32,
    lv: Levels,
    base: (u8, u8, u8),
    kind: FieldKind,
) -> Vec<Line<'static>> {
    if width == 0 || height == 0 {
        return Vec::new();
    }
    let mut lines = Vec::with_capacity(height);
    let (w, hp) = (width as f64, (height * 2) as f64);
    let (bass, mid, treble, rms) = (
        lv.bass as f64,
        lv.mid as f64,
        lv.treble as f64,
        lv.rms as f64,
    );
    for row in 0..height {
        let mut spans: Vec<Span<'static>> = Vec::with_capacity(width);
        for x in 0..width {
            let mut px = [Color::Reset; 2];
            for (i, slot) in px.iter_mut().enumerate() {
                let y = (row * 2 + i) as f64;
                let (nx, ny) = (x as f64 / w, y / hp);
                let v = match kind {
                    FieldKind::Plasma => {
                        // 三个不同频率的波叠加，低频调制振幅、高频调制细节
                        let amp = 0.6 + bass * 2.2;
                        let s1 = ((nx * 6.0 + t * 0.9).sin() + (ny * 4.0 - t * 0.6).cos()) * amp;
                        let s2 = ((nx * 13.0 - ny * 9.0 + t * 1.7).sin()) * (0.4 + mid);
                        let s3 = ((nx * 27.0 + ny * 21.0 - t * 2.6).cos()) * (0.2 + treble * 0.9);
                        (s1 + s2 + s3) / 3.0
                    }
                    FieldKind::Metaballs => {
                        // 三个球：低频、中频、高频各管一个半径
                        let mut f = 0.0;
                        let balls = [(0.30f64, bass), (0.62, mid), (0.85, treble)];
                        for (k, &(_, c)) in balls.iter().enumerate() {
                            let cx = 0.5 + 0.34 * (t * 0.5 + k as f64 * 2.1).sin();
                            let cy = 0.5 + 0.34 * (t * 0.37 + k as f64 * 1.7).cos();
                            let r = 0.10 + c * 0.42 + beat as f64 * 0.12;
                            let dx = nx - cx;
                            let dy = (ny - cy) * 0.6; // 字符高宽比补偿
                            let d = (dx * dx + dy * dy).sqrt();
                            f += (r / (d + 0.02)).min(3.0);
                        }
                        f / 3.0 - 0.4
                    }
                };
                let ax = (v * 0.9 + 0.5).clamp(0.0, 1.0) as f32;
                *slot = palette(ax + rms as f32 * 0.2, base, ax);
            }
            spans.push(Span::styled("▀", TStyle::default().fg(px[0]).bg(px[1])));
        }
        lines.push(Line::from(spans));
    }
    lines
}

/// ASCII 密度地形：字符疏密表现高度，颜色表现亮度
fn terrain(
    width: usize,
    height: usize,
    t: f64,
    beat: f32,
    lv: Levels,
    base: (u8, u8, u8),
) -> Vec<Line<'static>> {
    const RAMP: [char; 10] = [' ', '.', ':', '-', '=', '+', '*', '#', '%', '@'];
    if width == 0 || height == 0 {
        return Vec::new();
    }
    let mut lines = Vec::with_capacity(height);
    let (bass, treble) = (lv.bass as f64, lv.treble as f64);
    let beat = beat as f64;
    for row in 0..height {
        let mut spans: Vec<Span<'static>> = Vec::with_capacity(width);
        for x in 0..width {
            let nx = x as f64 / width as f64;
            let ny = row as f64 / height as f64;
            // 行波 + 低频鼓包 + 节拍脉冲
            let wave = ((nx * 9.0 + t * 1.1).sin()
                + (nx * 17.0 - t * 1.9).cos() * 0.5
                + (nx * 4.0 + ny * 3.0 + t * 0.7).sin() * 0.8)
                * (0.35 + bass * 0.9);
            let h = (0.5 + wave * 0.5 + beat * 0.1).clamp(0.0, 1.0);
            // 高度决定字符，也决定"山"的等高线感
            let level = ((h - ny * 0.9).max(0.0) * 1.6).clamp(0.0, 1.0);
            let idx = (level as f32 * (RAMP.len() - 1) as f32).round() as usize;
            let ch = RAMP[idx.min(RAMP.len() - 1)];
            let color = palette((level * 0.75 + treble * 0.15) as f32, base, level as f32);
            spans.push(Span::styled(ch.to_string(), TStyle::default().fg(color)));
        }
        lines.push(Line::from(spans));
    }
    lines
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn styles_cycle_through_all() {
        let mut s = Style::Spectrum;
        for _ in 0..4 {
            s = s.next();
        }
        assert_eq!(s, Style::Spectrum, "循环四种回到起点");
        for (i, st) in Style::ALL.iter().enumerate() {
            assert_eq!(st.next(), Style::ALL[(i + 1) % Style::ALL.len()]);
            assert!(!st.name().is_empty());
        }
    }

    #[test]
    fn levels_split_bands_into_three() {
        let bands: Vec<f32> = (0..30).map(|i| if i < 10 { 1.0 } else { 0.0 }).collect();
        let lv = levels(&bands);
        assert!(lv.bass > 0.9, "低频段应满");
        assert!(lv.mid < 0.1 && lv.treble < 0.1);
        assert!(lv.rms > 0.2 && lv.rms < 0.5);
    }

    #[test]
    fn every_style_renders_exact_size() {
        let bands: Vec<f32> = (0..24).map(|i| (i as f32 / 24.0).sin().abs()).collect();
        for st in Style::ALL {
            let lines = render(st, 40, 6, &bands, 1.23, 0.4, (120, 200, 160));
            assert_eq!(lines.len(), 6, "{} 应画 6 行", st.name());
            for l in &lines {
                let w: usize = l.spans.iter().map(|s| s.content.chars().count()).sum();
                assert_eq!(w, 40, "{} 每行应正好 40 列", st.name());
            }
        }
    }

    #[test]
    fn empty_bands_do_not_panic() {
        for st in Style::ALL {
            let lines = render(st, 10, 3, &[], 0.0, 0.0, (1, 2, 3));
            assert!(lines.len() <= 3);
        }
    }

    #[test]
    fn hsv_roundtrip() {
        let (h, s, v) = rgb_to_hsv(0.8, 0.2, 0.4);
        let (r, g, b) = hsv_to_rgb(h, s, v);
        assert!((r - 0.8).abs() < 0.01 && (g - 0.2).abs() < 0.01 && (b - 0.4).abs() < 0.01);
    }
}
