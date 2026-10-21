//! 频谱绘制：把 64 段对数频段铺满整个宽度（一列一根细柱），1/8 格高度 + 竖直渐变。
//!
//! 音频来自 `visualizer`（WASAPI 环回 + FFT）。

use ratatui::style::{Color, Style as TStyle};
use ratatui::text::{Line, Span};

/// 把 n 段频段线性重采样成 `width` 列（一列一根柱，越宽越细腻）
pub fn resample(bands: &[f32], width: usize) -> Vec<f32> {
    if bands.is_empty() || width == 0 {
        return Vec::new();
    }
    if width == 1 {
        return vec![bands[0]];
    }
    (0..width)
        .map(|x| {
            let t = x as f32 / (width - 1) as f32 * (bands.len() - 1) as f32;
            let i = t.floor() as usize;
            let f = t - i as f32;
            let a = bands[i.min(bands.len() - 1)];
            let b = bands[(i + 1).min(bands.len() - 1)];
            a * (1.0 - f) + b * f
        })
        .collect()
}

/// HSV → RGB（h/s/v 均为 0~1）
fn hsv(h: f32, s: f32, v: f32) -> (u8, u8, u8) {
    let h = h.rem_euclid(1.0);
    let i = (h * 6.0).floor();
    let f = h * 6.0 - i;
    let p = v * (1.0 - s);
    let q = v * (1.0 - f * s);
    let t = v * (1.0 - (1.0 - f) * s);
    let (r, g, b) = match (i as i32).rem_euclid(6) {
        0 => (v, t, p),
        1 => (q, v, p),
        2 => (p, v, t),
        3 => (p, q, v),
        4 => (t, p, v),
        _ => (v, p, q),
    };
    (
        (r * 255.0).clamp(0.0, 255.0) as u8,
        (g * 255.0).clamp(0.0, 255.0) as u8,
        (b * 255.0).clamp(0.0, 255.0) as u8,
    )
}

/// 柱身颜色：横向走彩虹（低频红 → 高频蓝），越高的位置越亮
fn bar_color(x_frac: f32, h_frac: f32) -> Color {
    let hue = 0.66 * x_frac;
    let val = (0.40 + 0.60 * h_frac).clamp(0.0, 1.0);
    let (r, g, b) = hsv(hue, 0.88, val);
    Color::Rgb(r, g, b)
}

/// 峰值余辉：同色更亮更淡（偏白），一眼看出"正在掉"
fn peak_color(x_frac: f32) -> Color {
    let hue = 0.66 * x_frac;
    let (r, g, b) = hsv(hue, 0.30, 1.0);
    Color::Rgb(r, g, b)
}

/// 画频谱：width 列 × height 行，一列一根细柱 + 峰值余辉
pub fn spectrum(
    width: usize,
    height: usize,
    bands: &[f32],
    peaks: &[f32],
    _base: (u8, u8, u8),
) -> Vec<Line<'static>> {
    const LV: [char; 9] = [' ', '▁', '▂', '▃', '▄', '▅', '▆', '▇', '█'];
    if width == 0 || height == 0 || bands.is_empty() {
        return Vec::new();
    }
    let cols = resample(bands, width);
    let pk = resample(peaks, width);
    let mut lines = Vec::with_capacity(height);
    for row in 0..height {
        let from_bottom = (height - 1 - row) as f32;
        let mut spans: Vec<Span<'static>> = Vec::with_capacity(width);
        for (x, v) in cols.iter().enumerate() {
            let x_frac = if width > 1 {
                x as f32 / (width - 1) as f32
            } else {
                0.0
            };
            let units = (*v).clamp(0.0, 1.0) * 8.0 * height as f32;
            let here = (units - from_bottom * 8.0).clamp(0.0, 8.0);
            let h_frac = (from_bottom + here / 8.0) / height as f32;

            // 峰值落在这一格 → 画一条亮线（余辉）
            let peak_units =
                pk.get(x).copied().unwrap_or(0.0).clamp(0.0, 1.0) * 8.0 * height as f32;
            let peak_row = (peak_units / 8.0).floor();
            if peak_units > 0.5 && (peak_row - from_bottom).abs() < 0.5 && here < 7.9 {
                spans.push(Span::styled("▔", TStyle::default().fg(peak_color(x_frac))));
                continue;
            }

            let ch = if here >= 8.0 {
                '█'
            } else {
                LV[here.floor() as usize]
            };
            spans.push(Span::styled(
                ch.to_string(),
                TStyle::default().fg(bar_color(x_frac, h_frac)),
            ));
        }
        lines.push(Line::from(spans));
    }
    lines
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn resample_matches_width() {
        let bands: Vec<f32> = (0..64).map(|i| i as f32 / 63.0).collect();
        for w in [1usize, 7, 40, 200] {
            assert_eq!(resample(&bands, w).len(), w, "宽度 {w} 应正好 {w} 列");
        }
        let empty: Vec<f32> = Vec::new();
        assert!(resample(&empty, 10).is_empty());
    }

    #[test]
    fn resample_is_monotonic_for_ramp() {
        let bands: Vec<f32> = (0..16).map(|i| i as f32 / 15.0).collect();
        let out = resample(&bands, 40);
        for w in out.windows(2) {
            assert!(w[1] >= w[0] - 1e-6, "斜坡重采样后仍应单调不降");
        }
    }

    #[test]
    fn spectrum_fills_exact_area() {
        let bands: Vec<f32> = (0..64).map(|i| ((i as f32) * 0.3).sin().abs()).collect();
        let peaks = bands.clone();
        let lines = spectrum(80, 5, &bands, &peaks, (120, 200, 160));
        assert_eq!(lines.len(), 5);
        for l in &lines {
            let w: usize = l.spans.iter().map(|s| s.content.chars().count()).sum();
            assert_eq!(w, 80, "每行应正好 80 列（一列一根柱）");
        }
    }

    #[test]
    fn silence_draws_nothing() {
        let bands = vec![0.0f32; 64];
        let lines = spectrum(30, 4, &bands, &bands, (0, 200, 0));
        let blocks: usize = lines
            .iter()
            .flat_map(|l| l.spans.iter())
            .filter(|s| s.content.chars().any(|c| c != ' '))
            .count();
        assert_eq!(blocks, 0, "静音时应全是空格");
    }

    #[test]
    fn colors_run_across_frequency() {
        let Color::Rgb(r1, _, b1) = bar_color(0.0, 1.0) else {
            unreachable!()
        };
        let Color::Rgb(r2, _, b2) = bar_color(1.0, 1.0) else {
            unreachable!()
        };
        assert!(r1 > b1, "左端应偏红，实际 {:?}", (r1, b1));
        assert!(b2 > r2, "右端应偏蓝，实际 {:?}", (r2, b2));
    }

    #[test]
    fn peaks_show_above_bars() {
        let bands = vec![0.1f32; 32];
        let peaks = vec![0.9f32; 32];
        let lines = spectrum(32, 5, &bands, &peaks, (120, 200, 160));
        let has_peak = lines
            .iter()
            .flat_map(|l| l.spans.iter())
            .any(|s| s.content.contains('▔'));
        assert!(has_peak, "峰值应画成 ▔ 亮线");
    }
}
