//! 频谱绘制：把 64 段对数频段铺满整个宽度（一列一根细柱），1/8 格高度 + 竖直渐变。
//!
//! 音频来自 `visualizer`（WASAPI 环回 + FFT）。

use ratatui::style::{Color, Style as TStyle};
use ratatui::text::{Line, Span};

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

/// 柱身颜色：暗色系，低频偏红 → 高频偏青蓝，越高的位置略亮（整体压暗，不扎眼）
fn bar_color(x_frac: f32, h_frac: f32) -> Color {
    let hue = 0.60 * x_frac;
    let val = (0.28 + 0.44 * h_frac).clamp(0.0, 1.0);
    let (r, g, b) = hsv(hue, 0.55, val);
    Color::Rgb(r, g, b)
}

/// 峰值余辉：同色但很淡（一条细亮线，不是霓虹）
fn peak_color(x_frac: f32) -> Color {
    let hue = 0.60 * x_frac;
    let (r, g, b) = hsv(hue, 0.16, 0.82);
    Color::Rgb(r, g, b)
}

/// 最近邻取样（不做插值：相邻柱要有差别，才看得出"一根一根在跳"）
fn nearest(bands: &[f32], n: usize) -> Vec<f32> {
    if bands.is_empty() || n == 0 {
        return Vec::new();
    }
    if n == 1 || bands.len() == 1 {
        return vec![bands[0]];
    }
    (0..n)
        .map(|i| {
            let idx = (i * (bands.len() - 1) + (n - 1) / 2) / (n - 1);
            bands[idx.min(bands.len() - 1)]
        })
        .collect()
}

/// 画频谱：width 列 × height 行。够宽时"柱 + 空隙"交替，柱子才一根根分得开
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
    let gap = width >= 56;
    let step = if gap { 2 } else { 1 };
    let nbars = width.div_ceil(step);
    let cols = nearest(bands, nbars);
    let pk = nearest(peaks, nbars);

    let mut lines = Vec::with_capacity(height);
    for row in 0..height {
        let from_bottom = (height - 1 - row) as f32;
        let mut spans: Vec<Span<'static>> = Vec::with_capacity(width);
        for x in 0..width {
            if gap && x % 2 == 1 {
                spans.push(Span::raw(" "));
                continue;
            }
            let bi = (x / step).min(cols.len().saturating_sub(1));
            let x_frac = if nbars > 1 {
                bi as f32 / (nbars - 1) as f32
            } else {
                0.0
            };
            let v = cols.get(bi).copied().unwrap_or(0.0);
            let units = v.clamp(0.0, 1.0) * 8.0 * height as f32;
            let here = (units - from_bottom * 8.0).clamp(0.0, 8.0);
            let h_frac = (from_bottom + here / 8.0) / height as f32;

            // 峰值落在这一格 → 画一条淡亮线（余辉）
            let peak_units =
                pk.get(bi).copied().unwrap_or(0.0).clamp(0.0, 1.0) * 8.0 * height as f32;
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
    fn nearest_spans_full_range() {
        let bands: Vec<f32> = (0..64).map(|i| i as f32 / 63.0).collect();
        let got = nearest(&bands, 10);
        assert_eq!(got.len(), 10);
        assert!(got[0] < 0.05, "第一根应接近最低频");
        assert!(got[9] > 0.95, "最后一根应接近最高频");
        let one = nearest(&bands, 1);
        assert_eq!(one.len(), 1);
        assert!(nearest(&[], 5).is_empty());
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
