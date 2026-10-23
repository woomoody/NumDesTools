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

/// 柱身颜色：低频红 → 高频琥珀（色相只走暖色段，不出现蓝），越高的位置越亮
fn bar_color(x_frac: f32, h_frac: f32) -> Color {
    let hue = 0.12 * x_frac;
    let val = (0.30 + 0.45 * h_frac).clamp(0.0, 1.0);
    let (r, g, b) = hsv(hue, 0.60, val);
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
        let lines = spectrum(80, 5, &bands, (120, 200, 160));
        assert_eq!(lines.len(), 5);
        for l in &lines {
            let w: usize = l.spans.iter().map(|s| s.content.chars().count()).sum();
            assert_eq!(w, 80, "每行应正好 80 列（一列一根柱）");
        }
    }

    #[test]
    fn silence_draws_nothing() {
        let bands = vec![0.0f32; 64];
        let lines = spectrum(30, 4, &bands, (0, 200, 0));
        let blocks: usize = lines
            .iter()
            .flat_map(|l| l.spans.iter())
            .filter(|s| s.content.chars().any(|c| c != ' '))
            .count();
        assert_eq!(blocks, 0, "静音时应全是空格");
    }

    #[test]
    fn bars_brighten_with_height() {
        let Color::Rgb(b_r, ..) = bar_color(0.0, 0.0) else {
            unreachable!()
        };
        let Color::Rgb(t_r, ..) = bar_color(0.0, 1.0) else {
            unreachable!()
        };
        assert!(t_r > b_r, "高处应比低处亮，实际 {b_r} vs {t_r}");
    }

    #[test]
    fn colors_run_red_to_amber_and_never_blue() {
        let rgb = |x| match bar_color(x, 1.0) {
            Color::Rgb(r, g, b) => (r, g, b),
            _ => unreachable!(),
        };
        let (r0, g0, _) = rgb(0.0);
        let (_, g1, _) = rgb(1.0);
        assert!(r0 > g0, "左端应偏红，实际 {:?}", rgb(0.0));
        assert!(
            g1 > g0,
            "右端应更偏黄，实际 {:?} vs {:?}",
            rgb(1.0),
            rgb(0.0)
        );
        for i in 0..=10 {
            let (r, _, b) = rgb(i as f32 / 10.0);
            assert!(
                r > b,
                "不应出现蓝色调，x={i} 实际 {:?}",
                rgb(i as f32 / 10.0)
            );
        }
    }
}
