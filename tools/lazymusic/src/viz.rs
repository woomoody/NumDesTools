//! 频谱绘制：把 64 段对数频段铺满整个宽度（一列一根细柱），1/8 格高度 + 竖直渐变。
//!
//! 音频来自 `visualizer`（WASAPI 环回 + FFT）。

use ratatui::style::{Color, Style as TStyle};
use ratatui::text::{Line, Span};

/// 柱身颜色：主色的单色明度阶梯（越高越亮），不走彩虹
fn bar_color(base: (u8, u8, u8), h_frac: f32) -> Color {
    let k = (0.30 + 0.70 * h_frac).clamp(0.0, 1.0);
    Color::Rgb(
        (base.0 as f32 * k) as u8,
        (base.1 as f32 * k) as u8,
        (base.2 as f32 * k) as u8,
    )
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
    base: (u8, u8, u8),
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
                TStyle::default().fg(bar_color(base, h_frac)),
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
        let Color::Rgb(b_r, b_g, b_b) = bar_color((120, 200, 160), 0.0) else {
            unreachable!()
        };
        let Color::Rgb(t_r, t_g, t_b) = bar_color((120, 200, 160), 1.0) else {
            unreachable!()
        };
        assert!(
            t_r > b_r && t_g > b_g && t_b > b_b,
            "高处应比低处亮，实际 {:?} vs {:?}",
            (b_r, b_g, b_b),
            (t_r, t_g, t_b)
        );
    }
}
