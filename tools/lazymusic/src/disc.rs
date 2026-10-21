//! 黑胶唱片渲染。
//!
//! 终端里画一个"转着的唱片"：深色盘面 + 同心沟槽 + 一道扫过的高光，
//! 中间是专辑封面当标签，最中间一个小轴孔。
//!
//! 用 `▀` 半块字符实现纵向两倍分辨率（一格两个像素：上像素当前景、下像素当背景），
//! 圆心/半径都在归一化坐标里算，所以单元格不是正方形也能画圆。

use ratatui::style::{Color, Style as TStyle};
use ratatui::text::{Line, Span};

/// 标签半径（占盘面半径的比例）
const LABEL_R: f64 = 0.34;
/// 外圈亮边起始半径
const RIM_R: f64 = 0.965;

/// 像素级采样：返回 None 表示这里在唱片外面（保持背景透明）
pub fn sample(
    nx: f64,
    ny: f64,
    angle: f64,
    cover: Option<&image::RgbImage>,
    accent: (u8, u8, u8),
) -> Option<Color> {
    let r = (nx * nx + ny * ny).sqrt();
    if r > 1.0 + 1e-9 {
        return None;
    }
    // 标签：封面（标签本身不转，转的是外面的盘面）
    if r <= LABEL_R {
        if let Some(img) = cover {
            let (w, h) = (img.width() as f64, img.height() as f64);
            let u = (nx / LABEL_R * 0.5 + 0.5).clamp(0.0, 1.0);
            let v = (ny / LABEL_R * 0.5 + 0.5).clamp(0.0, 1.0);
            let px = img.get_pixel(
                ((u * (w - 1.0)) as u32).min(img.width().saturating_sub(1)),
                ((v * (h - 1.0)) as u32).min(img.height().saturating_sub(1)),
            );
            // 轴孔
            if r < 0.035 {
                return Some(Color::Rgb(20, 20, 24));
            }
            return Some(Color::Rgb(px[0], px[1], px[2]));
        }
        // 没封面：用主色画一个标签
        let k = 0.35 + 0.25 * ((angle * 0.0) as f32 as f64);
        return Some(Color::Rgb(
            (accent.0 as f64 * k) as u8,
            (accent.1 as f64 * k) as u8,
            (accent.2 as f64 * k) as u8,
        ));
    }

    // 标签边界：一圈很细的暗环，把标签和盘面分开
    if r < LABEL_R + 0.022 {
        return Some(Color::Rgb(28, 28, 32));
    }

    // 盘面：深色底 + 同心沟槽（低频为主，避免被采样成噪点）
    let groove = ((r * 34.0).sin() * 0.5 + 0.5) * 6.0;
    let groove2 = ((r * 34.0 + 1.9).sin() * 0.5 + 0.5) * 3.0;
    let mut lum = 13.0 + groove + groove2;

    // 旋转高光：一道较窄的亮弧，盘面中段最亮、靠近标签和外圈变暗
    let theta = ny.atan2(nx);
    let d = angdiff(theta, angle);
    let sheen = (-(d * d) / (2.0 * 0.17 * 0.17)).exp();
    let band = ((r - 0.42) / 0.5).clamp(0.0, 1.0);
    let band = 1.0 - (band - 0.5).abs() * 1.4; // 中段最高
    lum += sheen * 44.0 * band.max(0.0);

    // 外圈亮边
    if r >= RIM_R {
        lum += 26.0;
    }

    // 尘埃：极少量亮点（固定图案，跟着转，用相对角度）
    if dust(nx, ny, theta + angle) {
        lum += 20.0;
    }

    let l = lum.clamp(0.0, 255.0);
    Some(Color::Rgb(
        (l * 0.92) as u8,
        (l * 0.94) as u8,
        (l * 1.0) as u8,
    ))
}

/// 角度差（-π..π）
fn angdiff(a: f64, b: f64) -> f64 {
    let mut d = (a - b) % (std::f64::consts::TAU);
    if d > std::f64::consts::PI {
        d -= std::f64::consts::TAU;
    }
    if d < -std::f64::consts::PI {
        d += std::f64::consts::TAU;
    }
    d
}

/// 稀疏的"灰尘"点（确定性，不随机）
fn dust(nx: f64, ny: f64, theta: f64) -> bool {
    let r = (nx * nx + ny * ny).sqrt();
    if !(0.36..0.94).contains(&r) {
        return false;
    }
    let cell = (r * 26.0).floor() as i64 * 131 + (theta * 9.0).floor() as i64 * 17;
    let h = (cell as u64).wrapping_mul(0x9E3779B97F4A7C15);
    (h >> 61) == 0 // 约 1/8 的格子有灰尘，太多就显脏
}

/// 画整张唱片：cols 列 × rows 行（rows 自动用 2 倍子像素）
pub fn render(
    cols: usize,
    rows: usize,
    angle: f64,
    cover: Option<&image::RgbImage>,
    accent: (u8, u8, u8),
) -> Vec<Line<'static>> {
    if cols == 0 || rows == 0 {
        return Vec::new();
    }
    let mut lines: Vec<Line<'static>> = Vec::with_capacity(rows);
    for row in 0..rows {
        let mut spans: Vec<Span<'static>> = Vec::with_capacity(cols);
        for x in 0..cols {
            // 每格上下两个子像素
            let ny_t = ((row as f64 * 2.0 + 0.5) / (rows as f64 * 2.0)) * 2.0 - 1.0;
            let ny_b = ((row as f64 * 2.0 + 1.5) / (rows as f64 * 2.0)) * 2.0 - 1.0;
            let nx = ((x as f64 + 0.5) / cols as f64) * 2.0 - 1.0;
            let top = sample(nx, ny_t, angle, cover, accent);
            let bot = sample(nx, ny_b, angle, cover, accent);
            let span = match (top, bot) {
                (None, None) => Span::raw(" "),
                (Some(t), None) => Span::styled("▀", TStyle::default().fg(t)),
                (None, Some(b)) => Span::styled("▄", TStyle::default().fg(b)),
                (Some(t), Some(b)) => Span::styled("▀", TStyle::default().fg(t).bg(b)),
            };
            spans.push(span);
        }
        lines.push(Line::from(spans));
    }
    lines
}

#[cfg(test)]
mod tests {
    use super::*;

    fn cover() -> image::RgbImage {
        image::RgbImage::from_pixel(64, 64, image::Rgb([200, 60, 60]))
    }

    #[test]
    fn outside_disc_is_transparent() {
        assert!(sample(1.2, 0.0, 0.0, None, (10, 200, 100)).is_none());
        assert!(sample(0.0, -1.3, 0.0, None, (10, 200, 100)).is_none());
        assert!(sample(0.5, 0.0, 0.0, None, (10, 200, 100)).is_some());
    }

    #[test]
    fn label_uses_cover_colors() {
        let img = cover();
        let c = sample(0.05, 0.05, 0.0, Some(&img), (0, 0, 0)).unwrap();
        assert_eq!(c, Color::Rgb(200, 60, 60), "标签区域应取封面颜色");
    }

    #[test]
    fn grooves_vary_with_radius() {
        let a = sample(0.50, 0.0, 0.0, None, (0, 0, 0)).unwrap();
        let b = sample(0.53, 0.0, 0.0, None, (0, 0, 0)).unwrap();
        assert_ne!(a, b, "相邻半径的沟槽亮度应有差别");
    }

    #[test]
    fn sheen_moves_with_angle() {
        // 高光在 angle 方向：正对高光的位置应比背对时亮
        let face = sample(0.7, 0.0, 0.0, None, (0, 0, 0)).unwrap();
        let back = sample(0.7, 0.0, std::f64::consts::PI, None, (0, 0, 0)).unwrap();
        let lum = |c: Color| match c {
            Color::Rgb(r, g, b) => r as u32 + g as u32 + b as u32,
            _ => 0,
        };
        assert!(lum(face) > lum(back), "正对高光应更亮");
    }

    #[test]
    fn full_turn_is_identical() {
        let img = cover();
        let a = render(20, 10, 0.3, Some(&img), (10, 20, 30));
        let b = render(
            20,
            10,
            0.3 + std::f64::consts::TAU,
            Some(&img),
            (10, 20, 30),
        );
        let s = |v: &Vec<Line>| -> String {
            v.iter()
                .map(|l| {
                    l.spans
                        .iter()
                        .map(|s| s.content.to_string())
                        .collect::<String>()
                })
                .collect::<Vec<_>>()
                .join("\n")
        };
        assert_eq!(s(&a), s(&b), "转一整圈应回到同一帧");
    }

    #[test]
    fn renders_exact_size() {
        let lines = render(30, 15, 1.0, None, (0, 0, 0));
        assert_eq!(lines.len(), 15);
        for l in &lines {
            let w: usize = l.spans.iter().map(|s| s.content.chars().count()).sum();
            assert_eq!(w, 30);
        }
    }

    #[test]
    fn circle_is_round_not_square() {
        // 四角必须是空的（否则画成方块了）
        let lines = render(40, 20, 0.0, None, (0, 0, 0));
        let corner = &lines[0].spans[0];
        assert_eq!(corner.content, " ", "左上角应在圆外");
        let mid_left = &lines[10].spans[0];
        assert_ne!(mid_left.content, " ", "左侧中线应在圆内");
    }
}
