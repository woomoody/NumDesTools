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
const LABEL_R: f64 = 0.40;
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

    // 逆着转角采样 = 图案绕中心顺时针转
    let (ca, sa) = (angle.cos(), angle.sin());
    let rx = nx * ca + ny * sa;
    let ry = -nx * sa + ny * ca;

    // 标签：封面也跟着盘面一起转（真唱片的标签是贴在唱片上的）
    if r <= LABEL_R {
        // 轴孔：边缘按覆盖率过渡，别是一个硬方块
        if r < 0.038 {
            let k = ((r - 0.024) / 0.014).clamp(0.0, 1.0); // 0 = 全黑孔，1 = 全封面
            let hole = 12.0;
            let k = k * k;
            return Some(Color::Rgb(
                (hole + (255.0 - hole) * k * 0.08) as u8,
                (hole + (255.0 - hole) * k * 0.08) as u8,
                (hole + (255.0 - hole) * k * 0.10) as u8,
            ));
        }
        if let Some(img) = cover {
            let u = (rx / LABEL_R * 0.5 + 0.5).clamp(0.0, 1.0);
            let v = (ry / LABEL_R * 0.5 + 0.5).clamp(0.0, 1.0);
            let px = img.get_pixel(
                ((u * (img.width() - 1) as f64) as u32).min(img.width().saturating_sub(1)),
                ((v * (img.height() - 1) as f64) as u32).min(img.height().saturating_sub(1)),
            );
            let mut c = [px[0] as f64, px[1] as f64, px[2] as f64];
            // 小图上加点对比和饱和度，20 像素大的图才"立得住"
            let lum = (c[0] * 0.299 + c[1] * 0.587 + c[2] * 0.114) / 255.0;
            for v in c.iter_mut() {
                *v = ((*v / 255.0 - lum) * 1.25 + lum) * 255.0; // 饱和度
                *v = ((*v - 128.0) * 1.12 + 128.0).clamp(0.0, 255.0); // 对比度
            }
            // 标签外缘压暗一点，和盘面接得自然
            let edge = ((r - (LABEL_R - 0.05)) / 0.05).clamp(0.0, 1.0);
            for v in c.iter_mut() {
                *v *= 1.0 - 0.45 * edge;
            }
            return Some(Color::Rgb(c[0] as u8, c[1] as u8, c[2] as u8));
        }
        // 没封面：用主色画标签
        let k = 0.42;
        return Some(Color::Rgb(
            (accent.0 as f64 * k) as u8,
            (accent.1 as f64 * k) as u8,
            (accent.2 as f64 * k) as u8,
        ));
    }

    // 标签边界：一圈很细的暗环，把标签和盘面分开
    if r < LABEL_R + 0.018 {
        return Some(Color::Rgb(26, 26, 30));
    }

    // 盘面：深色底 + 同心环带。
    // 低分辨率下画正弦细纹会混叠成放射状噪点，所以用「亮环 + 暗分隔线」的离散环带，
    // 环数控制在横向采样能分辨的范围内（6 环）。
    let t = (r - LABEL_R) / (1.0 - LABEL_R); // 0..1 从标签边到外圈
                                             // 终端一个字符格≈2 个纵向像素：4 条环 + 细暗分隔，比正弦细纹清楚得多
    let rings = 4.0;
    let phase = t * rings;
    let frac = phase - phase.floor();
    let mut lum = if !(0.045..=0.90).contains(&frac) {
        13.0 // 环之间的细暗线
    } else {
        24.0 + (frac * std::f64::consts::PI).sin() * 6.0
    };

    // 旋转高光：黑胶是各向异性反射，正对光的一侧亮、对侧还有一道弱光（"蝴蝶结"）
    let theta = ny.atan2(nx);
    let d = angdiff(theta, angle);
    let near = (-(d * d) / (2.0 * 0.19 * 0.19)).exp();
    let dp = angdiff(theta, angle + std::f64::consts::PI);
    let far = (-(dp * dp) / (2.0 * 0.30 * 0.30)).exp();
    let band = 1.0 - ((t - 0.45).abs() * 1.6);
    lum += (near * 62.0 + far * 34.0) * band.max(0.0);

    // 外缘轮廓光：让黑盘在黑背景里也有完整的一圈边（否则四边会"融"进背景）
    if r >= RIM_R {
        lum += 34.0;
    } else if r >= RIM_R - 0.12 {
        let k = (r - (RIM_R - 0.12)) / 0.12;
        lum += 30.0 * k;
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
        // 标签会做对比/饱和度增强，颜色不会和原图逐通道相等，但色相必须保持
        let Color::Rgb(r, g, b) = c else {
            panic!("应为 RGB");
        };
        assert!(
            r > g + 40 && r > b + 40,
            "标签应保持封面的红色基调，实际 {c:?}"
        );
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
