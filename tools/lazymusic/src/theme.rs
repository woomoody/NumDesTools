//! 配色：一套暖灰默认主题。
//!
//! 强调色可被 config.toml 的 `accent` 或封面主色（`i` 开启跟随封面）覆盖，
//! 其余字段固定为暖灰默认值。不做主题文件、不做多主题。

use ratatui::style::Color;
use std::sync::Mutex;

/// 蓝区封面主色回退用的固定暖琥珀强调色
pub const AMBER: (u8, u8, u8) = (204, 140, 72);

/// 未配置 `accent` 时的默认主色
const DEFAULT_ACCENT: (u8, u8, u8) = (120, 200, 160);

static CONFIG_ACCENT: std::sync::OnceLock<(u8, u8, u8)> = std::sync::OnceLock::new();
static COVER_ACCENT: Mutex<Option<(u8, u8, u8)>> = Mutex::new(None);

#[derive(Clone, Copy, Debug)]
pub struct Theme {
    pub fg: Color,
    pub dim: Color,
    pub muted: Color,
    pub border: Color,
    pub accent: Color,
    pub accent_dim: Color,
    pub lyric: Color,
    pub lyric_active: Color,
    pub warn: Color,
}

impl Theme {
    pub fn with_accent(accent: (u8, u8, u8)) -> Theme {
        Theme {
            fg: Color::Rgb(208, 206, 200),
            dim: Color::Rgb(136, 132, 126),
            muted: Color::Rgb(76, 74, 70),
            border: Color::Rgb(136, 132, 126),
            accent: Color::Rgb(accent.0, accent.1, accent.2),
            accent_dim: Color::Rgb(
                (accent.0 as f32 * 0.72) as u8,
                (accent.1 as f32 * 0.75) as u8,
                (accent.2 as f32 * 0.76) as u8,
            ),
            lyric: Color::Rgb(186, 178, 122),
            lyric_active: Color::Rgb(222, 202, 96),
            warn: Color::Rgb(220, 160, 90),
        }
    }
}

impl Default for Theme {
    fn default() -> Theme {
        Theme::with_accent(DEFAULT_ACCENT)
    }
}

/// 启动时调一次，把配置里的主色装进来
pub fn set_theme(rgb: Option<(u8, u8, u8)>) {
    let _ = CONFIG_ACCENT.set(rgb.unwrap_or(DEFAULT_ACCENT));
}

/// 设置/清除封面主色（None = 用配置里的主色）
pub fn set_cover_accent(rgb: Option<(u8, u8, u8)>) {
    let clamped = rgb.map(clamp_accent);
    if let Ok(mut c) = COVER_ACCENT.lock() {
        *c = clamped;
    }
}

pub fn accent_rgb() -> (u8, u8, u8) {
    if let Ok(c) = COVER_ACCENT.lock() {
        if let Some(rgb) = *c {
            return rgb;
        }
    }
    CONFIG_ACCENT.get().copied().unwrap_or(DEFAULT_ACCENT)
}

/// 当前主题（强调色取当前配置/封面，其余暖灰默认）
pub fn theme() -> Theme {
    Theme::with_accent(accent_rgb())
}

/// 选中行底色：主色压暗到很低饱和
pub fn sel_bg() -> Color {
    let (r, g, b) = accent_rgb();
    Color::Rgb(
        (r as f32 * 0.17) as u8 + 8,
        (g as f32 * 0.17) as u8 + 10,
        (b as f32 * 0.19) as u8 + 12,
    )
}

/// 封面主色钳制：蓝区回退到暖琥珀，其余压饱和、锁亮度
pub fn clamp_accent(rgb: (u8, u8, u8)) -> (u8, u8, u8) {
    let (h, s, l) = rgb_to_hsl(rgb.0, rgb.1, rgb.2);
    // 中性灰没有色相可调，原样保留
    if s < 0.08 {
        return rgb;
    }
    if (180.0..=260.0).contains(&h) {
        return AMBER;
    }
    let s = s.min(0.35);
    let l = l.clamp(0.32, 0.60);
    hsl_to_rgb(h, s, l)
}

fn rgb_to_hsl(r: u8, g: u8, b: u8) -> (f32, f32, f32) {
    let (r, g, b) = (r as f32 / 255.0, g as f32 / 255.0, b as f32 / 255.0);
    let max = r.max(g).max(b);
    let min = r.min(g).min(b);
    let l = (max + min) / 2.0;
    let d = max - min;
    if d < 1e-4 {
        return (0.0, 0.0, l);
    }
    let s = if l > 0.5 {
        d / (2.0 - max - min)
    } else {
        d / (max + min)
    };
    let h = if max == r {
        60.0 * ((g - b) / d % 6.0)
    } else if max == g {
        60.0 * ((b - r) / d + 2.0)
    } else {
        60.0 * ((r - g) / d + 4.0)
    };
    (if h < 0.0 { h + 360.0 } else { h }, s, l)
}

fn hsl_to_rgb(h: f32, s: f32, l: f32) -> (u8, u8, u8) {
    let c = (1.0 - (2.0 * l - 1.0).abs()) * s;
    let hp = h / 60.0;
    let x = c * (1.0 - (hp % 2.0 - 1.0).abs());
    let (r1, g1, b1) = match hp as i32 {
        0 => (c, x, 0.0),
        1 => (x, c, 0.0),
        2 => (0.0, c, x),
        3 => (0.0, x, c),
        4 => (x, 0.0, c),
        _ => (c, 0.0, x),
    };
    let m = l - c / 2.0;
    (
        ((r1 + m) * 255.0).round().clamp(0.0, 255.0) as u8,
        ((g1 + m) * 255.0).round().clamp(0.0, 255.0) as u8,
        ((b1 + m) * 255.0).round().clamp(0.0, 255.0) as u8,
    )
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn blue_falls_back_to_amber() {
        assert_eq!(clamp_accent((30, 60, 255)), AMBER);
        assert_eq!(clamp_accent((0, 0, 255)), AMBER);
        assert_eq!(clamp_accent((0, 255, 255)), AMBER, "青色在蓝区边界");
    }

    #[test]
    fn high_saturation_red_gets_muted() {
        let out = clamp_accent((255, 0, 0));
        assert_ne!(out, (255, 0, 0));
        let (h, s, l) = rgb_to_hsl(out.0, out.1, out.2);
        assert!(s <= 0.36, "饱和度应被压低，实际 {s}");
        assert!((0.32..=0.60).contains(&l), "亮度应锁在区间，实际 {l}");
        assert!(!(20.0..=340.0).contains(&h), "红色相应保持，实际 {h}");
    }

    #[test]
    fn gray_is_unchanged() {
        assert_eq!(clamp_accent((128, 128, 128)), (128, 128, 128));
        assert_eq!(clamp_accent((200, 200, 200)), (200, 200, 200));
        assert_eq!(clamp_accent((0, 0, 0)), (0, 0, 0));
    }

    #[test]
    fn hsl_round_trip_keeps_hue() {
        for (r, g, b) in [(255, 0, 0), (0, 255, 0), (0, 0, 255), (200, 140, 72)] {
            let (h, s, l) = rgb_to_hsl(r, g, b);
            let back = hsl_to_rgb(h, s, l);
            assert!(
                (back.0 as i32 - r as i32).abs() <= 2
                    && (back.1 as i32 - g as i32).abs() <= 2
                    && (back.2 as i32 - b as i32).abs() <= 2,
                "{:?} 应能往返，实际 {:?}",
                (r, g, b),
                back
            );
        }
    }
}
