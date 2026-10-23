//! 配色：一套暖灰默认主题。
//!
//! 强调色可被 config.toml 的 `accent` 或封面主色（`i` 开启跟随封面）覆盖，
//! 其余字段固定为暖灰默认值。不做主题文件、不做多主题。

use ratatui::style::Color;
use std::sync::Mutex;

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
    if let Ok(mut c) = COVER_ACCENT.lock() {
        *c = rgb;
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
