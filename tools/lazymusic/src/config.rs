//! 配置文件：`%LOCALAPPDATA%\lazymusic\config.toml`
//!
//! 只支持这几个键（故意不引 toml 依赖，行内 `key = value` 即可）：
//! ```toml
//! # 主色，十六进制，默认 #78c8a0
//! accent = "#78c8a0"
//! # 起播音质：auto / sq / hq / std
//! quality = "auto"
//! # 初始音量 0~130
//! volume = 100
//! # 频谱开关
//! viz = true
//! ```

use std::path::PathBuf;

#[derive(Debug, Clone, Default, PartialEq)]
pub struct Config {
    /// 主色 RGB
    pub accent: Option<(u8, u8, u8)>,
    pub quality: Option<String>,
    pub volume: Option<i64>,
    pub viz: Option<bool>,
    /// 终端字符格的高/宽比（唱片要画成正圆就得按它算列数；常见 1.8~2.2）
    pub disc_aspect: Option<f32>,
}

pub fn path() -> PathBuf {
    crate::state::runtime_dir().join("config.toml")
}

/// 首次运行时写一份带注释的示例，用户照着改
pub fn ensure_sample() {
    let p = path();
    if p.exists() {
        return;
    }
    if let Some(dir) = p.parent() {
        let _ = std::fs::create_dir_all(dir);
    }
    let _ = std::fs::write(&p, SAMPLE);
}

pub const SAMPLE: &str = r##"# lazymusic 配置（改完重启生效）

# 主色（十六进制），默认薄荷绿
accent = "#78c8a0"

# 起播音质：auto（默认，按档降级） / sq / hq / std
quality = "auto"

# 初始音量 0~130（没有保存过播放状态时生效）
volume = 100

# 播放条上的频谱（WASAPI 环回，默认开）
viz = true

# 终端字符格的高/宽比（唱片要画成正圆就靠它；看起来是椭圆就调这个，常见 1.8~2.2）
# Windows Terminal 常见字体默认 2.0
disc_aspect = 2.0
"##;

pub fn load() -> Config {
    let mut cfg = Config::default();
    let Ok(text) = std::fs::read_to_string(path()) else {
        return cfg;
    };
    for line in text.lines() {
        let line = line.trim();
        if line.is_empty() || line.starts_with('#') {
            continue;
        }
        let Some((k, v)) = line.split_once('=') else {
            continue;
        };
        let k = k.trim().to_lowercase();
        let v = v.trim().trim_matches('"').trim_matches('\'');
        match k.as_str() {
            "accent" => cfg.accent = parse_hex(v),
            "quality" => {
                let q = v.to_lowercase();
                if matches!(q.as_str(), "auto" | "sq" | "hq" | "std") {
                    cfg.quality = Some(q);
                }
            }
            "volume" => cfg.volume = v.parse::<i64>().ok().map(|n| n.clamp(0, 130)),
            "disc_aspect" | "disc-aspect" => {
                cfg.disc_aspect = v.parse::<f32>().ok().filter(|f| (1.2..=3.0).contains(f))
            }
            "viz" => {
                cfg.viz = Some(matches!(
                    v.to_lowercase().as_str(),
                    "true" | "1" | "yes" | "on"
                ))
            }
            _ => {}
        }
    }
    cfg
}

/// `#rrggbb` 或 `rrggbb` → RGB
pub fn parse_hex(s: &str) -> Option<(u8, u8, u8)> {
    let s = s.trim().trim_start_matches('#');
    if s.len() != 6 {
        return None;
    }
    let r = u8::from_str_radix(&s[0..2], 16).ok()?;
    let g = u8::from_str_radix(&s[2..4], 16).ok()?;
    let b = u8::from_str_radix(&s[4..6], 16).ok()?;
    Some((r, g, b))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn parses_hex_with_and_without_hash() {
        assert_eq!(parse_hex("#78c8a0"), Some((0x78, 0xc8, 0xa0)));
        assert_eq!(parse_hex("78C8A0"), Some((0x78, 0xc8, 0xa0)));
        assert_eq!(parse_hex("#78c8a"), None);
        assert_eq!(parse_hex("zzzzzz"), None);
    }

    #[test]
    fn sample_config_is_valid_and_parses() {
        // 示例配置本身必须能被解析（否则用户改完没效果还不知道为什么）
        let mut cfg = Config::default();
        for line in SAMPLE.lines() {
            let line = line.trim();
            if line.is_empty() || line.starts_with('#') {
                continue;
            }
            let Some((k, v)) = line.split_once('=') else {
                continue;
            };
            let v = v.trim().trim_matches('"');
            match k.trim() {
                "accent" => cfg.accent = parse_hex(v),
                "quality" => cfg.quality = Some(v.to_string()),
                "volume" => cfg.volume = v.parse().ok(),
                "viz" => cfg.viz = Some(v == "true"),
                "disc_aspect" => cfg.disc_aspect = v.parse().ok(),
                _ => {}
            }
        }
        assert_eq!(cfg.accent, Some((0x78, 0xc8, 0xa0)));
        assert_eq!(cfg.quality.as_deref(), Some("auto"));
        assert_eq!(cfg.volume, Some(100));
        assert_eq!(cfg.viz, Some(true));
        assert_eq!(cfg.disc_aspect, Some(2.0));
    }
}
