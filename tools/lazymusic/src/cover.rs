//! 专辑封面：QQ 的封面是免登录的 300x300 jpg。
//!
//! 终端没有 sixel/kitty 也能画图——用 `▀` 半块字符：
//! 上半像素当前景色、下半像素当背景色，一格装两个像素。真彩色终端就能显示真封面。
//! （kew 的 `b` 键、ytm-player 都是这个做法。）

use image::imageops::FilterType;
use ratatui::style::{Color, Style};
use ratatui::text::{Line, Span};
use std::path::PathBuf;

/// 渲染好的封面（每行是一串半块字符）
pub type CoverLines = Vec<Line<'static>>;
/// 渲染结果：字符画 + 主色 + 降采样图片（唱片标签要按像素采样）
pub struct Rendered {
    pub lines: CoverLines,
    pub accent: Option<(u8, u8, u8)>,
    pub img: Option<image::RgbImage>,
}

fn cache_dir() -> PathBuf {
    crate::state::runtime_dir().join("covers")
}

/// 简单的稳定哈希（同一 url 永远同一个文件名）
fn url_key(url: &str) -> String {
    let mut h: u64 = 0xcbf29ce484222325;
    for b in url.as_bytes() {
        h ^= *b as u64;
        h = h.wrapping_mul(0x100000001b3);
    }
    format!("{h:016x}")
}

/// 下载（带磁盘缓存）
fn load_bytes(url: &str) -> Result<Vec<u8>, String> {
    let dir = cache_dir();
    let f = dir.join(format!("{}.img", url_key(url)));
    if let Ok(b) = std::fs::read(&f) {
        if !b.is_empty() {
            return Ok(b);
        }
    }
    let resp = ureq::get(url)
        .timeout(std::time::Duration::from_secs(12))
        .call()
        .map_err(|e| format!("下载封面失败: {e}"))?;
    let mut buf = Vec::new();
    use std::io::Read;
    resp.into_reader()
        .take(8 * 1024 * 1024)
        .read_to_end(&mut buf)
        .map_err(|e| format!("读封面失败: {e}"))?;
    if buf.is_empty() {
        return Err("封面是空的".into());
    }
    let _ = std::fs::create_dir_all(&dir);
    let _ = std::fs::write(&f, &buf);
    Ok(buf)
}

/// 下载并渲染成 rows 行、cols 列的半块字符画
pub fn render(url: &str, cols: u16, rows: u16) -> Result<Rendered, String> {
    if url.is_empty() {
        return Err("这首歌没有封面".into());
    }
    let bytes = load_bytes(url)?;
    let img = image::load_from_memory(&bytes).map_err(|e| format!("封面解码失败: {e}"))?;
    let accent = dominant(&img);
    // 唱片标签按像素采样，160 足够（终端最多几十像素宽）
    // 唱片标签只有 ~20 像素，双线性会糊成一团；最近邻保留硬边的"像素画"观感
    let small = img.resize_exact(160, 160, FilterType::Nearest).to_rgb8();
    Ok(Rendered {
        lines: render_image(&img, cols, rows),
        accent,
        img: Some(small),
    })
}

/// 居中裁成正方形再缩放，然后每格两像素
pub fn render_image(img: &image::DynamicImage, cols: u16, rows: u16) -> CoverLines {
    let w = cols.max(1) as u32;
    let h = (rows.max(1) as u32) * 2;
    let (iw, ih) = (img.width(), img.height());
    let side = iw.min(ih).max(1);
    let crop = img.crop_imm((iw - side) / 2, (ih - side) / 2, side, side);
    let small = crop.resize_exact(w, h, FilterType::Triangle).to_rgb8();
    let mut lines: CoverLines = Vec::with_capacity(rows as usize);
    for row in 0..h / 2 {
        let mut spans: Vec<Span<'static>> = Vec::with_capacity(w as usize);
        for x in 0..w {
            let top = small.get_pixel(x, row * 2);
            let bot = small.get_pixel(x, (row * 2 + 1).min(h - 1));
            spans.push(Span::styled(
                "▀",
                Style::default()
                    .fg(Color::Rgb(top[0], top[1], top[2]))
                    .bg(Color::Rgb(bot[0], bot[1], bot[2])),
            ));
        }
        lines.push(Line::from(spans));
    }
    lines
}

/// 取主色：按 4bit/通道分桶，跳过近黑近白，取出现最多且有饱和度的桶
pub fn dominant(img: &image::DynamicImage) -> Option<(u8, u8, u8)> {
    let small = img.resize_exact(32, 32, FilterType::Nearest).to_rgb8();
    let mut buckets: std::collections::HashMap<(u8, u8, u8), u32> =
        std::collections::HashMap::new();
    for p in small.pixels() {
        let (r, g, b) = (p[0], p[1], p[2]);
        let max = r.max(g).max(b);
        let min = r.min(g).min(b);
        // 近黑/近白/灰 都不适合当主色
        if max < 40 || min > 225 || (max - min) < 18 {
            continue;
        }
        let key = (r >> 4, g >> 4, b >> 4);
        *buckets.entry(key).or_insert(0) += 1;
    }
    let best = buckets.into_iter().max_by_key(|(_, n)| *n)?;
    let (r, g, b) = best.0;
    // 回到可读的亮度区间（终端深色底上要有对比）
    Some(normalize_for_term(
        (r << 4) | 0x08,
        (g << 4) | 0x08,
        (b << 4) | 0x08,
    ))
}

/// 把颜色拉到适合深色终端当强调色的亮度/饱和度
fn normalize_for_term(r: u8, g: u8, b: u8) -> (u8, u8, u8) {
    let (rf, gf, bf) = (r as f32, g as f32, b as f32);
    let max = rf.max(gf).max(bf);
    if max <= 1.0 {
        return (120, 200, 160);
    }
    // 统一拉到 0.86 亮度，保持色相
    let k = 220.0 / max;
    let (mut nr, mut ng, mut nb) = (rf * k, gf * k, bf * k);
    // 抬高最低通道一点，避免太"脏"
    let floor = nr.max(ng).max(nb) * 0.42;
    nr = nr.max(floor * 0.85);
    ng = ng.max(floor * 0.85);
    nb = nb.max(floor * 0.85);
    (
        nr.clamp(0.0, 255.0) as u8,
        ng.clamp(0.0, 255.0) as u8,
        nb.clamp(0.0, 255.0) as u8,
    )
}

#[cfg(test)]
mod tests {
    use super::*;
    use image::{Rgb, RgbImage};

    fn solid(w: u32, h: u32, c: [u8; 3]) -> image::DynamicImage {
        image::DynamicImage::ImageRgb8(RgbImage::from_pixel(w, h, Rgb(c)))
    }

    #[test]
    fn renders_two_pixels_per_cell() {
        let img = solid(8, 8, [200, 40, 80]);
        let lines = render_image(&img, 4, 3);
        assert_eq!(lines.len(), 3, "3 行字符");
        // 每个 span 是一个半块字符，一宽 4 个
        let spans = lines[0].spans.len();
        assert_eq!(spans, 4);
    }

    #[test]
    fn dominant_skips_gray_and_black() {
        // 纯灰图没有可用主色
        assert_eq!(dominant(&solid(16, 16, [128, 128, 128])), None);
        assert_eq!(dominant(&solid(16, 16, [4, 4, 4])), None);
        // 有饱和度就有主色，且色相保持（红多于绿蓝）
        let c = dominant(&solid(16, 16, [200, 40, 40])).expect("应有主色");
        assert!(c.0 > c.1 && c.0 > c.2, "主色应偏红，实际 {c:?}");
    }

    #[test]
    fn url_key_is_stable() {
        let u = "https://y.gtimg.cn/music/photo_new/T002R300x300M000abc.jpg";
        assert_eq!(url_key(u), url_key(u));
        assert_ne!(url_key(u), url_key("https://x/y.jpg"));
    }
}
