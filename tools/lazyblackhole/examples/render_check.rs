use lazyblackhole::config::Config;
use lazyblackhole::render::render_frame;

fn main() {
    let cfg = Config {
        radius_px: 260,
        drift_amp: 0.0,
        ..Default::default()
    };
    let (w, h) = (2194usize, 1234usize);
    let mut bg = vec![10u8; w * h * 4];
    for y in 300..310 {
        for x in 0..w {
            let i = (y * w + x) * 4;
            bg[i] = 200;
            bg[i + 1] = 220;
            bg[i + 2] = 255;
        }
    }
    for y in 900..910 {
        for x in 0..w {
            let i = (y * w + x) * 4;
            bg[i] = 200;
            bg[i + 1] = 220;
            bg[i + 2] = 255;
        }
    }
    let out = render_frame(&bg, w, h, w, h, (w as f32 / 2.0, h as f32 / 2.0), &cfg, 0.0);
    // 写原始 RGBA 文件（BGR 交换成 RGB，drop alpha），Python 端拼 PNG
    let mut rgba = Vec::with_capacity(w * h * 3);
    for px in out.chunks_exact(4) {
        rgba.push(px[2]);
        rgba.push(px[1]);
        rgba.push(px[0]);
    }
    std::fs::write("render_check.raw", &rgba).unwrap();
    std::fs::write("render_check.meta", format!("{} {}", w, h)).unwrap();
    println!("raw saved");
}
