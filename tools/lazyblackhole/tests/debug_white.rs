use lazyblackhole::config::Config;
use lazyblackhole::render::render_frame;
#[test]
fn debug_white() {
    let cfg = Config {
        radius_px: 260,
        drift_amp: 0.0,
        ..Default::default()
    };
    let (w, h) = (1234usize, 2194usize);
    let bg = vec![0u8; w * h * 4]; // 黑桌面
    let out = render_frame(&bg, w, h, w, h, (w as f32 / 2.0, h as f32 / 2.0), &cfg, 5.0);
    let px = |x: usize, y: usize| {
        let i = (y * w + x) * 4;
        (out[i], out[i + 1], out[i + 2], out[i + 3])
    };
    println!("center: {:?}", px(w / 2, h / 2));
    println!("r+300: {:?}", px(w / 2 + 300, h / 2));
    println!("r+600: {:?}", px(w / 2 + 600, h / 2));
    println!("r-560: {:?}", px(w / 2 - 560, h / 2));
    let white = (0..w)
        .step_by(10)
        .map(|x| {
            (0..h)
                .step_by(10)
                .filter(|y| {
                    let i = (y * w + x) * 4;
                    out[i] > 240 && out[i + 1] > 240 && out[i + 2] > 240
                })
                .count()
        })
        .sum::<usize>();
    println!("white sampled: {}", white);
}
