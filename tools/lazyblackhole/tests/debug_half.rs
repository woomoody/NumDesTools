use lazyblackhole::config::Config;
use lazyblackhole::render::render_frame;
#[test]
fn debug_half_res() {
    let mut cfg = Config {
        radius_px: 130,
        drift_amp: 0.0,
        ..Default::default()
    };
    let (rw, rh) = (617usize, 1097usize);
    let bg = vec![10u8; 1234 * 2194 * 4];
    let out = render_frame(&bg, 1234, 2194, rw, rh, (352.0, 650.0), &cfg, 0.0);
    let px = |x: usize, y: usize| {
        let i = (y * rw + x) * 4;
        (out[i + 2], out[i + 3])
    }; // (R, A)
    println!("shadow center (352,650): {:?}", px(352, 650));
    println!("shadow r-200 (352,450): {:?}", px(352, 450));
    println!("ring ~2.5rs (352,650-325=325): {:?}", px(352, 325));
    println!("outside (352,80): {:?}", px(352, 80));
}
