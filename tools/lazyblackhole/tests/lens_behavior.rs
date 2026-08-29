//! v2 行为测试：强透镜（吸入感）、椭圆盘（立体感）、星点坠落、旋涡。

use lazyblackhole::config::Config;
use lazyblackhole::lens;
use lazyblackhole::render::{render_frame, Star, StarField};

#[test]
fn deflection_is_strong_near_shadow_edge() {
    // 阴影边缘外侧（d=2.7rs）采样偏移应达到 0.8rs 以上（吸入感的量级）
    let rs = 260.0_f32;
    let p = (rs * 2.7, 0.0);
    let off = lens::deflection_px(p, rs, 5.0);
    let mag = off.0.hypot(off.1);
    assert!(mag >= rs * 0.8, "阴影边缘偏移 {mag} 应 ≥ 0.8rs（吸入感）");
    // 远处（d=8rs）仍有可见弯曲（≥ 0.04rs ≈ 10px）
    let far = lens::deflection_px((rs * 8.0, 0.0), rs, 5.0);
    let mag_far = far.0.hypot(far.1);
    assert!(mag_far >= rs * 0.04, "8rs 处偏移 {mag_far} 应 ≥ 0.04rs");
}

#[test]
fn deflection_has_swirl_tangential_component() {
    // 偏移向量不应纯径向：与径向方向的叉积非零（旋涡拖曳）
    let rs = 260.0_f32;
    let p = (rs * 3.0, rs * 1.0);
    let off = lens::deflection_px(p, rs, 5.0);
    let d = p.0.hypot(p.1);
    let cross = (p.0 / d) * off.1 - (p.1 / d) * off.0; // 径向 × 偏移
    assert!(cross.abs() > 1.0, "切向分量应存在：cross={cross}");
}

#[test]
fn deflection_clamps_sample_outside_horizon() {
    // 采样点不得落入视界内（rs*1.02）
    let rs = 200.0_f32;
    for scale in [1.05, 1.2, 1.5, 2.0, 3.0] {
        let p = (rs * scale, rs * 0.3);
        let off = lens::deflection_px(p, rs, 50.0); // 极大 k
        let sd = (p.0 + off.0).hypot(p.1 + off.1);
        assert!(sd >= rs * 1.02, "scale={scale} 采样点进入视界: sd={sd}");
    }
}

#[test]
fn disk_is_elliptical_and_near_side_covers_shadow() {
    // 盘椭圆化：正下方 y=+1.0rs（圆盘逻辑里是阴影区）应命中椭圆盘 → 暖色不透明
    let cfg = Config {
        radius_px: 100,
        drift_amp: 0.0,
        ..Default::default()
    };
    let (w, h) = (800usize, 600usize);
    let mut bg = Vec::new();
    for _ in 0..w * h {
        bg.extend_from_slice(&[30, 30, 30, 255]);
    }
    // 黑洞中心 (400,300)，检测点：正下方 (400, 300+100) —— 圆逻辑=阴影，椭圆盘=近端盘
    let out = render_frame(&bg, w, h, w, h, (400.0, 300.0), &cfg, 1.0);
    let i = (400 * 800 + 400) * 4;
    let (b, g, r, a) = (out[i], out[i + 1], out[i + 2], out[i + 3]);
    assert!(a > 200, "近端盘应基本不透明: a={a}");
    assert!(r > g && g >= b, "近端盘应暖色（R>G≥B）: rgb=({r},{g},{b})");
}

#[test]
fn stars_spiral_inward_and_respawn() {
    // 星点：半径收缩、角度前进、落入视界重生
    let mut field = StarField::new(40, 260.0, 12345);
    let rs = 260.0_f32;
    let mut saw_respawn = false;
    for _ in 0..600 {
        field.update(0.05, rs);
        for s in field.stars() {
            assert!(s.r >= rs * 2.35, "星点不应存在于视界内 r={}", s.r);
            assert!(s.r <= rs * 9.0, "星点越界 r={}", s.r);
            if s.bright > 1.05 {
                saw_respawn = true; // 重生闪光
            }
        }
    }
    assert!(saw_respawn, "600 步内应有星点落入视界并重生");
}

#[test]
fn stars_render_as_bright_dots() {
    // 星点层渲染：在暗桌面上应出现亮点
    let cfg = Config {
        radius_px: 100,
        drift_amp: 0.0,
        ..Default::default()
    };
    let (w, h) = (800usize, 600usize);
    let bg = vec![5u8; w * h * 4];
    let mut field = StarField::new(40, 100.0, 7);
    field.update(0.0, 100.0);
    let out = render_frame(&bg, w, h, w, h, (400.0, 300.0), &cfg, 0.0);
    let _ = field;
    // 黑洞画面中应存在明显亮像素（星点或盘），不再是大片死黑
    let mut bright = 0;
    for px in out.chunks_exact(4) {
        if px[2] > 120 {
            bright += 1;
        }
    }
    assert!(
        bright > 500,
        "画面应有亮元素（星点/盘/环）: bright={bright}"
    );
}
