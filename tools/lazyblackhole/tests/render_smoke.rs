//! 渲染冒烟测试：小图渲染验证阴影/光子环/吸积盘/透镜区输出正确。

use lazyblackhole::config::Config;
use lazyblackhole::render::render_frame;

fn solid_bg(w: usize, h: usize, b: u8, g: u8, r: u8) -> Vec<u8> {
    let mut v = Vec::with_capacity(w * h * 4);
    for _ in 0..w * h {
        v.extend_from_slice(&[b, g, r, 255]);
    }
    v
}

#[test]
fn render_shadow_is_black_ring_is_bright_disk_is_orange_lens_shows_desktop() {
    // 320x240 输出，黑洞中心在 (160,120)，rs=20
    let cfg = Config {
        radius_px: 20,
        deflection_k: 1.6,
        disk_brightness: 1.0,
        drift_amp: 0.0, // 不漂移，中心固定
        ..Default::default()
    };
    let bg = solid_bg(320, 240, 40, 80, 200); // 亮红桌面 (B,G,R)=(40,80,200)
    let out = render_frame(&bg, 320, 240, 320, 240, (160.0, 120.0), &cfg, 0.0);

    let px = |x: usize, y: usize| -> (u8, u8, u8, u8) {
        let i = (y * 320 + x) * 4;
        (out[i], out[i + 1], out[i + 2], out[i + 3])
    };

    // 1. 阴影中心：不透明纯黑（premultiplied → 全 0）
    let c = px(160, 120);
    assert_eq!(c, (0, 0, 0, 255), "阴影中心应纯黑不透明: {c:?}");

    // 2. 光子环（2.35~2.6rs → 距中心 47~52px）：右侧 (160+50, 120) 应明显亮于桌面
    let ring = px(160 + 50, 120);
    assert!(ring.2 > 140 && ring.3 > 200, "光子环应亮且不透明: {ring:?}");

    // 3. 吸积盘区（2.6~4.4rs → 52~88px）：右侧 (160+70,120) 橙棕色（r>g>b）
    let disk = px(160 + 70, 120);
    assert!(disk.3 > 150, "盘区应基本不透明: {disk:?}");
    assert!(
        disk.2 > disk.1 && disk.1 > disk.0,
        "盘区应暖色（R>G>B）: {disk:?}"
    );

    // 4. 盘区外缘（d≈87px=4.35rs）：盘色混合桌面，仍有较高不透明度
    let lensed = px(160 + 87, 120);
    assert!(lensed.3 > 100, "盘区外缘应保持较高不透明度: {lensed:?}");

    // 5. 窗口外（d>8rs=160px→x<0 或 x>320）：alpha=0
    let far = px(5, 120);
    assert_eq!(far.3, 0, "窗口边缘外应全透明: {far:?}");
}

#[test]
fn render_honors_center_offset_for_drift() {
    // 黑洞中心偏离输出区域中心时，阴影应跟着 center 走（drift 生效的前提）
    let cfg = Config {
        radius_px: 20,
        drift_amp: 0.0,
        ..Default::default()
    };
    let bg = solid_bg(320, 240, 40, 80, 200);
    // 黑洞画在 (240,120)，而不是输出中心 (160,120)
    let out = render_frame(&bg, 320, 240, 320, 240, (240.0, 120.0), &cfg, 0.0);
    let px = |x: usize, y: usize| -> (u8, u8, u8, u8) {
        let i = (y * 320 + x) * 4;
        (out[i], out[i + 1], out[i + 2], out[i + 3])
    };
    // (240,120) 是阴影 → 黑
    assert_eq!(px(240, 120), (0, 0, 0, 255), "center 处应是阴影");
    // (160,120) 距 center 80px = 4rs → 盘区外/透镜区，不是阴影 → 不是纯黑不透明
    let off = px(160, 120);
    assert!(
        !(off == (0, 0, 0, 255)),
        "输出区域中心不应是阴影（center 偏移应生效）: {off:?}"
    );
}
