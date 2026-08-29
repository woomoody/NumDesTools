//! lazyblackhole 行为测试：透镜数学、漂移路径、alpha 轮廓、配置解析。
//! 这些是纯逻辑，可在 CI 验证；窗口/采集/合成走真实运行验证。

use lazyblackhole::config::Config;
use lazyblackhole::lens;

#[test]
fn deflection_pulls_samples_toward_center_and_decays_with_distance() {
    // 距离越远，采样偏移越小（透镜强度 ~ 1/d）
    let rs = 100.0_f32;
    let k = 1.6_f32;
    let near = lens::deflection_px((150.0, 0.0), rs, k);
    let far = lens::deflection_px((900.0, 0.0), rs, k);
    let d_near = near.0.hypot(near.1);
    let d_far = far.0.hypot(far.1);
    assert!(d_near > d_far, "近处偏移 {d_near} 应大于远处 {d_far}");
    // 偏移方向必须指向黑洞中心（负 x 方向，起点在 +x 侧）
    assert!(near.0 < 0.0, "采样点应向中心拉，得到 x 偏移 {}", near.0);
}

#[test]
fn deflection_is_bounded_by_distance_to_center() {
    // 采样偏移不能把采样点推过中心到对侧（否则纹理环绕错乱）
    let rs = 200.0_f32;
    let p = (rs * 1.2, 0.0_f32);
    let off = lens::deflection_px(p, rs, 50.0); // 极大 k 也要被钳制
    let sample_d = p.0 + off.0; // 采样点距中心
    assert!(
        sample_d >= 0.0,
        "采样点越过中心：p={} off={} sample_d={}",
        p.0,
        off.0,
        sample_d
    );
}

#[test]
fn drift_path_is_bounded_and_continuous() {
    let amp = 260.0_f32;
    let mut prev = lens::drift_offset(0.0, amp);
    for i in 1..=600 {
        let t = i as f32 * 0.1;
        let cur = lens::drift_offset(t, amp);
        // 有界
        assert!(
            cur.0.abs() <= amp && cur.1.abs() <= amp,
            "漂移越界: {cur:?}"
        );
        // 连续（每 0.1s 位移不超过幅值的 12%）
        let jump = (cur.0 - prev.0).hypot(cur.1 - prev.1);
        assert!(jump < amp * 0.12, "漂移跳变过大: {jump} @ t={t}");
        prev = cur;
    }
}

#[test]
fn alpha_is_opaque_in_shadow_and_zero_at_window_edge() {
    let rs = 300.0_f32;
    let edge = rs * 8.0; // 窗口半径 = 8rs
    let a_center = lens::alpha_profile(rs * 0.5, rs, edge);
    let a_shadow_edge = lens::alpha_profile(rs * 2.6 - 1.0, rs, edge);
    let a_outside_disk = lens::alpha_profile(rs * 5.0, rs, edge);
    let a_window_edge = lens::alpha_profile(edge - 1.0, rs, edge);
    assert!(
        (a_center - 1.0).abs() < 1e-4,
        "阴影中心应全不透明: {a_center}"
    );
    assert!(
        (a_shadow_edge - 1.0).abs() < 1e-4,
        "视界边缘仍应不透明: {a_shadow_edge}"
    );
    assert!(
        a_outside_disk < 0.35,
        "盘外区域应基本透明让桌面透出: {a_outside_disk}"
    );
    assert!(
        a_window_edge <= 0.02,
        "窗口边缘 alpha 必须归零防接缝: {a_window_edge}"
    );
}

#[test]
fn config_defaults_and_json_override() {
    // 缺字段用默认值
    let c: Config = serde_json::from_str("{}").unwrap();
    assert!(c.radius_px > 0 && c.fps > 0 && c.deflection_k > 0.0);
    // JSON 覆盖生效
    let c: Config = serde_json::from_str(r#"{"radius_px": 500, "fps": 60}"#).unwrap();
    assert_eq!(c.radius_px, 500);
    assert_eq!(c.fps, 60);
}
