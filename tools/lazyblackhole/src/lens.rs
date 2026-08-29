//! lens — 纯数学层：透镜偏移、漂移路径、alpha 轮廓。
//! 不依赖任何 Windows API，可独立测试。

/// 透镜采样偏移（像素）。
/// 桌面像素点 `p`（相对黑洞中心）应显示桌面上 `p + deflection_px(p)` 处的内容。
/// 物理近似：偏折角 ∝ rs/d，拉向中心；d 越小偏移越大，远处衰减。
/// 返回值已钳制：采样点不会越过中心（防纹理环绕错乱）。
pub fn deflection_px(p: (f32, f32), rs: f32, k: f32) -> (f32, f32) {
    let d = p.0.hypot(p.1);
    if d < 1.0 {
        return (0.0, 0.0);
    }
    // 强度：k * rs / d，随距离衰减；近处（< 2.6rs，视界内）无需采样——被阴影覆盖
    let strength = k * rs / d;
    // 单位向量指向中心
    let ux = -p.0 / d;
    let uy = -p.1 / d;
    let mut off = (ux * strength, uy * strength);
    // 钳制：采样点距中心不小于视界半径（采样点不穿过视界到对侧）
    let sample_d = d + strength;
    if sample_d < rs * 1.02 {
        let max_pull = d - rs * 1.02;
        if max_pull <= 0.0 {
            off = (0.0, 0.0);
        } else {
            let scale = max_pull / strength;
            off = (off.0 * scale, off.1 * scale);
        }
    }
    off
}

/// 黑洞中心漂移路径：双频 Lissajous + 慢相移，有界且连续。
/// t 秒 → 相对初始位置的偏移（像素），幅值 amp。
pub fn drift_offset(t: f32, amp: f32) -> (f32, f32) {
    // 两个不可通约频率 + 缓慢转相，轨迹不重复且有停顿感
    let x = amp * (0.62 * (t * 0.11).sin() + 0.38 * (t * 0.043 + 1.7).sin() * (t * 0.021).cos());
    let y =
        amp * (0.58 * (t * 0.083 + 0.9).sin() + 0.42 * (t * 0.031).sin() * (t * 0.017 + 0.4).cos());
    (x, y)
}

/// 合成 alpha 轮廓（0=全透明露出真实桌面，1=完全不透明）。
/// d: 像素距黑洞中心；rs: 视界半径；win: 窗口半径（边缘必须归零）。
/// 结构：视界内全黑不透明 → 光子环亮环 → 吸积盘（含透镜像，不透明度较高）
///       → 盘外微弱光晕 → 窗口边缘平滑归零。
pub fn alpha_profile(d: f32, rs: f32, win: f32) -> f32 {
    // 窗口边缘淡出带：外圈 12% 半径
    let fade = win * 0.12;
    let edge = ((win - d) / fade).clamp(0.0, 1.0);
    let edge = edge * edge * (3.0 - 2.0 * edge); // smoothstep

    if d <= rs * 2.6 {
        // 视界 + 光子环：全不透明（颜色层负责画黑/环）
        return edge.min(1.0);
    }
    if d <= rs * 4.4 {
        // 吸积盘区（含上下透镜像所在的投影带）：较不透明
        let t = (d - rs * 2.6) / (rs * 1.8);
        let a = 1.0 - t * 0.5; // 1.0 → 0.5
        return (a * edge).min(1.0);
    }
    // 盘外光晕：很快衰减到接近 0
    let t = ((d - rs * 4.4) / (rs * 1.4)).clamp(0.0, 1.0);
    let glow = 0.22 * (1.0 - t) * (1.0 - t);
    glow * edge
}
