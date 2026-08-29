//! lens — 纯数学层：透镜偏移、漂移路径、alpha 轮廓。
//! 不依赖任何 Windows API，可独立测试。

/// 透镜采样偏移（像素）。
/// 桌面像素点 `p`（相对黑洞中心）应显示桌面上 `p + deflection_px(p)` 处的内容。
/// v2：幂律强度 k·rs·(rs/d)^1.5 —— 阴影边缘量级 ~1rs（明显吸入），
/// 加 35% 切向分量形成旋涡拖曳；采样点钳制在视界外。
pub fn deflection_px(p: (f32, f32), rs: f32, k: f32) -> (f32, f32) {
    let d = p.0.hypot(p.1);
    if d < 1.0 {
        return (0.0, 0.0);
    }
    // 幂律径向强度：d=2.6rs 时 ≈ k·rs·0.238 → k=5 → 1.19rs
    let q = rs / d;
    let strength = k * rs * q * q.sqrt(); // x^1.5 = x*sqrt(x)，sqrt 硬件指令
                                          // 单位向量：径向向内 + 切向（顺时针旋涡）
    let ux = -p.0 / d;
    let uy = -p.1 / d;
    let tx = -uy; // 切向 = 径向旋转 90°
    let ty = ux;
    let off = (
        ux * strength + tx * strength * 0.35,
        uy * strength + ty * strength * 0.35,
    );
    let mag = off.0.hypot(off.1);
    // 钳制：采样点距中心不小于视界（1.02rs）
    let sd = (p.0 + off.0).hypot(p.1 + off.1);
    if sd < rs * 1.02 {
        let room = sd - rs * 1.02; // 允许再向内移动的距离
        if mag <= 1e-4 {
            return (0.0, 0.0);
        }
        let scale = ((room / mag).max(0.0)).min(1.0);
        return (off.0 * scale, off.1 * scale);
    }
    off
}

/// 黑洞中心漂移路径：双频 Lissajous + 慢相移，有界且连续。
pub fn drift_offset(t: f32, amp: f32) -> (f32, f32) {
    let x = amp * (0.62 * (t * 0.11).sin() + 0.38 * (t * 0.043 + 1.7).sin() * (t * 0.021).cos());
    let y =
        amp * (0.58 * (t * 0.083 + 0.9).sin() + 0.42 * (t * 0.031).sin() * (t * 0.017 + 0.4).cos());
    (x, y)
}

/// 合成 alpha 轮廓（0=全透明露出真实桌面，1=完全不透明）。
/// d: 像素距黑洞中心；rs: 视界半径；win: 窗口半径（边缘必须归零）。
pub fn alpha_profile(d: f32, rs: f32, win: f32) -> f32 {
    let fade = win * 0.12;
    let edge = ((win - d) / fade).clamp(0.0, 1.0);
    let edge = edge * edge * (3.0 - 2.0 * edge);

    if d <= rs * 2.6 {
        // 视界 + 光子环：全不透明
        return edge.min(1.0);
    }
    if d <= rs * 4.4 {
        // 吸积盘区：较不透明
        let t = (d - rs * 2.6) / (rs * 1.8);
        let a = 1.0 - t * 0.5;
        return (a * edge).min(1.0);
    }
    // 盘外光晕：快速衰减
    let t = ((d - rs * 4.4) / (rs * 1.4)).clamp(0.0, 1.0);
    let glow = 0.22 * (1.0 - t) * (1.0 - t);
    glow * edge
}
