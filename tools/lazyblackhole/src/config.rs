//! config — JSON 配置（serde），所有字段有默认值。
//! 预设系统：忠实复刻参考项目 blackhole_presets.txt 的 16 个 DiskLook。

use serde::{Deserialize, Serialize};

/// 参考项目 DiskLook：盘的全部外观参数（shader 逐字段对应）
#[derive(Debug, Clone, Copy, Deserialize, Serialize)]
pub struct DiskLook {
    /// 盘最热环带温度（K，黑体色）
    pub temp: f32,
    /// 倾角（rad，0=正对，1.57=侧视）
    pub incl: f32,
    /// 整体平面内旋转（rad）
    pub roll: f32,
    /// 内缘（r_s）
    pub inner: f32,
    /// 外缘（r_s）
    pub outer: f32,
    /// 不透明度 0..1
    pub opac: f32,
    /// 多普勒混合 0..1
    pub dopp: f32,
    /// 相对论束流指数
    pub beam: f32,
    /// 盘发光亮度
    pub gain: f32,
    /// 丝缕对比度
    pub contr: f32,
    /// 螺旋缠绕度
    pub wind: f32,
    /// 丝缕图案速度（负=反转）
    pub speed: f32,
    /// 色调映射曝光
    pub expo: f32,
    /// 透镜星场亮度（0=关）
    pub star: f32,
}

/// 参考项目 blackhole_presets.txt v4 的全部 16 个预设（数值逐字照抄）
pub const PRESETS: &[(&str, DiskLook)] = &[
    ("Inferno",        DiskLook { temp:  5500.0, incl: 1.50, roll:  0.35, inner: 1.8, outer:  8.0, opac: 0.90, dopp: 0.60, beam: 2.5, gain: 2.20, contr: 1.60, wind:  7.0, speed: 5.0, expo: 1.40, star: 0.000 }),
    ("Gargantua",      DiskLook { temp:  4500.0, incl: 1.52, roll:  0.10, inner: 2.2, outer:  7.0, opac: 0.85, dopp: 0.35, beam: 2.0, gain: 1.40, contr: 0.50, wind:  7.0, speed: 5.0, expo: 1.20, star: 0.000 }),
    ("M87* Donut",     DiskLook { temp:  3800.0, incl: 0.55, roll: -0.30, inner: 2.2, outer:  6.0, opac: 0.45, dopp: 0.90, beam: 3.5, gain: 1.60, contr: 0.40, wind:  3.0, speed: 2.5, expo: 1.10, star: 0.000 }),
    ("Face-on Ember",  DiskLook { temp:  6500.0, incl: 0.30, roll:  0.00, inner: 3.0, outer: 10.0, opac: 0.50, dopp: 0.80, beam: 2.5, gain: 1.00, contr: 1.10, wind:  7.0, speed: 5.0, expo: 1.00, star: 0.000 }),
    ("Quasar",         DiskLook { temp: 15000.0, incl: 1.30, roll:  0.35, inner: 3.0, outer: 14.0, opac: 0.35, dopp: 1.00, beam: 4.0, gain: 1.20, contr: 1.30, wind:  8.0, speed: 5.0, expo: 0.80, star: 0.000 }),
    ("Blazar",         DiskLook { temp: 18000.0, incl: 1.05, roll:  0.55, inner: 3.0, outer: 16.0, opac: 0.30, dopp: 1.00, beam: 5.0, gain: 1.00, contr: 1.50, wind:  9.0, speed: 6.0, expo: 0.75, star: 0.000 }),
    ("Pure Lens",      DiskLook { temp:  5500.0, incl: 1.50, roll:  0.35, inner: 1.8, outer:  8.0, opac: 0.00, dopp: 1.00, beam: 2.5, gain: 0.00, contr: 1.60, wind:  7.0, speed: 5.0, expo: 1.00, star: 0.600 }),
    ("Inferno 2",      DiskLook { temp:  5500.0, incl: 1.50, roll:  0.35, inner: 1.8, outer:  8.0, opac: 0.90, dopp: 0.60, beam: 2.5, gain: 2.20, contr: 1.60, wind:  7.0, speed: 5.0, expo: 1.40, star: 0.000 }),
    ("Crimson Vortex", DiskLook { temp:  3200.0, incl: 1.45, roll:  0.60, inner: 2.0, outer:  9.0, opac: 0.95, dopp: 0.20, beam: 1.5, gain: 3.00, contr: 2.00, wind:  5.0, speed: 4.0, expo: 1.60, star: 0.000 }),
    ("Azure Spiral",   DiskLook { temp:  8000.0, incl: 1.20, roll: -0.50, inner: 2.5, outer:  7.0, opac: 0.70, dopp: 0.75, beam: 2.8, gain: 1.80, contr: 1.40, wind:  8.0, speed: 5.5, expo: 1.30, star: 0.000 }),
    ("Ruby Ring",      DiskLook { temp:  2500.0, incl: 1.55, roll:  0.20, inner: 1.6, outer:  6.0, opac: 0.60, dopp: 0.10, beam: 1.2, gain: 2.60, contr: 1.80, wind:  4.0, speed: 3.0, expo: 1.50, star: 0.000 }),
    ("Ghost Halo",     DiskLook { temp: 12000.0, incl: 0.80, roll:  0.45, inner: 2.8, outer: 12.0, opac: 0.40, dopp: 0.95, beam: 3.5, gain: 1.50, contr: 1.20, wind:  8.5, speed: 5.0, expo: 0.90, star: 0.000 }),
    ("Top-down Galaxy",DiskLook { temp:  5000.0, incl: 0.10, roll:  0.00, inner: 2.0, outer:  9.0, opac: 0.85, dopp: 0.50, beam: 2.0, gain: 1.30, contr: 1.50, wind:  6.0, speed: 4.5, expo: 1.10, star: 0.000 }),
    ("White Dwarf Beam",DiskLook{ temp: 22000.0, incl: 1.40, roll:  0.70, inner: 3.5, outer: 18.0, opac: 0.25, dopp: 1.00, beam: 4.5, gain: 0.90, contr: 1.70, wind: 10.0, speed: 6.5, expo: 0.70, star: 0.000 }),
    ("Solar Forge",    DiskLook { temp:  4200.0, incl: 1.48, roll:  0.15, inner: 1.9, outer:  7.5, opac: 0.80, dopp: 0.45, beam: 2.2, gain: 2.00, contr: 0.80, wind:  6.5, speed: 4.8, expo: 1.25, star: 0.000 }),
    ("Obsidian Eye",   DiskLook { temp:  9000.0, incl: 0.45, roll: -0.15, inner: 2.6, outer: 11.0, opac: 0.55, dopp: 0.85, beam: 3.0, gain: 1.10, contr: 1.30, wind:  7.5, speed: 5.2, expo: 1.05, star: 0.000 }),
];

/// 按名称查预设（大小写不敏感），找不到返回 Gargantua。
pub fn preset_by_name(name: &str) -> DiskLook {
    PRESETS
        .iter()
        .find(|(n, _)| n.eq_ignore_ascii_case(name))
        .map(|(_, l)| *l)
        .unwrap_or(PRESETS[1].1)
}

#[derive(Debug, Clone, Deserialize, Serialize)]
#[serde(default)]
pub struct Config {
    /// 显示器索引（0=主屏；可被 --screen 覆盖）
    #[serde(skip)]
    pub monitor: Option<usize>,
    /// 预设名（16 选 1，或 "Gargantua" 等）
    pub preset: String,
    /// HOLE_RADIUS：阴影半径 = 此值 × 屏幕高度（默认 0.04，用户偏好大黑洞）
    pub hole_radius: f32,
    /// 目标帧率
    pub fps: u32,
    /// 漂移速度倍率（参考 DRIFT_SPEED）
    pub drift_speed: f32,
    /// 底部保留不扭曲的屏幕比例（参考 WORK_AREA；窗口版我们默认 0）
    pub work_area: f32,
    /// 漂移幅值（像素）
    pub drift_amp: f32,
    /// 黑洞中心垂直位置比例
    pub center_y_ratio: f32,
    /// 覆盖单字段（可选，不填用预设值）
    pub temp: Option<f32>,
    pub incl: Option<f32>,
    pub gain: Option<f32>,
    pub expo: Option<f32>,
    /// LENS_DEPTH（弯曲强度，参考默认 13）
    pub lens_depth: f32,
    /// 窗口大小倍率（窗口边长 = 14rh × win_scale，默认 1.0）
    #[serde(default = "default_win_scale")]
    pub win_scale: f32,
    /// 点击穿透（整窗穿透）
    #[serde(default = "default_true")]
    pub clickthrough: bool,
    /// 是否从最小尺寸成长到最大尺寸，关闭时保持最大尺寸
    #[serde(default)]
    pub grow_enabled: bool,
    /// 成长起始尺寸，相对于最大尺寸
    #[serde(default = "default_initial_size")]
    pub initial_size: f32,
    /// 最大尺寸倍率；当前 C++ 基线为原始最大值的 50%
    #[serde(default = "default_maximum_size")]
    pub maximum_size: f32,
    /// 生命周期成长秒数
    #[serde(default = "default_life_seconds")]
    pub life_seconds: f32,
    /// 湮灭秒数
    #[serde(default = "default_annihilation_seconds")]
    pub annihilation_seconds: f32,
    /// 0=主屏，1=副屏，2=虚拟桌面双屏
    #[serde(default)]
    pub display_mode: u32,
    /// 黑洞运动速度倍率
    #[serde(default = "default_movement_speed")]
    pub movement_speed: f32,

    pub custom_name: Option<String>,
    pub custom_look: Option<DiskLook>,
    pub custom_roll: Option<f32>,
    pub custom_inner: Option<f32>,
    pub custom_outer: Option<f32>,
    pub custom_opac: Option<f32>,
    pub custom_dopp: Option<f32>,
    pub custom_beam: Option<f32>,
    pub custom_contr: Option<f32>,
    pub custom_wind: Option<f32>,
    pub custom_speed: Option<f32>,
    pub custom_star: Option<f32>,
}

fn default_win_scale() -> f32 {
    1.0
}

fn default_initial_size() -> f32 {
    0.30
}

fn default_maximum_size() -> f32 {
    0.50
}

fn default_life_seconds() -> f32 {
    45.0
}

fn default_annihilation_seconds() -> f32 {
    0.5
}

fn default_movement_speed() -> f32 {
    0.5
}

fn default_true() -> bool {
    true
}

impl Default for Config {
    fn default() -> Self {
        Self {
            monitor: None,
            preset: "Gargantua".into(),
            hole_radius: 0.04,
            fps: 120,
            drift_speed: 1.0,
            work_area: 0.0,
            drift_amp: 120.0,
            center_y_ratio: 0.5,
            temp: None,
            incl: None,
            gain: None,
            expo: None,
            lens_depth: 13.0,
            win_scale: 1.0,
            clickthrough: true,
            grow_enabled: false,
            initial_size: 0.30,
            maximum_size: 0.50,
            life_seconds: 45.0,
            annihilation_seconds: 0.5,
            display_mode: 0,
            movement_speed: 0.5,
            custom_name: None,
            custom_look: None,
            custom_roll: None,
            custom_inner: None,
            custom_outer: None,
            custom_opac: None,
            custom_dopp: None,
            custom_beam: None,
            custom_contr: None,
            custom_wind: None,
            custom_speed: None,
            custom_star: None,
        }
    }
}

impl Config {
    /// 从 exe 同目录的 lazyblackhole.json 读取；文件不存在用全默认。
    pub fn load() -> Self {
        let path = std::env::current_exe()
            .ok()
            .and_then(|p| p.parent().map(|d| d.join("lazyblackhole.json")));
        if let Some(path) = path {
            if let Ok(text) = std::fs::read_to_string(&path) {
                match serde_json::from_str::<Self>(&text) {
                    Ok(c) => return c,
                    Err(e) => {
                        eprintln!("[lazyblackhole] 配置解析失败，使用默认值: {e}");
                    }
                }
            }
        }
        Self::default()
    }

    /// 生效的 DiskLook（自定义方案 > 预设 + 单字段覆盖）
    pub fn look(&self) -> DiskLook {
        let mut l = match &self.custom_look {
            Some(cl) => *cl,
            None => {
                let mut l0 = preset_by_name(&self.preset);
                if let Some(v) = self.temp { l0.temp = v; }
                if let Some(v) = self.incl { l0.incl = v; }
                if let Some(v) = self.gain { l0.gain = v; }
                if let Some(v) = self.expo { l0.expo = v; }
                l0
            }
        };
        if let Some(v) = self.custom_roll { l.roll = v; }
        if let Some(v) = self.custom_inner { l.inner = v; }
        if let Some(v) = self.custom_outer { l.outer = v; }
        if let Some(v) = self.custom_opac { l.opac = v; }
        if let Some(v) = self.custom_dopp { l.dopp = v; }
        if let Some(v) = self.custom_beam { l.beam = v; }
        if let Some(v) = self.custom_contr { l.contr = v; }
        if let Some(v) = self.custom_wind { l.wind = v; }
        if let Some(v) = self.custom_speed { l.speed = v; }
        if let Some(v) = self.custom_star { l.star = v; }
        l
    }
}
