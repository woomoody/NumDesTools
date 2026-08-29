//! config — JSON 配置（serde），所有字段有默认值。

use serde::Deserialize;

#[derive(Debug, Clone, Deserialize)]
#[serde(default)]
pub struct Config {
    /// 显示器索引（0=主屏；可被 --screen 覆盖）
    #[serde(skip)]
    pub monitor: Option<usize>,
    /// 视界半径（物理像素）
    pub radius_px: u32,
    /// 目标帧率
    pub fps: u32,
    /// 透镜强度系数（偏折 ∝ k·rs/d）
    pub deflection_k: f32,
    /// 漂移幅值（像素，0 = 固定不动）
    pub drift_amp: f32,
    /// 吸积盘亮度倍率
    pub disk_brightness: f32,
    /// 采样降质：1=全分辨率，2=半分辨率（大半径时省 CPU）
    pub render_scale: u32,
    /// 黑洞中心垂直位置比例（0=顶，0.5=居中，1=底）
    pub center_y_ratio: f32,
}

impl Default for Config {
    fn default() -> Self {
        Self {
            monitor: None,
            radius_px: 260,
            fps: 30,
            deflection_k: 1.6,
            drift_amp: 220.0,
            disk_brightness: 1.0,
            render_scale: 1,
            center_y_ratio: 0.5,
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
                    Ok(c) => {
                        let _ = std::fs::write(
                            path.with_file_name("lbh.log"),
                            format!("config loaded: {c:?}"),
                        );
                        return c;
                    }
                    Err(e) => {
                        let _ = std::fs::write(
                            path.with_file_name("lbh.log"),
                            format!("config parse FAILED: {e}"),
                        );
                        eprintln!("[lazyblackhole] 配置解析失败，使用默认值: {e}");
                    }
                }
            } else {
                let _ = std::fs::write(
                    path.with_file_name("lbh.log"),
                    format!("config file not readable: {}", path.display()),
                );
            }
        }
        Self::default()
    }
}
