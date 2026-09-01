//! lazyblackhole — 黑洞桌面可视化
//! 结构：lens(纯数学) / render(CPU软渲染,保留) / gpu(D3D11测地线渲染)
//!       / capture(DXGI实时桌面捕获) / win(窗口+采集+合成) / main

pub mod capture;
pub mod config;
pub mod desktop_layout;
pub mod gpu;
pub mod settings;
pub mod lens;
// pub mod render; // 老 CPU 软渲染，已被 GPU 移植版替代
pub mod lifecycle;
pub mod win;
