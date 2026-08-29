//! lazyblackhole — 黑洞桌面可视化
//! 结构：lens(纯数学) / render(CPU软渲染,保留) / gpu(D3D11测地线渲染)
//!       / capture(DXGI实时桌面捕获) / win(窗口+采集+合成) / main

pub mod capture;
pub mod config;
pub mod gpu;
pub mod lens;
pub mod render;
pub mod win;
