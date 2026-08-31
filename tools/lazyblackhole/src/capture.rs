//! capture — DXGI Desktop Duplication 实时桌面捕获
//!
//! 抓取目标显示器的实时合成帧（GPU 纹理直通，零 CPU 拷贝），
//! 配合 SetWindowDisplayAffinity(WDA_EXCLUDEFROMCAPTURE)（在 win.rs 中设置），
//! 黑洞自身窗口不出现在捕获画面里 → shader 弯曲的是"没有黑洞的活桌面"，
//! 根治静态快照时代的自反馈吞噬问题。

#![allow(non_snake_case)]

use windows::{
    core::*,
    Win32::Graphics::{
        Direct3D11::{ID3D11Device, ID3D11DeviceContext, ID3D11Texture2D},
        Dxgi::{
            IDXGIAdapter, IDXGIDevice, IDXGIOutput, IDXGIOutput1, IDXGIOutputDuplication,
            IDXGIResource, DXGI_ERROR_ACCESS_LOST, DXGI_ERROR_WAIT_TIMEOUT,
            DXGI_OUTDUPL_FRAME_INFO,
        },
    },
};

pub struct DxgiCapture {
    duplication: IDXGIOutputDuplication,
    /// 捕获帧拷入的目标纹理（output 全尺寸，GpuRenderer 的 snapshot 纹理）
    output_w: u32,
    output_h: u32,
    /// 连续失败计数（ACCESS_LOST 时由调用方重建）
    pub lost: bool,
    /// 统计：成功帧数 / timeout 次数
    pub frames_ok: u64,
    pub timeouts: u64,
}

impl DxgiCapture {
    /// 对第 output_index 个显示器创建 Desktop Duplication。
    /// device 必须与该 output 属于同一 adapter。
    pub unsafe fn new(
        device: &ID3D11Device,
        output_index: usize,
        output_w: u32,
        output_h: u32,
    ) -> std::result::Result<Self, String> {
        let dxgi_device: IDXGIDevice = device
            .cast()
            .map_err(|e| format!("cast IDXGIDevice: {e}"))?;
        let adapter: IDXGIAdapter = dxgi_device
            .GetAdapter()
            .map_err(|e| format!("GetAdapter: {e}"))?;
        let output: IDXGIOutput = adapter
            .EnumOutputs(output_index as u32)
            .map_err(|e| format!("EnumOutputs({output_index}): {e}"))?;
        let output1: IDXGIOutput1 = output
            .cast()
            .map_err(|e| format!("cast IDXGIOutput1: {e}"))?;
        let duplication = output1
            .DuplicateOutput(device)
            .map_err(|e| format!("DuplicateOutput: {e}"))?;
        Ok(Self {
            duplication,
            output_w,
            output_h,
            lost: false,
            frames_ok: 0,
            timeouts: 0,
        })
    }

    /// 尝试获取一帧最新桌面并拷入 target（GPU-GPU CopyResource）。
    /// 返回 true = 有新帧；false = 无新帧或丢失（target 保持上一帧内容）。
    /// timeout_ms: 0=非阻塞轮询；>0=阻塞等待新帧最多这么久（低延迟模式：
    /// 桌面合成后立即返回，省掉轮询间隔的平均 ~8ms 捕获延迟）
    pub unsafe fn acquire(&mut self, ctx: &ID3D11DeviceContext, target: &ID3D11Texture2D, timeout_ms: u32) -> bool {
        if self.lost {
            return false;
        }
        let mut info = DXGI_OUTDUPL_FRAME_INFO::default();
        let mut resource: Option<IDXGIResource> = None;
        match self
            .duplication
            .AcquireNextFrame(timeout_ms, &mut info, &mut resource)
        {
            Ok(()) => {
                let mut got = false;
                if let Some(res) = resource {
                    if let Ok(tex) = res.cast::<ID3D11Texture2D>() {
                        // 尺寸校验（意外不匹配时不拷贝，避免 D3D 报错刷屏）
                        let mut desc =
                            windows::Win32::Graphics::Direct3D11::D3D11_TEXTURE2D_DESC::default();
                        tex.GetDesc(&mut desc);
                        if desc.Width == self.output_w && desc.Height == self.output_h {
                            ctx.CopyResource(target, &tex);
                            got = true;
                        }
                    }
                }
                let _ = self.duplication.ReleaseFrame();
                self.frames_ok += 1;
                got
            }
            Err(e) if e.code() == DXGI_ERROR_WAIT_TIMEOUT => {
                self.timeouts += 1;
                false
            }
            Err(e) if e.code() == DXGI_ERROR_ACCESS_LOST => {
                self.lost = true; // 全屏切换/分辨率变化，调用方重建
                false
            }
            Err(_) => false,
        }
    }
}
