//! gpu — D3D11 渲染：交换链到普通窗口，全屏三角形 + 透镜像素着色器。
//! 替代 CPU 软渲染（每帧逐像素计算 → GPU 并行，解决卡顿）。
//!
//! 管线：
//!   启动：BitBlt 拍快照 → 快照纹理（Texture2D + SRV）
//!   每帧：UpdateSubresource uniform（时间/中心/参数）→ Draw → Present(SyncInterval=1)
//!   像素着色器：透镜弯曲采样快照纹理 + 程序化光子环/吸积盘/星点

#![allow(non_snake_case)]

use windows::{
    core::*,
    Win32::Foundation::*,
    Win32::Graphics::{
        Direct3D::{
            Fxc::D3DCompile, ID3DBlob, D3D_DRIVER_TYPE_HARDWARE, D3D_FEATURE_LEVEL_11_0,
            D3D_PRIMITIVE_TOPOLOGY_TRIANGLELIST,
        },
        Direct3D11::{
            D3D11CreateDeviceAndSwapChain, ID3D11Buffer, ID3D11ClassLinkage, ID3D11Device,
            ID3D11DeviceContext, ID3D11PixelShader, ID3D11RasterizerState, ID3D11RenderTargetView,
            ID3D11SamplerState, ID3D11ShaderResourceView, ID3D11Texture2D, ID3D11VertexShader,
            D3D11_BIND_CONSTANT_BUFFER, D3D11_BIND_RENDER_TARGET, D3D11_BIND_SHADER_RESOURCE,
            D3D11_BUFFER_DESC, D3D11_CPU_ACCESS_WRITE, D3D11_CREATE_DEVICE_FLAG, D3D11_CULL_NONE,
            D3D11_FILL_SOLID, D3D11_FILTER_MIN_MAG_MIP_LINEAR, D3D11_MAPPED_SUBRESOURCE,
            D3D11_MAP_WRITE_DISCARD, D3D11_RASTERIZER_DESC, D3D11_SAMPLER_DESC, D3D11_SDK_VERSION,
            D3D11_SUBRESOURCE_DATA, D3D11_TEXTURE2D_DESC, D3D11_TEXTURE_ADDRESS_CLAMP,
            D3D11_USAGE_DEFAULT, D3D11_USAGE_DYNAMIC,
        },
        Dxgi::{
            Common::{DXGI_FORMAT_B8G8R8A8_UNORM, DXGI_MODE_DESC, DXGI_RATIONAL, DXGI_SAMPLE_DESC},
            IDXGISwapChain, DXGI_SWAP_CHAIN_DESC, DXGI_SWAP_EFFECT_FLIP_DISCARD,
            DXGI_USAGE_RENDER_TARGET_OUTPUT,
        },
    },
};

/// 常量缓冲（与 shader cbuffer 对齐，16 字节倍数）
#[repr(C)]
#[derive(Clone, Copy)]
pub struct Uniforms {
    pub resolution: [f32; 2], // 窗口像素
    pub time: f32,
    pub radius_px: f32,   // rs
    pub center: [f32; 2], // 渲染中心（窗口坐标）
    pub deflection_k: f32,
    pub disk_brightness: f32,
    pub _pad: [f32; 2],
    pub mask_params: [f32; 4], // x=窗口半径px(0=禁用) y=visible开关 zw=备用
}

pub struct GpuRenderer {
    pub device: ID3D11Device,
    pub context: ID3D11DeviceContext,
    pub swapchain: IDXGISwapChain,
    pub rtv: ID3D11RenderTargetView,
    pub const_buf: ID3D11Buffer,
    pub snapshot_srv: Option<ID3D11ShaderResourceView>,
    /// t1：启动快照（visible 模式掩码用）
    pub mask_srv: Option<ID3D11ShaderResourceView>,
    pub sampler: ID3D11SamplerState,
    pub rasterizer_state: ID3D11RasterizerState,
    pub width: u32,
    pub height: u32,
}

impl GpuRenderer {
    /// 创建设备+交换链+管线。hwnd: 目标窗口。
    pub unsafe fn new(hwnd: HWND, width: u32, height: u32) -> std::result::Result<Self, String> {
        let mut desc = DXGI_SWAP_CHAIN_DESC {
            BufferDesc: DXGI_MODE_DESC {
                Width: width,
                Height: height,
                RefreshRate: DXGI_RATIONAL {
                    Numerator: 60,
                    Denominator: 1,
                },
                Format: DXGI_FORMAT_B8G8R8A8_UNORM,
                ..Default::default()
            },
            SampleDesc: DXGI_SAMPLE_DESC {
                Count: 1,
                Quality: 0,
            },
            BufferUsage: DXGI_USAGE_RENDER_TARGET_OUTPUT,
            BufferCount: 2,
            OutputWindow: hwnd,
            Windowed: true.into(),
            SwapEffect: windows::Win32::Graphics::Dxgi::DXGI_SWAP_EFFECT_DISCARD,
            Flags: 0,
        };

        let mut device: Option<ID3D11Device> = None;
        let mut context: Option<ID3D11DeviceContext> = None;
        let mut swapchain: Option<IDXGISwapChain> = None;
        D3D11CreateDeviceAndSwapChain(
            None,
            D3D_DRIVER_TYPE_HARDWARE,
            None,
            D3D11_CREATE_DEVICE_FLAG(0),
            Some(&[D3D_FEATURE_LEVEL_11_0]),
            D3D11_SDK_VERSION,
            Some(&mut desc),
            Some(&mut swapchain),
            Some(&mut device),
            None,
            Some(&mut context),
        )
        .map_err(|e| format!("D3D11CreateDeviceAndSwapChain: {e}"))?;

        let device = device.ok_or("no device")?;
        let context = context.ok_or("no context")?;
        let swapchain = swapchain.ok_or("no swapchain")?;

        // RTV
        let backbuffer: ID3D11Texture2D = swapchain
            .GetBuffer::<ID3D11Texture2D>(0)
            .map_err(|e| format!("GetBuffer: {e}"))?;
        let mut rtv_out: Option<ID3D11RenderTargetView> = None;
        device
            .CreateRenderTargetView(&backbuffer, None, Some(&mut rtv_out))
            .map_err(|e| format!("CreateRenderTargetView: {e}"))?;
        let rtv = rtv_out.ok_or("CreateRenderTargetView 无输出")?;

        // 常量缓冲
        let cb_size = ((std::mem::size_of::<Uniforms>() + 15) / 16 * 16) as u32;
        let cb_desc = D3D11_BUFFER_DESC {
            ByteWidth: cb_size,
            Usage: D3D11_USAGE_DYNAMIC,
            BindFlags: D3D11_BIND_CONSTANT_BUFFER.0 as u32,
            CPUAccessFlags: D3D11_CPU_ACCESS_WRITE.0 as u32,
            ..Default::default()
        };
        let mut const_buf_out: Option<ID3D11Buffer> = None;
        device
            .CreateBuffer(&cb_desc, None, Some(&mut const_buf_out))
            .map_err(|e| format!("CreateBuffer: {e}"))?;
        let const_buf = const_buf_out.ok_or("CreateBuffer 无输出")?;

        // 采样器
        let sampler_desc = D3D11_SAMPLER_DESC {
            Filter: D3D11_FILTER_MIN_MAG_MIP_LINEAR,
            AddressU: D3D11_TEXTURE_ADDRESS_CLAMP,
            AddressV: D3D11_TEXTURE_ADDRESS_CLAMP,
            AddressW: D3D11_TEXTURE_ADDRESS_CLAMP,
            MaxLOD: f32::MAX,
            ..Default::default()
        };
        let mut sampler_out: Option<ID3D11SamplerState> = None;
        device
            .CreateSamplerState(&sampler_desc, Some(&mut sampler_out))
            .map_err(|e| format!("CreateSamplerState: {e}"))?;
        let sampler = sampler_out.ok_or("CreateSamplerState 无输出")?;

        // 光栅化状态：CullMode=None（全屏三角形绕序在 D3D 默认下判定为背面，
        // 不关剔除会导致 Draw 被光栅化阶段整体丢弃——黑屏根因）
        let rast_desc = D3D11_RASTERIZER_DESC {
            FillMode: D3D11_FILL_SOLID,
            CullMode: D3D11_CULL_NONE,
            DepthClipEnable: true.into(),
            ..Default::default()
        };
        let mut rast_out: Option<ID3D11RasterizerState> = None;
        device
            .CreateRasterizerState(&rast_desc, Some(&mut rast_out))
            .map_err(|e| format!("CreateRasterizerState: {e}"))?;
        let rasterizer_state = rast_out.ok_or("CreateRasterizerState 无输出")?;

        Ok(Self {
            device,
            context,
            swapchain,
            rtv,
            const_buf,
            snapshot_srv: None,
            mask_srv: None,
            sampler,
            rasterizer_state,
            width,
            height,
        })
    }

    /// 编译并安装 shader（VS+PS）
    pub unsafe fn install_shaders(
        &mut self,
        vs_src: &[u8],
        ps_src: &[u8],
    ) -> std::result::Result<(), String> {
        let compile = |src: &[u8], target: PCSTR| -> std::result::Result<ID3DBlob, String> {
            let mut blob: Option<ID3DBlob> = None;
            let mut err: Option<ID3DBlob> = None;
            D3DCompile(
                src.as_ptr() as *const core::ffi::c_void,
                src.len(),
                None,
                None,
                None,
                s!("main"),
                target,
                0,
                0,
                &mut blob,
                Some(&mut err),
            )
            .map_err(|e| {
                let detail = err
                    .as_ref()
                    .map(|e| {
                        let p = e.GetBufferPointer();
                        let l = e.GetBufferSize();
                        unsafe {
                            String::from_utf8_lossy(std::slice::from_raw_parts(p as *const u8, l))
                                .to_string()
                        }
                    })
                    .unwrap_or_default();
                format!(
                    "D3DCompile({}): {e} {detail}",
                    String::from_utf8_lossy(target.as_bytes())
                )
            })?;
            blob.ok_or_else(|| "D3DCompile 无输出".to_string())
        };

        let vs_blob = compile(vs_src, s!("vs_5_0"))?;
        let ps_blob = compile(ps_src, s!("ps_5_0"))?;

        let vs_code = std::slice::from_raw_parts(
            vs_blob.GetBufferPointer() as *const u8,
            vs_blob.GetBufferSize(),
        );
        let mut vs_out: Option<ID3D11VertexShader> = None;
        self.device
            .CreateVertexShader(vs_code, None::<&ID3D11ClassLinkage>, Some(&mut vs_out))
            .map_err(|e| format!("CreateVertexShader: {e}"))?;
        let vs = vs_out.ok_or("CreateVertexShader 无输出")?;

        let ps_code = std::slice::from_raw_parts(
            ps_blob.GetBufferPointer() as *const u8,
            ps_blob.GetBufferSize(),
        );
        let mut ps_out: Option<ID3D11PixelShader> = None;
        self.device
            .CreatePixelShader(ps_code, None::<&ID3D11ClassLinkage>, Some(&mut ps_out))
            .map_err(|e| format!("CreatePixelShader: {e}"))?;
        let ps = ps_out.ok_or("CreatePixelShader 无输出")?;

        let ctx = &self.context;
        ctx.VSSetShader(&vs, None);
        ctx.PSSetShader(&ps, None);
        // 无顶点缓冲：SV_VertexID 生成全屏三角形
        ctx.IASetPrimitiveTopology(D3D_PRIMITIVE_TOPOLOGY_TRIANGLELIST);
        Ok(())
    }

    /// 创建供 DXGI 捕获 CopyResource 的目标纹理（显示器全尺寸，GPU-only）
    pub unsafe fn create_texture(
        &self,
        w: u32,
        h: u32,
    ) -> std::result::Result<ID3D11Texture2D, String> {
        let desc = D3D11_TEXTURE2D_DESC {
            Width: w,
            Height: h,
            MipLevels: 1,
            ArraySize: 1,
            Format: DXGI_FORMAT_B8G8R8A8_UNORM,
            SampleDesc: DXGI_SAMPLE_DESC {
                Count: 1,
                Quality: 0,
            },
            Usage: D3D11_USAGE_DEFAULT,
            BindFlags: (D3D11_BIND_SHADER_RESOURCE.0 | D3D11_BIND_RENDER_TARGET.0) as u32,
            ..Default::default()
        };
        let mut tex_out: Option<ID3D11Texture2D> = None;
        self.device
            .CreateTexture2D(&desc, None, Some(&mut tex_out))
            .map_err(|e| format!("CreateTexture2D(live): {e}"))?;
        tex_out.ok_or("CreateTexture2D 无输出".into())
    }

    /// CPU 数据上传到纹理（初始化兜底快照用，仅启动时一次）
    pub unsafe fn upload_texture(&self, tex: &ID3D11Texture2D, pixels: &[u8], w: u32, h: u32) {
        let mut desc = D3D11_TEXTURE2D_DESC::default();
        tex.GetDesc(&mut desc);
        let mut sub = D3D11_SUBRESOURCE_DATA {
            pSysMem: pixels.as_ptr() as *const core::ffi::c_void,
            SysMemPitch: w * 4,
            ..Default::default()
        };
        // 与目标纹理同规格的 staging 上传
        let mut up_desc = desc;
        up_desc.Usage = windows::Win32::Graphics::Direct3D11::D3D11_USAGE_STAGING;
        up_desc.BindFlags = 0;
        up_desc.CPUAccessFlags =
            windows::Win32::Graphics::Direct3D11::D3D11_CPU_ACCESS_WRITE.0 as u32;
        up_desc.MipLevels = 1;
        up_desc.SampleDesc = DXGI_SAMPLE_DESC {
            Count: 1,
            Quality: 0,
        };
        let mut st_out: Option<ID3D11Texture2D> = None;
        if self
            .device
            .CreateTexture2D(&up_desc, Some(&mut sub), Some(&mut st_out))
            .is_err()
        {
            return;
        }
        let Some(st) = st_out else { return };
        self.context.CopyResource(tex, &st);
    }

    /// 设置 shader 采样的捕获源纹理（live_tex），并建 SRV
    /// 设置 t1 = 启动快照（visible 模式自反馈掩码）
    pub unsafe fn set_mask_source(
        &mut self,
        tex: Option<ID3D11Texture2D>,
    ) -> std::result::Result<(), String> {
        let Some(tex) = tex else {
            self.mask_srv = None;
            return Ok(());
        };
        let mut srv_out: Option<ID3D11ShaderResourceView> = None;
        self.device
            .CreateShaderResourceView(&tex, None, Some(&mut srv_out))
            .map_err(|e| format!("CreateSRV(mask): {e}"))?;
        self.mask_srv = srv_out;
        Ok(())
    }

    pub unsafe fn set_capture_source(
        &mut self,
        tex: Option<ID3D11Texture2D>,
    ) -> std::result::Result<(), String> {
        let Some(tex) = tex else {
            self.snapshot_srv = None;
            return Ok(());
        };
        let mut srv_out: Option<ID3D11ShaderResourceView> = None;
        self.device
            .CreateShaderResourceView(&tex, None, Some(&mut srv_out))
            .map_err(|e| format!("CreateSRV(live): {e}"))?;
        self.snapshot_srv = srv_out;
        Ok(())
    }

    /// 整幅读回 backbuffer 存 PPM（诊断：WDA 会挡一切外部截屏，
    /// 这是唯一能看到窗口真实内容的通道；仅 --dump 时调用）
    pub unsafe fn dump_frame_ppm(&self, path: &str) {
        let bb: ID3D11Texture2D = match self.swapchain.GetBuffer(0) {
            Ok(t) => t,
            Err(_) => return,
        };
        let mut desc = D3D11_TEXTURE2D_DESC::default();
        bb.GetDesc(&mut desc);
        desc.Usage = windows::Win32::Graphics::Direct3D11::D3D11_USAGE_STAGING;
        desc.BindFlags = 0;
        desc.CPUAccessFlags = windows::Win32::Graphics::Direct3D11::D3D11_CPU_ACCESS_READ.0 as u32;
        desc.MipLevels = 1;
        desc.SampleDesc = DXGI_SAMPLE_DESC {
            Count: 1,
            Quality: 0,
        };
        let mut st_out: Option<ID3D11Texture2D> = None;
        if self
            .device
            .CreateTexture2D(&desc, None, Some(&mut st_out))
            .is_err()
        {
            return;
        }
        let Some(st) = st_out else { return };
        let ctx = &self.context;
        ctx.CopyResource(&st, &bb);
        let mut mapped = D3D11_MAPPED_SUBRESOURCE::default();
        if ctx
            .Map(
                &st,
                0,
                windows::Win32::Graphics::Direct3D11::D3D11_MAP_READ,
                0,
                Some(&mut mapped),
            )
            .is_err()
        {
            return;
        }
        let w = desc.Width as usize;
        let h = desc.Height as usize;
        let mut out = format!("P6\n{} {}\n255\n", w, h).into_bytes();
        let row = mapped.RowPitch as usize;
        let ptr = mapped.pData as *const u8;
        for yy in 0..h {
            for xx in 0..w {
                let o = yy * row + xx * 4; // BGRA
                let px = std::slice::from_raw_parts(ptr.add(o), 4);
                out.push(px[2]);
                out.push(px[1]);
                out.push(px[0]);
            }
        }
        ctx.Unmap(&st, 0);
        let _ = std::fs::write(path, out);
    }

    /// 渲染一帧并 Present
    pub unsafe fn draw_frame(&mut self, u: &Uniforms) {
        let ctx = &self.context;
        ctx.OMSetRenderTargets(Some(&[Some(self.rtv.clone())]), None);
        ctx.RSSetState(&self.rasterizer_state);
        // 必须设置 viewport，否则光栅化裁剪掉所有像素（黑屏根因）
        let vp = windows::Win32::Graphics::Direct3D11::D3D11_VIEWPORT {
            TopLeftX: 0.0,
            TopLeftY: 0.0,
            Width: self.width as f32,
            Height: self.height as f32,
            MinDepth: 0.0,
            MaxDepth: 1.0,
        };
        ctx.RSSetViewports(Some(&[vp]));

        // 常量缓冲更新
        let mut mapped = D3D11_MAPPED_SUBRESOURCE::default();
        if ctx
            .Map(
                &self.const_buf,
                0,
                D3D11_MAP_WRITE_DISCARD,
                0,
                Some(&mut mapped),
            )
            .is_ok()
        {
            std::ptr::copy_nonoverlapping(
                u as *const Uniforms as *const u8,
                mapped.pData as *mut u8,
                std::mem::size_of::<Uniforms>(),
            );
            ctx.Unmap(&self.const_buf, 0);
        }
        ctx.PSSetConstantBuffers(0, Some(&[Some(self.const_buf.clone())]));

        // 快照纹理绑定（槽 0）+ 采样器
        if let Some(srv) = &self.snapshot_srv {
            ctx.PSSetShaderResources(0, Some(&[Some(srv.clone())]));
        }
        ctx.PSSetSamplers(0, Some(&[Some(self.sampler.clone())]));

        ctx.Draw(3, 0);
        // 诊断转储：Present 前读（blt 模式 Present 后 back 内容不可靠）
        if std::env::args().any(|a| a == "--dump") {
            static N: std::sync::atomic::AtomicU32 = std::sync::atomic::AtomicU32::new(0);
            let n = N.fetch_add(1, std::sync::atomic::Ordering::Relaxed);
            if n == 300 {
                // 稳定 5 秒后 dump 一次
                self.dump_frame_ppm("lbh_dump.ppm");
            }
        }
        let _ = self
            .swapchain
            .Present(1, windows::Win32::Graphics::Dxgi::DXGI_PRESENT(0)); // vsync
    }
}
