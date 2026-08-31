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
    pub resolution: [f32; 2], // backbuffer 像素
    pub time: f32,
    pub radius_px: f32,       // 兼容占位
    pub center: [f32; 2],     // 黑洞中心（显示器物理像素）
    pub mon: [f32; 2],        // 显示器物理尺寸
    pub pad_xy: [f32; 2],     // 窗口左上角（显示器像素）
    pub _align: [f32; 2],     // 16B 对齐填充（HLSL float4 规则）
    pub look0: [f32; 4],      // temp, incl, roll, inner
    pub look1: [f32; 4],      // outer, opac, dopp, beam
    pub look2: [f32; 4],      // gain, contr, wind, speed
    pub look3: [f32; 4],      // expo, star, holeRadius, driftT
    pub misc: [f32; 4],       // maskEnabled, maskRadiusPx, ss(超采样), 0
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
    // bloom 管线
    pub scene_rt: ID3D11Texture2D,
    pub scene_rtv: ID3D11RenderTargetView,
    pub scene_srv: ID3D11ShaderResourceView,
    pub bloom_rt: [ID3D11Texture2D; 2],
    pub bloom_rtv: [ID3D11RenderTargetView; 2],
    pub bloom_srv: [ID3D11ShaderResourceView; 2],
    pub bloom_cb: ID3D11Buffer,
    pub ps_extract: ID3D11PixelShader,
    pub ps_blur: ID3D11PixelShader,
    pub ps_composite: ID3D11PixelShader,
    pub bloom_width: u32,
    pub bloom_height: u32,
    pub width: u32,
    pub height: u32,
    /// ULW 读回用 staging 纹理（惰性创建）
    pub staging: Option<ID3D11Texture2D>,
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

        // ---- Bloom 管线资源（对齐参考：HDR scene RT + 1/2 分辨率 ping-pong 模糊）----
        let make_rt = |w: u32, h: u32| -> std::result::Result<(ID3D11Texture2D, ID3D11RenderTargetView, ID3D11ShaderResourceView), String> {
            let td = D3D11_TEXTURE2D_DESC {
                Width: w,
                Height: h,
                MipLevels: 1,
                ArraySize: 1,
                Format: DXGI_FORMAT_B8G8R8A8_UNORM,
                SampleDesc: DXGI_SAMPLE_DESC { Count: 1, Quality: 0 },
                Usage: D3D11_USAGE_DEFAULT,
                BindFlags: (D3D11_BIND_RENDER_TARGET.0 | D3D11_BIND_SHADER_RESOURCE.0) as u32,
                CPUAccessFlags: 0,
                MiscFlags: 0,
            };
            let mut tex_out: Option<ID3D11Texture2D> = None;
            device
                .CreateTexture2D(&td, None, Some(&mut tex_out))
                .map_err(|e| format!("CreateTexture2D(bloom): {e}"))?;
            let tex = tex_out.ok_or("CreateTexture2D(bloom) 无输出")?;
            let mut rtv_out: Option<ID3D11RenderTargetView> = None;
            device
                .CreateRenderTargetView(&tex, None, Some(&mut rtv_out))
                .map_err(|e| format!("CreateRTV(bloom): {e}"))?;
            let rtv2 = rtv_out.ok_or("CreateRTV(bloom) 无输出")?;
            let mut srv_out: Option<ID3D11ShaderResourceView> = None;
            device
                .CreateShaderResourceView(&tex, None, Some(&mut srv_out))
                .map_err(|e| format!("CreateSRV(bloom): {e}"))?;
            let srv2 = srv_out.ok_or("CreateSRV(bloom) 无输出")?;
            Ok((tex, rtv2, srv2))
        };
        let (scene_rt, scene_rtv, scene_srv) = make_rt(width, height)?;
        let bloom_width = (width / 2).max(1);
        let bloom_height = (height / 2).max(1);
        let (b0, b0r, b0s) = make_rt(bloom_width, bloom_height)?;
        let (b1, b1r, b1s) = make_rt(bloom_width, bloom_height)?;
        let bloom_rt = [b0, b1];
        let bloom_rtv = [b0r, b1r];
        let bloom_srv = [b0s, b1s];

        // bloom 常量缓冲（texel/dir）16B
        let bcb_desc = D3D11_BUFFER_DESC {
            ByteWidth: 16,
            Usage: D3D11_USAGE_DYNAMIC,
            BindFlags: D3D11_BIND_CONSTANT_BUFFER.0 as u32,
            CPUAccessFlags: D3D11_CPU_ACCESS_WRITE.0 as u32,
            ..Default::default()
        };
        let mut bloom_cb_out: Option<ID3D11Buffer> = None;
        device
            .CreateBuffer(&bcb_desc, None, Some(&mut bloom_cb_out))
            .map_err(|e| format!("CreateBuffer(bloom cb): {e}"))?;
        let bloom_cb = bloom_cb_out.ok_or("CreateBuffer(bloom cb) 无输出")?;

        // bloom 着色器（运行时编译 bloom.hlsl 的三个入口）
        let bloom_src = include_bytes!("bloom.hlsl");
        let compile_ps = |entry: windows::core::PCSTR, tag: &str| -> std::result::Result<ID3D11PixelShader, String> {
            let mut blob_out: Option<ID3DBlob> = None;
            let mut err: Option<ID3DBlob> = None;
            D3DCompile(
                bloom_src.as_ptr() as *const core::ffi::c_void,
                bloom_src.len(),
                None,
                None,
                None,
                entry,
                s!("ps_5_0"),
                0,
                0,
                &mut blob_out,
                Some(&mut err),
            )
            .map_err(|e| format!("D3DCompile(bloom {tag}): {e}"))?;
            let blob = blob_out.ok_or(format!("D3DCompile(bloom {tag}) 无输出"))?;
            let mut ps_out: Option<ID3D11PixelShader> = None;
            device
                .CreatePixelShader(
                    std::slice::from_raw_parts(
                        blob.GetBufferPointer() as *const u8,
                        blob.GetBufferSize(),
                    ),
                    None::<&ID3D11ClassLinkage>,
                    Some(&mut ps_out),
                )
                .map_err(|e| format!("CreatePixelShader(bloom {tag}): {e}"))?;
            ps_out.ok_or(format!("CreatePixelShader(bloom {tag}) 无输出"))
        };
        let ps_extract = compile_ps(s!("extractPS"), "extract")?;
        let ps_blur = compile_ps(s!("blurPS"), "blur")?;
        let ps_composite = compile_ps(s!("compositePS"), "composite")?;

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
            scene_rt,
            scene_rtv,
            scene_srv,
            bloom_rt,
            bloom_rtv,
            bloom_srv,
            bloom_cb,
            ps_extract,
            ps_blur,
            ps_composite,
            bloom_width,
            bloom_height,
            sampler,
            rasterizer_state,
            width,
            height,
            staging: None,
        })
    }

    /// ULW 路径：把当前 backbuffer 读回 CPU（BGRA，premultiplied alpha 无需
    /// 处理——shader 输出 alpha 恒 1）。返回 (像素 buffer, row pitch)。
    pub unsafe fn readback_frame(&mut self) -> std::result::Result<(Vec<u8>, u32), String> {
        use windows::Win32::Graphics::Direct3D11::{
            ID3D11Texture2D, D3D11_TEXTURE2D_DESC, D3D11_USAGE_STAGING,
            D3D11_CPU_ACCESS_READ, D3D11_MAP_READ, D3D11_MAPPED_SUBRESOURCE,
        };
        // 惰性创建 staging
        if self.staging.is_none() {
            let mut desc = D3D11_TEXTURE2D_DESC::default();
            let backbuf: ID3D11Texture2D = self.swapchain.GetBuffer(0)
                .map_err(|e| format!("GetBuffer: {e}"))?;
            backbuf.GetDesc(&mut desc);
            desc.Usage = D3D11_USAGE_STAGING;
            desc.BindFlags = 0;
            desc.CPUAccessFlags = D3D11_CPU_ACCESS_READ.0 as u32;
            desc.MipLevels = 1;
            desc.SampleDesc.Count = 1;
            let mut tex: Option<ID3D11Texture2D> = None;
            self.device.CreateTexture2D(&desc, None, Some(&mut tex))
                .map_err(|e| format!("CreateTexture2D staging: {e}"))?;
            self.staging = tex;
        }
        let staging = self.staging.as_ref().unwrap();
        let backbuf: ID3D11Texture2D = self.swapchain.GetBuffer(0)
            .map_err(|e| format!("GetBuffer: {e}"))?;
        self.context.CopyResource(staging, &backbuf);
        let mut mapped = D3D11_MAPPED_SUBRESOURCE::default();
        self.context.Map(staging, 0, D3D11_MAP_READ, 0, Some(&mut mapped))
            .map_err(|e| format!("Map: {e}"))?;
        let pitch = mapped.RowPitch;
        let total = (pitch * self.height) as usize;
        let mut data = vec![0u8; total];
        std::ptr::copy_nonoverlapping(mapped.pData as *const u8, data.as_mut_ptr(), total);
        self.context.Unmap(staging, 0);
        Ok((data, pitch))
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
pub unsafe fn dump_scene_ppm(&self, path: &str) {
        let bb: ID3D11Texture2D = self.scene_rt.clone();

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
        self.draw_frame_ex(u, true)
    }

    /// present=false：跳过 swapchain Present（clickthrough 用 GDI 呈现，
    /// 需要在 Present 之前 readback，否则 DISCARD 模型下内容不可靠）
    pub unsafe fn draw_frame_ex(&mut self, u: &Uniforms, present: bool) {
        let ctx = &self.context;
        // pass0: 主渲染 → scene RT（HDR 内容在此，供 bloom 提取）
        ctx.OMSetRenderTargets(Some(&[Some(if std::env::args().any(|a| a == "--bloom3p") { self.scene_rtv.clone() } else { self.rtv.clone() })]), None);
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
        if std::env::args().any(|a| a == "--dump") {
            static NS: std::sync::atomic::AtomicU32 = std::sync::atomic::AtomicU32::new(0);
            let n = NS.fetch_add(1, std::sync::atomic::Ordering::Relaxed);
            if n == 300 { self.dump_scene_ppm("lbh_scene.ppm"); }
        }

        // ---- bloom 三 pass ----
        if std::env::args().any(|a| a == "--bloom3p") {
        // unbind SRV（RT/SRV 不能同时绑同一纹理）
        // unbind SRV（RT/SRV 不能同时绑同一纹理）
        ctx.PSSetShaderResources(0, Some(&[None, None]));

        // pass1: extract + H blur（scene_srv → bloom_rt[0]）
        let bvp = windows::Win32::Graphics::Direct3D11::D3D11_VIEWPORT {
            TopLeftX: 0.0,
            TopLeftY: 0.0,
            Width: self.bloom_width as f32,
            Height: self.bloom_height as f32,
            MinDepth: 0.0,
            MaxDepth: 1.0,
        };
        ctx.RSSetViewports(Some(&[bvp]));
        ctx.OMSetRenderTargets(Some(&[Some(self.bloom_rtv[0].clone())]), None);
        ctx.PSSetShader(&self.ps_extract, None);
        ctx.PSSetShaderResources(0, Some(&[Some(self.scene_srv.clone())]));
        let mut bdata = [0f32; 4];
        bdata[0] = 1.0 / self.bloom_width as f32;
        bdata[1] = 1.0 / self.bloom_height as f32;
        bdata[2] = 0.0; // 水平
        unsafe {
            let mut bm = D3D11_MAPPED_SUBRESOURCE::default();
            if ctx.Map(&self.bloom_cb, 0, D3D11_MAP_WRITE_DISCARD, 0, Some(&mut bm)).is_ok() {
                std::ptr::copy_nonoverlapping(
                    bdata.as_ptr() as *const u8,
                    bm.pData as *mut u8,
                    16,
                );
                ctx.Unmap(&self.bloom_cb, 0);
            }
        }
        ctx.PSSetConstantBuffers(0, Some(&[Some(self.bloom_cb.clone())]));
        ctx.Draw(3, 0);

        // pass2: V blur（bloom_rt[0] → bloom_rt[1]）
        ctx.OMSetRenderTargets(Some(&[Some(self.bloom_rtv[1].clone())]), None);
        ctx.PSSetShader(&self.ps_blur, None);
        ctx.PSSetShaderResources(0, Some(&[Some(self.bloom_srv[0].clone())]));
        bdata[2] = 1.0; // 垂直
        unsafe {
            let mut bm = D3D11_MAPPED_SUBRESOURCE::default();
            if ctx.Map(&self.bloom_cb, 0, D3D11_MAP_WRITE_DISCARD, 0, Some(&mut bm)).is_ok() {
                std::ptr::copy_nonoverlapping(
                    bdata.as_ptr() as *const u8,
                    bm.pData as *mut u8,
                    16,
                );
                ctx.Unmap(&self.bloom_cb, 0);
            }
        }
        ctx.Draw(3, 0);

        // pass3: composite（scene + bloom → backbuffer）
        ctx.RSSetViewports(Some(&[vp]));
        ctx.OMSetRenderTargets(Some(&[Some(self.rtv.clone())]), None);
        ctx.PSSetShader(&self.ps_composite, None);
        ctx.PSSetShaderResources(0, Some(&[Some(self.scene_srv.clone()), Some(self.bloom_srv[1].clone())]));
        bdata[0] = 1.0 / self.width as f32;
        bdata[1] = 1.0 / self.height as f32;
        unsafe {
            let mut bm = D3D11_MAPPED_SUBRESOURCE::default();
            if ctx.Map(&self.bloom_cb, 0, D3D11_MAP_WRITE_DISCARD, 0, Some(&mut bm)).is_ok() {
                std::ptr::copy_nonoverlapping(
                    bdata.as_ptr() as *const u8,
                    bm.pData as *mut u8,
                    16,
                );
                ctx.Unmap(&self.bloom_cb, 0);
            }
        }
        ctx.Draw(3, 0);
        } // end bloom3p
        // 诊断转储：Present 前读（blt 模式 Present 后 back 内容不可靠）
        if std::env::args().any(|a| a == "--dump") {
            static N: std::sync::atomic::AtomicU32 = std::sync::atomic::AtomicU32::new(0);
            let n = N.fetch_add(1, std::sync::atomic::Ordering::Relaxed);
            if n == 300 {
                // 稳定 5 秒后 dump 一次
                self.dump_frame_ppm("lbh_dump.ppm");
            }
        }
        if present {
            let _ = self
                .swapchain
                .Present(0, windows::Win32::Graphics::Dxgi::DXGI_PRESENT(0)); // 立即呈现（120fps 低延迟；撕裂由弯曲内容瞬时性掩盖）
        }
    }
}
