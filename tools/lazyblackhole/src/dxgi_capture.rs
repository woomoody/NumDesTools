#![cfg(windows)]

use windows::core::Interface;
use windows::Win32::Graphics::Direct3D::{D3D_DRIVER_TYPE_HARDWARE, D3D_FEATURE_LEVEL};
use windows::Win32::Graphics::Direct3D11::{
    D3D11CreateDevice, ID3D11Device, ID3D11DeviceContext, ID3D11Texture2D, D3D11_CPU_ACCESS_READ,
    D3D11_CREATE_DEVICE_BGRA_SUPPORT, D3D11_MAPPED_SUBRESOURCE, D3D11_MAP_READ, D3D11_SDK_VERSION,
    D3D11_TEXTURE2D_DESC, D3D11_USAGE_STAGING,
};
use windows::Win32::Graphics::Dxgi::Common::DXGI_MODE_ROTATION;
use windows::Win32::Graphics::Dxgi::{
    IDXGIAdapter, IDXGIDevice, IDXGIOutput1, IDXGIOutputDuplication, IDXGIResource,
    DXGI_ERROR_ACCESS_LOST, DXGI_OUTDUPL_FRAME_INFO,
};
use windows::Win32::Graphics::Gdi::HMONITOR;

#[derive(Debug, Clone)]
pub struct CapturedFrame {
    pub pixels: Vec<u8>,
    pub row_pitch: usize,
    pub width: u32,
    pub height: u32,
    pub output_x: i32,
    pub output_y: i32,
    pub rotation: DXGI_MODE_ROTATION,
}

pub struct DxgiCapture {
    pub width: u32,
    pub height: u32,
    pub output_x: i32,
    pub output_y: i32,
    pub rotation: DXGI_MODE_ROTATION,
    device: ID3D11Device,
    context: ID3D11DeviceContext,
    duplication: IDXGIOutputDuplication,
    staging: Option<ID3D11Texture2D>,
    pub lost: bool,
}

impl DxgiCapture {
    pub fn new(monitor: HMONITOR) -> Result<Self, String> {
        unsafe {
            let mut device = None;
            let mut context = None;
            let mut level = D3D_FEATURE_LEVEL(0);
            D3D11CreateDevice(
                None,
                D3D_DRIVER_TYPE_HARDWARE,
                None,
                D3D11_CREATE_DEVICE_BGRA_SUPPORT,
                None,
                D3D11_SDK_VERSION,
                Some(&mut device),
                Some(&mut level),
                Some(&mut context),
            )
            .map_err(|e| format!("D3D11CreateDevice: {e}"))?;
            let device = device.ok_or("D3D11CreateDevice returned no device")?;
            let context = context.ok_or("D3D11CreateDevice returned no context")?;
            let dxgi_device: IDXGIDevice =
                device.cast().map_err(|e| format!("IDXGIDevice: {e}"))?;
            let adapter: IDXGIAdapter = dxgi_device
                .GetAdapter()
                .map_err(|e| format!("GetAdapter: {e}"))?;
            let mut index = 0;
            let mut selected = None;
            while let Ok(output) = adapter.EnumOutputs(index) {
                let desc = output.GetDesc().map_err(|e| format!("GetDesc: {e}"))?;
                if monitor.is_invalid() || desc.Monitor == monitor {
                    selected = Some((output, desc));
                    break;
                }
                index += 1;
            }
            let (output, desc) = selected.ok_or("DXGI output for monitor not found")?;
            let output1: IDXGIOutput1 = output.cast().map_err(|e| format!("IDXGIOutput1: {e}"))?;
            let duplication = output1
                .DuplicateOutput(&device)
                .map_err(|e| format!("DuplicateOutput: {e}"))?;
            Ok(Self {
                width: (desc.DesktopCoordinates.right - desc.DesktopCoordinates.left) as u32,
                height: (desc.DesktopCoordinates.bottom - desc.DesktopCoordinates.top) as u32,
                output_x: desc.DesktopCoordinates.left,
                output_y: desc.DesktopCoordinates.top,
                rotation: desc.Rotation,
                device,
                context,
                duplication,
                staging: None,
                lost: false,
            })
        }
    }

    pub fn acquire(&mut self) -> Result<Option<CapturedFrame>, String> {
        unsafe {
            let mut info = DXGI_OUTDUPL_FRAME_INFO::default();
            let mut resource: Option<IDXGIResource> = None;
            match self
                .duplication
                .AcquireNextFrame(100, &mut info, &mut resource)
            {
                Ok(()) => {}
                Err(error) if error.code() == DXGI_ERROR_ACCESS_LOST.into() => {
                    self.lost = true;
                    return Err(format!("DXGI access lost: {error}"));
                }
                Err(error) => return Err(format!("AcquireNextFrame: {error}")),
            }
            let Some(resource) = resource else {
                let _ = self.duplication.ReleaseFrame();
                return Ok(None);
            };
            let texture: ID3D11Texture2D =
                resource.cast().map_err(|e| format!("frame texture: {e}"))?;
            let result = self.copy_to_cpu(&texture);
            let _ = self.duplication.ReleaseFrame();
            result.map(Some)
        }
    }

    unsafe fn copy_to_cpu(&mut self, source: &ID3D11Texture2D) -> Result<CapturedFrame, String> {
        let mut desc = D3D11_TEXTURE2D_DESC::default();
        source.GetDesc(&mut desc);
        let recreate = self
            .staging
            .as_ref()
            .map(|staging| {
                let mut current = D3D11_TEXTURE2D_DESC::default();
                staging.GetDesc(&mut current);
                current.Width != desc.Width
                    || current.Height != desc.Height
                    || current.Format != desc.Format
            })
            .unwrap_or(true);
        if recreate {
            let staging_desc = D3D11_TEXTURE2D_DESC {
                Width: desc.Width,
                Height: desc.Height,
                MipLevels: 1,
                ArraySize: 1,
                Format: desc.Format,
                SampleDesc: desc.SampleDesc,
                Usage: D3D11_USAGE_STAGING,
                BindFlags: 0,
                CPUAccessFlags: D3D11_CPU_ACCESS_READ.0 as u32,
                MiscFlags: 0,
            };
            let mut staging = None;
            self.device
                .CreateTexture2D(&staging_desc, None, Some(&mut staging))
                .map_err(|e| format!("CreateTexture2D staging: {e}"))?;
            self.staging = staging;
        }
        let staging = self.staging.as_ref().ok_or("staging texture missing")?;
        self.context.CopyResource(staging, source);
        let mut mapped = D3D11_MAPPED_SUBRESOURCE::default();
        self.context
            .Map(staging, 0, D3D11_MAP_READ, 0, Some(&mut mapped))
            .map_err(|e| format!("Map: {e}"))?;
        let row_pitch = mapped.RowPitch as usize;
        let bytes =
            std::slice::from_raw_parts(mapped.pData as *const u8, row_pitch * desc.Height as usize)
                .to_vec();
        self.context.Unmap(staging, 0);
        Ok(CapturedFrame {
            pixels: bytes,
            row_pitch,
            width: desc.Width,
            height: desc.Height,
            output_x: self.output_x,
            output_y: self.output_y,
            rotation: self.rotation,
        })
    }
}
