use windows::core::*;
use windows::Win32::Graphics::Direct3D::Fxc::D3DCompile;

fn main() {
    let shader = include_bytes!("../src/pixel.hlsl");
    let mut blob = None;
    let mut errors = None;
    let result = unsafe {
        D3DCompile(
            shader.as_ptr() as *const _,
            shader.len(),
            None,
            None,
            None,
            s!("main"),
            s!("ps_5_0"),
            0,
            0,
            &mut blob,
            Some(&mut errors),
        )
    };
    if let Err(error) = result {
        let detail = errors.as_ref().map(|e| unsafe {
            String::from_utf8_lossy(std::slice::from_raw_parts(
                e.GetBufferPointer() as *const u8,
                e.GetBufferSize(),
            ))
            .into_owned()
        }).unwrap_or_default();
        panic!("shader compile failed: {error}\n{detail}");
    }
    assert!(blob.is_some());
}
