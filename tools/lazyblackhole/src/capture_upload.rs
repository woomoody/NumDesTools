use crate::gl;
use crate::gl_texture::Texture;

pub fn plan_upload(
    output_x: i32,
    output_y: i32,
    width: i32,
    height: i32,
    atlas_x: i32,
    atlas_y: i32,
    atlas_width: i32,
    atlas_height: i32,
) -> Option<(i32, i32, i32, i32, i32, i32)> {
    let left = output_x.max(atlas_x);
    let top = output_y.max(atlas_y);
    let right = (output_x + width).min(atlas_x + atlas_width);
    let bottom = (output_y + height).min(atlas_y + atlas_height);
    (right > left && bottom > top).then_some((
        left - output_x,
        top - output_y,
        right - left,
        bottom - top,
        left - atlas_x,
        top - atlas_y,
    ))
}

pub fn rotate_bgra(
    pixels: &[u8],
    row_pitch: usize,
    width: u32,
    height: u32,
    rotation: i32,
) -> (Vec<u8>, usize, u32, u32) {
    if rotation != 2 && rotation != 4 {
        return (pixels.to_vec(), row_pitch, width, height);
    }
    let out_w = height as usize;
    let mut out = vec![0u8; out_w * width as usize * 4];
    for y in 0..height as usize {
        for x in 0..width as usize {
            let (ox, oy) = if rotation == 2 {
                (height as usize - 1 - y, x)
            } else {
                (y, width as usize - 1 - x)
            };
            let src = y * row_pitch + x * 4;
            let dst = (oy * out_w + ox) * 4;
            out[dst..dst + 4].copy_from_slice(&pixels[src..src + 4]);
        }
    }
    (out, out_w * 4, height, width)
}

pub unsafe fn upload_frame(
    glf: &gl::Functions,
    texture: &Texture,
    frame: &crate::dxgi_capture::CapturedFrame,
    atlas_x: i32,
    atlas_y: i32,
) {
    let (pixels, row_pitch, width, height) = rotate_bgra(
        &frame.pixels,
        frame.row_pitch,
        frame.width,
        frame.height,
        frame.rotation.0,
    );
    if let Some((source_x, source_y, width, height, target_x, target_y)) = plan_upload(
        frame.output_x,
        frame.output_y,
        width as i32,
        height as i32,
        atlas_x,
        atlas_y,
        texture.width,
        texture.height,
    ) {
        texture.upload_region(
            glf,
            &pixels,
            row_pitch,
            source_x as usize,
            source_y as usize,
            width,
            height,
            target_x,
            target_y,
        );
    }
}
