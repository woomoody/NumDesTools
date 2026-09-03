#![cfg(windows)]

use crate::gl;
use std::ffi::c_void;

pub const GL_RGBA: gl::GLenum = 0x1908;
pub const GL_BGRA: gl::GLenum = 0x80E1;
pub const GL_UNSIGNED_BYTE: gl::GLenum = 0x1401;
pub const GL_TEXTURE_MIN_FILTER: gl::GLenum = 0x2801;
pub const GL_TEXTURE_MAG_FILTER: gl::GLenum = 0x2800;
pub const GL_LINEAR: gl::GLint = 0x2601;
pub const GL_UNPACK_ROW_LENGTH: gl::GLenum = 0x0CF2;
pub const GL_UNPACK_SKIP_PIXELS: gl::GLenum = 0x0CF4;
pub const GL_UNPACK_SKIP_ROWS: gl::GLenum = 0x0CF3;

pub struct Texture {
    pub id: gl::GLuint,
    pub width: i32,
    pub height: i32,
}

impl Texture {
    pub unsafe fn new(glf: &gl::Functions, width: i32, height: i32) -> Self {
        let mut id = 0;
        (glf.gen_textures)(1, &mut id);
        (glf.bind_texture)(gl::GL_TEXTURE_2D, id);
        (glf.tex_parameter_i)(gl::GL_TEXTURE_2D, GL_TEXTURE_MIN_FILTER, GL_LINEAR);
        (glf.tex_parameter_i)(gl::GL_TEXTURE_2D, GL_TEXTURE_MAG_FILTER, GL_LINEAR);
        (glf.tex_image_2d)(
            gl::GL_TEXTURE_2D,
            0,
            GL_RGBA as gl::GLint,
            width,
            height,
            0,
            GL_BGRA,
            GL_UNSIGNED_BYTE,
            std::ptr::null(),
        );
        (glf.bind_texture)(gl::GL_TEXTURE_2D, 0);
        Self { id, width, height }
    }

    pub unsafe fn upload_region(
        &self,
        glf: &gl::Functions,
        pixels: &[u8],
        row_pitch: usize,
        source_x: usize,
        source_y: usize,
        width: i32,
        height: i32,
        atlas_x: i32,
        atlas_y: i32,
    ) {
        if width <= 0 || height <= 0 {
            return;
        }
        (glf.bind_texture)(gl::GL_TEXTURE_2D, self.id);
        (glf.pixel_store_i)(GL_UNPACK_ROW_LENGTH, (row_pitch / 4) as gl::GLint);
        (glf.pixel_store_i)(GL_UNPACK_SKIP_PIXELS, source_x as gl::GLint);
        (glf.pixel_store_i)(GL_UNPACK_SKIP_ROWS, source_y as gl::GLint);
        (glf.tex_sub_image_2d)(
            gl::GL_TEXTURE_2D,
            0,
            atlas_x,
            atlas_y,
            width,
            height,
            GL_BGRA,
            GL_UNSIGNED_BYTE,
            pixels.as_ptr() as *const c_void,
        );
        (glf.pixel_store_i)(GL_UNPACK_ROW_LENGTH, 0);
        (glf.pixel_store_i)(GL_UNPACK_SKIP_PIXELS, 0);
        (glf.pixel_store_i)(GL_UNPACK_SKIP_ROWS, 0);
        (glf.bind_texture)(gl::GL_TEXTURE_2D, 0);
    }

    pub unsafe fn destroy(self, glf: &gl::Functions) {
        (glf.delete_textures)(1, &self.id);
    }
}
