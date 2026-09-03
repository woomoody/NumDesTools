#![cfg(windows)]

use crate::gl;
use std::ffi::{c_void, CString};

const GL_FRAMEBUFFER: gl::GLenum = 0x8D40;
const GL_COLOR_ATTACHMENT0: gl::GLenum = 0x8CE0;
const GL_FRAMEBUFFER_COMPLETE: gl::GLenum = 0x8CD5;
const GL_RGBA16F: gl::GLint = 0x881A;
const GL_FLOAT: gl::GLenum = 0x1406;
const GL_LINEAR: gl::GLint = 0x2601;
const GL_CLAMP_TO_EDGE: gl::GLint = 0x812F;
const GL_TEXTURE_MIN_FILTER: gl::GLenum = 0x2801;
const GL_TEXTURE_MAG_FILTER: gl::GLenum = 0x2800;
const GL_TEXTURE_WRAP_S: gl::GLenum = 0x2802;
const GL_TEXTURE_WRAP_T: gl::GLenum = 0x2803;
const GL_RGBA: gl::GLenum = 0x1908;
const GL_TEXTURE1: gl::GLenum = 0x84C1;
const GL_TRIANGLES: gl::GLenum = 0x0004;

const FULLSCREEN_VERTEX: &str = r#"#version 330 core
out vec2 uv;
void main() {
    vec2 p = vec2(float((gl_VertexID << 1) & 2), float(gl_VertexID & 2));
    uv = p;
    gl_Position = vec4(p * 2.0 - 1.0, 0.0, 1.0);
}
"#;

const BLUR_FRAGMENT: &str = r#"#version 330 core
in vec2 uv;
out vec4 fragColor;
uniform sampler2D sceneTexture;
uniform vec2 blurDirection;
uniform int extractBright;
void main() {
    float weight[5] = float[](0.227027, 0.1945946, 0.1216216, 0.054054, 0.016216);
    vec3 source = texture(sceneTexture, uv).rgb;
    if (extractBright > 0) source = max(source - vec3(1.02), vec3(0.0));
    vec2 texel = 1.0 / vec2(textureSize(sceneTexture, 0));
    vec3 result = source * weight[0];
    for (int i = 1; i < 5; ++i) {
        vec2 offset = blurDirection * texel * float(i);
        result += texture(sceneTexture, uv + offset).rgb * weight[i];
        result += texture(sceneTexture, uv - offset).rgb * weight[i];
    }
    fragColor = vec4(result, 1.0);
}
"#;

const COMPOSITE_FRAGMENT: &str = r#"#version 330 core
in vec2 uv;
out vec4 fragColor;
uniform sampler2D sceneTexture;
uniform sampler2D bloomTexture;
void main() {
    vec3 scene = texture(sceneTexture, uv).rgb;
    vec3 bloom = texture(bloomTexture, uv).rgb;
    vec3 preservedScene = clamp(scene, vec3(0.0), vec3(1.0));
    vec3 hdrGlow = max(scene - vec3(1.0), vec3(0.0)) + bloom * 0.38;
    vec3 glowResponse = vec3(1.0) - exp(-hdrGlow * 1.05);
    vec3 mapped = preservedScene + (vec3(1.0) - preservedScene) * glowResponse;
    fragColor = vec4(mapped, 1.0);
}
"#;

pub fn blur_pass_target(pass: usize) -> usize {
    pass & 1
}

unsafe fn uniform_location(glf: &gl::Functions, program: gl::GLuint, name: &str) -> gl::GLint {
    let name = CString::new(name).expect("uniform names cannot contain NUL");
    (glf.get_uniform_location)(program, name.as_ptr() as *const gl::GLchar)
}

unsafe fn target(
    glf: &gl::Functions,
    width: i32,
    height: i32,
) -> Result<(gl::GLuint, gl::GLuint), String> {
    let mut fbo = 0;
    let mut texture = 0;
    (glf.gen_framebuffers)(1, &mut fbo);
    (glf.bind_framebuffer)(GL_FRAMEBUFFER, fbo);
    (glf.gen_textures)(1, &mut texture);
    (glf.bind_texture)(gl::GL_TEXTURE_2D, texture);
    (glf.tex_image_2d)(
        gl::GL_TEXTURE_2D,
        0,
        GL_RGBA16F,
        width,
        height,
        0,
        GL_RGBA,
        GL_FLOAT,
        std::ptr::null::<c_void>(),
    );
    for (name, value) in [
        (GL_TEXTURE_MIN_FILTER, GL_LINEAR),
        (GL_TEXTURE_MAG_FILTER, GL_LINEAR),
        (GL_TEXTURE_WRAP_S, GL_CLAMP_TO_EDGE),
        (GL_TEXTURE_WRAP_T, GL_CLAMP_TO_EDGE),
    ] {
        (glf.tex_parameter_i)(gl::GL_TEXTURE_2D, name, value);
    }
    (glf.framebuffer_texture_2d)(
        GL_FRAMEBUFFER,
        GL_COLOR_ATTACHMENT0,
        gl::GL_TEXTURE_2D,
        texture,
        0,
    );
    let status = (glf.check_framebuffer_status)(GL_FRAMEBUFFER);
    (glf.bind_texture)(gl::GL_TEXTURE_2D, 0);
    if status != GL_FRAMEBUFFER_COMPLETE {
        return Err(format!("Bloom FBO incomplete: 0x{status:04x}"));
    }
    Ok((fbo, texture))
}

pub struct Bloom {
    scene_fbo: gl::GLuint,
    scene_texture: gl::GLuint,
    ping_fbo: [gl::GLuint; 2],
    ping_texture: [gl::GLuint; 2],
    vao: gl::GLuint,
    blur_program: gl::GLuint,
    composite_program: gl::GLuint,
    blur_scene: gl::GLint,
    blur_direction: gl::GLint,
    extract_bright: gl::GLint,
    composite_scene: gl::GLint,
    bloom_texture: gl::GLint,
    width: i32,
    height: i32,
    bloom_width: i32,
    bloom_height: i32,
}

impl Bloom {
    pub unsafe fn new(glf: &gl::Functions, width: i32, height: i32) -> Result<Self, String> {
        let blur_program = gl::compile_program(glf, FULLSCREEN_VERTEX, BLUR_FRAGMENT)?;
        let composite_program =
            match gl::compile_program(glf, FULLSCREEN_VERTEX, COMPOSITE_FRAGMENT) {
                Ok(program) => program,
                Err(error) => {
                    (glf.delete_program)(blur_program);
                    return Err(error);
                }
            };
        let (scene_fbo, scene_texture) = target(glf, width, height)?;
        let bloom_width = (width / 2).max(1);
        let bloom_height = (height / 2).max(1);
        let first = target(glf, bloom_width, bloom_height)?;
        let second = target(glf, bloom_width, bloom_height)?;
        let mut vao = 0;
        (glf.gen_vertex_arrays)(1, &mut vao);
        (glf.bind_framebuffer)(GL_FRAMEBUFFER, 0);
        (glf.bind_vertex_array)(0);
        Ok(Self {
            scene_fbo,
            scene_texture,
            ping_fbo: [first.0, second.0],
            ping_texture: [first.1, second.1],
            vao,
            blur_scene: uniform_location(glf, blur_program, "sceneTexture"),
            blur_direction: uniform_location(glf, blur_program, "blurDirection"),
            extract_bright: uniform_location(glf, blur_program, "extractBright"),
            composite_scene: uniform_location(glf, composite_program, "sceneTexture"),
            bloom_texture: uniform_location(glf, composite_program, "bloomTexture"),
            blur_program,
            composite_program,
            width,
            height,
            bloom_width,
            bloom_height,
        })
    }

    pub unsafe fn begin(&self, glf: &gl::Functions) {
        (glf.bind_framebuffer)(GL_FRAMEBUFFER, self.scene_fbo);
        (glf.viewport)(0, 0, self.width, self.height);
        (glf.clear)(gl::GL_COLOR_BUFFER_BIT);
    }

    pub unsafe fn end(&self, glf: &gl::Functions) {
        (glf.bind_vertex_array)(self.vao);
        (glf.use_program)(self.blur_program);
        if self.blur_scene >= 0 {
            (glf.uniform_1i)(self.blur_scene, 0);
        }
        for pass in 0..3 {
            let target_index = blur_pass_target(pass);
            let source = if pass == 0 {
                self.scene_texture
            } else {
                self.ping_texture[1 - target_index]
            };
            (glf.bind_framebuffer)(GL_FRAMEBUFFER, self.ping_fbo[target_index]);
            (glf.viewport)(0, 0, self.bloom_width, self.bloom_height);
            (glf.active_texture)(gl::GL_TEXTURE0);
            (glf.bind_texture)(gl::GL_TEXTURE_2D, source);
            if self.blur_direction >= 0 {
                if target_index == 0 {
                    (glf.uniform_2f)(self.blur_direction, 1.0, 0.0);
                } else {
                    (glf.uniform_2f)(self.blur_direction, 0.0, 1.0);
                }
            }
            if self.extract_bright >= 0 {
                (glf.uniform_1i)(self.extract_bright, i32::from(pass == 0));
            }
            (glf.draw_arrays)(GL_TRIANGLES, 0, 3);
        }

        (glf.bind_framebuffer)(GL_FRAMEBUFFER, 0);
        (glf.viewport)(0, 0, self.width, self.height);
        (glf.clear)(gl::GL_COLOR_BUFFER_BIT);
        (glf.use_program)(self.composite_program);
        (glf.active_texture)(gl::GL_TEXTURE0);
        (glf.bind_texture)(gl::GL_TEXTURE_2D, self.scene_texture);
        if self.composite_scene >= 0 {
            (glf.uniform_1i)(self.composite_scene, 0);
        }
        (glf.active_texture)(GL_TEXTURE1);
        (glf.bind_texture)(gl::GL_TEXTURE_2D, self.ping_texture[0]);
        if self.bloom_texture >= 0 {
            (glf.uniform_1i)(self.bloom_texture, 1);
        }
        (glf.draw_arrays)(GL_TRIANGLES, 0, 3);
        (glf.active_texture)(GL_TEXTURE1);
        (glf.bind_texture)(gl::GL_TEXTURE_2D, 0);
        (glf.active_texture)(gl::GL_TEXTURE0);
        (glf.bind_texture)(gl::GL_TEXTURE_2D, 0);
        (glf.use_program)(0);
        (glf.bind_vertex_array)(0);
    }

    pub unsafe fn destroy(self, glf: &gl::Functions) {
        (glf.delete_framebuffers)(1, &self.scene_fbo);
        (glf.delete_framebuffers)(2, self.ping_fbo.as_ptr());
        (glf.delete_textures)(1, &self.scene_texture);
        (glf.delete_textures)(2, self.ping_texture.as_ptr());
        (glf.delete_vertex_arrays)(1, &self.vao);
        (glf.delete_program)(self.blur_program);
        (glf.delete_program)(self.composite_program);
    }
}
