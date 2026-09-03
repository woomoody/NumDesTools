#![cfg(windows)]

use crate::wgl_window::proc_address;
use std::ffi::c_void;

pub type GLenum = u32;
pub type GLuint = u32;
pub type GLint = i32;
pub type GLsizei = i32;
pub type GLsizeiptr = isize;
pub type GLchar = i8;
pub type GLfloat = f32;
pub type GLboolean = u8;

pub const GL_VERTEX_SHADER: GLenum = 0x8B31;
pub const GL_FRAGMENT_SHADER: GLenum = 0x8B30;
pub const GL_COMPILE_STATUS: GLenum = 0x8B81;
pub const GL_LINK_STATUS: GLenum = 0x8B82;
pub const GL_INFO_LOG_LENGTH: GLenum = 0x8B84;
pub const GL_ARRAY_BUFFER: GLenum = 0x8892;
pub const GL_STATIC_DRAW: GLenum = 0x88E4;
pub const GL_FLOAT: GLenum = 0x1406;
pub const GL_TRIANGLE_STRIP: GLenum = 0x0005;
pub const GL_TEXTURE0: GLenum = 0x84C0;
pub const GL_TEXTURE_2D: GLenum = 0x0DE1;
pub const GL_COLOR_BUFFER_BIT: GLenum = 0x00004000;

pub struct Functions {
    pub create_shader: unsafe extern "system" fn(GLenum) -> GLuint,
    pub shader_source:
        unsafe extern "system" fn(GLuint, GLsizei, *const *const GLchar, *const GLint),
    pub compile_shader: unsafe extern "system" fn(GLuint),
    pub get_shader_iv: unsafe extern "system" fn(GLuint, GLenum, *mut GLint),
    pub get_shader_info_log: unsafe extern "system" fn(GLuint, GLsizei, *mut GLsizei, *mut GLchar),
    pub create_program: unsafe extern "system" fn() -> GLuint,
    pub attach_shader: unsafe extern "system" fn(GLuint, GLuint),
    pub link_program: unsafe extern "system" fn(GLuint),
    pub get_program_iv: unsafe extern "system" fn(GLuint, GLenum, *mut GLint),
    pub get_program_info_log: unsafe extern "system" fn(GLuint, GLsizei, *mut GLsizei, *mut GLchar),
    pub delete_shader: unsafe extern "system" fn(GLuint),
    pub delete_program: unsafe extern "system" fn(GLuint),
    pub use_program: unsafe extern "system" fn(GLuint),
    pub get_uniform_location: unsafe extern "system" fn(GLuint, *const GLchar) -> GLint,
    pub uniform_1i: unsafe extern "system" fn(GLint, GLint),
    pub uniform_1f: unsafe extern "system" fn(GLint, GLfloat),
    pub uniform_3f: unsafe extern "system" fn(GLint, GLfloat, GLfloat, GLfloat),
    pub uniform_4f: unsafe extern "system" fn(GLint, GLfloat, GLfloat, GLfloat, GLfloat),
    pub uniform_1fv: unsafe extern "system" fn(GLint, GLsizei, *const GLfloat),
    pub uniform_2f: unsafe extern "system" fn(GLint, GLfloat, GLfloat),
    pub active_texture: unsafe extern "system" fn(GLenum),
    pub gen_framebuffers: unsafe extern "system" fn(GLsizei, *mut GLuint),
    pub bind_framebuffer: unsafe extern "system" fn(GLenum, GLuint),
    pub framebuffer_texture_2d: unsafe extern "system" fn(GLenum, GLenum, GLenum, GLuint, GLint),
    pub check_framebuffer_status: unsafe extern "system" fn(GLenum) -> GLenum,
    pub delete_framebuffers: unsafe extern "system" fn(GLsizei, *const GLuint),
    pub gen_vertex_arrays: unsafe extern "system" fn(GLsizei, *mut GLuint),
    pub gen_buffers: unsafe extern "system" fn(GLsizei, *mut GLuint),
    pub bind_vertex_array: unsafe extern "system" fn(GLuint),
    pub bind_buffer: unsafe extern "system" fn(GLenum, GLuint),
    pub buffer_data: unsafe extern "system" fn(GLenum, GLsizeiptr, *const c_void, GLenum),
    pub vertex_attrib_pointer:
        unsafe extern "system" fn(GLuint, GLint, GLenum, GLboolean, GLsizei, *const c_void),
    pub enable_vertex_attrib_array: unsafe extern "system" fn(GLuint),
    pub draw_arrays: unsafe extern "system" fn(GLenum, GLint, GLsizei),
    pub delete_vertex_arrays: unsafe extern "system" fn(GLsizei, *const GLuint),
    pub delete_buffers: unsafe extern "system" fn(GLsizei, *const GLuint),
    pub clear: unsafe extern "system" fn(GLenum),
    pub viewport: unsafe extern "system" fn(GLint, GLint, GLsizei, GLsizei),
    pub gen_textures: unsafe extern "system" fn(GLsizei, *mut GLuint),
    pub bind_texture: unsafe extern "system" fn(GLenum, GLuint),
    pub tex_parameter_i: unsafe extern "system" fn(GLenum, GLenum, GLint),
    pub tex_image_2d: unsafe extern "system" fn(
        GLenum,
        GLint,
        GLint,
        GLsizei,
        GLsizei,
        GLint,
        GLenum,
        GLenum,
        *const c_void,
    ),
    pub tex_sub_image_2d: unsafe extern "system" fn(
        GLenum,
        GLint,
        GLint,
        GLint,
        GLsizei,
        GLsizei,
        GLenum,
        GLenum,
        *const c_void,
    ),
    pub pixel_store_i: unsafe extern "system" fn(GLenum, GLint),
    pub delete_textures: unsafe extern "system" fn(GLsizei, *const GLuint),
}

unsafe fn load<T>(name: &str) -> Result<T, String> {
    let ptr =
        proc_address(name).ok_or_else(|| format!("OpenGL entry point unavailable: {name}"))?;
    Ok(std::mem::transmute_copy(&ptr))
}

impl Functions {
    pub unsafe fn load() -> Result<Self, String> {
        Ok(Self {
            create_shader: load("glCreateShader")?,
            shader_source: load("glShaderSource")?,
            compile_shader: load("glCompileShader")?,
            get_shader_iv: load("glGetShaderiv")?,
            get_shader_info_log: load("glGetShaderInfoLog")?,
            create_program: load("glCreateProgram")?,
            attach_shader: load("glAttachShader")?,
            link_program: load("glLinkProgram")?,
            get_program_iv: load("glGetProgramiv")?,
            get_program_info_log: load("glGetProgramInfoLog")?,
            delete_shader: load("glDeleteShader")?,
            delete_program: load("glDeleteProgram")?,
            use_program: load("glUseProgram")?,
            get_uniform_location: load("glGetUniformLocation")?,
            uniform_1i: load("glUniform1i")?,
            uniform_1f: load("glUniform1f")?,
            uniform_3f: load("glUniform3f")?,
            uniform_4f: load("glUniform4f")?,
            uniform_1fv: load("glUniform1fv")?,
            uniform_2f: load("glUniform2f")?,
            active_texture: load("glActiveTexture")?,
            gen_framebuffers: load("glGenFramebuffers")?,
            bind_framebuffer: load("glBindFramebuffer")?,
            framebuffer_texture_2d: load("glFramebufferTexture2D")?,
            check_framebuffer_status: load("glCheckFramebufferStatus")?,
            delete_framebuffers: load("glDeleteFramebuffers")?,
            gen_vertex_arrays: load("glGenVertexArrays")?,
            gen_buffers: load("glGenBuffers")?,
            bind_vertex_array: load("glBindVertexArray")?,
            bind_buffer: load("glBindBuffer")?,
            buffer_data: load("glBufferData")?,
            vertex_attrib_pointer: load("glVertexAttribPointer")?,
            enable_vertex_attrib_array: load("glEnableVertexAttribArray")?,
            draw_arrays: load("glDrawArrays")?,
            delete_vertex_arrays: load("glDeleteVertexArrays")?,
            delete_buffers: load("glDeleteBuffers")?,
            clear: load("glClear")?,
            viewport: load("glViewport")?,
            gen_textures: load("glGenTextures")?,
            bind_texture: load("glBindTexture")?,
            tex_parameter_i: load("glTexParameteri")?,
            tex_image_2d: load("glTexImage2D")?,
            tex_sub_image_2d: load("glTexSubImage2D")?,
            pixel_store_i: load("glPixelStorei")?,
            delete_textures: load("glDeleteTextures")?,
        })
    }
}

pub unsafe fn compile_program(
    gl: &Functions,
    vertex: &str,
    fragment: &str,
) -> Result<GLuint, String> {
    let vs = compile_shader(gl, GL_VERTEX_SHADER, vertex)?;
    let fs = match compile_shader(gl, GL_FRAGMENT_SHADER, fragment) {
        Ok(shader) => shader,
        Err(error) => {
            (gl.delete_shader)(vs);
            return Err(error);
        }
    };
    let program = (gl.create_program)();
    (gl.attach_shader)(program, vs);
    (gl.attach_shader)(program, fs);
    (gl.link_program)(program);
    let mut linked = 0;
    (gl.get_program_iv)(program, GL_LINK_STATUS, &mut linked);
    (gl.delete_shader)(vs);
    (gl.delete_shader)(fs);
    if linked == 0 {
        let error = program_log(gl, program);
        (gl.delete_program)(program);
        return Err(error);
    }
    Ok(program)
}

unsafe fn compile_shader(gl: &Functions, kind: GLenum, source: &str) -> Result<GLuint, String> {
    let shader = (gl.create_shader)(kind);
    let bytes = source.as_bytes();
    let ptr = bytes.as_ptr() as *const GLchar;
    let len = bytes.len() as GLint;
    (gl.shader_source)(shader, 1, &ptr, &len);
    (gl.compile_shader)(shader);
    let mut compiled = 0;
    (gl.get_shader_iv)(shader, GL_COMPILE_STATUS, &mut compiled);
    if compiled == 0 {
        let error = shader_log(gl, shader);
        (gl.delete_shader)(shader);
        return Err(error);
    }
    Ok(shader)
}

unsafe fn shader_log(gl: &Functions, shader: GLuint) -> String {
    let mut buffer = vec![0i8; 4096];
    let mut length = 0;
    (gl.get_shader_info_log)(
        shader,
        buffer.len() as GLsizei,
        &mut length,
        buffer.as_mut_ptr(),
    );
    String::from_utf8_lossy(std::slice::from_raw_parts(
        buffer.as_ptr() as *const u8,
        length.max(0) as usize,
    ))
    .into_owned()
}

unsafe fn program_log(gl: &Functions, program: GLuint) -> String {
    let mut buffer = vec![0i8; 4096];
    let mut length = 0;
    (gl.get_program_info_log)(
        program,
        buffer.len() as GLsizei,
        &mut length,
        buffer.as_mut_ptr(),
    );
    String::from_utf8_lossy(std::slice::from_raw_parts(
        buffer.as_ptr() as *const u8,
        length.max(0) as usize,
    ))
    .into_owned()
}

pub unsafe fn fullscreen_quad(gl: &Functions) -> (GLuint, GLuint) {
    let vertices: [f32; 8] = [-1.0, -1.0, 1.0, -1.0, -1.0, 1.0, 1.0, 1.0];
    let mut vao = 0;
    let mut vbo = 0;
    (gl.gen_vertex_arrays)(1, &mut vao);
    (gl.gen_buffers)(1, &mut vbo);
    (gl.bind_vertex_array)(vao);
    (gl.bind_buffer)(GL_ARRAY_BUFFER, vbo);
    (gl.buffer_data)(
        GL_ARRAY_BUFFER,
        size_of_val(&vertices) as GLsizeiptr,
        vertices.as_ptr() as *const c_void,
        GL_STATIC_DRAW,
    );
    (gl.vertex_attrib_pointer)(0, 2, GL_FLOAT, 0, 8, std::ptr::null());
    (gl.enable_vertex_attrib_array)(0);
    (gl.bind_vertex_array)(0);
    (vao, vbo)
}
