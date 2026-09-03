#[cfg(windows)]
fn main() {
    let args: Vec<String> = std::env::args().collect();
    if args.iter().any(|arg| arg == "--help") {
        println!("lazyblackhole\n  Rust port of the C++ WGL/OpenGL desktop renderer\n  --config  open parameter settings\n  --help    show this message");
        return;
    }
    if args.iter().any(|arg| arg == "--config") {
        lazyblackhole::config_window::show_blocking();
        return;
    }
    if let Err(error) = unsafe { run_renderer_bootstrap() } {
        eprintln!("lazyblackhole: {error}");
        std::process::exit(1);
    }
}

#[cfg(windows)]
unsafe fn run_renderer_bootstrap() -> Result<(), String> {
    use lazyblackhole::{
        bloom, capture_upload,
        config::{load_runtime_config, PRESETS},
        config_window, dxgi_capture, gl,
        gl_texture::Texture,
        lifecycle, monitors, preset_policy, shader_source, tray, uniforms, wgl_window,
    };
    use std::time::{Duration, Instant};

    let monitors = monitors::enumerate();
    if monitors.is_empty() {
        return Err("no monitor found".into());
    }
    let virtual_rect = monitors::virtual_desktop();
    let atlas_x = virtual_rect.left;
    let atlas_y = virtual_rect.top;
    let atlas_width = virtual_rect.right - virtual_rect.left;
    let atlas_height = virtual_rect.bottom - virtual_rect.top;
    let window = wgl_window::create("lazyblackhole", -32000, -32000, atlas_width, atlas_height)?;
    let glf = match gl::Functions::load() {
        Ok(functions) => functions,
        Err(error) => {
            wgl_window::destroy(window);
            return Err(error);
        }
    };
    let header = include_str!(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/assets/shaders/frag_desktop_header.glsl"
    ));
    let body = include_str!(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/assets/blackhole.glsl"
    ));
    let fragment = shader_source::build_fragment_shader(header, body)?;
    let vertex = include_str!(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/assets/shaders/vert.glsl"
    ));
    let program = match gl::compile_program(&glf, vertex, &fragment) {
        Ok(program) => program,
        Err(error) => {
            wgl_window::destroy(window);
            return Err(error);
        }
    };
    let (vao, vbo) = gl::fullscreen_quad(&glf);
    let texture = Texture::new(&glf, atlas_width, atlas_height);

    let mut captures = Vec::new();
    for (index, monitor) in monitors.iter().enumerate() {
        match dxgi_capture::DxgiCapture::new(monitor.handle) {
            Ok(capture) => {
                eprintln!(
                    "[lazyblackhole] DXGI output={} origin=({}, {}) size={}x{} rotation={}",
                    index,
                    capture.output_x,
                    capture.output_y,
                    capture.width,
                    capture.height,
                    capture.rotation.0
                );
                captures.push(capture);
            }
            Err(error) => eprintln!(
                "[lazyblackhole] DXGI output={} unavailable: {}",
                index, error
            ),
        }
    }
    if captures.is_empty() {
        (glf.delete_vertex_arrays)(1, &vao);
        (glf.delete_buffers)(1, &vbo);
        (glf.delete_program)(program);
        wgl_window::destroy(window);
        return Err("no DXGI output capture initialized".into());
    }

    let tray = tray::Tray::start();
    let uniforms = uniforms::Uniforms::load(&glf, program);
    // C++ baseline defaults lightingEffect=false. Bloom must not run unless the
    // configuration explicitly enables it; otherwise the HDR composite can
    // amplify the desktop texture into a full-screen white flash.
    let runtime_config = load_runtime_config("blackhole_advanced.txt");
    let lighting_effect = runtime_config.lighting_effect;
    let bloom = if lighting_effect {
        bloom::Bloom::new(&glf, window.width, window.height)
            .map_err(|error| {
                eprintln!("[lazyblackhole] Bloom disabled: {error}");
                error
            })
            .ok()
    } else {
        None
    };
    let mut lifecycle = lifecycle::Lifecycle::new(30.0, 1.5);
    let mut play_mode = runtime_config.play_mode;
    let mut preset_index =
        preset_policy::next_index(play_mode, PRESETS.len(), None, 0).unwrap_or(0) as i32;
    let start_time = Instant::now();
    let mut previous_frame = start_time;
    eprintln!(
        "[lazyblackhole] Rust WGL/OpenGL/DXGI ready monitors={} captures={} atlas={}x{} origin=({}, {})",
        monitors.len(), captures.len(), atlas_width, atlas_height, atlas_x, atlas_y
    );
    wgl_window::show(&window, atlas_x, atlas_y);
    let mut frame_count = 0u64;
    let mut last_report = Instant::now();
    while wgl_window::poll() {
        if tray.take_exit() {
            break;
        }
        let now = Instant::now();
        if tray.paused() {
            std::thread::sleep(Duration::from_millis(50));
            previous_frame = now;
            continue;
        }
        let selected = tray.take_preset();
        if selected >= 0 {
            preset_index = selected;
        }
        let play_mode_selection = tray.take_play_mode();
        if play_mode_selection >= 0 {
            play_mode = play_mode_selection;
            eprintln!("[lazyblackhole] tray play mode={play_mode}");
        }
        if tray.take_settings() {
            config_window::show();
        }
        let dt = now.duration_since(previous_frame).as_secs_f32().min(0.25);
        previous_frame = now;
        if lifecycle.advance(dt) == lifecycle::LifecycleEvent::Respawned {
            preset_index = preset_policy::next_index(
                play_mode,
                PRESETS.len(),
                Some(preset_index as usize),
                frame_count as u32,
            )
            .unwrap_or(0) as i32;
            eprintln!("[lazyblackhole] lifecycle respawn preset={preset_index}");
        }
        for (index, capture) in captures.iter_mut().enumerate() {
            match capture.acquire() {
                Ok(Some(frame)) => {
                    capture_upload::upload_frame(&glf, &texture, &frame, atlas_x, atlas_y);
                    frame_count += 1;
                }
                Ok(None) => {}
                Err(error) => {
                    if !capture.lost {
                        eprintln!(
                            "[lazyblackhole] DXGI output={} frame failed: {}",
                            index, error
                        );
                    }
                }
            }
        }
        if let Some(bloom) = bloom.as_ref() {
            bloom.begin(&glf);
        } else {
            (glf.bind_framebuffer)(0x8D40, 0);
            (glf.viewport)(0, 0, window.width, window.height);
            (glf.clear)(gl::GL_COLOR_BUFFER_BIT);
        }
        (glf.active_texture)(gl::GL_TEXTURE0);
        (glf.bind_texture)(gl::GL_TEXTURE_2D, texture.id);
        (glf.use_program)(program);
        uniforms.set(
            &glf,
            start_time.elapsed().as_secs_f32(),
            window.width,
            window.height,
            lifecycle.size_factor(),
            preset_index,
            play_mode,
            &runtime_config,
        );
        (glf.bind_vertex_array)(vao);
        (glf.draw_arrays)(gl::GL_TRIANGLE_STRIP, 0, 4);
        (glf.bind_vertex_array)(0);
        (glf.use_program)(0);
        if let Some(bloom) = bloom.as_ref() {
            bloom.end(&glf);
        }
        wgl_window::swap(&window);
        if last_report.elapsed() >= Duration::from_secs(1) {
            eprintln!(
                "[lazyblackhole] captured_frames={} outputs={}",
                frame_count,
                captures.len()
            );
            frame_count = 0;
            last_report = Instant::now();
        }
        std::thread::sleep(Duration::from_millis(16));
    }
    texture.destroy(&glf);
    if let Some(bloom) = bloom {
        bloom.destroy(&glf);
    }
    (glf.delete_vertex_arrays)(1, &vao);
    (glf.delete_buffers)(1, &vbo);
    (glf.delete_program)(program);
    wgl_window::destroy(window);
    Ok(())
}

#[cfg(not(windows))]
fn main() {
    eprintln!("lazyblackhole requires Windows");
}
