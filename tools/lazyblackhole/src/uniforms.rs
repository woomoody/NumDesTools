use crate::config::{DiskPreset, PRESETS};
use crate::gl;
use std::ffi::CString;

pub struct Uniforms {
    resolution: gl::GLint,
    time: gl::GLint,
    movement_time: gl::GLint,
    date: gl::GLint,
    channel0: gl::GLint,
    hole_radius: gl::GLint,
    disk_gain: gl::GLint,
    disk_temp: gl::GLint,
    exposure: gl::GLint,
    speed: gl::GLint,
    star_gain: gl::GLint,
    disk_incl: gl::GLint,
    play_mode: gl::GLint,
    slot_seconds: gl::GLint,
    preset_count: gl::GLint,
    preset: [gl::GLint; 14],
    born: gl::GLint,
    fixed_size: gl::GLint,
    fixed_level: gl::GLint,
    grow_enabled: gl::GLint,
    initial_size: gl::GLint,
    lighting: gl::GLint,
    distortion: gl::GLint,
    home_x: gl::GLint,
    home_y: gl::GLint,
    follow_mouse: gl::GLint,
    phase: gl::GLint,
    preset_offset: gl::GLint,
    cycle_preset: gl::GLint,
}

unsafe fn location(glf: &gl::Functions, program: gl::GLuint, name: &str) -> gl::GLint {
    let name = CString::new(name).unwrap();
    (glf.get_uniform_location)(program, name.as_ptr() as *const gl::GLchar)
}

impl Uniforms {
    pub unsafe fn load(glf: &gl::Functions, program: gl::GLuint) -> Self {
        let names = [
            "uPresetTemp",
            "uPresetIncl",
            "uPresetRoll",
            "uPresetInner",
            "uPresetOuter",
            "uPresetOpac",
            "uPresetDopp",
            "uPresetBeam",
            "uPresetGain",
            "uPresetContr",
            "uPresetWind",
            "uPresetSpd",
            "uPresetExpo",
            "uPresetStar",
        ];
        Self {
            resolution: location(glf, program, "iResolution"),
            time: location(glf, program, "iTime"),
            movement_time: location(glf, program, "uMovementTime"),
            date: location(glf, program, "iDate"),
            channel0: location(glf, program, "iChannel0"),
            hole_radius: location(glf, program, "uHoleRadius"),
            disk_gain: location(glf, program, "uDiskGain"),
            disk_temp: location(glf, program, "uDiskTemp"),
            exposure: location(glf, program, "uExposure"),
            speed: location(glf, program, "uSpeed"),
            star_gain: location(glf, program, "uStarGain"),
            disk_incl: location(glf, program, "uDiskIncl"),
            play_mode: location(glf, program, "uPlayMode"),
            slot_seconds: location(glf, program, "uSlotSec"),
            preset_count: location(glf, program, "uPresetCount"),
            preset: names.map(|name| location(glf, program, name)),
            born: location(glf, program, "uBornProgress"),
            fixed_size: location(glf, program, "uFixedSize"),
            fixed_level: location(glf, program, "uFixedLevel"),
            grow_enabled: location(glf, program, "uGrowEnabled"),
            initial_size: location(glf, program, "uInitialSize"),
            lighting: location(glf, program, "uLightingEffect"),
            distortion: location(glf, program, "uDistortion"),
            home_x: location(glf, program, "uHomeX"),
            home_y: location(glf, program, "uHomeY"),
            follow_mouse: location(glf, program, "uFollowMouse"),
            phase: location(glf, program, "uRandPhase"),
            preset_offset: location(glf, program, "uPresetOffset"),
            cycle_preset: location(glf, program, "uCyclePreset"),
        }
    }

    pub unsafe fn set(
        &self,
        glf: &gl::Functions,
        time: f32,
        width: i32,
        height: i32,
        size: f32,
        preset_index: i32,
        play_mode: i32,
        config: &crate::config::RuntimeConfig,
    ) {
        let f = |loc: gl::GLint, value: f32| {
            if loc >= 0 {
                (glf.uniform_1f)(loc, value)
            }
        };
        let i = |loc: gl::GLint, value: i32| {
            if loc >= 0 {
                (glf.uniform_1i)(loc, value)
            }
        };
        if self.resolution >= 0 {
            (glf.uniform_3f)(self.resolution, width as f32, height as f32, 0.0);
        }
        f(self.time, time);
        f(self.movement_time, time * 0.5);
        f(self.date, 0.0);
        i(self.channel0, 0);
        f(self.hole_radius, config.hole_radius);
        f(self.disk_gain, config.disk_gain);
        f(self.disk_temp, config.disk_temp);
        f(self.exposure, config.exposure);
        f(self.speed, config.speed);
        f(self.star_gain, config.star_gain);
        f(self.disk_incl, config.disk_incl);
        f(self.born, size);
        i(self.play_mode, play_mode);
        f(self.slot_seconds, 5.25);
        i(self.preset_count, PRESETS.len() as i32);
        let fields: [fn(&DiskPreset) -> f32; 14] = [
            |p| p.temp,
            |p| p.incl,
            |p| p.roll,
            |p| p.inner,
            |p| p.outer,
            |p| p.opac,
            |p| p.dopp,
            |p| p.beam,
            |p| p.gain,
            |p| p.contr,
            |p| p.wind,
            |p| p.speed,
            |p| p.expo,
            |p| p.star,
        ];
        for (loc, field) in self.preset.iter().zip(fields) {
            let values: Vec<f32> = PRESETS.iter().map(field).collect();
            if *loc >= 0 {
                (glf.uniform_1fv)(*loc, values.len() as i32, values.as_ptr());
            }
        }
        i(self.fixed_size, 0);
        f(self.fixed_level, size);
        i(self.grow_enabled, 0);
        f(self.initial_size, 0.3);
        i(self.lighting, 0);
        f(self.distortion, 1.0);
        f(self.home_x, 0.5);
        f(self.home_y, 0.5);
        i(self.follow_mouse, 0);
        f(self.phase, 0.0);
        f(self.preset_offset, 0.0);
        i(self.cycle_preset, preset_index);
    }
}
