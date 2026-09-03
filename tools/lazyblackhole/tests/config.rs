use lazyblackhole::config::{load_runtime_config, save_runtime_config, RuntimeConfig};
use std::fs;

#[test]
fn missing_advanced_config_keeps_cpp_safe_defaults() {
    let path = std::env::temp_dir().join("lazyblackhole-config-missing.txt");
    let _ = fs::remove_file(&path);
    let config = load_runtime_config(&path);
    assert!(!config.lighting_effect);
    assert_eq!(config.distortion, 1.0);
    assert!(!config.grow_enabled);
}

#[test]
fn advanced_config_parses_bloom_and_clamps_values() {
    let path = std::env::temp_dir().join("lazyblackhole-config-values.txt");
    fs::write(
        &path,
        "lightingEffect=1\ndistortion=-2\ninitialSize=2\nplayMode=9\n",
    )
    .unwrap();
    let config = load_runtime_config(&path);
    assert!(config.lighting_effect);
    assert_eq!(config.distortion, 0.0);
    assert_eq!(config.initial_size, 1.0);
    assert_eq!(config.play_mode, 2);
    let _ = fs::remove_file(path);
}

#[test]
fn save_and_reload_preserves_runtime_config() {
    let path = std::env::temp_dir().join("lazyblackhole-config-roundtrip.txt");
    let original = RuntimeConfig {
        hole_radius: 0.12,
        disk_gain: 2.0,
        disk_temp: 5500.0,
        exposure: 1.1,
        speed: 0.8,
        star_gain: 0.3,
        disk_incl: 1.2,
        play_mode: 2,
        lighting_effect: true,
        distortion: 0.4,
        grow_enabled: true,
        initial_size: 0.25,
    };
    save_runtime_config(&path, &original).unwrap();
    let loaded = load_runtime_config(&path);
    assert_eq!(loaded.play_mode, 2);
    assert!(loaded.lighting_effect);
    assert!(loaded.grow_enabled);
    assert!((loaded.hole_radius - 0.12).abs() < 0.001);
    assert!((loaded.initial_size - 0.25).abs() < 0.001);
    let _ = fs::remove_file(path);
}

#[test]
fn runtime_config_default_matches_cpp_baseline() {
    let config = RuntimeConfig::default();
    assert_eq!(config.hole_radius, -1.0);
    assert_eq!(config.disk_gain, -1.0);
    assert_eq!(config.disk_temp, -1.0);
    assert_eq!(config.exposure, -1.0);
    assert_eq!(config.speed, -1.0);
    assert_eq!(config.star_gain, -1.0);
    assert_eq!(config.disk_incl, -1.0);
}
