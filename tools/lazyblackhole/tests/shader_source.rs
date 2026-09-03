use lazyblackhole::shader_source::build_fragment_shader;

#[test]
fn builds_cpp_compatible_fragment_source_without_dangling_patch_text() {
    let header = include_str!(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/assets/shaders/frag_desktop_header.glsl"
    ));
    let body = include_str!(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/assets/blackhole.glsl"
    ));
    let source = build_fragment_shader(header, body).expect("shader source should assemble");
    assert!(source.contains("uniform float uMovementTime;"));
    assert!(source.contains("uniform int uCyclePreset"));
    assert!(source.contains("void main()"));
    assert!(!source.contains("float shield = vis;,"));
    assert!(!source.contains("WORK_AREA + 0.18, yUp);"));
}
