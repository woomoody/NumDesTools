use std::fmt::Write;

pub fn build_fragment_shader(header: &str, body: &str) -> Result<String, String> {
    if header.trim().is_empty() || body.trim().is_empty() {
        return Err("shader header/body is empty".into());
    }
    let mut header = normalize(header);
    let mut body = normalize(body);

    replace_once(
        &mut header,
        "uniform float iTime;",
        "uniform float iTime;\nuniform float uMovementTime;",
    );
    replace_once(&mut body, "const float TOKEN_HOME_X", "float TOKEN_HOME_X");
    replace_once(&mut body, "const float TOKEN_HOME_Y", "float TOKEN_HOME_Y");
    replace_once(
        &mut body,
        "const float WORK_AREA     = 0.3300;",
        "const float WORK_AREA = 0.0;",
    );
    replace_once(
        &mut body,
        "float shield = vis * smoothstep(WORK_AREA, WORK_AREA + 0.18, yUp);",
        "float shield = vis;",
    );
    replace_once(
        &mut body,
        "const float DEMO_XFADE    = 0.1800;",
        "const float DEMO_XFADE = 0.65;",
    );

    let mut output = String::with_capacity(header.len() + body.len() + 160);
    output.push_str(&header);
    output.push_str("\n// ===== blackhole.glsl =====\n");
    output.push_str(&body);
    output.push_str("\nvoid main() { vec4 c; vec2 fc = vec2(gl_FragCoord.x, iResolution.y - gl_FragCoord.y); mainImage(c, fc); fragColor = c; }\n");
    if !output.contains("void main()") {
        return Err("assembled shader has no main entry point".into());
    }
    Ok(output)
}

fn normalize(source: &str) -> String {
    source.trim_start_matches('\u{feff}').replace('\r', "")
}

fn replace_once(source: &mut String, needle: &str, replacement: &str) {
    if let Some(index) = source.find(needle) {
        source.replace_range(index..index + needle.len(), replacement);
    }
}

pub fn shader_line(source: &str, line: usize) -> String {
    let mut output = String::new();
    for (index, value) in source.lines().enumerate() {
        if index + 1 == line {
            let _ = write!(output, "{value}");
            break;
        }
    }
    output
}
