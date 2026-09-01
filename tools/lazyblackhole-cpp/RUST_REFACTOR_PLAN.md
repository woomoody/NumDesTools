# Rust lazyblackhole refactor plan

## Goal

Replace the current Rust runtime with a behavior-equivalent implementation of the verified `tools/lazyblackhole-cpp` fullscreen path, without carrying C++ legacy backends into Rust.

## Production path to port

- Rust + D3D11 + DXGI Desktop Duplication.
- One fullscreen window covering the virtual desktop in multi-monitor mode.
- Primary and secondary outputs captured independently; portrait dimensions and rotation preserved.
- One virtual-desktop texture atlas uploaded with bounds checks.
- Win32 click-through styles and window-procedure behavior matching the verified C++ path.
- Independent tray message window/thread with pause, 16 presets, settings, and exit.
- Lifecycle state machine with distinct user exit and cycle annihilation states.
- Optional growth only, 50% maximum cap, fade-out, random respawn at minimum size.

## Do not port automatically

- C++ legacy D3D11 renderer branch and `win32_window` legacy path.
- WGC backend unless a separate acceptance requirement reopens it.
- Foreground/game/media suppression and monitor-mode autostart until their behavior is explicitly required.
- C++ ImGui implementation; use Rust settings infrastructure or a deliberately scoped replacement.
- Renderer abstraction leftovers that do not serve the single D3D11 production path.

## Required Rust module shape

- `src/config.rs`: typed config, 16 presets, size/speed/lifecycle/display fields.
- `src/lifecycle.rs`: pure state machine; user exit and cycle annihilation cannot share a state.
- `src/monitors.rs`: monitor rectangles, virtual desktop bounds, output identity and rotation.
- `src/capture.rs`: one `DxgiCapture` per output, staging texture dimension validation/recreation, access-lost handling.
- `src/atlas.rs`: virtual-desktop texture allocation and clipped/rotated region uploads.
- `src/gpu.rs`: D3D11 fullscreen renderer and shader resources.
- `src/win.rs`: WGL-free D3D11 window, click-through WndProc, tray controller, lifecycle integration.
- `src/pixel.hlsl`: behavior-equivalent port of the C++ runtime shader, including size cap and `bornProgress`.
- `src/main.rs`: DPI setup and thin entry point only.

## TDD gates

1. Pure lifecycle tests: normal state, optional growth, max trigger, annihilation, random respawn, user exit.
2. Pure monitor/atlas tests: virtual bounds, portrait output dimensions, clipped destination regions.
3. Config compatibility tests: existing JSON loads and new fields default safely.
4. Shader contract test: required uniforms and cap/visibility symbols exist.
5. Rust build/test gate before any GUI launch.
6. Runtime gate: launch on display 2, verify both output capture dimensions in logs and no white secondary region.
7. Manual user gate: click-through, tray pause/preset/settings/exit, lifecycle annihilation and no residual process.

## Acceptance commands

```text
cargo test --all-targets
cargo build --release
lazyblackhole.exe --render --display 2
```

The runtime acceptance must inspect fresh logs and process state. Headless build output is not sufficient for visual claims.
