# C++ lazyblackhole provenance and scope audit

## Source baseline

- Reference project: `C:\Users\cent\AppData\Local\Temp\ghostty-blackhole-main`
- Reference tag: `v1.2.4`
- Reference commit observed during audit: `994e8b5`
- C++ project: `tools/lazyblackhole-cpp`
- The shader sources remain byte-identical to the reference for:
  - `blackhole.glsl`
  - `shaders/frag_desktop_header.glsl`
  - `shaders/vert.glsl`

## What the C++ project preserves from the reference

The C++ project retains the reference OpenGL/WGL rendering foundation, shader files, DXGI/WGC capture modules, bloom implementation, monitor enumeration, DPI handling, configuration GUI, frame limiter, and Win32 window foundation. The current C++ `main.cpp`, `win32_gl.cpp`, capture and texture files are modified from the reference rather than a clean copy.

## User-required behavior added on top

- One fullscreen virtual-desktop renderer for display mode 2.
- Primary + secondary DXGI capture, including portrait output dimensions and rotation metadata.
- Virtual-desktop texture atlas uploads with bounds handling.
- Full-window click-through using the tested Win32 styles and hit-test messages.
- Independent tray message-window thread with pause, 16 presets, settings, and exit.
- Ctrl+left drag support in the codebase; current fullscreen acceptance focuses on click-through and multi-monitor behavior.
- Lifecycle: optional growth, capped maximum size, timed annihilation, random respawn.
- Exit cleanup so tray exit does not continuously respawn or leave renderer processes.
- Runtime speed and size scaling requested by the user.

## Known redundancy candidates for the Rust rewrite

These are present in the C++ tree but are not part of the verified fullscreen C++ path and should not be ported automatically:

- `src/d3d11_renderer.cpp/.h`: legacy compile-time D3D11 renderer path, disabled in the current CMake build.
- `src/win32_window.cpp/.h`: legacy non-WGL window path, only used by the disabled D3D11 branch.
- `src/capture_wgc.cpp/.h`: WGC backend is retained for auto/manual compatibility but the verified fullscreen path forces DXGI in auto mode.
- `src/foreground_window.cpp/.h`, `src/game_detection.cpp/.h`, `src/media_session.cpp/.h`: monitor-mode suppression features; not part of direct `--render --display 2` runtime acceptance.
- `src/autostart_registry.cpp/.h`: configuration/monitor support; not required for direct renderer behavior.
- `src/renderer_interface.*`, `src/renderer_instance.*`, `src/texture_source.h`: abstraction leftovers from the earlier multi-backend design.
- ImGui files and `gui_config.cpp`: retain only if Rust settings UI is required; the direct fullscreen runtime does not need the C++ ImGui implementation itself.

## Findings

1. The C++ project is not a minimal clean port. It is a reference-derived tree with legacy backends and monitor/config features still included.
2. The core shader is preserved exactly; the functional behavior changes are primarily in the host, capture, texture upload, Win32, and lifecycle code.
3. The C++ project has duplicated/conditional paths. A Rust rewrite should target one explicit production path: Rust + D3D11 + DXGI + fullscreen virtual desktop + tray controller.
4. The current Rust project already has useful D3D11/DXGI/config foundations, but its old window geometry and shader lifecycle do not satisfy the current C++ contract. It needs a controlled rewrite, not incremental patching.

## Porting rule

Do not port files solely because they exist in the C++ tree. Port behavior contracts and only the source needed to implement them. Keep a mapping table in the Rust project for every retained, rewritten, or deleted C++ concern.
