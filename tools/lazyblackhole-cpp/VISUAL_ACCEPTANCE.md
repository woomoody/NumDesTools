# Visual acceptance notes

## 当前确认的视觉问题

The small-window mode must capture the desktop region under the moved window, not the monitor's top-left corner. Otherwise the shader samples a stale/unrelated desktop image and the lensing cannot be visually judged as the content directly behind the black hole.

## Verification method

- Start the renderer with `--render --display 1 --windowed --visible` when a compositor screenshot is needed.
- The renderer must crop the WGC/DXGI monitor frame using the live window rectangle before uploading to the GL texture.
- Capture the real screen only after the user has placed the window; do not move Excel or steal focus.
- Compare the crop under the window with the rendered result; do not use log/headless output as visual evidence.
