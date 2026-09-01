# lazyblackhole C++ 复刻路线

## 目标
以 `ghostty-blackhole v1.2.4` 的 C++17 + WGL/OpenGL + DXGI/WGC 源码为主体，做出单窗口：

- 黑洞实时渲染保持参考源码效果
- 普通鼠标左键/右键完全穿透到 Excel 等下层窗口
- Ctrl+左键拖动移动同一个黑洞窗口
- 黑洞跨显示器移动并切换捕获源
- 系统托盘小图标右键菜单：暂停、预设、配置、退出

## 已确认的参考实现

- 参考源码：`C:\Users\cent\AppData\Local\Temp\ghostty-blackhole-main`
- tag：`v1.2.4`
- 当前 commit：`994e8b5`
- 关键文件：
  - `src/main.cpp`
  - `src/win32_gl.cpp/.h`
  - `src/capture_dxgi.cpp/.h`
  - `src/capture_wgc.cpp/.h`
  - `src/gl_texture.cpp/.h`
  - `blackhole.glsl`
  - `shaders/frag_desktop_header.glsl`
- 参考窗口配方：`WS_EX_NOACTIVATE | WS_EX_TOPMOST | WS_EX_TOOLWINDOW | WS_EX_TRANSPARENT`
- 参考 wndproc：`WM_NCHITTEST=HTTRANSPARENT`、`WM_NCACTIVATE=FALSE`、`WM_MOUSEACTIVATE=MA_NOACTIVATEANDEAT`、`WM_NCCALCSIZE=0`、`WM_ERASEBKGND=1`
- 参考没有使用 `WH_MOUSE_LL` 进行普通穿透。
- 参考托盘使用独立隐藏 message window，不把菜单依赖到渲染窗口。

## 执行阶段

1. 复制参考源码到 NumDesTools/tools/lazyblackhole-cpp，保持原目录结构和 shader 文件名。
2. 先原样构建并启动参考 renderer，确认 OpenGL/WGL/捕获基线。
3. 仅替换资源路径、程序名和配置路径，重新构建验证无行为变化。
4. 增加单窗口位置状态和 Ctrl 键状态跟踪；不使用低级鼠标钩子吞普通点击。
5. 增加跨屏捕获切换和位置结算。
6. 复刻参考 hidden message window + tray menu。
7. 用真实 Excel 做验收：左键单元格、右键菜单、Ctrl+拖动、跨屏、渲染效果。

## 禁止事项

- 不再在 Rust/D3D11 版本上继续叠加穿透补丁。
- 不使用 `WH_MOUSE_LL` 处理普通鼠标输入。
- 不把 `HTTRANSPARENT` 说成已经验证成功，必须用真实 Excel 验证。
- 不手写“伪参考实现”；每个窗口/渲染行为先从参考源码读取再迁移。
