# Rust 重构状态

当前 Rust worktree 已完成第一阶段：

- C++ 已验证的 16 个预设继续由 `config.rs` 提供；
- 配置增加 `display_mode`、`movement_speed`、成长/最大尺寸/湮灭参数；
- `lifecycle.rs` 将周期湮灭与用户退出分为独立状态机；
- `win.rs` 已接入生命周期 tick、45 秒成长周期、0.5 秒湮灭、随机重生日志；
- `display_mode=1/2` 已映射到副屏/虚拟桌面几何；
- 旧 render smoke/lens 调试测试已移除，新增生命周期回归测试。

验证：

```text
cargo test --all-targets
3 tests passed
```

仍未完成：

- 生命周期尺寸目前已进入 uniform 路径，但需要进一步对照 HLSL 的实际尺寸语义；
- Rust 全屏窗口仍使用 D3D11，不是 C++ 的 WGL/OpenGL；
- `WS_EX_LAYERED`/SLWA 尚未接入 Rust 真实呈现路径；
- DXGI 虚拟桌面 atlas 和旋转副屏仍需按 C++ 实现迁移；
- 尚未进行真实窗口、屏幕 2、穿透、托盘和退出验证。
