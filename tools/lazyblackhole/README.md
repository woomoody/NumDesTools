# lazyblackhole

桌面黑洞覆盖层——逐行移植 XboxNahida/ghostty-blackhole-main 的 blackhole.glsl
（Eric Bruneton 史瓦西测地线数值积分），Rust + D3D11 + DXGI Desktop Duplication。

## 用法

    lazyblackhole.exe [--screen 0] [--visible] [--dump] [--dumplive]

- 默认：WDA_EXCLUDEFROMCAPTURE（截屏/远程隐身，防自反馈）
- `--visible`：截屏可见（掩码圆防自反馈），远程桌面可看
- `--screen N`：0=主屏，1=第一副屏……
- ESC 退出（热键被占用时右键窗口退出）；圆内可拖动，拖动冻结漂移

## 配置（exe 同目录 lazyblackhole.json）

```jsonc
{
  "preset": "Gargantua",   // 16 预设之一（见下）
  "hole_radius": 0.03,     // 阴影半径 = 屏高的比例（参考默认 0.02）
  "fps": 30,
  "drift_speed": 1.0,      // 漂移速度（参考 DRIFT_SPEED）
  "drift_amp": 60.0,       // 漂移幅值（像素）
  "center_y_ratio": 0.5,   // 中心垂直位置（0=顶 1=底）
  "temp": null,            // 单字段覆盖（可选）：覆盖预设的 temp
  "gain": null, "expo": null, "incl": null,
  "lens_depth": 13.0       // 弯曲强度（参考默认 13）
}
```

## 16 预设（与参考项目 blackhole_presets.txt 逐字一致）

Inferno / Gargantua / M87* Donut / Face-on Ember / Quasar / Blazar /
Pure Lens / Inferno 2 / Crimson Vortex / Azure Spiral / Ruby Ring /
Ghost Halo / Top-down Galaxy / White Dwarf Beam / Solar Forge / Obsidian Eye

## 渲染管线

- 近场：48 步 leapfrog 测地线积分（a = -(3/2)h²x/r⁵），阴影/光子环/盘/透镜全部自然产生
- 远场：有限相机解析弱透镜（与积分器拟合 <1% 误差，无接缝）
- 盘：Shakura–Sunyaev 温度 + 黑体色 + 相对论多普勒/束流 + 值噪声丝缕
- 桌面采样：DXGI 捕获 GPU 直通；`--visible` 模式掩码圆内用启动快照防自反馈
- 2x 超采样渲染，DWM 缩回窗口时天然抗锯齿
