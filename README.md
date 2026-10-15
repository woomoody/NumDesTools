# lazyxlsx

最小独立 Rust TUI 演示，用于浏览/编辑 `.xlsx`（多 sheet）并做原地覆盖保存（临时文件 + 原子替换）。

## 启动

```powershell
cargo run --manifest-path tools/lazyxlsx/Cargo.toml -- path\to\file.xlsx
```

```powershell
cargo run --manifest-path tools/lazyxlsx/Cargo.toml -- --dump path\to\file.xlsx
```

不带路径启动会直接进入 TUI 的工作簿选择器（可在应用内筛选并打开）。

## 已支持操作

- 方向键：单元格移动
- Vim-style large jumps：`Ctrl+D`/`Ctrl+U` 整页，`Ctrl+F` 搜索，`Ctrl+B` 已移除，`g` 首行，`G` 末行
- `Ctrl+G`：输入 A1 地址（例如 `A1`、`B62131`）并跳转
- 鼠标左键：定位单元格
- 鼠标滚轮 / `PageUp` / `PageDown`：按页滚动行
- `Tab` / `Shift+Tab`：切换 sheet
- `Enter`：进入编辑；编辑态 `Enter` 提交
- 编辑态 `Esc`：取消编辑；`Left`/`Right` 在文本中移动 caret，字符在 caret 处插入；`Backspace`/`Delete` 按 caret 位置删除
- Normal 模式 `Ctrl+C`：复制当前单元格纯文本到 Windows 系统剪贴板；`Ctrl+V`：从系统剪贴板读取矩形 TSV 批量粘贴，保留空单元格并作为一次编辑/撤销单元提交（编辑态不拦截）
- `Ctrl+Z` / `Ctrl+Y`：Normal 模式逐次撤销 / 重做已提交编辑；编辑态不会触发
- `Ctrl+S`：保存（先写 `*.xlsx.tui.tmp`，成功后替换原文件）
- `Ctrl+O`：从当前工作簿所在目录递归扫描 `.xlsx` 打开选择器（dirty 时先确认 save/discard/cancel）
- `q` / `Esc`：退出（dirty 时进入确认）
- dirty 退出确认：`s` 保存并退出，`y` 放弃并退出，`n` 取消
- `?`：帮助弹窗
- `F6`：切换当前单元格的行/列 spotlight 标记（默认开启）；当前单元格保持稳定强高亮，移动后上一单元格短暂弱高亮并按 tick 淡出
- `F7`：将当前选中单元格左上方的行和列设为冻结区域（默认前 4 行、前 2 列）
- `F8`：清除冻结行和列
- 大跳转只显示约 160ms 的当前单元格高对比 overlay；普通方向键不触发动画。ratatui 的单元格无法安全表达真实平行四边形，因此使用窄/扩展的高对比单元格近似。
- 当前 sheet 的列宽按表头和内容的 Unicode 显示宽度自适应，保留最小间距并限制为 24 个显示单元格；编辑变更以浅黄色/浅绿色标记，光标高亮优先。
- 编辑态状态栏显示 before/current 值；成功保存后清除编辑历史、变更标记并建立新的基线。
- spotlight 与冻结设置按规范化工作簿绝对路径保存到 `%LOCALAPPDATA%/lazyxlsx/settings.json`；配置损坏时使用默认值（spotlight 开启、冻结前 4 行、前 2 列）

## 开发验证

```powershell
cargo test --manifest-path tools/lazyxlsx/Cargo.toml
cargo clippy --manifest-path tools/lazyxlsx/Cargo.toml --all-targets --all-features -- -D warnings
cargo build --manifest-path tools/lazyxlsx/Cargo.toml --release
cargo install --path tools/lazyxlsx --force --locked
```

## 保存行为（本演示）

- 读取展示使用 `calamine`
- 保存不使用 `umya-spreadsheet`
- 保存时仅补丁修改目标 worksheet XML，其他 ZIP entry 走 raw-copy
- 编辑文本写为 `inlineStr`，数字写 `<v>`
- 未编辑公式单元格保留 `<f>`，不做公式计算/转换

## dump 模式

- `lazyxlsx --dump <path>`：打印工作簿文本预览后退出
- `lazyxlsx --dump --skip-rows <n> <path>`：从数据行偏移 `n` 后打印预览
- 不进入终端 raw mode，不切换 alternate screen

## 递归打开选择器规则

- 仅扫描当前工作簿父目录
- 递归查找 `.xlsx`（扩展名大小写不敏感）
- 不跟随符号链接目录
- 单个目录读取失败会跳过，不中断整体扫描
- 列表显示相对路径并按稳定字典序排序
- 查询为文件名/相对路径的大小写不敏感子序列匹配

## 风险与注意

- `Ctrl+S` 是覆盖原文件，请先在副本上试用
- 保存失败会保留 dirty 状态并显示错误；原文件不应被删除

## 明确不支持

- 公式计算
- 排序 / 筛选
- 整行 / 整列选择
- 样式、合并单元格、图表、图片编辑
- Ribbon / Excel-DNA 集成