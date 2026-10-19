# lazyxlsx TUI 路线图（最终版 · r2）

- **日期**：2026-10-15（r2 增补参考项目比对及由此产生的任务）
- **工程**：`C:\Pro\ExcelToolsAlbum\ExcelDna-Pro\NumDesTools-xlsx-tui\`（独立 git 仓，基线提交 `3b02c68`）
- **定位**：`NumDesTools.XlsxEditor`（WPF）的终端版——在 yazi / lazygit 工作流里就地查看与编辑 xlsx
- **对标**：VisiData（功能上限）+ excel-cli（同形态竞品，本机已装并实测）+ zellij-sheets（搜索交互）

---

## 1. 现状快照（已核实）

### 1.1 源码与验证

| 项 | 结果 |
|---|---|
| 源码位置 | `tools\lazyxlsx`（现役）+ `tools\xlsx-tui`（早期）+ `tools\xlsx-tui-poc`（POC） |
| 恢复方式 | 从 `~/.claude/transcripts/*.jsonl` 重放 apply_patch/edit/write 记录（目录曾被永久删除且从未入库） |
| 构建 | `cargo build --release` 通过，产物 1,780,224 B（安装版 1,772,544 B，差 7.7KB） |
| 测试 | `cargo test --release` **133 个测试 0 失败**（含 68s 真实 xlsx 往返） |
| 真实表 | `--dump` 跑 ActivityClientData.xlsx（2493×34）中文表头完好 |
| 归档 | `scratch\lazyxlsx-recovered-src-20261015.tgz` |

### 1.2 模块结构

`main.rs`(CLI) / `lib.rs` / `app.rs`(944行,状态机) / `app/actions.rs`(564行) / `input.rs`(键位映射) / `tui.rs`(终端生命周期+handle_event) / `tui/view.rs`(1035行,渲染) / `io.rs`+`io/io_xml.rs`(读与定点写回) / `model.rs` / `editor.rs` / `clipboard.rs` / `file_picker.rs` / `settings.rs` / `dump.rs`

### 1.3 已支持（不要重复造）

- **查看**：多 sheet（Tab/Shift+Tab）、鼠标定位、滚轮/PageUp/PageDown、`g`/`G` 首末行、`Ctrl+D`/`Ctrl+U` 整页
- **定位**：`Ctrl+G` 输入 `A1`/`B62131` 地址跳转
- **搜索**：`Ctrl+F`（基础版）
- **编辑**：`Enter` 编辑、caret 移动、`Ctrl+Z`/`Ctrl+Y` 撤销重做（按次、可跨粘贴单元）
- **剪贴板**：`Ctrl+C` 复制单元格、`Ctrl+V` 从系统剪贴板读矩形 TSV 批量粘贴（保留空格）
- **保存**：`Ctrl+S` 定点 OOXML 补丁（仅改目标 worksheet XML，其余 ZIP entry raw-copy；文本 inlineStr、数字 `<v>`、公式 `<f>` 保留）+ 临时文件原子替换
- **打开**：`Ctrl+O` 递归扫描同目录 `.xlsx` 的选择器（子序列过滤、不跟随符号链接）
- **视觉**：`F6` spotlight、`F7` 冻结（默认前 4 行 2 列）、`F8` 清除冻结、列宽按 Unicode 显示宽度自适应（上限 24 单元格）、编辑变更着色
- **持久化**：spotlight/冻结按工作簿绝对路径存 `%LOCALAPPDATA%\lazyxlsx\settings.json`
- **脚本模式**：`--dump [--skip-rows n] <path>` 文本预览后退出（不进 raw mode）
- **帮助**：`?`；退出确认 `s`/`y`/`n`

### 1.4 明确不支持（现状）

公式计算、排序、筛选、整行/整列选择、样式/合并单元格/图表/图片编辑、Ribbon/Excel-DNA 集成

### 1.5 已知缺陷

~~**大表打开即假死**：Item.xlsx（24MB，双 sheet）启动后全空白无响应——同步全量解析阻塞渲染线程，无骨架屏、无进度、无取消。~~

**✅ 已修复（2026-10-15，M1）**：改为「探针秒开 + 后台流式分批填充」，实测 Item.xlsx（24MB / 77,426 行 × 85 列 / 解压后 260MB XML）：

| 指标 | 修复前 | 修复后 |
|---|---|---|
| 首屏出现 | 永不出现（83s 无响应） | **8 ms** |
| 前 800 行到屏 | — | **104 ms** |
| 全表加载完成 | ~83 s 且阻塞 | ~3 s（后台，可交互） |
| 峰值内存 | 35 GB（远列格式残留撑爆行宽） | **287 MB** |

实现要点：`probe_workbook` 流式读 worksheet 头部（不做 DOM 解析）、`io/stream.rs` quick-xml 流式扫行、`loader.rs` 后台 400 行分批 + 行宽按 dimension 截断、TUI 显示进度且 `Esc` 可取消。

### 1.6 生态接线现状

| 入口 | 状态 |
|---|---|
| yazi | ✅ `*.xlsx` opener = `lazyxlsx`（block=true）、previewer = `xlsx` 插件 |
| lazygit | ✅ 走自带 `o`（openFile）→ `os.open` → `~/.local/bin/open-by-ext.cmd` 按后缀分流：表格(xlsx/xlsm/xls) 在新 WT 标签跑 `lazyxlsx`，其余交系统默认程序（2026-10-15 实测 dry-run 与链路均正常；无需自定义键） |
| 安装位 | ✅ `~/.cargo/bin/lazyxlsx.exe`（2026-10-15 M1 构建，1,880,576 B） |

### 1.7 参考项目比对（r2 增补；均已本机实测或拉源码核实）

| 项目 | 形态 | 与本项目关系 | 可借鉴点 |
|---|---|---|---|
| **excel-cli** v1.3.2（本机已装；crates.io；13,034 行 Rust） | CLI(JSON) + Vim 式 TUI | **同形态竞品，最值得对标** | ① **懒加载**：`open_workbook(path, enable_lazy_loading)`，切 sheet 才载入，加载中有遮罩（`draw_lazy_loading_overlay`）② **命令模式 `:`**（`:w`/`:wq`/`:x`，状态栏 NORMAL/COMMAND）③ 单元格详情面板（`Cell A1 | String | Len 1`）+ 通知面板 ④ 标题栏冻结指示（`Frozen: D5`）⑤ **表区域自动检测**（`header_row` + `confidence`；实测对本项目 4 行表头给出 `header_row=2, confidence=0.83`）⑥ 列元数据（`inferred_type`/`non_null_ratio`/`formula_ratio`/`is_duplicate`/`safe_name`）⑦ **8 条质量规则**（blank_headers/duplicate_headers/blank_rows/blank_columns/null_ratio/duplicate_values/type_drift/formula_presence）⑧ **无头 JSON API**（稳定信封 + `schema_version`；stdout 只放结果、stderr 只放错误、退出码语义化）⑨ **非破坏性保存**（时间戳另存 `name_YYYYMMDD_HHMMSS.xlsx`，绝不改原文件）⑩ 多 sheet 增删、行/列删除 |
| **xleak**（曾试用后弃用） | Rust TUI 只读查看器 | 已否决（中文渲染出局） | 懒加载、全文本搜索、行/列跳转、单元格详情、导出 CSV/JSON、OSC52 剪贴板（SSH 场景） |
| **zellij-sheets** | Zellij 插件 + 原生 CLI | 形态不同（Zellij 生态） | `/`、`?`、`n`、`N` 搜索导航；CLI 预览/stdin/单元格与区域读取/CSV 写回 |
| **VisiData**（已卸载） | Python 数据分析 TUI | 功能上限参考 | 排序/筛选/分组透视/列运算/命令日志重放 |
| `xlsx-tui` / `xlsx-tui-poc` | 本项目早期版 | 本工程内历史资产 | 定点 OOXML 写回的最初验证 |

**lazyxlsx 必须守住的差异化优势：**

- **保存是定点 OOXML 补丁**：其余 ZIP entry raw-copy，公式/样式/列宽保留、原文件原子替换；而 excel-cli 保存会**丢弃样式并另存新文件**，xleak 完全不支持编辑
- 已有 spotlight / 冻结 / TSV 矩形批量粘贴 / 撤销重做（excel-cli 无 spotlight）
- 中文宽字符渲染达标（xleak 的死因）

**excel-cli 源码已下载到本机可对照**（仅参考思路，不引入代码/依赖）：

```
scratch\excel-cli-src\excel-cli-1.3.2\src\excel\workbook.rs       # 懒加载入口 open_workbook(..., enable_lazy_loading)
scratch\...\src\excel\workbook\save.rs                            # timestamped_save_path 另存策略
scratch\...\src\ui\render\mod.rs:302                              # draw_lazy_loading_overlay 加载遮罩
scratch\...\src\json_export\                                      # 无头 JSON 信封
scratch\...\src\ui\handlers.rs                                    # COMMAND / lazy_loading 模式键位分流
```

---

## 2. 里程碑总览

| 里程碑 | 内容 | 验收标准 | 预估 |
|---|---|---|---|
| **M0** 接线与基线 | lazygit V 键、部署最新构建、性能基准脚本 | lazygit 按 V 打开真实表；`where lazyxlsx` 指向新构建；基准数据入档 | 0.5 天 |
| **M1** 大表可用 | 懒加载 + 骨架屏 + 窗口缓存 | Item.xlsx 首屏 ≤1.5s、滚动无可感知卡顿；133 测试全绿 | 1~1.5 天 |
| **M2** P0 功能 + 交互对齐 | 排序、筛选、搜索 vim 化、跳转增强、导出、列宽手动、命令模式、表头行检测 | 每项单测 + 真机跑 2493×34 与 24MB 两档表；中文表头不错位 | 3~4 天 |
| **M3** P1 | 分组透视、sheet 栈、列隐藏/重排、编辑增强、递归预览、表体检 | 同上；撤销栈与视图操作交互有明确策略 | 4~6 天 |
| **M4** 生态集成 P2 | lazygit 深化、Scanner 联动、@HEAD 版本查看、yazi 预览、无头 JSON CLI、安全保存 | 各链路真机演示一次；JSON 信封经脚本调用验证 | 2~3 天 |

---

## 3. 任务清单

### M0 接线与基线（0.5 天）

| ID | 任务 | 验收 | 风险/备注 |
|---|---|---|---|
| T0.1 ✅ | ~~lazygit 补 `V` 键~~ → 已确认**无需自定义键**：lazygit 自带 `o` + `open-by-ext.cmd` 已把表格分流到新 WT 标签的 lazyxlsx（实测链路正常） | 表格 `o` 打开、非表格走默认程序 | 原地跑 TUI 会出现「画得出来按键进不去」，新标签规避 |
| T0.2 ✅ | 已 `cargo install --path tools/lazyxlsx --force --locked` 部署 M1 构建 | `where.exe lazyxlsx` → `~/.cargo/bin/lazyxlsx.exe`（1,880,576 B @18:55） | 后续每次发布复用该流程 |
| T0.3 ✅ | 基准脚本 `scripts/bench-open.ps1`（流式指标 + TUI 首屏），输出 `docs/bench/<日期>-baseline.json` | 已产出 2026-10-15 基线（Item.xlsx 首屏 8ms / 全表 ~0.4–3s） | 另有 `examples/bench_stream` 单独跑流式基准 |
| T0.4 ✅ | README 重写：恢复说明、懒加载行为、性能追踪（`LAZYXLSX_TRACE`）、基准命令、已支持/不支持清单 | README 与代码一致 | remote 决策仍开放 |

### M1 大表可用（1~1.5 天）—— ✅ 已完成（2026-10-15）

实测：Item.xlsx 首屏 **8ms**、800 行 **104ms**、全表 ~3s、峰值内存 **287MB**（修复前 83s 无响应 / 35GB）。提交 `a886343`，已 `cargo install` 部署到 `~/.cargo/bin`。

| ID | 任务 | 验收 | 备注 |
|---|---|---|---|
| T1.1 ✅ | **打开异步化**：探针先出维度并立刻渲染，行数据后台流式填充 | Item.xlsx 首屏 8ms（目标 ≤1.5s） | 探针失败回落整表加载 |
| T1.2 ✅ | **加载进度 + `Esc` 取消**（保留已读行） | 状态栏显示 `Loading Sheet1: n/total rows — Esc 取消` | 取消后可继续浏览已加载部分 |
| T1.3 ✅ | **流式按批取行**（400 行/批，quick-xml 顺序扫描，不重读文件） | 全表 3s 内完成且 UI 全程可交互 | 与 calamine 全量一致性有测试覆盖 |
| T1.4 ✅ | **大数据降级**：行宽按 dimension 截断（远列格式残留曾致 35GB） | 峰值内存 287MB | 列宽采样优化仍可后续再做 |
| T1.5 ✅ | **对照 excel-cli 懒加载思路**（其 `enable_lazy_loading` + 加载遮罩） | 已落地等价能力（后台加载 + 进度提示） | 未引用其代码 |

### M2 P0 功能 + 交互对齐（3~4 天）

| ID | 任务 | 验收 | 备注 |
|---|---|---|---|
| T2.1 ✅ | **排序**：`[` 升序 / `]` 降序 / `\` 清除（VisiData 风格）；数值感知（"2" < "9" < "10"）；类型分组恒定（数值在文本前）；空值恒排最后；稳定排序 | 视图态排序，不改动数据；进入编辑自动复位并提示；冻结行仍钉住前 N 行 | 提交含 7 个测试（含 ratatui TestBackend 渲染级断言） |
| T2.2 ✅ | **列筛选**：`|` 输入（不区分大小写正则），Enter 应用 / Esc 取消；可叠加于排序之上；越界行渲染为空行；状态栏常显 `[排序 A列↑ 筛选 A列~/ap/ · 可见 N 行]` | 状态栏常显激活条件；0 命中与非法正则均有明确提示 | 依赖 `regex` crate；与排序共用视图层（先筛选后排序） |
| T2.3 ✅ | **搜索增强（vim 化）**：`/`（或 `Ctrl+F`）进入、Enter 提交并跳出输入态、`n`/`N` 循环命中、`Tab` 切「本表/全部表」范围、命中单元格加底色、状态栏常显 `搜索 /q/ N 命中`；`\` 一并清除高亮 | 2493×34 表命中 <100ms（实测 ms 级，有测试断言） | Enter 语义改为提交+跳出（vim 风格；原「Enter 循环」由 n/N 取代）；`?` 保留为帮助 |
| T2.4 ✅ | **跳转增强**：`Ctrl+Home`→A1、`Ctrl+End`→表尾最后一个非空单元格、`Home`/`End`→行首/本行最后非空列、`Ctrl+←`/`Ctrl+→`→本行上一个/下一个非空单元格；保留 `g`/`G`/`Ctrl+G` | 各项有单测；跳转后光标必然滚入可见区 | 只扫描已加载行（懒加载大表以已物化范围为准） |
| T2.5 ✅ | **导出**：`Ctrl+E` 导出当前视图（含排序/筛选）为 `<源文件名>.view.tsv`（UTF-8 **带 BOM**，Excel 直接可开），同一份内容同时进系统剪贴板；另有无头 CLI `--export-view <xlsx> [<out.tsv>]`（走流式懒加载） | 实测 ActivityClientData 2493×34 / 51ms、Item.xlsx **77426×85 / 3.16s / 19.4MB**，BOM 与字段数逐行校验通过 | 只导出已物化行（摘要显示真实导出行数）；单元格内 Tab/换行替换为空格 |
| T2.6 ✅ | **列宽手动**：`+`/`=` 加宽、`-`/`_` 收窄（步长 2，范围 4–80）、`0` 恢复内容自适应；鼠标**拖拽列标题右边界**调整（按下→拖动→松开保存）；按文件写入 `settings.json` 的 `col_widths`（key `sheet:col`） | 中文长表头默认被截断、加宽后完整可见（有渲染级断言）；旧 settings（无 `col_widths`）正常加载 | 数据模型无关：只改视图列宽 |
| T2.7 ✅ | **命令模式 `:`**：`:w` 保存、`:wq` 保存并退出、`:q` 退出（脏则确认）、`:q!` 放弃退出、`:sort [列] [asc\|desc]`、`:filter <正则>`、`:clear`、`:freeze <n>`、`:goto A1`、`:export`、`:help`；未知/空命令与缺参都有明确提示 | 状态栏与标题显示 `COMMAND` 并回显 `:命令`；`:w`/`:wq` 复用 `save_requested`（与 Ctrl+S 同一条链） | 单键全部保留；命令均为既有能力的薄封装 |
| T2.8 ✅ | **表头行自动检测**：`F9` 一键检测并冻结、`Ctrl+F9`? 无（用 `:header` 仅检测 / `:header apply` 应用）；启发式 = 首列 `#` + 类型行 + 「表头行非数字 / 数据行含数字」，无强信号时判 0 并给低置信度 | 真机实测：ActivityClientData **4 行(0.80)**、Item.xlsx **4 行(0.79)**、Type表枚举查询 1 行(0.80)、A-LTE 配置模版 1 行(0.40，修正过一次 8 行过检)；无数值表/纯文本表判 0 | 只扫前 8 行与当前 sheet；CLI `--header <xlsx>` 可无头检测 |

### M3 P1（4~6 天）

| ID | 任务 | 备注 |
|---|---|---|
| T3.1 ✅ | **分组透视**：`Shift+F` 按当前列 count；`:group count\|sum\|min\|max [值列]`；`:group close` 关闭。结果作为**只读临时表**追加（列名 `分组:<表头名>·<聚合>`，首行为表头），复用渲染/搜索/导出；数值列非数值单元格跳过并计数，空键归 `(空)`，5000 组上限截断 | 只读（`Enter` 编辑被拒并提示）；`Ctrl+E` 可导出分组结果；源数据不变 | 只统计已加载行 |
| T3.2 ✅ | **sheet 栈**：`F10`/`:sheets` 打开工作表列表浮层（序号/表名/行列数/当前标记/临时表标记，`j/k`/↑↓ 选择、Enter 切换、Esc 取消）；`:sheet <序号\|表名>` 直接切（精确优先、包含匹配、歧义列出候选、越界提示）；`:sheet close` 关闭分组等临时表；**切表自动复位排序/筛选**（修复：此前带着旧表的视图映射渲染新表）；跨 sheet 搜索已由 T2.3 支持（`Tab` 切范围 + `n`/`N` 自动切表） | 临时表关闭后回到打开它的那张表；源文件工作表拒绝删除并说明原因 | 不做建/删源表（写回链路只支持单元格定点补丁） |
| T3.3 ✅ | **列隐藏/重排（视图态）**：`h` 隐藏当前列、`U` 取消全部隐藏、`<`/`>` 左右移动当前列；`:hide`/`:show`/`:colmove <列> <偏移>`；渲染、行内移动、鼠标命中、**导出**全部走「可视列 → 数据列」映射；冻结列以「可见序列前 N 列」为准；切表自动复位 | 隐藏列不出现在渲染与导出里（有渲染级与导出文件断言）；源数据不变 | 数据模型无关；列状态随切表复位 |
| T3.4 ✅ | **编辑增强**：**类型感知输入**（读表头类型行 int/float/bool/string；非法输入被拒绝并留在编辑态提示，清空单元格永远允许）+ **区域批量填充** `:filldown <n>`（当前值向下填 n 行，整批进撤销栈，`Ctrl+Z` 一次回滚）+ **公式单元格标记**（懒加载解析 `<f>`，斜体+青色渲染，编辑时提示会覆盖公式）+ **日期/百分比显示**（解析 `xl/styles.xml` 的 `numFmts`/`cellXfs` + 单元格 `s=`，日期序列号与百分比按 numFmt 显示；1900/1904 两套日期系统） | 类型校验/填充/公式标记/numFmt 均有单测（含真实 xlsx fixture、渲染级断言、导出断言）；numFmt **只改显示与导出**，数据本体与写回保持原始值 | 表头类型行缺失时不做类型校验（不打扰）；单元格 `s=` 只在懒加载路径解析（calamine 回退路径不套 numFmt） |
| T3.5 ✅ | **递归打开与表格预览**：`Ctrl+O` 选择器**递归**扫当前目录（只收 `.xlsx` 普通文件、跳过软链接目录、相对路径**不区分大小写排序并按绝对路径去重**）+ 子序列模糊匹配（文件名与相对路径）；`--dump` 输出对齐规格的纯文本表格（列字母表头/行号/分隔线、30 个有数据行、列宽自适应、`--width` 按预览宽度保留左侧列、CJK 按显示宽截断） | picker 与 dump 均有单测（20 个相关用例）；**`--dump` 改为流式读前若干行**：Item.xlsx 77426 行预览 0.2s（原全量解析约 80s）；yazi 插件传 `--width` | 交互式 Yazi 内预览与鼠标滚轮未在真实 Yazi 里驱动验证（只验证了插件实际拼出的命令行） |
| T3.6 ✅ | **表体检**：`Shift+C` / `:check` / `lazyxlsx --check <xlsx>`。四条规则 `blank_headers`/`duplicate_headers`/`blank_rows`/`blank_columns`，结果进浮层面板（`j/k` 选择、Enter 跳到该位置、`y` 复制报告、Esc 关闭） | 规则只读；单次上限 200 条并标记截断；表头未知时跳过表头类规则并提示（防误报）；真机：Item.xlsx 77426×85 表头 4 行 → 通过，整本 3.7s | 余下四条规则（null_ratio/duplicate_values/type_drift/formula_presence）留作扩展 |

### M4 生态集成 P2（2~3 天）

| ID | 任务 | 备注 |
|---|---|---|
| T4.1 ✅ | **lazygit 文件历史 → 版本感知**（不新增键）：`U` 打开的 git-history TUI 里按 **`o`** 用 `lazyxlsx <file> @<sha>` 打开选中提交里的那一版（新 WT 标签，不动工作区、不改键位；原「V 打开」按废弃处理） | `tools/git-history`：新增 `o` 键 + 浮标命令构造（纯函数 + 5 例单测）、状态行提示、帮助行更新；`GIT_HISTORY_DRYRUN=1` 可只记命令不开窗口（自动化验证用）。**真机 E2E**：真实 Public 仓按 ↓↓ 选中第 3 个提交 → 日志命令 `@97a3191451`、路径无 `\\?\` 前缀、lazyxlsx 缓存副本与 git blob **SHA-256 逐字节一致** | 只有表格（.xlsx/.xlsm/.xls）可开；git-history 里没有单元格信息，所以是「打开该版本」而非「定位到某格」（单元格级历史需要解析 diff，未做） |
| T4.2 ✅ | **Scanner 联动**：搜索结果直接跳转 lazyxlsx 定位单元格。lazyxlsx 侧 `lazyxlsx <book> --goto "表名!A1"`（也支持 `A1`、`'带空格 表名'!A1`、1 基序号 `2!A1`，可配 `@版本`）与 `--find <文本>`（懒加载表延迟到行加载完成后执行）；**Scanner 侧已接入**：`SearchTui.OpenFile` 默认 `wt new-tab` 起 lazyxlsx + `--goto`，`NDT_XLSX_VIEWER=excel` 回退 Excel COM | lazyxlsx 侧 12 测试（地址/表名/序号/引号/越界夹取/错误分型、字面匹配不当正则、跨表切表、延迟搜索、CLI 坏参数退出码 2、verbatim 路径容错）；Scanner 侧 4 单测覆盖命令构造（中文表名/带空格路径/不含 COM）；**真机**：`Item.xlsx --goto 2!C5` 真实 TTY 帧状态栏「已切换到第2张：#配置工具表，并定位到#配置工具表!C5」，切表+定位 <2ms | 需要在真实 Scanner 里按 `o` 才算完整验收（人工一遍）；`--find` 只搜已加载的工作表 |
| T4.3 ✅ | **git 版本查看**：`lazyxlsx file.xlsx @HEAD[:sha]`（也支持 `@HEAD~2`、完整提交号）与 TUI 内 `:git <版本>`；把该提交里的 xlsx 取到缓存目录再照常打开，不 checkout、不动工作区；`--dump ... @HEAD` 同样可用 | 8 个测试（真 git 仓库 fixture：v1/v2 提交 + 未提交工作区，验证取的是提交内容而非工作区、版本切换、错误分型、CLI 与 `:git`）；**真机**：Public 仓两个历史版本的 `Item.xlsx` 缓存副本与 git blob **SHA-256 逐字节一致** | 临时副本会留在缓存目录（可 `LAZYXLSX_GIT_CACHE` 覆盖），暂未做容量淘汰 |
| T4.4 ✅ | **yazi 预览增强**：previewer 走 `lazyxlsx --dump` 限量行（yazi 插件 `xlsx.yazi` 按 `job.area.w` 传 `--width`、按 `job.skip` 传 `--skip-rows`，滚动走 `seek` 增量），控制预览行数避免卡 yazi | 用插件**实际拼出的命令行**在真表上量延迟：ActivityClientData(460KB) 95ms、Item.xlsx(77426×85) 211~264ms（skip 0/100/1000 无显著增长）；用 lupa 真跑插件的 `colorize_lines`：表头高亮/提示淡化/分隔线/管道淡化四条分支在 CRLF 与 LF 下全部命中、`\r` 已清理、旧格式回归通过 | 顺手修了两个真问题：① yazi `Ctrl+E`（Scanner 搜索）绑定的脚本路径早已不存在（指向 `Documents/LazyGit/`，实际在 NumDesTools 仓 `tools/lazygit/`）→ 已修；② T3.5 重写 dump 后插件两条着色分支失效（`^%+[-+]+%+$` 与 `^|`）→ 改为格式无关并防 CRLF。**像素级仍未在真实 yazi 窗口里看过**（合成 pty 过不了 yazi 的终端响应探测 TRT，yazi 直接不渲染），需人工瞄一眼 |
| T4.5 ✅ | **无头 JSON CLI**：`lazyxlsx --json inspect\|read\|check <file> [--sheet/--range/--skip/--limit] [@版本]`；契约写在 `docs/json-schema.md`（自持），stdout 只放结果、stderr 只放错误 | 8 个 CLI 测试（用 serde_json 解析真实信封）：信封字段、区域/行号映射、`--sheet` 名字与序号、numFmt `display_overrides`、findings→退出码 1、四类错误→退出码 2 且 stdout 为空、无参数也返回信封 | 提示类（未检测到表头）放 `notices` 而非 findings，避免退出码与内容自相矛盾（测试抓到的真 bug）；暂未做 `--json schema` 自描述 |
| T4.6 ✅ | **安全保存模式**：`:w` / `Ctrl+S` 默认**时间戳另存** `<原名>_YYYYMMDD_HHMMSS.xlsx`（源文件逐字节不动，保存后切到新副本）；原地覆盖须显式 `:w!` / `:wq!` / 确认框 `S`；同一秒重复保存自动 `_2`；无改动不写盘 | 8 个测试（真 xlsx：另存后源文件字节不变 + 副本含改动、原地覆盖只改源文件且不多文件、无改动是 no-op、同秒不覆盖、命令/确认框模式选择、Ctrl+S 不继承 `:w!`、确认框文案渲染断言）；**真机**：ActivityClientData(460KB) 另存 61ms、Item.xlsx(24MB) 另存 2.2s，源文件 SHA 未变、维度 2493×34 / 77426×85 一致、第 2 行起内容指纹完全相同 | 另存副本由补丁链路重建 zip，压缩率不同导致文件更小（内容指纹一致，非丢数据）；副本不会自动清理 |

---

## 4. 横切要求（贯穿所有任务）

1. **TDD**：每项先写失败测试再实现（现有 133 测试为基线，只增不减）
2. **真机验收**：不接受"编译通过"当完工——须真机跑真实表（2493×34 与 24MB 两档）并检查真实帧
3. **性能门禁**：每个涉及读取/渲染的改动，用 T0.3 基准脚本对照记录
4. **中文渲染回归**：任何改动列宽/截断/滚动的任务，必须验证中文表头与宽字符不错位（xleak 死因）
5. **settings 兼容**：新增字段必须有默认值，旧文件可读
6. **发布流程**：`cargo fmt → cargo clippy -D warnings → cargo test → build --release → install --path → 版本号 bump`
7. **仓库边界**：本工程独立仓，不改动 NumDesTools 仓（WPF 侧另行演进）
8. **参考不抄袭**：excel-cli / xleak / zellij-sheets 仅作思路对照，不引入其代码与依赖

---

## 5. 明确非目标

公式计算引擎、样式/合并单元格/图表/图片编辑、协同编辑、远程数据源、xlsb/ods 格式、Ribbon/Excel-DNA 集成、SQL 查询界面、绘图、Zellij 插件形态

---

## 6. 风险表

| 风险 | 对策 |
|---|---|
| calamine 0.26 无流式行读取，懒加载难做 | 先 spike：按窗口切片重读 + LRU 缓存；对照 excel-cli 的 `enable_lazy_loading` 实现；必要时升级 calamine |
| 24MB xlsx 解压后内存峰值 | 窗口缓存上限 + 只保留文本；必要时降级为只读模式 |
| 排序/筛选与编辑撤销栈冲突 | 视图态与数据态分离：排序/筛选只影响视图，编辑前自动复位视图并提示 |
| 恢复源码与安装版 7.7KB 差异 | 已记录；以测试全绿 + 真实表渲染为准，后续以 git 为准演进 |
| 首屏 1.5s 目标与全量解析冲突 | 首屏只读前 N 行（元数据 + 可视窗口），后台补齐；必要时预解析缓存到 `%LOCALAPPDATA%` |
| 命令模式引入后的键位冲突（`:` 与现有单键） | NORMAL / COMMAND 双模式互斥，命令模式内不解析单键 |

---

## 7. 开放问题（需你拍板）

1. **优先级**：先做 M1（修大表假死）还是先做 M2（排序/筛选/搜索）？（建议 M0 → M1，假死是硬阻断）
2. 本工程要不要加 remote（GitLab/GitHub）？现在是本地独立仓
3. WPF 侧（XlsxEditor）与 TUI 侧的功能边界：透视/导出/表体检是否只在一边做？
4. ~~T4.5 的 JSON 无头模式是否作为与 Scanner / AI 集成的正式接口（对齐 excel-cli 的信封格式）？~~ **已定（2026-10-15）：是，作为正式接口；采用「语义对齐、schema 自持」——顶层信封与退出码语义对齐 excel-cli，字段由本项目 `docs/json-schema.md` 固化，不承诺逐字段兼容、不跟随其版本漂移、不引入其代码。**

---

## 附录 A：源码恢复经过（简）

1. cargo 注册表只剩路径字符串 → 目录确认被永久删除（回收站 C/D 双盘 UTF-16 解析 `$I` 元数据后确认无）
2. 全盘 Cargo.toml 扫描 + NumDesTools 仓悬空对象扫描 → 确认源码从未入库
3. `~/.claude/transcripts/*.jsonl` 命中 98 个相关会话（`apply_patch` 292 / `edit` 154 / `write` 6 + `read` 全文快照）
4. 恢复策略：**最新完整快照（offset=1 且未被 limit 截断）做基线 → 按时间戳叠加其后事件（旧事件 stale-skip）→ 编译驱动修 3 处补丁残留（丢分号、`};`）**
5. 验收：构建通过 + 133 测试全绿 + 真实表 dump 正常 → `git init` 提交 `3b02c68`
6. 方法已固化为 skill：`recover-lost-source-from-transcripts`

## 附录 B：本机参考资产位置

| 资产 | 路径 |
|---|---|
| excel-cli 二进制 | `~/.cargo/bin/excel-cli.exe`（v1.3.2，含 `ui`/`inspect`/`read`/`check`） |
| excel-cli 源码（对照用） | `scratch\excel-cli-src\excel-cli-1.3.2\`（懒加载 `excel/workbook.rs`、另存 `excel/workbook/save.rs`、加载遮罩 `ui/render/mod.rs:302`、`json_export/`） |
| 本项目恢复归档 | `scratch\lazyxlsx-recovered-src-20261015.tgz` |
| 早期设计文档 | 工程内 `docs\superpowers\specs\2026-08-08-lazyxlsx-recursive-open-preview-design.md` |
