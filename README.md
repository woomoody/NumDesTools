# lazyxlsx

独立 Rust TUI，用于浏览/编辑 `.xlsx`（多 sheet）并做原地覆盖保存（临时文件 + 原子替换）。

- **位置**：`NumDesTools-xlsx-tui\tools\lazyxlsx`（独立 git 仓，本工程同时保留早期版 `tools\xlsx-tui` 与 `tools\xlsx-tui-poc`）
- **定位**：`NumDesTools.XlsxEditor`（WPF）的终端版；在 yazi / lazygit 工作流里就地查看与编辑表格
- **源码说明**：2026-10 该目录曾被删除且未入库，后从 agent 会话转录重放恢复（方法见 skill `recover-lost-source-from-transcripts`）；路线图见 `docs/plans/2026-10-15-lazyxlsx-roadmap.md`

## 启动

```powershell
cargo run --manifest-path tools/lazyxlsx/Cargo.toml -- path\to\file.xlsx
```

```powershell
cargo run --manifest-path tools/lazyxlsx/Cargo.toml -- --dump path\to\file.xlsx
```

不带路径启动会直接进入 TUI 的工作簿选择器（可在应用内筛选并打开）。

## 大表加载（懒加载）

打开大表时不再阻塞等待全量解析：

1. **探针**：只流式读取 worksheet 头部（`dimension` + 视图状态）拿到行列维度，立即渲染首屏（不整读 ZIP entry、不做 DOM 解析）；
2. **后台流式填充**：由后台线程用 `quick-xml` 顺序扫描工作表 XML，按 400 行一批送入 UI；加载期间状态栏显示 `Loading <sheet>: <已加载>/<总数> rows — Esc 取消`；
3. **取消**：`Esc` 停止加载并保留已读到的行（不退出程序）；切表或再次打开会重新评估是否需要加载；
4. **内存护栏**：每行宽度按 `dimension` 截断（部分工作簿含远列格式残留，不截断会把行宽撑到上万列并吃光内存）。

实测基线（`docs/bench/2026-10-15-baseline.json`）：

| 文件 | 规模 | 首屏 | 前 N 行到屏 | 全表加载 | 峰值内存 |
|---|---|---|---|---|---|
| ActivityClientData.xlsx | 0.44MB / 2493×34 | 8 ms | 109 ms | 2.5 s | — |
| Item.xlsx | 22.8MB / 77426×85（解压 260MB XML） | 9 ms | 103 ms | ~0.8 s | 287 MB |

（修复前：Item.xlsx 首屏永不出现、全量解析 ~83 s、峰值内存 35 GB。）

### 性能追踪与基准

```powershell
# 一次性跑「流式读取 + TUI 首屏」基准，写入 docs\bench\<日期>-baseline.json
pwsh -File scripts\bench-open.ps1
pwsh -File scripts\bench-open.ps1 -Files 'C:\path\a.xlsx' -Rows 200

# 只跑流式读取基准
cargo run --release --example bench_stream -- "C:\path\file.xlsx" Sheet1 200

# 可选：把 TUI 首屏里程碑写入 trace 文件（默认 %LOCALAPPDATA%\lazyxlsx\trace.log）
$env:LAZYXLSX_TRACE = '1'          # 或指定文件路径
```

## 已支持操作

> **界面语言**：TUI 内全部文案为中文（标题栏模式名、状态栏、弹窗、底部提示）。
> **键位真源**：`src/keymap.rs`（`GROUPS` 表）——按 `?` 打开的分组键位面板与底部高频提示
> 都由它生成，改那里界面自动跟着变（测试会校验「面板必须画出表里的每一项」）。
> 在 30 行以上的终端里 `?` 面板自动分两栏，一屏看全；条目过长按列宽截断成一行。

- 方向键：单元格移动
- Vim-style large jumps：`Ctrl+D`/`Ctrl+U` 整页，`Ctrl+F` 搜索，`g` 首行，`G` 末行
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
- `q` / `Esc`：退出（dirty 时进入确认）；**加载中 `Esc` = 取消加载**
- dirty 退出确认：`s` 保存并退出，`y` 放弃并退出，`n` 取消
- `?`：帮助弹窗
- `F6`：切换当前单元格的行/列 spotlight 标记（默认开启）；当前单元格保持稳定强高亮，移动后上一单元格短暂弱高亮并按 tick 淡出
- `F7`：将当前选中单元格左上方的行和列设为冻结区域（默认前 4 行、前 2 列）
- `F8`：清除冻结行和列
- `F9`：**自动检测表头行并冻结**（面本项目 `#` / 类型 / 中文名 约定；无强信号时判 0 并提示，不会乱冻结）
  - 启发式：首列 `#`、类型行、表头行非数字 / 数据行含数字；只扫前 8 行与当前 sheet
  - `:header` 仅检测并报置信度，`:header apply` 检测并应用；无头检测：`lazyxlsx --header <book.xlsx>`
- **编辑增强（T3.4 已完成部分）**
  - **类型感知输入**：列类型取自表头类型行（`int`/`float`/`bool`/`string`）；`Enter` 提交时校验，非法输入**不写入并留在编辑态**提示（`Esc` 可取消），清空单元格永远允许
  - **区域批量填充**：`:filldown <n>` 把当前单元格的值向下填 n 行（跳过本来同值的行），整批作为**一次可撤销编辑**（`Ctrl+Z` 一次回滚），并进入 `changes` 等待 `Ctrl+S` 定点写回
  - **公式单元格标记**：懒加载时按 `<f>` 标出公式单元格，**斜体 + 青色**渲染；光标进入编辑会提示「该单元格是公式，保存后公式会被替换为当前值」（仍允许编辑，只提示不阻拦）
  - **日期 / 百分比显示（numFmt）**：解析 `xl/styles.xml` 的 `numFmts` 与 `cellXfs`，按单元格 `s=` 索引把日期序列号与百分比显示成 `2023-01-01` / `12.50%`（支持内建 14–22/45–47/9–10 与自定义格式；1900/1904 日期系统都处理）
    - **只影响显示与导出**（导出为所见即所得）；单元格数据本体、编辑种子、写回仍是原始值，不会把 `44927` 写成日期串
    - 列宽按显示文本重算；无样式或非数字的单元格一律不改写
- **无头 JSON CLI**（`lazyxlsx --json inspect|read|check <file> [选项]`；契约见 `docs/json-schema.md`）
  - 顶层信封 `schema_version`/`command`/`file`/`data`/`error`；**stdout 只放结果、stderr 只放错误**；退出码 `0` 成功 / `1` 有 findings / `2` 参数或文件错误
  - `inspect`：表清单 + 活动表的表头检测（带置信度），只读表头区，大表亚秒级
  - `read`：`--range A1:D20`（优先）或 `--skip/--limit`（默认 50 行）、`--sheet <名或1基序号>`；给**原始值** + 真实行号 + 稀疏 `display_overrides`（numFmt 显示差异）+ `truncated`
  - `check`：与 TUI `Shift+C` 同一套规则；有 findings → 退出码 1；`notices` 放提示（如未检测到明确表头，不影响退出码）
  - 支持 `@版本`（**独立参数**）：`lazyxlsx --json read Item.xlsx @HEAD~1 --limit 5`；写成 `Item.xlsx@HEAD~1` 会当成文件名报 `not_found`
  - `blame`：「谁的锅」，按行键追溯某格的值变化链（`--sheet S --cell H5 [--key-col N] [--depth N]`；`changes` 新→旧，工作区未提交记 `sha=worktree`；不接受 `@版本`）
- **Git 历史版本查看**（`lazyxlsx <book.xlsx> @HEAD` / `@HEAD~2` / `@<提交号>`；TUI 内 `:git <版本>`）
  - 不 checkout、不动工作区：把该提交里的 xlsx 取到 `%LOCALAPPDATA%\lazyxlsx\git\<原名>@<短提交号>.xlsx` 再照常打开（排序/筛选/搜索/表体检等只读能力全可用）
  - 打开时状态栏标明版本；**保存只写到临时副本，不影响原文件**；`:git` 可连续往前翻历史
  - `--dump <book.xlsx> @HEAD` 同样可用（yazi/脚本里也能看历史版本）
  - 缓存目录可用 `LAZYXLSX_GIT_CACHE` 覆盖；错误分型：不是仓库 / 找不到版本 / 该版本里没有这个文件
- **Yazi 预览**（`lazyxlsx --dump [--skip-rows N] [--width N] <book.xlsx> [@版本]`）
  - 输出纯文本表格（不进 TUI、不打 ANSI 控制序列、不等待输入）：`Sheet: 表名 (N rows x M cols)` + 列字母表头 + 行号 + 分隔线
  - 默认 **30 个有数据的行**（整行为空的跳过，行号仍是真实行号）；列宽按内容自适应，按 `--width`（Yazi 传的是预览区宽度）贪心保留左侧列
  - 中文宽字符按显示宽度截断加 `…`，不破坏表格边界
  - **只流式读需要的前若干行**：`Item.xlsx`（77426 行 × 85 列）预览 **0.2s**（此前走全量解析约 80s）
  - yazi 插件 `xlsx.yazi` 已改为传 `--width job.area.w`，滚动走 `--skip-rows`
- **表体检**（`Shift+C` 或 `:check`；对齐 excel-cli `check`）
  - 四条规则：`blank_headers`（表头空但列里有数据）· `duplicate_headers`（表头重名，列出涉及列）· `blank_rows`（夹在数据之间的空行，连续空行合并）· `blank_columns`（整列为空）
  - 表头行数取**冻结行数**；没冻结时用 `F9` 同一套启发式检测，**检测不到明确表头就跳过表头类规则**并提示（不刷误报）
  - 结果进浮层面板：`j/k` 选择 · **`Enter` 跳到该位置**（行被筛选隐藏时会清筛选）· `y` 复制报告文本 · `Esc` 关闭；没问题时不开面板，只在状态栏汇报
  - 单次最多 200 条并标记截断；只读，不改数据
  - 无头用法：`lazyxlsx --check <book.xlsx>`（逐表打印摘要与问题清单）
- **谁的锅**（`B`；无头 `lazyxlsx --json blame <book> --sheet S --cell H5 [--key-col N] [--depth N]`）
  - 这格的值是谁改的、什么时候、从什么改成什么——用 git 历史反推（移植 NumDesTools 的归属追溯）
  - **两条路径，快的在先**：① **lua 索引**（导出产物 `Code/Assets/LuaScripts/Tables/<表>.lua.txt` 的 git 历史，`git log -G` 行级 pickaxe，覆盖全历史全分支，秒级）② **xlsx 逐版本**（兜底；lua 命中时只扫它之后的新提交，补「还没导表」的改动）。结果里每条都标 `source`（`lua`/`xlsx`/`worktree`），`source` 字段给整体来源
  - lua 查询按 **Unity 仓 HEAD + 文件 + 行键 + 列名** 缓存到 `%LOCALAPPDATA%\lazyxlsx\git\blame\`（`LAZYXLSX_GIT_CACHE` 可覆盖）：同一格再查是秒开
  - 规则：第 2 行是字段名行、第 3 行起才是数据；列名不能为空或以 `#` 开头（`#` 备注列直接拒）；**行按「行键」跨历史跟踪**（第 2 行第一个非 `#` 字段的取值），所以中间插行/删行也能对上
  - **每条带分支名**（`git branch -a --contains`，与 NumDesTools 同口径），气泡底行也给当前分支
  - **悬浮气泡**（对齐 NumDesTools 的归属气泡）：贴在**光标格右侧**（右边放不下就改左侧 / 上移），最多约屏幕 2/5 高（3~12 行，其余 `j/k` 滚动）、不超过半屏宽；**不给背景加遮罩**，表格、工作表标签、状态栏都还看得见——不是另开一个窗口
  - `j/k` 选择 · **`Enter` 打开那一版**（取缓存副本再看当时的样子，原文件不动）· **`a` 切整行/单列** · `Esc` 关闭；每条显示 `短提交 日期 作者 旧值 → 新值`（CJK 按显示宽度截断）+ 提交标题；**工作区还没提交的改动**单独一条（黄色，标「未提交」）；来源与快捷键就地写在气泡底行
  - **整行视角**（`a`）：一次 pickaxe 顺带解析出这行**所有字段**的改动（零额外成本），按提交列出「改了 N 个字段」+ 每个字段的旧值→新值——「这行谁动过」直接看这个
  - **光标行预热**：光标在同一行停稳 2.5 秒后，后台先把这行的 lua 索引算进缓存 → 再按 `B` 基本秒开（结果只进缓存，不动界面、不抢前台 git）
  - 性能：lua 侧一次 `git log -p -G`（实测 2~4s，命中缓存后 <1s）；xlsx 侧只流式读目标表、命中行键即停；`--depth` 只约束 xlsx 侧窗口（默认 100，lua 命中时实际只扫最近 20 个提交），面板会标「更早的历史未扫」
  - 本列没改动但这一行被改过时，面板会直说「这列没被改过，但这一行在 N 个提交里改过（改的是别的列）」——不是空结果
  - `blame` 不接受 `@版本`（它本身就遍历历史）
- **列隐藏 / 重排**（视图态，不改数据、不写回）：`h` 隐藏当前列、`U` 取消全部隐藏、`<`/`>` 把当前列左移/右移一位；命令 `:hide` / `:show` / `:colmove <列> <偏移>`
  - 渲染、行内左右移动、鼠标点击、`Ctrl+E` 导出**全部遵循同一映射**（隐藏列不出现在帧里，也不出现在导出文件里）
  - 冻结列按「可见序列的前 N 列」计算；切表会复位列状态
- **工作表栈**：`F10` 或 `:sheets` 打开列表浮层（`j/k`/↑↓ 选择、`Home`/`End` 首尾、Enter 切换、Esc 取消）；`:sheet <序号|表名>` 直接切（表名精确优先，其次包含匹配，歧义会列出候选）；`:sheet close` 关闭分组等**临时表**并回到打开它的那张表
  - 列表浮层显示每张表的 `序号. 名称 行×列`，并标注 `← 当前` 与 `[临时视图]`
  - **切表会自动复位排序/筛选**（否则会按旧表的行号映射渲染新表）；搜索高亮保留，配合 `Tab` 范围开关可做跨表搜索（`n`/`N` 命中其他表时自动切表）
  - 不支持新建/删除源文件中的工作表（写回链路只做单元格定点补丁）
- **分组透视**：`Shift+F` 按当前列分组计数；`:group count|sum|min|max [值列]` 指定聚合与值列；`:group close` 关闭
  - 结果作为**只读临时表**追加到工作表列表末尾（表名 `分组:<列名>·<聚合>`，首行是 `列名 (列字母) / 聚合`），可直接用 `/` 搜索、`Ctrl+E` 导出
  - 空键归入 `(空)`；`sum/min/max` 跳过非数值单元格并在状态栏报数量；一组内没有任何数值时聚合值留空；5000 组上限截断并提示
  - 临时表**不可编辑**（`Enter` 会被拒绝并提示），避免改动被写回源文件
- **安全保存**（`:w` / `Ctrl+S`）
  - **默认时间戳另存**：写到同目录 `<原名>_YYYYMMDD_HHMMSS.xlsx`，**源文件逐字节不动**；保存后自动切到新副本继续看
  - **原地覆盖必须显式**：`:w!`、`:wq!`，或退出确认框里按 `S`（确认框 `s` 也是安全另存）
  - 同一秒内重复保存会自动加 `_2`/`_3` 后缀，**不会覆盖已有副本**；没有改动时不写盘
- **命令模式 `:`**（`:` 进入，Enter 执行，Esc 取消；未知命令与缺参都有提示）
  - `:w` 时间戳另存（原文件不动）· `:w!` 原地覆盖 · `:wq` / `:wq!` 另存/覆盖并退出 · `:q` 退出（有未保存修改时先确认）· `:q!` 放弃修改直接退出
  - `:sort [列] [asc|desc]`（省略列=当前列，省略方向=升序）· `:filter <正则>`（当前列）· `:clear`（清排序/筛选/搜索高亮）
  - `:freeze <n>` 冻结前 n 行 · `:goto A1` 地址跳转 · `:export` 导出当前视图 · `:filldown <n>` 向下批量填充 · `:header` 检测表头 / `:header apply` 检测并冻结 · `:check` 表体检 · `:git <版本>` 看历史版本 · `:help` 打开帮助
  - 上述命令都是既有能力的薄封装（例如 `:w` 与 `Ctrl+S` 走同一条保存链）
- **列宽**：`+`/`=` 加宽、`-`/`_` 收窄当前列（步长 2，范围 4–80 显示格）、`0` 恢复内容自适应；也可用鼠标**拖拽列标题右边界**（按下→拖动→松开）；手动宽度按文件写入 `settings.json`（`col_widths`，key 为 `sheet:col`）
- **导出**：`Ctrl+E` 把**当前视图**（含排序/筛选；懒加载表只含已物化行）写成 `<源文件名>.view.tsv`，并同时复制到剪贴板；状态栏显示行×列与字节数
  - 编码为 UTF-8 **带 BOM**，Excel 双击打开中文不乱码；单元格内的 Tab/换行替换为空格以保证 TSV 结构
  - 无头模式：`lazyxlsx --export-view <book.xlsx> [<out.tsv>]`（省参数时写到源文件同目录的同名 `.view.tsv`），走流式读取，大表无需整体解析
- **跳转**：`g`/`G` 首/末行，`Ctrl+G` 地址跳转，`Home`/`End` 行首 / 本行最后一个非空列，`Ctrl+Home`/`Ctrl+End` 到 A1 / 表尾最后一个非空单元格，`Ctrl+←`/`Ctrl+→` 本行上一个 / 下一个非空单元格（跳过连续空格块；只扫描已加载行）
- **搜索（vim 化）**：
  - `/` 或 `Ctrl+F` 进入输入态；输入即实时显示命中数
  - `Enter` 提交：跳到光标之后的第一个命中并**退出输入态**（此后 `n`/`N` 循环）；无命中时留在输入态便于修改，`Esc` 退出输入态
  - `n` / `N`：下一个 / 上一个命中，末尾回绕
  - `Tab`（输入态内）：切换搜索范围「当前工作表 ↔ 全部工作表」；跨表命中会自动切换工作表并提示
  - 命中单元格加暗黄底色（光标高亮优先）；状态栏常显 `[搜索 /q/ N 命中]`
  - `\` 一次清除排序 / 筛选 / 搜索高亮

- **视图态排序 / 筛选**（只影响显示与移动，不改动数据，也不写入文件）：
  - `[` 按当前列升序、`]` 按当前列降序：数值感知（`2 < 9 < 10`）、类型分组恒定（数值在文本之前）、空值恒排最后、同值保持原行序
  - `|` 按当前列筛选：输入**不区分大小写正则**，`Enter` 应用 / `Esc` 取消；非法正则会提示并保留原视图
  - `\` 一次清除排序 / 筛选 / 搜索高亮
  - 筛选后视口只渲染命中行，越界行为空行；状态栏常显 `[排序 A列↑ 筛选 B列~/x/ · 可见 N 行]`
  - 排序/筛选生效时上下移动按「可视顺序」步进并跳过被筛掉的行；行号列始终显示原始数据行号
  - `Enter` 进入编辑前自动复位视图变换（编辑按数据下标定位），并在状态栏提示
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

- 展示读取：小表走 `calamine` 全量读取；大表走 `quick-xml` 流式读取（见上）
- 保存不使用 `umya-spreadsheet`
- 保存时仅补丁修改目标 worksheet XML，其他 ZIP entry 走 raw-copy
- 编辑文本写为 `inlineStr`，数字写 `<v>`
- 未编辑公式单元格保留 `<f>`，不做公式计算/转换
- 显示层限制：流式读取下「按样式格式化」的数值（如日期）显示为原始数值；编辑与保存不受影响

## dump 模式

- `lazyxlsx --dump <path>`：打印工作簿文本预览后退出
- `lazyxlsx --dump --skip-rows <n> <path>`：从数据行偏移 `n` 后打印预览
- 不进入终端 raw mode，不切换 alternate screen

## 定位 / 搜索联动（T4.2，供 Scanner、脚本、AI 调用）

- `lazyxlsx <path> --goto "表名!A1"`：打开后把光标定位到该格（省略表名 = 当前表；支持 `'带空格 表名'!A1` 与 1 基序号 `2!A1`）
  - 地址越界会夹到表内；表名不存在 / 地址非法 → **退出码 2** + 人话错误（不会进 TUI）
  - 表名支持中文；可配 `@版本`（`lazyxlsx <path> @HEAD --goto "表名!A1"`）
- `lazyxlsx <path> --find "文本"`：**字面**匹配（非正则，大小写不敏感），跳到第一处命中并保留高亮
  - 懒加载表在打开瞬间还没有行数据 → 登记为**延迟搜索**，等后台行加载完成后自动定位；找不到时状态栏说明「只搜索了已加载的工作表」
- 实测：`Item.xlsx --goto 2!C5` 切表+定位 <2ms；11 个测试覆盖参数解析、表名/序号/引号、越界夹取、错误退出码、字面匹配与延迟搜索
- `lazyxlsx --help` 打印完整用法（退出码 0）；未知参数退出码 2
- Scanner 侧的接入方式见 `docs/scanner-integration.md`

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

- 公式计算（保留原单元格内容，不重算）
- 整行 / 整列选择
- 样式、合并单元格、图表、图片编辑
- 无头 JSON CLI（路线图 M4）
- Ribbon / Excel-DNA 集成
