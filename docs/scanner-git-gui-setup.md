# xlsx 冲突/合并工具配置指南（NumDesTools Scanner）

> 目标读者：策划/程序，第一次在自己的机器上配置 xlsx 冲突解决与自动合并。
> 所有配置都指向**同一个已安装的 exe**：`%LOCALAPPDATA%\NumDesTools\Scanner\NumDesTools.Scanner.exe`。
> 用它的 `--install-merge-driver` 双击安装后，路径固定，任何 GUI 只需指向这个路径。

---

## 0. 安装（所有配置的前提）

**双击 `NumDesTools.Scanner.exe`（无参数）即可**，它做三件事：

1. 把自己拷贝到固定路径 `%LOCALAPPDATA%\NumDesTools\Scanner\`
2. 写入 git 全局配置 `merge.xlsx.driver`（xlsx 三方合并驱动）
3. 打印自检结果

更新版本 = 拿到新 exe 重新双击一次（路径不变，GUI 配置不用改）。
卸载 = `NumDesTools.Scanner.exe --uninstall-merge-driver`（加 `--purge-config` 连 git 配置一起清）。
随时检查状态 = `NumDesTools.Scanner.exe --merge-driver-status`。

其他功能（影响面分析等）不需要安装，exe 本体直接跑：

```bash
# 查一个 ID 被哪些表引用（影响面矩阵）
NumDesTools.Scanner.exe --impact 12040101

# 重建搜索索引（表改动后刷新）
NumDesTools.Scanner.exe --build-index C:\M1Work\Public\Excels
```

---

## 0.5 为什么不能用插件 xll 代替 exe（FAQ）

**Q：NumDesTools.xll 已经发到每个人 Excel 里了，git 能直接调它吗？省得再装 exe。**

不能。PE 头实测 `Characteristics=0x2022`（DLL 标志位置位）——xll 是 **DLL**，不是 exe：

1. **Windows 无法执行 DLL**。git spawn 子进程要的是带入口点的 exe；DLL 只能被宿主
   进程 `LoadLibrary` 加载——xll 的宿主是 Excel，脱离 Excel 它就是一块死数据。
2. **xll 的代码活在 Excel 进程里**（C API/COM/RTD 全是进程内调用）。而 git merge driver
   需要：独立进程启动 → 读三个文件参数 → stdout 输出结果 → 退出码回报。两个运行时世界。
3. 反过来同理：Scanner.exe 的合并/影响面逻辑**不依赖 Excel**，所以它能被 git、lazygit、
   CI 任意调用——这正是拆成 exe 的原因。

所以形态分工是：**xll 管 Excel 里的功能（ribbon/UDF/冲突GUI入口），exe 管 Excel 外的
（git 合并/CLI 查询）**。exe 双击即装（§0），后续更新只是覆盖一个文件。

---

## 1. 冲突自动解决（主推方案：--auto-resolve）

**两条路线怎么选**：

| | 路线 A：`--auto-resolve`（本节，推荐） | 路线 B：merge driver（§附录） |
|---|---|---|
| 原理 | 冲突照旧产生（git 原生标注），事后一键解决 | 合并过程中直接拦掉可解的 |
| 需要 .gitattributes / hook | 不需要（hook 可选） | 需要 |
| 冲突文件可见性 | git 原生 UU/红感叹号 | 部分文件被静默合并 |
| 与插件冲突窗口一致性 | 同源（BatchAutoResolve） | 独立实现 |

**机制**：xlsx 是二进制，git merge/pull 时照旧产生冲突（SmartGit 红感叹号 / `git status` UU）——
这是 git 原生标注，哪个文件冲突一目了然。然后运行一次：

```bash
Scanner.exe --auto-resolve
```

Scanner 对每个冲突的 xlsx 做**三方语义合并**（与 Excel 插件里「一键自动解决」同一套逻辑）：

- **能自动解决的**（每处差异只有一边改过）→ 直接写回合并结果 + `git add`，
  commit message 自动带一行 `解决冲突（NumDesTools）: <文件名>`
- **有真冲突的**（同一格子两边都改了）→ **弹出 WPF 冲突窗口**逐格人工选择
  （窗口里也有"一键"处理剩余可预选的格子）

结果汇总：`自动解决 N，人工待处理 M`。解决完自己 commit 即可。

### 1.0 手动使用（一次都不用配置）

pull 后发现有冲突，随时手动跑：

```bash
cd C:\M1Work\Public
Scanner.exe --auto-resolve          # 交互式：自动解决 + 弹窗人工
Scanner.exe --auto-resolve --quiet  # 静默：只自动解决，真冲突列出来不弹窗
```

### 1.1 自动触发（post-merge hook，可选）

想让 pull 后**自动**跑一遍，在仓库里装 post-merge hook（每个 clone 一次）：

```bash
cd C:\M1Work\Public
cat > .git/hooks/post-merge <<'EOF'
#!/bin/sh
"C:/Users/cent/AppData/Local/NumDesTools/Scanner/NumDesTools.Scanner.exe" --auto-resolve --quiet
EOF
```

`--quiet` 模式：能自动解的全部解决并 add；有真冲突的不弹窗（pull 是后台动作，
弹窗会打断），只把文件名列出来提醒你人工处理。

### 1.2 验证

```bash
git status --short   # UU = 冲突待处理（真冲突或还没跑 auto-resolve）
Scanner.exe --merge-driver-status
```

---

## 2. 冲突人工解决（WPF 窗口，各 GUI 统一链路）

**统一机制**：全局已注册 `git mergetool` 工具 `numdes`（= Scanner WPF 冲突窗口），并设为默认
（`git config --global merge.tool numdes`）。任何 GUI 里对冲突文件触发"解决冲突/mergetool"
都会弹同一个 Scanner WPF 窗口。各 GUI 入口见下。

自动合并搞不定的（两边改同一格子），git 回退成冲突状态。此时用 Scanner 的冲突 TUI：

```bash
Scanner.exe --conflict <当前分支: ours文件> <合并基: base文件> <对方分支: theirs文件> <输出文件>
```

各 GUI 的调用方式见下表（`%X%` 指已安装 exe 的完整路径）。

### 2.1 命令行 git（含 lazygit）

**lazygit**：冲突文件上按 `M`（git mergetool）→ 直接弹 Scanner WPF 窗口
（依赖全局 `merge.tool=numdes`，已配置）。解决完窗口关闭，lazygit 刷新即绿色。

**命令行**：冲突后 `git mergetool` 一条命令。

手动三步（不依赖任何配置时）：

```bash
# 从 git 取三个版本
git show :1:Tables/Item.xlsx > %TEMP%\base.xlsx   # 共同祖先
git show :2:Tables/Item.xlsx > %TEMP%\ours.xlsx   # 我这边
git show :3:Tables/Item.xlsx > %TEMP%\theirs.xlsx # 对方
%X% --conflict %TEMP%\ours.xlsx %TEMP%\base.xlsx %TEMP%\theirs.xlsx Tables/Item.xlsx
git add Tables/Item.xlsx
```

lazygit 用户可用自定义命令（`%LOCALAPPDATA%\lazygit\config.yml`）：

```yaml
customCommands:
  - key: '<c-x>'
    context: 'files'
    command: 'C:\Users\<你>\AppData\Local\NumDesTools\Scanner\NumDesTools.Scanner.exe --conflict-tui "{{.SelectedFile.Name}}"'
    description: 'xlsx 冲突解决 (NumDesTools)'
```

> 注：`--conflict-tui` 自动从 git 取三版并回写，是上面手动流程的封装（若你的版本还没有该子命令，用 §2.1 手动三步）。

### 2.2 TortoiseGit

右键仓库 → **Settings → Diff/Merge Tools**：

| 项 | 值 |
|---|---|
| Extension | `.xlsx` |
| Diff Viewer | External，路径 `%X%`，参数 `--diff "%base" "%mine"` |
| Merge Tool | External，路径 `%X%`，参数 `--conflict "%base" "%mine" "%theirs" "%merged"` |

（TortoiseGit 变量名：`%base`=祖先、`%mine`=本地、`%theirs`=对方、`%merged`=输出。）

### 2.3 VS Code

VS Code 内置 merge editor 不识别 xlsx。冲突时用命令面板执行外部工具：
装 **External Diff/Merge** 类扩展，或直接在终端跑 §2.1 的手动三步。
（VS Code 的 `git.mergeEditor` 对 xlsx 无效，不要指望内置。）

### 2.4 SmartGit / SourceTree

两者都已配置过 **xlsx diff 预览**（`~/.attributes_global` 里有 `*.xlsx diff=xlsx`，
走 `xlsx_textconv.py`，diff 视图直接可读表格内容）——这部分**保持现状即可**。

冲突合并（实际验证过的两条路径，二选一）：

**路径 A：git mergetool 注册（推荐，配置一次到处生效）**

冲突发生时 GUI 调 `git mergetool`，git 按 `.gitattributes`/config 找工具。
全局已注册（`~/.gitconfig`）：

```bash
[merge "xlsx-manual"]
	# 占位：没有安装 Scanner 的机器，xlsx 冲突一律人工
[mergetool "numdes"]
	name = NumDesTools xlsx 冲突解决（WPF）
	cmd = "C:/Users/cent/AppData/Local/NumDesTools/ConflictTool/NumDesTools.Scanner.exe" --conflict-gui "$LOCAL" "$REMOTE" "$BASE" --merged "$MERGED"
	trustexitcode = true
	keepbackup = false
```

命令行冲突时执行 `git mergetool --tool=numdes` 即弹 Scanner 的 WPF 三方对比窗口。
SourceTree 中要让它生效：**Tools → Options → Diff → 合并工具下拉选 `numdes`**
（当前选的是 SystemDefault，指向第三方 xlCompare 的 diff 脚本，见路径 B）。

**路径 B：SourceTree 直接改配置文件（当前机器的历史配置）**

SourceTree 的"合并工具"读写的就是全局 git config：

```bash
# 查当前（示例：曾指向 xlCompare 的 diff 脚本——只有两参数，不是合并工具）
git config --global --get mergetool.sourcetree.cmd

# 改成 Scanner 冲突 GUI（$LOCAL=我方 $REMOTE=对方 $BASE=祖先 $MERGED=输出）
git config --global mergetool.sourcetree.cmd '"C:/Users/cent/AppData/Local/NumDesTools/ConflictTool/NumDesTools.Scanner.exe" --conflict-gui "$LOCAL" "$REMOTE" "$BASE" --merged "$MERGED"'
git config --global mergetool.sourcetree.trustexitcode true
git config --global mergetool.sourcetree.keepbackup false
```

改完重启 SourceTree，Options → Diff 里合并工具会显示新命令。
**注意**：SourceTree Pull 前会先 stash 本地改动；xlsx 被 Excel 占用时 stash 失败，
Pull 直接中止（表现为 `stash failed`，合并根本不会开始）——先提交或关闭 Excel。

**路径 C：SmartGit** → Preferences → Tools → Conflict Solvers：

| 项 | 值 |
|---|---|
| File Pattern | `*.xlsx` |
| Command | `%X%` |
| Arguments | `--conflict-gui "${leftFile}" "${rightFile}" "${baseFile}"` |

### 2.5 Fork

Fork 用**自带的内置 git**（`%LOCALAPPDATA%\Fork\gitInstance\<版本>\`，当前 2.50.1），
但读的全局 `~/.gitconfig` 与系统一致，`mergetool` 配置通用。

GUI 配置：Preferences → **Integration** → External Merge Tools → 点 `+` 添加：

| 项 | 值 |
|---|---|
| Name | `NumDesTools Scanner` |
| Path | `C:\Users\cent\AppData\Local\NumDesTools\ConflictTool\NumDesTools.Scanner.exe` |
| Arguments | `--conflict-gui "$LOCAL" "$REMOTE" "$BASE" --merged "$MERGED"` |

添加后在冲突文件的 merge 视图右上角工具下拉里选它。
Fork 的工具列表还有内置预设（VS Code / Beyond Compare 等），都只适合文本文件，
xlsx 不要选它们。

> Fork 自带 git 版本（2.50.1）与系统 git（2.54）是**两个独立实例**；
> `merge.strategy=recursive` 仓库配置对两者都生效，但 Driver 注册（全局 config）也通用。

### 2.6 GitKraken / Tower

支持 per-extension external merge tool，模板同 Fork：
GitKraken 用 `$BASE/$OURS/$THEIRS/$MERGED`，Arguments：
`--conflict-gui "$OURS" "$THEIRS" "$BASE" --merged "$MERGED"`。

---

## 3. 变量名对照表（配 GUI 时抄这张）

**Scanner `--conflict-gui` 参数顺序：`<ours> <theirs> [base] --merged <output>`**
（ours 第 1、theirs 第 2、base 第 3 可选、输出用 `--merged` 指定）

| GUI | 我方(ours) | 对方(theirs) | 祖先(base) | 输出 |
|---|---|---|---|---|
| git mergetool 惯例 | `$LOCAL` | `$REMOTE` | `$BASE` | `$MERGED` |
| TortoiseGit | `%mine` | `%theirs` | `%base` | `%merged` |
| SourceTree | `$LOCAL` | `$REMOTE` | `$BASE` | `$MERGED` |
| Fork | `$LOCAL` | `$REMOTE` | `$BASE` | `$MERGED` |
| GitKraken | `$OURS` | `$THEIRS` | `$BASE` | `$MERGED` |
| SmartGit | `${leftFile}` | `${rightFile}` | `${baseFile}` | —（原位写回） |

---

## 4. 故障排查

| 症状 | 原因 | 处理 |
|---|---|---|
| merge 时 xlsx 直接冲突，没走自动合并 | git 2.54+ ort 策略跳过 binary driver | `git config merge.strategy recursive`（仓库级） |
| `.gitattributes` 写了但没生效 | 文件里有引号/编码问题；或写在错误层级被覆盖 | `git check-attr -a -- Tables/Item.xlsx` 查实际生效值 |
| driver 执行了但退出码 1 | 两边改了同一格子（真冲突），走人工工具 | 正常行为，见 §2 |
| key 列缺失或三方不一致 | 表头 row2 没有 id 列 / 三方表结构漂移 | 该表用 §2 人工解决；长期修表头 |
| GUI 里点了没反应 | 路径含空格没加引号；GUI 变量名写错 | 对照 §3 表；路径一律加引号 |
| 双击安装没反应 | exe 被杀软拦截 | 检查 `%LOCALAPPDATA%\NumDesTools\Scanner\` 是否生成，`--merge-driver-status` 自检 |

---

## 5. 更新与卸载

```bash
# 更新：覆盖双击即可（固定路径不变）
NumDesTools.Scanner.exe

# 查当前安装状态
NumDesTools.Scanner.exe --merge-driver-status

# 卸载 exe（git 配置保留）
NumDesTools.Scanner.exe --uninstall-merge-driver
# 连 git 全局配置一起清
NumDesTools.Scanner.exe --uninstall-merge-driver --purge-config
```

---

*本文档随 NumDesTools 仓库维护；scanner 行为如有变更请同步更新 §0/§2。*

---

## 附录 A：merge driver 路线（可选，进阶）

不想"事后解决"、想让 `git merge` 过程中**直接把可解的 xlsx 合掉**的机器可配这条路线。
前提：双击安装 Scanner（全局 driver 注册）+ 仓库侧两步：

```bash
cd 仓库根
echo *.xlsx merge=xlsx>> .gitattributes
echo *.xls  merge=xlsx>> .gitattributes
git add .gitattributes && git commit -m "chore: xlsx 用 Scanner 自动合并"
git config merge.strategy recursive   # git 2.54 ort 不调 binary driver，必须 recursive
```

- driver 路径**必须正斜杠**（`C:/Users/...`），反斜杠会被 POSIX shell 吃掉导致静默失效
- 未装 Scanner 的同事 pull 不受影响（git 静默回退 binary 冲突，行为同现状）
- 兼容性说明：driver 的自动解决与 `--auto-resolve` 同一套三方语义，两边可共存
  （driver 拦下可解的；剩余真冲突走 §2 人工流程）

