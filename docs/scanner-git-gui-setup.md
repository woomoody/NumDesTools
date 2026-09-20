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

## 1. 自动合并（merge driver）——让 git 自动合 xlsx

配好后，`git merge` 遇到两边改同一张表时，Scanner 会按 key 列做单元格级三方合并：
**一边改一边没改 → 自动采纳；两边改同一格子不同值 → 退出冲突流程（交给 §2 的冲突工具）**。

> ⚠️ **安装器只负责写全局 driver 注册（第 3 步）。** 下面第 1、2 步是**每个仓库**的配置，
> 安装器碰不到你的仓库，必须**手动做**。没做这两步，自动合并不会生效——
> 表现为：pull/merge 时 xlsx 直接进冲突状态，或被全局 `xlsx-manual` 占位拦下（见 §1.1）。

### 1.0 手动配置（每个仓库一次性，共 3 步）——以 `C:\M1Work\Public` 为例

```bash
cd C:\M1Work\Public

:: 第 1 步：仓库声明 xlsx 用 Scanner 合并（覆盖全局的 xlsx-manual 占位）
::   在 .gitattributes 末尾追加三行（没有该文件就新建）
::   第三行：driver 的自动合并记录文件 .xlsx-merge-log 用 union 策略（行追加永不冲突）
echo *.xlsx merge=xlsx>> .gitattributes
echo *.xls  merge=xlsx>> .gitattributes
echo .xlsx-merge-log merge=union>> .gitattributes
git add .gitattributes && git commit -m "chore: xlsx 用 Scanner 自动合并"

:: 第 2 步：仓库合并策略（git 2.54+ 的 ort 策略对二进制文件不调用 custom driver，
::          必须改 recursive 才生效——2026-09 实测）
git config merge.strategy recursive

:: 第 3 步（双击安装已自动完成；未装/重装时可手动验证）：
::   全局注册 driver。注意路径必须用正斜杠！
git config --global merge.xlsx.driver "C:/Users/<你>/AppData/Local/NumDesTools/Scanner/NumDesTools.Scanner.exe --merge-driver %O %A %B %P"
git config --global merge.xlsx.name "xlsx 三方按 key 合并 (NumDesTools Scanner)"

:: 验证：三样都齐才算配好
git check-attr merge -- Excels/Tables/Item.xlsx
::   期望输出: ... merge: xlsx   （如果是 merge: xlsx-manual → 第 1 步没生效）
git config --get merge.strategy
::   期望输出: recursive
git config --global --get merge.xlsx.driver
::   期望输出: C:/Users/.../Scanner.exe --merge-driver %O %A %B %P（正斜杠！）
```

> ⚠️ **路径必须正斜杠**：driver 命令经 POSIX shell 执行，反斜杠 `C:\Users` 会被当转义
> 吃掉，driver 静默不执行（无任何报错，表現就是"没自动合并"）。双击安装写入的值已是
> 正斜杠，如果你手动改过配置后失效，先查这里。
>
> ⚠️ **`merge.strategy=recursive` 是仓库级**配置（不加 `--global`），只影响本仓库。
> git 修复 ort 对 binary + custom driver 的支持后可去掉。

### 1.1 全局 `xlsx-manual` 占位与本配置的关系

`~/.attributes_global`（git `core.attributesfile` 指向）里有历史配置：

```gitattributes
*.xlsx merge=xlsx-manual   # 当年定的"xlsx 冲突一律人工处理"占位
```

它对应 `merge.xlsx-manual.driver=false`——**永远失败、强制人工**。
仓库 `.gitattributes` 里的 `merge=xlsx` 会**按路径优先级覆盖**它（仓库级 > 全局）。
所以第 1 步做完后，`git check-attr` 必须显示 `merge: xlsx` 而不是 `xlsx-manual`；
仍显示 xlsx-manual 说明 `.gitattributes` 没提交或路径大小写不一致。

### 1.2 SmartGit 用户注意

- SmartGit 执行 Pull(Merge) 前会**先 stash 本地未提交改动**；stash 失败（常见于文件被
  Excel 占用锁定）会直接中止整个操作，**合并根本不会开始**——先提交或关掉 Excel 再 Pull。
- SmartGit 使用的 git.exe 与命令行一致时配置通用；如果 SmartGit 内嵌了独立 git，
  到 Settings → 确认它指向 `C:\Program Files\Git\bin\git.exe`，否则全局配置不生效。

### 1.3 命令行/git bash 用户：完成 1.0 的三步即可，无额外配置。

### 懒人版汇总（新机器全流程）

```bash
# 1. 双击 Scanner.exe（或右键→打开）——安装+注册（全局 driver）
# 2. 进配置仓库，做 1.0 的第 1、2 步（仓库 .gitattributes + merge.strategy）：
cd C:\M1Work\Public
echo *.xlsx merge=xlsx> .gitattributes
echo *.xls  merge=xlsx>> .gitattributes
echo .xlsx-merge-log merge=union>> .gitattributes
git add .gitattributes && git commit -m "chore: xlsx 用 Scanner 自动合并"
git config merge.strategy recursive
# 3. 自检三件套（详见 §1.0 验证部分）：
git check-attr merge -- Excels/Tables/Item.xlsx    # 期望 merge: xlsx
git config --get merge.strategy                     # 期望 recursive
git config --global --get merge.xlsx.driver         # 期望正斜杠路径
# 4. 完事。git pull/merge 遇 xlsx 改动自动合并
```

---

## 2. 冲突解决（合并失败后的人工工具）

自动合并搞不定的（两边改同一格子），git 回退成冲突状态。此时用 Scanner 的冲突 TUI：

```bash
Scanner.exe --conflict <当前分支: ours文件> <合并基: base文件> <对方分支: theirs文件> <输出文件>
```

各 GUI 的调用方式见下表（`%X%` 指已安装 exe 的完整路径）。

### 2.1 命令行 git（含 lazygit）

无需配置——冲突发生后手动起 TUI：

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
