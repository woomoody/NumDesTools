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

## 1. 自动合并（merge driver）——让 git 自动合 xlsx

配好后，`git merge` 遇到两边改同一张表时，Scanner 会按 key 列做单元格级三方合并：
**一边改一边没改 → 自动采纳；两边改同一格子不同值 → 退出冲突流程（交给 §2 的冲突工具）**。

### 仓库侧（每人一次性，或随仓库分发）

M1Work 配置仓库根目录的 `.gitattributes` 加两行：

```gitattributes
*.xlsx merge=xlsx
*.xls  merge=xlsx
```

并提交进仓库。再执行一条（**仓库级**配置，每个 clone 一次）：

```bash
git config merge.strategy recursive
```

> ⚠️ **为什么需要 merge.strategy=recursive**：git 2.54+ 默认的 ort 策略对二进制文件
> **不调用** custom merge driver（2026-09 实测）；recursive 策略会正常调用。
> 该配置只影响本仓库，其他仓库不受影响。等 ort 修复后可去掉。

### 命令行/git bash 用户：完成上面两步即可，无额外配置。

安装器已写好全局 driver 配置（等效于手动执行）：

```bash
git config --global merge.xlsx.driver "C:\Users\<你>\AppData\Local\NumDesTools\Scanner\NumDesTools.Scanner.exe --merge-driver %O %A %B %P"
git config --global merge.xlsx.name "xlsx 三方按 key 合并 (NumDesTools Scanner)"
```

### 懒人版汇总（新机器全流程）

```bash
# 1. 双击 Scanner.exe（或右键→打开）——安装+注册
# 2. 进配置仓库：
cd C:\M1Work\Public
echo *.xlsx merge=xlsx> .gitattributes
echo *.xls  merge=xlsx>> .gitattributes
git add .gitattributes && git commit -m "chore: xlsx 用 Scanner 自动合并"
git config merge.strategy recursive
# 3. 完事。git pull/merge 遇 xlsx 改动自动合并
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

冲突合并：SmartGit → Preferences → **Tools → Conflict Solvers**：

| 项 | 值 |
|---|---|
| File Pattern | `*.xlsx` |
| Command | `%X%` |
| Arguments | `--conflict "${leftFile}" "${baseFile}" "${rightFile}" "${outputFile}"` |

SourceTree → Tools → Options → **Diff** → External Merge Tool：

| 项 | 值 |
|---|---|
| Merge Command | `%X%` |
| Arguments | `--conflict "$BASE" "$LOCAL" "$REMOTE" "$MERGED"` |

### 2.5 Fork / GitKraken / Tower

均支持 per-extension external merge tool，模板相同，变量名各自文档为准：
Fork 用 `$BASE/$LOCAL/$REMOTE/$MERGED`；GitKraken 用 `$BASE/$OURS/$THEIRS/$MERGED`。
Arguments 统一格式：`--conflict <base> <ours/LOCAL> <theirs/REMOTE> <merged/输出>`。

---

## 3. 变量名对照表（配 GUI 时抄这张）

| GUI | 祖先 | 我方 | 对方 | 输出 |
|---|---|---|---|---|
| Scanner 参数顺序 | 第2个 | 第1个 | 第3个 | 第4个 |
| TortoiseGit | `%base` | `%mine` | `%theirs` | `%merged` |
| SourceTree | `$BASE` | `$LOCAL` | `$REMOTE` | `$MERGED` |
| Fork | `$BASE` | `$LOCAL` | `$REMOTE` | `$MERGED` |
| GitKraken | `$BASE` | `$OURS` | `$THEIRS` | `$MERGED` |
| SmartGit | `${baseFile}` | `${leftFile}` | `${rightFile}` | `${outputFile}` |

Scanner 参数固定顺序：`--conflict <ours> <base> <theirs> <output>`（ours 永远第一）。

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
