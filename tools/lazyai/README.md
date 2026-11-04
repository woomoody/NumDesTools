# lazyai

本地 AI 项目索引管理器。它管理**人工确认**的项目路径、简述与标签；不会递归扫描硬盘，也不会自动改写 Hermes 的内部记忆文件。

## 默认数据位置

`%USERPROFILE%\.hermes\ai-projects.json`。如果设置 `HERMES_HOME`，数据放在该目录下；`LAZYAI_REGISTRY` 可指定其他 JSON 文件。

## 命令

```text
lazyai list [--json]
lazyai show <id>
lazyai add --name NAME --path PATH --summary TEXT [--id ID] [--tag TAG[,TAG...]] [--status active|archived]
lazyai update <id> [--name NAME] [--path PATH] [--summary TEXT] [--tag TAG[,TAG...]] [--status STATUS]
lazyai remove <id> --yes
lazyai check
lazyai memory
lazyai export-memory [--out PATH]
lazyai init
```

示例：

```powershell
lazyai add --name "CCGK" --path "C:\Users\cent\CCGK" --summary "AI 辅助的 Godot 2D 项目与键盘世界素材管线" --tag game,ai-art
lazyai update ccgk --summary "更新后的项目摘要"
lazyai check
lazyai export-memory
```

`lazyai memory` 在终端打印当前未归档项目的 Markdown 摘要；`lazyai export-memory` 默认写到索引旁的 `ai-projects-memory.md`。审核摘要后，让 Hermes 调用其内置 `memory` 工具同步必要的短摘要/索引路径；该工具不应绕过 Hermes 直接改写 `MEMORY.md`。完整项目清单长期保存在 JSON 索引，避免塞满 2,200 字符的常驻记忆。

`check` 只检查已登记路径是否存在，不遍历任何盘符。外部 HTTP(S) 项目链接按远程条目处理。
