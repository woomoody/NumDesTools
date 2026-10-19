# token-guard 计划

## 目标

在调用前拦截会浪费 token 的操作（超大文件整文件读取），做到 harness 强制，而不是靠提示词。

**当前范围：Claude Code CLI。** 先把 CLI 做到有效果，再适配其他端：
1. Claude Code CLI（当前）
2. Claude Code 桌面版（CLI 有效果后）
3. Hermes（CLI 有效果后）

Codex 无拦截点，已排除。

## 已核实的协议事实

| 项目 | Claude Code | Hermes |
|---|---|---|
| 配置位置 | `~/.claude/settings.json` 的 `hooks.PreToolUse` | `config.yaml` 顶层 `hooks:`，按事件名分组 |
| 读文件工具名 | `Read`，参数 `file_path`/`offset`/`limit` | `read_file`，参数 `path`/`offset`/`limit` |
| 命令工具名 | `Bash` | `terminal` |
| stdin | `tool_name`、`tool_input`、`session_id`、`cwd` 等 | `tool_name`、`tool_input`、`session_id`、`cwd`、`profile` 等 |
| 拒绝方式 | exit 2，原因写 stderr | exit 2（pre_tool_call 有效） |
| 出错默认 | fail-open | fail-open，`fail_closed: true` 可改 |
| 首次审批 | 无 | 需审批：TTY 提示或 `HERMES_ACCEPT_HOOKS=1` |
| 桌面版 | 文档称共用 settings.json，**未实测** | 未核实 |

## 功能命名与定位

- **用量上限**（代码 `usage_cap`）：当天用量超过 `rules.toml` 的 `daily_token_limit` 就暂停工具调用。这是**可控**功能，防止用量失控，**不是省 token 的证据**。用量取快照基线与本地账本的较大值；快照落后时以本地账本为准；快照缺失则放行。
- **守门（省 token 的来源）**：拦截超大文件的整文件读取，逼模型分段读。
- **对照（已做，结果见下）**：同一任务开/关守门各跑 N 次，记录真实 token、轮数、答案是否正确。这才是"省了多少、质量降没降"的证据。真实 token 数来源已验证：`claude -p --output-format json` 输出含 `usage.input_tokens`、`usage.output_tokens`、`usage.cache_read_input_tokens`、`usage.cache_creation_input_tokens`，另有 `num_turns`（轮数）与 `total_cost_usd`。

## 决策

- **fail-open**：守门脚本崩溃、超时、输入异常都放行，并写日志。
  理由：Claude Code 2.1.293 不支持 `onFailure: block`（需 2.1.295+），且守门卡死会影响全部工作。
- 规则放 `rules.toml`，用标准库 `tomllib` 读取（Python 3.14）。
- Hermes 审批不通过 `hooks_auto_accept` 绕过，由用户在 TTY 确认一次。

## 步骤与状态

| # | 内容 | 状态 |
|---|---|---|
| 1 | `guard.py` 核心判定（超大 Read 拦截、分段放行、fail-open） | 完成（自检通过） |
| 2 | Claude Code 接入 `settings.json`（matcher `Read`，保留 Orca hook） | 完成（已备份 `.pre-guard.bak`） |
| 3 | Hermes 适配：工具名映射 `read_file`，参数 `path`（TDD，10 个用例通过） | 完成 |
| 4 | Hermes 接入 `config.yaml` 顶层 `hooks:`（已备份 `config.yaml.pre-guard.bak`，YAML 解析通过） | 完成，首次运行需审批 |
| 5 | Claude Code 端到端验证：`claude -p` 新进程读 1000 行文件，被 `Read` 拦截（日志 10:09:59），模型改为分段读取 | 完成 |
| 6 | Claude Code 桌面版实测 | 未完成，需用户在桌面应用里操作一次 |
| 7 | Bash 绕过：`cat`/`type`/`Get-Content`（及 Hermes `terminal`）无管道整文件输出时拦截（TDD，16 个用例通过） | 完成 |
| 8 | 提交 git | 未完成，等用户确认范围后提交 |

日志隔离（TDD，18 个用例通过）：`TOKEN_GUARD_LOG` 环境变量可覆盖日志路径，测试模块默认指向临时文件，正式日志不再被测试写入。

### 已完成的提交

- `570a1d5`：四个源文件（`PLAN.md`、`guard.py`、`rules.toml`、`test_guard.py`）。仓库外的 `settings.json` 与 Hermes `config.yaml` 未入库。

### 未完成（需要用户实测，助手无法代为完成）

- **步骤 6 Claude Code 桌面版**：本轮按你的指示暂缓，改做 CLI。桌面版仍未验证。

### CLI 运行时验证（已完成）

- Read：`claude -p` 新进程读 1000 行文件，日志 `BLOCK Read`。
- Bash：修正配置缺口后（`settings.json` 的 token-guard matcher 由 `Read` 改为 `Read|Bash`，备份 `settings.json.pre-bash-guard.bak`），新进程执行 `cat` 大文件，日志 `BLOCK Bash`，模型改用 Read 分段读取。
- 缺口原因：之前只改了脚本的 Bash 判定，没把 matcher 接入 `settings.json`，导致 Bash 永远不会进入脚本。
- **Hermes 端到端**：
  - 已验证：Hermes 自带加载器能解析出该 hook（`pre_tool_call` / `read_file` / timeout 10 / fail_closed false）。
  - 未验证：运行时是否执行。需用户在 TTY 确认首次审批，然后让 Hermes 读大文件，看日志是否出现 `BLOCK read_file`。

## 验证方法

- 单元测试：`python3 -I -m unittest`（TDD，先写失败用例再实现）。
- 协议测试：模拟各 harness 的 stdin JSON，断言 exit code。
- 端到端：Claude Code 新会话读超大文件应被拦；Hermes 需用户审批后实测。

## 已知风险

1. 当前会话不会加载新 hook，端到端必须开新会话。
2. Bash `cat`、`terminal` 里的 `cat`/`sed` 可绕过 Read 守门。
3. 桌面版是否加载同一配置未验证。
4. 每次调用都启动一个 Python 进程，有启动开销。

## 对照结果（第一轮，n=3）

任务：1000 行文件，标记在第 501 行，问标记所在行的完整内容。`run_compare.py` 运行，守门关时临时移除 token-guard 条目并在结束后恢复。

| 组 | 平均 token | 平均轮数 | 正确率 | 明细（token/轮数） |
|---|---|---|---|---|
| 守门关 | 325,564 | 2.0 | 100% | 331,821/2 · 313,063/2 · 331,809/2 |
| 守门开 | 476,261 | 3.0 | 100% | 641,870/4 · 473,891/3 · 313,023/2 |

结论（只针对这一任务、n=3）：
- 守门开平均多花约 46% token，多 1 轮，**没有省 token**。
- 守门开的 3 次里，2 次被拦（日志 BLOCK Read），被拦后多 1–2 轮；1 次未被拦，结果与守门关相同。
- 当前策略（拦截整文件读取）不成立。省 token 的假设需要修正。

## 第二轮对照：建议模式（advise）

建议模式：不拦截，通过 `additionalContext` 给出分段读取建议（exit 0）。`TOKEN_GUARD_MODE=advise` 切换，settings 保持原样。

| 组 | 平均 token | 平均轮数 | 正确率 | 明细（token/轮数） |
|---|---|---|---|---|
| 守门关（基线） | 325,564 | 2.0 | 100% | 331,821/2 · 313,063/2 · 331,809/2 |
| 拦截 block | 476,261 | 3.0 | 100% | 641,870/4 · 473,891/3 · 313,023/2 |
| 建议 advise | 331,900 | 2.0 | 100% | 331,893/2 · 331,882/2 · 331,924/2 |

结论：
- 建议模式与基线几乎一致，没有省 token。
- 日志有 3 条 `ADVISE Read`，建议确实发出。
- 单次详细运行确认：模型收到建议后，`Read` 调用参数仍是 `{"file_path": ...}`，**没有 offset/limit，仍整文件读取**。建议没有改变行为。
- 结论：读文件守门（拦截或建议）在这个任务上都不省 token，拦截还更贵。

下一步：转向 Bash 输出层裁剪的对照，需要一个以命令输出为主的任务。

## 发现：前两轮实验的 prompt 设计有偏差

- 前两轮 prompt 写的是"读取文件"，相当于指定 `Read`，把模型引向整文件读取。
- 不指定工具的同一任务（"找出包含 TOKEN_ANCHOR 的那一行"），模型选 `Grep`，一次返回，没有整读。
- 因此前两轮对照测的是"指定 Read 时守门的效果"，不是"模型自然选工具时守门的效果"。
- 下一步：用不指定工具的任务重做对照；Bash 裁剪要用会产生大段命令输出的任务。

## 第三轮对照：中性 prompt（不指定工具），n=3

任务与前两轮相同，prompt 改为不指定工具。结果见 `token-guard-compare/result-round3-neutral.json`。

| 组 | 平均 token | 平均轮数 | 正确率 | 明细（token/轮数） |
|---|---|---|---|---|
| 守门关（基线） | 331,715 | 2.0 | 100% | 331,750/2 · 331,707/2 · 331,689/2 |
| 拦截 block | 473,700 | 3.0 | 100% | 473,681/3 · 473,702/3 · 473,718/3 |
| 建议 advise | 325,546 | 2.0 | 100% | 312,864/2 · 331,823/2 · 331,951/2 |

结论：
- 拦截稳定更贵（约 +43%），每次都 `BLOCK Read`，被拦后多一轮。
- 建议组三次中仅一次低于基线（312,864，约 -6%），另两次持平；日志只有 2 条 `ADVISE Read`，与 3 次运行不对应，该次低值不能归因于建议。
- 两种读文件守门在本任务上都**没有可靠省 token**。
- 下一步：设计会产生大段命令输出的任务，测 Bash 输出裁剪。

## 转向上下文：成本来源测量

任务：把 1000 行文件"原样输出全文"。3 次重复（usage 来自 API，非估算）：

| 运行 | 总 token | cache_read | 轮数 |
|---|---|---|---|
| 1 | 419,140 | 380,280 | 7 |
| 2 | 420,455 | 380,283 | 7 |
| 3 | 416,219 | 363,388 | 8 |

逐轮观察（单次）：
- 每一轮都重读全部历史（cache_read 逐轮上涨，约 88k → 96k → 100k）。
- 5 次分段 Read 结果约 1.2 万字符/次，全部留在上下文，之后每轮重复计费。
- 成本主要来自 **cache_read 的重复计费**，与轮数成正比。

结论：省 token 的可测方向是 **减少轮数** 和 **减少留在上下文里的工具结果体积**。拦截多一轮即多一次全量重读，这解释了第一轮拦截组变贵的原因。
