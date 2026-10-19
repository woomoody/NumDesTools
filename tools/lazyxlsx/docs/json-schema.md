# lazyxlsx JSON 接口 schema（v1.0）

面向 Scanner / AI / 脚本的**无头接口**，与 TUI 共用同一套读取层。

- **语义对齐、schema 自持**：顶层信封形状与退出码语义对齐 excel-cli（参考其 `inspect`/`check` 的 JSON 模式），
  但字段由本文档固化；**不承诺与 excel-cli 逐字段兼容**，也不跟随其版本漂移。
- **stdout 只放结果，stderr 只放错误**；成功时 stdout 是一段可直接 `json.parse` 的完整 JSON（无其它输出）。
- 读取只读，不改文件；支持 `@版本` 后缀看 git 历史版本（见 T4.3）。

## 信封

成功：

```json
{
  "schema_version": "1.0",
  "command": "inspect",
  "file": { "path": "C:\\...\\Item.xlsx", "format": "xlsx", "bytes": 24433999 },
  "data": { },
  "error": null
}
```

失败（该 JSON 打到 **stderr**，stdout 为空）：

```json
{
  "schema_version": "1.0",
  "command": "read",
  "file": { "path": "...", "format": "unknown", "bytes": 0 },
  "data": null,
  "error": { "code": "not_found", "message": "文件不存在：..." }
}
```

### 字段

| 字段 | 类型 | 说明 |
|---|---|---|
| `schema_version` | string | 本 schema 版本，当前 `"1.0"`；**消费者应按主版本兼容解析、忽略未知字段** |
| `command` | string | `inspect` / `read` / `check` / `blame` |
| `file.path` | string | 目标文件路径（git 版本则是取出的缓存副本路径） |
| `file.format` | string | `xlsx` / `unknown` |
| `file.bytes` | number | 文件字节数（取不到为 0） |
| `data` | object \| null | 成功时的结果；出错为 `null` |
| `error` | object \| null | 出错为 `{code, message}`，成功为 `null` |

### 退出码

| 码 | 含义 |
|---|---|
| 0 | 成功（`check` 表示没有发现任何问题） |
| 1 | 有 findings（目前只有 `check` 会返回：发现了表问题） |
| 2 | 参数/用法错误、文件不存在、不是合法工作簿、sheet 不存在、git 版本解析失败 |

错误 `code` 取值：`invalid_args` · `not_found` · `invalid_workbook` · `sheet_not_found` · `read_failed` · `git_error` · `internal`。
## 命令

命令行：`lazyxlsx --json <inspect|read|check|blame> <file.xlsx> [@版本] [选项]`

| 选项 | 适用 | 说明 |
|---|---|---|
| `--sheet <名字或序号>` | `read` / `check` | 省略 = 活动工作表 |
| `--range <A1:D20>` | `read` | 指定区域（行列都闭区间）；与 `--skip/--limit` 互斥，`--range` 优先 |
| `--skip <n>` | `read` | 从第 n 个数据行开始（0 基，按数据行计数，跳过整行为空的判断**不**做） |
| `--limit <n>` | `read` / `check` | 最多处理多少行（`read` 默认 50，`check` 默认全表） |

### `inspect`

表结构概览。不读全表（用探针 + 只读表头区），大表也是亚秒级。

```json
{ "data": {
  "active_sheet": 0,
  "sheet_count": 3,
  "sheets": [
    { "index": 0, "name": "Sheet1", "rows": 77426, "cols": 85,
      "header_rows": 4, "header_confidence": 0.79 }
  ] } }
```

- `header_rows` / `header_confidence` 只对**活动工作表**给出（与 `F9` 同一套启发式）；其它表为 `null`。
- `rows`/`cols` 来自工作簿声明的维度；实际内容可能少于此。

### `read`

按窗口读取单元格**原始值**（不套 numFmt 显示，便于脚本与写回语义一致）。

```json
{ "data": {
  "sheet": { "index": 0, "name": "Sheet1", "rows": 77426, "cols": 85 },
  "range": "A5:H9",
  "row_numbers": [5, 6, 7, 8, 9],
  "rows": [["", "11010001", "引导蘑菇1级"]],
  "display_overrides": [[4, 7, "4.37%"]],
  "truncated": false
} }
```

- `row_numbers` 是**真实行号**（1 基），与 `rows` 一一对应，因此被 `--range`/`--skip` 跳过时不会错位。
- `rows` 每行按请求的列区间给出等长数组；空单元格是 `""`。
- `display_overrides` 仅在该窗口存在 numFmt 显示差异时出现（稀疏三元组 `[行, 列, 显示文本]`，行列均 0 基）。
- `truncated` = 因为 `--limit`/表尾而没读完。

### `check`

表体检（与 TUI 的 `Shift+C` 同规则：`blank_headers`/`duplicate_headers`/`blank_rows`/`blank_columns`）。

```json
{ "data": {
  "sheet": { "index": 0, "name": "LTE【设计】", "rows": 360, "cols": 90 },
  "header_rows": 1,
  "header_confident": false,
  "summary": "共 28 个问题：空行 1 · 空列 26（未检测到明确表头，已跳过表头类规则）",
  "counts": { "blank_headers": 0, "duplicate_headers": 0, "blank_rows": 1, "blank_columns": 26 },
  "findings": [
    { "severity": "警告", "kind": "blank_columns", "row": null, "col": 7,
      "location": "H 列", "message": "整列为空（表头与数据都没有内容）" }
  ],
  "notices": ["未检测到明确表头，已按前 1 行判读并跳过表头类规则（按 F9 手动检测表头后再体检）"] } }
```

- 有 findings → **退出码 1**（信封仍打在 stdout，方便脚本一次拿全）；`findings` 为空则退出码 0。
- `notices` 是**提示**（不是问题，不影响退出码），目前只有「未检测到明确表头」这一种。
- `severity` 取值：`错误` / `警告`；`findings` 里不会出现提示级条目。


### `blame`（谁的锅）

`lazyxlsx --json blame <file.xlsx> --sheet <表名> --cell <A1> [--key-col N] [--depth N]`

追溯某个单元格的**值变化链**（移植自 NumDesTools 的「谁的锅」Phase 1）：

- 第 2 行是字段名行、第 3 行起才是数据；目标列的字段名不能为空、不能以 `#` 开头（否则 `invalid_args`）
- 行按「**行键**」跨历史跟踪 = 第 2 行里第一个非空且不以 `#` 开头的列的取值（`--key-col N` 可显式指定 1 基列号）——
  这样中间插入/删除行也能对上（不能按行号找）
- 逐提交取该表的 blob（复用 `%LOCALAPPDATA%\lazyxlsx\git` 缓存），流式读目标 sheet、**命中行键即停**；
  `--depth`（默认 100）限制扫描多少个「改动过该表」的提交；内部多取一个更旧的提交只作参照，
  所以 `--depth 1` 也能判断最新那次改动（参照版本本身不出现在 `changes` 里）
- `changes` 按**新 → 旧**排列；每条归因给**引入该值的那个提交**；工作区里还没提交的改动记为 `sha: "worktree"`
- 两条路径合并：`lua`（导出产物 `Assets/LuaScripts/Tables/<表>.lua.txt` 的 git 历史，全历史、秒级，字符串值是导出字面量即带引号）
  + `xlsx`（逐版本扫，兜底，也是最近未导表改动的权威来源）。每条带 `source`，整体在 `source` 字段里标 `lua`/`xlsx`/`lua+xlsx`
- `lua_note`：没用上 lua 索引时的原因（没找到 Unity 工程 / 没导出 / pickaxe 无命中）；`row_commits`：pickaxe 命中的「行级提交」数
  （本列没改动但这一行被改过时，用它解释「为什么这列是空的」）
- `branch`：当次追溯所在仓库的当前分支；每条 `changes` / `row_view` 也带自己的 `branch`（`git branch -a --contains`，与 NumDesTools 同口径）
- `row_view`：**整行视角**（TUI 面板里 `a` 切换）。一次 pickaxe 顺带解析这一行**所有字段**的变化，
  按提交（新 → 旧）列出 `fields`（字段名 + 旧值/新值，新增字段 `before = null`、删除字段 `after = null`）；
  lua 不可用时为空数组
- `truncated: true` 表示窗口被 `--depth` 截断、还有更早的历史没扫
- `blame` 不接受 `@版本`（它本身就遍历 git 历史）：给了只会打印一行提示，仍按当前工作区文件追溯

```json
{
  "schema_version": "1.0",
  "command": "blame",
  "file": { "path": "C:\\...\\Table.xlsx", "format": "xlsx", "bytes": 12345 },
  "data": {
    "sheet": "Sheet1", "cell": "C5", "row": 5, "col": 3,
    "column_name": "name", "key_column": "id", "row_key": "1001",
    "current": "新", "worktree_dirty": false,
    "commits_scanned": 12, "truncated": false,
    "source": "lua+xlsx", "lua_note": null, "row_commits": 7,
    "row_view": [
      { "sha": "…", "short": "…", "date": "2026-10-19 15:01:28 +0800", "author": "mona",
        "subject": "764401背包组id+飞行图标添加",
        "fields": [ { "field": "bgm", "before": null, "after": "\"lte_62006\"" } ] }
    ],
    "changes": [
      { "sha": "0123abcd...", "short": "0123abcd", "author": "tester", "date": "2026-10-18",
        "subject": "改名字", "branch": "dev/dev", "before": "旧", "after": "新", "source": "lua" }
    ]
  },
  "error": null
}
```

错误：文件不在 git 仓内 / git 命令失败 → `git_error`；目标行是表头、列名带 `#`、行键为空 → `invalid_args`。

## 消费者注意事项

1. **JSON 对象的键序不保证**（实现按字典序输出，视觉与本文档示例不同属正常）；按 key 取值，不要按下标。
2. 未知字段一律忽略，便于后续小版本增量加字段；`schema_version` 主版本变化才需要改适配。
3. 失败时 stdout 为空 —— 不要假定 stdout 一定有内容；先看退出码，再看 stderr。
4. `read` 的 `rows` 是**原始值**；要「人看到的样子」请用 `display_overrides` 或 `--dump`。
5. 大表 `read` 请用 `--range`/`--limit`：不限制时会读到你指定的行数为止（`--range` 决定上限）。

## 示例

```bash
lazyxlsx --json inspect Item.xlsx
lazyxlsx --json read ActivityClientData.xlsx --range A1:D10
lazyxlsx --json read Item.xlsx --sheet Sheet1 --skip 100 --limit 20
lazyxlsx --json check "LTE【设计】表.xlsx" --sheet "LTE【设计】"
lazyxlsx --json read Item.xlsx @HEAD~1 --limit 5     # 看历史版本（@版本 是独立参数，不能写成 Item.xlsx@HEAD~1）
lazyxlsx --json blame "FindTargetTemplateData.xlsx" --sheet Sheet1 --cell H30 --depth 50   # 谁的锅（H=findTargets 数据列）
```
