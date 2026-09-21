# 结构化判定集成（TypeSafe 理念 × 已有 LiteLLM 引擎）

> 把 AI 判断变成代码可直接消费的结构化判定（选项+概率+置信度）。
> **理念**来自 TypeSafe System One（类型化问题：Choice/Score/Noul），
> **引擎**复用用户已有的 LiteLLM 网关（deepseek-v4-flash + JSON 输出）——
> **分发用户零新增账号**，配好自己的 LLM key 即可用。
>
> 客户端：`NumDesTools.Core/AI/TypeSafeClient.cs`
> （组装判定 prompt → chat/completions → 强制 JSON 回包 → TypedAnswer）

## 启用

**默认即启用**：自动复用 `NumDesGlobalKey.json` 里已有的 `Llm.ApiKey` / `Llm.ApiUrl`。

可选覆盖（如指向真正的 TypeSafe API）：

```json
"TypeSafeApiKey": "…",        // 默认用 Llm.ApiKey
"TypeSafeApiEndpoint": "…"    // 默认用 Llm.ApiUrl
```

**判定引擎未配置（无 LLM key）时所有功能自动走旧逻辑，行为与之前完全一致。**

## 已接入的 5 个判定点

| # | 场景 | 判定类型 | 位置 |
|---|---|---|---|
| 1 | 冲突行"保留哪边"建议 | Choice(ours/theirs/both/uncertain) | 冲突窗口：**打开即自动批量判定**，行头亮角标（AI:保留我的 85% / AI:需人工）；详情面板"AI建议"按钮也优先走 Choice |
| 2 | 校验告警后果分级 | Score(无影响→数据错误 4 级) | Scanner --validate（ValidationIssueAiGrader） |
| 3 | AI 面板意图路由 | Choice(翻译/图片/分析/对话) + confidence 门限 | AutoModelRouter.RouteAsync（正则未命中时兜底） |
| 4 | Scanner 日报预筛 | Noul(值得出摘要吗) | ReportGenerator.GenerateSummaryAsync（<0.3 跳过 LLM 调用） |
| 5 | ai_commit 类型校对 | Choice(8 种 commit 类型) | tools/lazygit/ai_commit.ps1（复用 LITELLM_URL/LITELLM_KEY） |

## C# 用法示例

```csharp
var request = new TypeSafeClient.TypeSafeRequest
{
    State = new { ours = "A名", theirs = "B名", column = "name" },
    Questions =
    {
        ["pick"] = new TypeSafeClient.TypeSafeQuestion
        {
            Type = "choice",
            Options = ["ours", "theirs", "both", "uncertain"],
            Instructions = new { 问题 = "配置合并冲突，该保留哪边？参考 `state`。" },
        },
    },
};
var resp = await TypeSafeClient.EvaluateAsync(request, apiKey, endpoint);
var pick = resp.Answers["pick"];   // pick.Choice / pick.Probabilities / pick.Confidence
```

## 判定 prompt 契约

客户端把 state + questions 序列化进判定 prompt，要求只回 JSON：

```json
{ "<question_id>": { "choice": "…", "probabilities": {"…": 0..1}, "confidence": 0..1, "score": 数值, "noul": 0..1 } }
```

- choice：必须是 options 之一；probabilities 覆盖全部选项
- noul：命题成立概率；score：按 criteria 打分
- JSON 坏/缺答 → 抛异常 → **上层全部有降级路径**（继续旧逻辑/继续摘要/不修正类型）

## 注意

- 概率/置信度阈值要在实际数据上验证后再用于自动分流（deepseek 判定的校准度弱于专用 System One 模型，阈值宜宽松）
- 一次判定请求的全部问题共享一次生成，行数多时按批拆分（建议 50 行/批）
- 判定调用 temperature=0 + response_format=json_object，保证结构稳定
