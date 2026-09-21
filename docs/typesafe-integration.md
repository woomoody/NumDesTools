# TypeSafe System One 集成（v1）

> 把 AI 判断变成代码可直接消费的结构化判定（选项+概率+置信度）。
> 客户端：`NumDesTools.Core/AI/TypeSafeClient.cs`（HTTP：POST api.typesafe.ai/v1/systemone，模型 jev-latest）。

## 启用

在 `NumDesGlobalKey.json` 加：

```json
"TypeSafeApiKey": "你的 TypeSafe API Key",
"TypeSafeApiEndpoint": ""   // 可选，默认官方端点
```

**未配置 key 时所有功能自动走旧逻辑，行为与之前完全一致。**

## 已接入的 5 个判定点

| # | 场景 | 原语 | 位置 |
|---|---|---|---|
| 1 | 冲突行"保留哪边"建议 | Choice(ours/theirs/both/uncertain) | 冲突窗口：**打开即自动批量判定**，行头亮角标（AI:保留我的 85% / AI:需人工）；详情面板"AI建议"按钮也优先走 Choice |
| 2 | 校验告警后果分级 | Score(无影响→数据错误 4 级) | Scanner --validate（ValidationIssueAiGrader） |
| 3 | AI 面板意图路由 | Choice(翻译/图片/分析/对话) + confidence 门限 | AutoModelRouter.RouteAsync（正则未命中时兜底） |
| 4 | Scanner 日报预筛 | Noul(值得出摘要吗) | ReportGenerator.GenerateSummaryAsync（<0.3 跳过 LLM 调用） |
| 5 | ai_commit 类型校对 | Choice(8 种 commit 类型) | tools/lazygit/ai_commit.ps1（需环境变量 TypeSafeApiKey） |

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
var resp = await TypeSafeClient.EvaluateAsync(request, apiKey);
var pick = resp.Answers["pick"];   // pick.Choice / pick.Probabilities / pick.Confidence
```

## 注意

- 概率/置信度阈值要在实际数据上验证后再用于自动分流
- TypeSafe API 每请求可并行带多个问题（一个冲突文件的全部行=一次调用）
- key 泄漏风险同 LiteLLM key：桌面插件存本机 json，勿提交仓库
