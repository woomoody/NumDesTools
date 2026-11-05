using NumDesTools.AI;

namespace NumDesTools.Scanner;

/// <summary>
/// 校验告警的 AI 二次分级（TypeSafe Score）。
/// L1/L2 校验按硬规则产出 Severity（Error/Warning/Info），但同一级内实际影响差异巨大
/// （如引用断裂：真悬空 vs 备注/类型变更导致的误报）。用 Score 把每条 Warning/Info
/// 按"实际后果"重打分，代码按分数重排/折叠/升级。
/// </summary>
public static class ValidationIssueAiGrader
{
    /// <summary>Score 等级（有序，值=概率加权位置）。</summary>
    public static readonly string[] ImpactLevels =
    [
        "无影响：仅注释/展示类差异，不影响游戏运行",
        "轻微：显示类异常（文案/图标错误），不影响逻辑",
        "功能：逻辑取值错误（引用到错误配置），玩家可感知",
        "数据：结构性错误（表关联断裂/必填缺失），导表或运行会出错",
    ];

    public sealed record GradedIssue(ValidationIssue Issue, double ImpactScore, double Confidence);

    /// <summary>批量分级。只处理 Warning/Info（Error 本身已阻塞，无需再判）。</summary>
    public static async Task<List<GradedIssue>> GradeAsync(
        IEnumerable<ValidationIssue> issues,
        string apiKey,
        string? endpoint = null,
        CancellationToken ct = default)
    {
        if (!AiFeatureAvailability.IsEnabled)
            return [];
        var targets = issues.Where(i => i.Level != Severity.Error).ToList();
        if (targets.Count == 0)
            return [];

        var stateRows = targets.Select((i, idx) => new
        {
            idx,
            layer = i.Layer,
            file = i.ExcelFile,
            message = i.Message,
        }).ToList();

        var questions = stateRows.ToDictionary(
            r => IssueId(r.idx),
            r => new TypeSafeClient.TypeSafeQuestion
            {
                Type = "score",
                Instructions = new
                {
                    说明 = "这是游戏配置表校验系统的一条告警。评估它若不处理，实际会造成什么后果。" +
                          "按 levels 描述的严重程度打分。",
                    告警 = $"`state.issues[{r.idx}]`",
                },
                Criteria = ImpactLevels,
            });

        var request = new TypeSafeClient.TypeSafeRequest
        {
            State = new { issues = stateRows },
            Questions = questions,
        };

        var resp = await TypeSafeClient.EvaluateAsync(request, apiKey, endpoint, ct);

        var result = new List<GradedIssue>();
        foreach (var r in stateRows)
        {
            if (resp.Answers.TryGetValue(IssueId(r.idx), out var a) && a.Score.HasValue)
                result.Add(new GradedIssue(targets[r.idx], a.Score.Value, a.Confidence ?? 0));
        }
        return result;
    }

    private static string IssueId(int idx) => $"issue_{idx}";
}
