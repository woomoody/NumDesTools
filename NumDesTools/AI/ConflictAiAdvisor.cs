using System.Text.Json;
using System.Threading;
using System.Threading.Tasks;
using NumDesTools.ConflictResolver;

namespace NumDesTools.AI;

/// <summary>
/// 冲突行 AI 建议器（TypeSafe Choice 批量判定）。
/// 对冲突文件的全部 Modified 行，一次请求并行判定"该保留哪边"，
/// 返回结构化建议（选项+概率+置信度），替代逐行自由文本 LLM 调用。
/// </summary>
public static class ConflictAiAdvisor
{
    public sealed record RowAdvice(
        string SheetName,
        string RowKey,
        string Choice,          // ours | theirs | both | uncertain
        double Probability,     // 所选选项的概率
        double Confidence);

    private static readonly string[] Options = ["ours", "theirs", "both", "uncertain"];

    public static async Task<List<RowAdvice>> AdviseAsync(
        IReadOnlyList<RowConflict> rows,
        string apiKey,
        string? endpoint = null,
        CancellationToken ct = default)
    {
        // state = 行数组；questions = 每行一个 Choice（id 为 sheet/key 的短哈希）
        var stateRows = rows
            .Select((r, i) => new
            {
                idx = i,
                sheet = r.SheetName,
                rowKey = r.RowKey,
                cells = r.Cells.Select(c => new
                {
                    column = c.ColName,
                    ours = c.OursValue?.ToString() ?? "",
                    theirs = c.TheirsValue?.ToString() ?? "",
                }).ToList(),
            })
            .ToList();

        var questions = new Dictionary<string, TypeSafeClient.TypeSafeQuestion>();
        foreach (var r in stateRows)
        {
            questions[Qid(r.idx)] = new TypeSafeClient.TypeSafeQuestion
            {
                Type = "choice",
                Options = Options,
                Instructions = new
                {
                    说明 = "游戏配置表合并冲突：某行的若干格子，我方(ours)与对方(theirs)改成了不同的值。" +
                          "判断该保留哪边。两边互补（各自加了不同内容）选 both；无法判断选 uncertain。",
                    本行 = $"`state.rows[{r.idx}]`",
                },
            };
        }

        var request = new TypeSafeClient.TypeSafeRequest
        {
            State = new { rows = stateRows },
            Questions = questions,
        };

        var resp = await TypeSafeClient.EvaluateAsync(request, apiKey, endpoint, ct);

        var result = new List<RowAdvice>();
        foreach (var r in stateRows)
        {
            if (resp.Answers.TryGetValue(Qid(r.idx), out var a)
                && a.Choice != null && a.Probabilities != null)
            {
                result.Add(new RowAdvice(
                    r.sheet, r.rowKey, a.Choice,
                    a.Probabilities.GetValueOrDefault(a.Choice),
                    a.Confidence ?? 0));
            }
        }
        return result;
    }

    private static string Qid(int idx) => $"row_{idx}";
}
