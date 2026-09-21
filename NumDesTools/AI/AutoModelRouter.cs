using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;

using NumDesTools.Config;

namespace NumDesTools.AI;

public static class AutoModelRouter
{
    public const string AutoModelName = "🤖 自动";

    public static readonly string[] DefaultModelList =
    {
        AutoModelName,
        "claude-sonnet-5",
        "claude-opus-4-8",
        "deepseek-v4-flash",
        "gemini-3.1-flash-image-preview",
        "gpt-5.5",
        "kimi-k2.6",
    };

    private static readonly (Regex Pattern, string Model, string Reason)[] _rules =
    [
        (
            new Regex(@"翻译|translate|英文|中文互转", RegexOptions.IgnoreCase | RegexOptions.Compiled),
            "deepseek-v4-flash",
            "翻译任务"
        ),
        (
            new Regex(@"生成图片|画.{0,4}图|图片", RegexOptions.IgnoreCase | RegexOptions.Compiled),
            "gemini-3.1-flash-image-preview",
            "图片生成"
        ),
        (
            new Regex(
                @"设计.{0,4}系统|架构.{0,4}方案|留存.{0,4}分析|数值.{0,4}系统|前提.{0,4}矛盾",
                RegexOptions.IgnoreCase | RegexOptions.Compiled
            ),
            "claude-opus-4-8",
            "复杂推理/架构设计"
        ),
        (
            new Regex(
                @"代码|编程|C#|Python|Lua|脚本|算法|重构",
                RegexOptions.IgnoreCase | RegexOptions.Compiled
            ),
            "claude-sonnet-5",
            "代码任务"
        ),
        (
            new Regex(@"分析|统计|汇总|趋势|对比|报告", RegexOptions.IgnoreCase | RegexOptions.Compiled),
            "deepseek-v4-flash",
            "数据分析"
        ),
        (
            new Regex(
                @"Excel.{0,4}操作|读取|写入|公式|单元格",
                RegexOptions.IgnoreCase | RegexOptions.Compiled
            ),
            "deepseek-v4-flash",
            "Excel操作"
        ),
    ];

    public static (string Model, string Reason) Route(string input)
    {
        foreach (var (pattern, model, reason) in _rules)
        {
            if (pattern.IsMatch(input))
                return (model, reason);
        }

        // 正则未命中 → TypeSafe 语义路由兜底（未启用/失败则走默认模型，行为与旧版一致）
        return ("deepseek-v4-flash", "通用任务");
    }

    /// <summary>
    /// 语义路由（异步）：先走同步正则；未命中且 TypeSafe 已启用时，
    /// 用 Choice 判定意图（翻译/图片/分析/通用），confidence 高才采纳，否则默认模型。
    /// </summary>
    public static async Task<(string Model, string Reason)> RouteAsync(
        string input, CancellationToken ct = default)
    {
        var (fastModel, fastReason) = Route(input);
        if (fastReason != "通用任务")
            return (fastModel, fastReason);

        if (!TypeSafeConfig.Enabled)
            return ("deepseek-v4-flash", "通用任务");

        try
        {
            var request = new TypeSafeClient.TypeSafeRequest
            {
                State = input,
                Questions =
                {
                    ["intent"] = new TypeSafeClient.TypeSafeQuestion
                    {
                        Type = "choice",
                        Options = ["翻译", "图片生成", "数据分析", "通用对话"],
                        Instructions = new
                        {
                            说明 = "用户在 Excel AI 助手里输入的一句话。判断意图类别：" +
                                  "翻译=中英互译；图片生成=要求画图/生成图片；" +
                                  "数据分析=要求统计/对比/汇总配置数据；其余=通用对话。",
                        },
                    },
                },
            };
            var resp = await TypeSafeClient.EvaluateAsync(request, TypeSafeConfig.ApiKey, TypeSafeConfig.Endpoint, ct);
            var a = resp.Answers["intent"];
            var model = a.Choice switch
            {
                "翻译" => "deepseek-v4-flash",
                "图片生成" => "gemini-3.1-flash-image-preview",
                "数据分析" => "deepseek-v4-flash",
                _ => "deepseek-v4-flash",
            };
            if ((a.Confidence ?? 0) < 0.5)
                return ("deepseek-v4-flash", "通用任务");
            return (model, $"语义路由({a.Choice}, {a.Confidence:P0})");
        }
        catch
        {
            return ("deepseek-v4-flash", "通用任务");
        }
    }
}
