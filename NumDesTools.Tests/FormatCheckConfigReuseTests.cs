using System.Diagnostics;
using NumDesTools.Config;
using Xunit.Abstractions;

namespace NumDesTools.Tests;

public sealed class FormatCheckConfigReuseTests(ITestOutputHelper output)
{
    // 只断言检查结果一致；耗时仅诊断输出，不把一次计时当作性能保证。
    [Fact]
    public void SharedConfig_MatchesFreshConfig_ReportsTimingOnly()
    {
        string[] values = ["1,,2", "[1,2", "\"a", "正常", "1，2", "[[1,2],[3]]"];
        var shared = new GlobalVariable();
        Assert.Equal(TestEnvironment.ConfigPath, shared.FilePath);

        var sw = Stopwatch.StartNew();
        var fresh = values
            .Select(v => PubMetToExcel.ExcelCellValueFormatCheck(v, "int[]", "S", "f", 0, 0))
            .ToList();
        var freshMs = sw.Elapsed.TotalMilliseconds;

        sw.Restart();
        var reused = values
            .Select(v =>
                PubMetToExcel.ExcelCellValueFormatCheck(v, "int[]", "S", "f", 0, 0, shared)
            )
            .ToList();
        var reusedMs = sw.Elapsed.TotalMilliseconds;

        Assert.Equal(
            fresh.Select(r => string.Join("|", r)),
            reused.Select(r => string.Join("|", r))
        );
        output.WriteLine(
            $"per-cell: fresh={freshMs / values.Length:F3}ms reused={reusedMs / values.Length:F4}ms"
        );
    }
}
