using System.Diagnostics;
using NumDesTools.Config;
using Xunit.Abstractions;

namespace NumDesTools.Tests;

public sealed class FormatCheckConfigReuseTests(ITestOutputHelper output)
{
    // 传入复用的 config 与每次自建，检查结果必须一致；顺带记录两种方式的耗时差
    [Fact]
    public void SharedConfig_SameResult_AndFaster()
    {
        string[] values = ["1,,2", "[1,2", "\"a", "正常", "1，2", "[[1,2],[3]]"];
        var shared = new GlobalVariable();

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
