using System.Diagnostics;
using NPOI.XSSF.UserModel;
using Xunit.Abstractions;

namespace NumDesTools.Tests;

public class LookupPerformanceBenchmarkTests
{
    private readonly ITestOutputHelper _output;

    public LookupPerformanceBenchmarkTests(ITestOutputHelper output) => _output = output;

    [Fact]
    public void GeneratedWorkbookLegacyAndNewColdWarmSameWorkload()
    {
        var path = LookupPerformanceTests.Fixture(512);
        // Warm JIT and NPOI, not the optimized data cache. No input generation inside measurements.
        Assert.Equal(Legacy(path, "key-0"), LookupPerformanceTests.Lookup(path, "key-0"));
        for (var sample = 0; sample < 3; sample++)
        {
            LookupQueryCache.Clear();
            var oldCold = Measure(() => new[] { Legacy(path, "key-0") });
            var loads = LookupQueryCache.WorkbookLoadCount;
            var newCold = Measure(() => new[] { LookupPerformanceTests.Lookup(path, "key-0") });
            Assert.Equal(oldCold.Result, newCold.Result);
            Assert.Equal(loads + 1, LookupQueryCache.WorkbookLoadCount);
            var oldWarm = Measure(() =>
                Enumerable.Range(1, 8).Select(i => Legacy(path, $"key-{i}")).ToArray()
            );
            loads = LookupQueryCache.WorkbookLoadCount;
            var newWarm = Measure(() =>
                Enumerable
                    .Range(1, 8)
                    .Select(i => LookupPerformanceTests.Lookup(path, $"key-{i}"))
                    .ToArray()
            );
            Assert.Equal(oldWarm.Result, newWarm.Result);
            Assert.Equal(loads, LookupQueryCache.WorkbookLoadCount);
            _output.WriteLine(
                $"LOOKUP sample={sample} fixture_rows=512 sheets=2 distinct_warm_queries=8 old_cold_ms={oldCold.Ms:F3} new_cold_ms={newCold.Ms:F3} old_cold_bytes={oldCold.Bytes} new_cold_bytes={newCold.Bytes} old_warm_ms={oldWarm.Ms:F3} new_warm_ms={newWarm.Ms:F3} old_warm_bytes={oldWarm.Bytes} new_warm_bytes={newWarm.Bytes} old_warm_loads=8 new_warm_loads=0 retained_budget_bytes={LookupQueryCache.RetainedBytes}"
            );
        }
    }

    private static (string[] Result, double Ms, long Bytes) Measure(Func<string[]> operation)
    {
        var watch = new Stopwatch();
        var before = GC.GetAllocatedBytesForCurrentThread();
        watch.Start();
        var result = operation();
        watch.Stop();
        return (
            result,
            watch.Elapsed.TotalMilliseconds,
            GC.GetAllocatedBytesForCurrentThread() - before
        );
    }

    private static string Legacy(string path, string searchValue)
    {
        using var stream = new FileStream(
            path,
            FileMode.Open,
            FileAccess.Read,
            FileShare.ReadWrite
        );
        using var workbook = new XSSFWorkbook(stream);
        var sheet = workbook.GetSheet("First") ?? workbook.GetSheetAt(0);
        for (var row = sheet.FirstRowNum; row <= sheet.LastRowNum; row++)
        {
            var rowSource = sheet.GetRow(row);
            if (rowSource?.GetCell(0)?.ToString() == searchValue)
                return rowSource.GetCell(1)?.ToString() ?? string.Empty;
        }
        return "Error未找到";
    }
}
