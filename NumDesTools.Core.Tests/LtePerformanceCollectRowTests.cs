using System.Diagnostics;
using System.Reflection;
using Xunit;
using Xunit.Abstractions;

namespace NumDesTools.Tests;

public sealed class LtePerformanceCollectRowTests(ITestOutputHelper output)
{
    [Fact]
    public void CollectRow_TaskContext_ReusesFirstOrdinalIndexAcrossCalls()
    {
        // Reflection keeps RED a test failure rather than a compiler failure.
        var contextType = typeof(LteCore).Assembly.GetType("NumDesTools.LteCollectRowContext");
        Assert.NotNull(contextType);
        var context = Activator.CreateInstance(contextType);
        var method = typeof(LteCore)
            .GetMethods(BindingFlags.Static | BindingFlags.Public)
            .SingleOrDefault(m => m.Name == "CollectRow" && m.GetParameters().Length == 10);
        Assert.NotNull(method);
        var data = new Dictionary<string, List<string>>
        {
            ["id"] = ["0100", "100", "100", "101", "102"],
            ["消耗ID组"] = ["wrong", "1#2", "duplicate", "3", ""],
            ["消耗量组"] = ["0", "10#20", "0", "30", ""],
        };
        var dy = new Dictionary<string, string> { ["dep"] = " +0100 " };
        var expected = new[] { "[100,101]", "[[[1,10,1],[2,20,2]],[[3,30,3]]]", "102" };
        for (var i = 0; i < expected.Length; i++)
        {
            var result = method.Invoke(
                null,
                [dy, "dep", "1", "", "", "5", (i + 1).ToString(), data, "id", context]
            );
            Assert.Equal(expected[i], result);
        }
        var count = contextType.GetProperty(
            "IndexBuildCount",
            BindingFlags.Instance | BindingFlags.NonPublic
        );
        Assert.NotNull(count);
        Assert.Equal(1, count.GetValue(context));
    }

    [Fact]
    public void CollectRow_ColdAndSharedContext_AllocateLessThanLegacyForSameTask()
    {
        var data = new Dictionary<string, List<string>>
        {
            ["id"] = Enumerable.Range(1, 800).Select(i => (5000000000L + i).ToString()).ToList(),
            ["消耗ID组"] = Enumerable.Repeat("1#2", 800).ToList(),
            ["消耗量组"] = Enumerable.Repeat("10#20", 800).ToList(),
        };
        var dy = new Dictionary<string, string> { ["dep"] = "5000000700" };
        var context = new LteCollectRowContext();
        Func<string> old = () =>
            LtePerformanceCollectRowLegacy.CollectRow(dy, "dep", "1", "", "", "5", "2", data, "id");
        Func<string> current = () =>
            LteCore.CollectRow(dy, "dep", "1", "", "", "5", "2", data, "id", context);
        Assert.Equal(old(), current());
        static (long Bytes, double Ms) Measure(Func<string> run)
        {
            var before = GC.GetAllocatedBytesForCurrentThread();
            var watch = Stopwatch.StartNew();
            for (var i = 0; i < 12; i++)
                run();
            watch.Stop();
            return (
                GC.GetAllocatedBytesForCurrentThread() - before,
                watch.Elapsed.TotalMilliseconds
            );
        }
        var baseline = Measure(old);
        var shared = Measure(current);
        var coldStart = GC.GetAllocatedBytesForCurrentThread();
        var cold = new LteCollectRowContext();
        LteCore.CollectRow(dy, "dep", "1", "", "", "5", "2", data, "id", cold);
        var coldBytes = GC.GetAllocatedBytesForCurrentThread() - coldStart;
        output.WriteLine(
            $"CollectRow 800 rows, chain=6, x12: legacy={baseline.Bytes} B/{baseline.Ms:F3} ms shared={shared.Bytes} B/{shared.Ms:F3} ms cold(index+one call)={coldBytes} B"
        );
        Assert.True(shared.Bytes < baseline.Bytes / 4);
        Assert.True(coldBytes < 100_000);
        Assert.Equal(1, context.IndexBuildCount);
    }

    [Fact]
    public void CollectRow_LegacyBoundaries_ExactOutputOrExceptionType()
    {
        var fixtures = new[]
        {
            new Dictionary<string, List<string>>
            {
                ["id"] = ["100", "101", "102"],
                ["消耗ID组"] = ["1#2", "3", ""],
                ["消耗量组"] = ["10#20", "30", ""],
            },
            new Dictionary<string, List<string>>
            {
                ["id"] = ["0100", "100", "100", "101"],
                ["消耗ID组"] = ["wrong", "1", "duplicate", "3#4"],
                ["消耗量组"] = ["0", "10", "0", "30"],
            },
            new Dictionary<string, List<string>>
            {
                ["id"] = ["5000000000", "5000000001"],
                ["消耗ID组"] = ["1", "2"],
                ["消耗量组"] = ["10", "20"],
            },
            new Dictionary<string, List<string>>
            {
                ["id"] = [long.MaxValue.ToString(), long.MinValue.ToString()],
                ["消耗ID组"] = ["1", "2"],
                ["消耗量组"] = ["10", "20"],
            },
            new Dictionary<string, List<string>>
            {
                ["id"] = ["100"],
                ["消耗ID组"] = [],
                ["消耗量组"] = [],
            },
            new Dictionary<string, List<string>>(),
        };
        foreach (var data in fixtures)
        foreach (
            var start in new[]
            {
                " +0100 ",
                "5000000000",
                long.MaxValue.ToString(),
                "bad",
                "999",
                "",
            }
        )
        foreach (var step in new[] { "", "-1", "0", "1", "bad", "2147483648" })
        foreach (var loops in new[] { "-1", "0", "1", "3", "bad" })
        foreach (var mode in new[] { "1", "2", "3", "other" })
        {
            var dy = new Dictionary<string, string> { ["dep"] = start };
            var expected = Outcome(() =>
                LtePerformanceCollectRowLegacy.CollectRow(
                    dy,
                    "dep",
                    step,
                    "",
                    "",
                    loops,
                    mode,
                    data,
                    "id"
                )
            );
            var context = new LteCollectRowContext();
            var actual = Outcome(() =>
                LteCore.CollectRow(dy, "dep", step, "", "", loops, mode, data, "id", context)
            );
            Assert.True(
                expected == actual,
                $"start={start}, step={step}, loops={loops}, mode={mode}: {expected} != {actual}"
            );
        }
    }

    [Fact]
    public void AnalyzeWildcard_SharesOneContextAcrossCellsAndAllCollectRowModes()
    {
        var data = new Dictionary<string, List<string>>
        {
            ["id"] = ["100", "101"],
            ["消耗ID组"] = ["1", ""],
            ["消耗量组"] = ["10", ""],
        };
        var dy = new Dictionary<string, string> { ["dep"] = "100" };
        var rules = new Dictionary<string, string>();
        for (var i = 1; i <= 3; i++)
            rules[i.ToString()] = string.Join(
                "#",
                "CollectRow",
                "dep",
                "1",
                "",
                "",
                "5",
                i.ToString()
            );
        var context = new LteCollectRowContext();
        var dict = new Dictionary<string, Dictionary<string, List<string>>>();
        for (var cell = 0; cell < 3; cell++)
            Assert.Equal(
                "[100]|[[[1,10,1]]]|101",
                LteCore.AnalyzeWildcard("#1#|#2#|#3#", rules, dy, dict, data, "id", "", context)
            );
        Assert.Equal(1, context.IndexBuildCount);
    }

    [Fact]
    public void CollectRow_MissingIdColumn_DoesNotRetainAnEmptyIndexPerCall()
    {
        var context = new LteCollectRowContext();
        var data = new Dictionary<string, List<string>>();
        var dy = new Dictionary<string, string> { ["dep"] = "100" };
        for (var i = 0; i < 12; i++)
            Assert.Equal(
                "",
                LteCore.CollectRow(dy, "dep", "1", "", "", "5", "1", data, "missing", context)
            );
        Assert.Equal(0, context.IndexBuildCount);
    }

    private static string Outcome(Func<string> run)
    {
        try
        {
            return "value:" + run();
        }
        catch (Exception ex)
        {
            return "exception:" + ex.GetType().FullName;
        }
    }
}
