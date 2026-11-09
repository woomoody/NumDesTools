using System.Diagnostics;
using Xunit.Abstractions;

namespace NumDesTools.Tests;

public class ArrayJoinPerformanceBenchmarkTests
{
    private readonly ITestOutputHelper _output;

    public ArrayJoinPerformanceBenchmarkTests(ITestOutputHelper output) => _output = output;

    [Fact]
    public void LegacyAndLinearJoinSameWorkloadTimeAndAllocation()
    {
        var first = new object[2000, 1];
        var second = new object[2000, 1];
        for (var i = 0; i < 2000; i++)
        {
            first[i, 0] = "key";
            second[i, 0] = "value";
        }
        string Old() => ArrayJoinPerformanceTests.Legacy("[,]", "TRUE", "TRUE", first, second);
        string New() => ExcelUdf.CreatValueToArray2Dya("[,]", "TRUE", "TRUE", first, second);
        Assert.Equal(Old(), New());
        for (var sample = 0; sample < 3; sample++)
        {
            var old = Measure(Old);
            var current = Measure(New);
            Assert.Equal(old.Result, current.Result);
            _output.WriteLine(
                $"ARRAY sample={sample} fixture_rows=2000 ranges=2 chars={current.Result.Length} old_ms={old.Ms:F3} new_ms={current.Ms:F3} old_allocated_bytes={old.Bytes} new_allocated_bytes={current.Bytes}"
            );
        }
    }

    private static (string Result, double Ms, long Bytes) Measure(Func<string> operation)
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
}
