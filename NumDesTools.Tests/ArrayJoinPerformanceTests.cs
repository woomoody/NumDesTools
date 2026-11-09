using System.Diagnostics;
using ExcelDna.Integration;
using Xunit.Abstractions;

namespace NumDesTools.Tests;

public class ArrayJoinPerformanceTests
{
    private readonly ITestOutputHelper _output;

    public ArrayJoinPerformanceTests(ITestOutputHelper output) => _output = output;

    [Fact]
    public void Characterization_DefaultsRowMajorNullsErrorsAndFlags()
    {
        object[,] first =
        {
            { "a", ExcelEmpty.Value },
            { null!, "" },
        };
        object[,] second =
        {
            { "b", "c" },
            { ExcelError.ExcelErrorNA, "d" },
        };
        Assert.Equal(
            "[[a,b],[c],[],[d]]",
            ExcelUdf.CreatValueToArray2Dya("", "", "", first, second)
        );
        Assert.Equal(
            "{a;b};{c};{};{d}",
            ExcelUdf.CreatValueToArray2Dya("{;}ignored", "TRUE", "FALSE", first, second)
        );
        Assert.Equal(
            Legacy("[,]", "true", "true", first, second),
            ExcelUdf.CreatValueToArray2Dya("[,]", "true", "true", first, second)
        );
        Assert.Equal("", ExcelUdf.CreatValueToArray2Dya("[,]", "TRUE", "TRUE"));
        Assert.Equal(
            "",
            ExcelUdf.CreatValueToArray2Dya("[,]", "TRUE", "TRUE", ExcelError.ExcelErrorValue)
        );
        Assert.Equal("[]", ExcelUdf.CreatValueToArray2Dya("[,]", "TRUE", "TRUE", new object[0, 2]));
        Assert.Equal(
            "[]",
            ExcelUdf.CreatValueToArray2Dya(
                "[,]",
                "TRUE",
                "TRUE",
                new object[,]
                {
                    { ExcelEmpty.Value, "" },
                }
            )
        );
    }

    [Fact]
    public void Characterization_ValidationOrderAndExceptionMessages()
    {
        var mismatch = new object[,]
        {
            { "a", "b" },
        };
        var shortRange = new object[,]
        {
            { "c" },
        };
        Assert.Equal(
            "分隔符至少需要三个字符，例如: {,}",
            Assert
                .Throws<ArgumentException>(() => ExcelUdf.CreatValueToArray2Dya("xy", "", "", 4))
                .Message
        );
        Assert.Equal(
            "输入的范围必须是二维数组",
            Assert
                .Throws<ArgumentException>(() =>
                    ExcelUdf.CreatValueToArray2Dya("[,]", "", "", mismatch, shortRange, 4)
                )
                .Message
        );
        Assert.Equal(
            "所有单元格范围的长度必须一致",
            Assert
                .Throws<ArgumentException>(() =>
                    ExcelUdf.CreatValueToArray2Dya("[,]", "", "", mismatch, shortRange)
                )
                .Message
        );
        Assert.Throws<NullReferenceException>(() =>
            ExcelUdf.CreatValueToArray2Dya(null!, "", "", shortRange)
        );
        Assert.Throws<NullReferenceException>(() =>
            ExcelUdf.CreatValueToArray2Dya("[,]", "", "", (object)null!)
        );
        Assert.Throws<NullReferenceException>(() =>
            ExcelUdf.CreatValueToArray2Dya("[,]", "", "", (object[])null!)
        );
    }

    [Fact]
    public void Characterization_AllShapesAndNonZeroLowerBoundsMatchLegacy()
    {
        var ranges = new object[3];
        ranges[0] = new object[,]
        {
            { "a", 2 },
            { null!, true },
        };
        ranges[1] = new object[,]
        {
            { "x" },
            { "y" },
            { "" },
            { ExcelError.ExcelErrorRef },
        };
        var shifted = (object[,])
            Array.CreateInstance(typeof(object), new[] { 2, 2 }, new[] { 1, 3 });
        shifted[1, 3] = "shifted";
        shifted[2, 4] = "end";
        ranges[2] = shifted;
        foreach (var delimiter in new[] { "[,]", "{;}", "ABC-extra" })
        foreach (var ignore in new[] { "TRUE", "FALSE", "true", "", null })
        foreach (var outline in new[] { "TRUE", "FALSE", "true", "", null })
            Assert.Equal(
                Legacy(delimiter, ignore!, outline!, ranges),
                ExcelUdf.CreatValueToArray2Dya(delimiter, ignore!, outline!, ranges)
            );
    }

    [Fact]
    public void JoinTwoThousandRowsUsesLinearAllocationBudget()
    {
        object[,] first = new object[2000, 1];
        object[,] second = new object[2000, 1];
        for (var i = 0; i < 2000; i++)
        {
            first[i, 0] = "key";
            second[i, 0] = "value";
        }
        ExcelUdf.CreatValueToArray2Dya(
            "[,]",
            "TRUE",
            "TRUE",
            new object[,]
            {
                { "warm" },
            }
        );
        var before = GC.GetAllocatedBytesForCurrentThread();
        var watch = Stopwatch.StartNew();
        var actual = ExcelUdf.CreatValueToArray2Dya("[,]", "TRUE", "TRUE", first, second);
        watch.Stop();
        var allocated = GC.GetAllocatedBytesForCurrentThread() - before;
        Assert.Equal(Legacy("[,]", "TRUE", "TRUE", first, second), actual);
        _output.WriteLine(
            $"JOIN fixture=2000 rows x 2 ranges, chars={actual.Length}, elapsed_ms={watch.Elapsed.TotalMilliseconds:F3}, allocated_bytes={allocated}"
        );
        Assert.True(
            allocated < 512 * 1024,
            $"Join allocated {allocated:N0} bytes; budget is 512 KiB (not peak memory)."
        );
    }

    // Frozen pre-optimization implementation for exact behavior and same-workload benchmarks.
    internal static string Legacy(
        string delimiter,
        string ignoreEmpty,
        string isOutline,
        params object[] ranges
    )
    {
        if (delimiter == "")
            delimiter = "[,]";
        if (ignoreEmpty == "")
            ignoreEmpty = "TRUE";
        if (isOutline == "")
            isOutline = "TRUE";
        var result = string.Empty;
        var delimiterList = delimiter.ToCharArray().Select(c => c.ToString()).ToArray();
        if (delimiterList.Length < 3)
            throw new ArgumentException("分隔符至少需要三个字符，例如: {,}");
        var allValues = new List<object[]>();
        foreach (var range in ranges)
        {
            if (range.ToString() == "ExcelErrorValue")
                continue;
            if (range is object[,] rangeObj)
                allValues.Add(rangeObj.Cast<object>().ToArray());
            else
                throw new ArgumentException("输入的范围必须是二维数组");
        }
        if (allValues.Count == 0)
            return "";
        var maxLength = allValues.Max(arr => arr.Length);
        if (allValues.Any(arr => arr.Length != maxLength))
            throw new ArgumentException("所有单元格范围的长度必须一致");
        for (var i = 0; i < maxLength; i++)
        {
            var rowValues = new List<string>();
            foreach (var rangeValues in allValues)
            {
                var value = rangeValues[i];
                if (ignoreEmpty == "TRUE")
                {
                    var isExcelEmpty = value is ExcelEmpty;
                    var isExcelError = value is ExcelError;
                    var isStringEmpty = value?.ToString() == string.Empty;
                    if (isExcelEmpty || isStringEmpty || isExcelError)
                        continue;
                }
                rowValues.Add(value?.ToString() ?? string.Empty);
            }
            if (rowValues.Count > 0)
                result +=
                    delimiterList[0]
                    + string.Join(delimiterList[1], rowValues)
                    + delimiterList[2]
                    + delimiter[1];
        }
        if (!string.IsNullOrEmpty(result))
            result = result.Substring(0, result.Length - 1);
        if (isOutline == "TRUE")
            result = delimiterList[0] + result + delimiterList[2];
        return result;
    }
}
