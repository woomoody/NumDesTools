using System.Diagnostics;
using System.Globalization;
using System.Text.RegularExpressions;
using NumDesTools.AutoInsert;
using Xunit;
using Xunit.Abstractions;

namespace NumDesTools.Tests;

public sealed class LtePerformanceStringRegPlaceTests(ITestOutputHelper output)
{
    [Fact]
    public void StringRegPlace_ManyNumbers_UsesLessThanQuarterOfLegacyAllocations()
    {
        var input = string.Join(" / ", Enumerable.Range(1, 80).Select(i => i.ToString()));
        var rules = new List<(int, int)> { (0, 1) };
        Assert.Equal(Legacy(input, rules, 1), ExcelDataAutoInsert.StringRegPlace(input, rules, 1));
        (long Bytes, double Ms) Measure(Func<string> run)
        {
            run();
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
        var baseline = Measure(() => Legacy(input, rules, 1));
        var actual = Measure(() => ExcelDataAutoInsert.StringRegPlace(input, rules, 1));
        output.WriteLine(
            $"StringRegPlace 80 numbers x12: legacy={baseline.Bytes} B/{baseline.Ms:F3} ms optimized={actual.Bytes} B/{actual.Ms:F3} ms"
        );
        Assert.True(
            actual.Bytes < baseline.Bytes / 4,
            $"Actual {actual.Bytes} B, legacy {baseline.Bytes} B"
        );
    }

    [Fact]
    public void StringRegPlace_SequentialLegacySemantics_ExactOutputOrExceptionType()
    {
        string?[] inputs =
        [
            null,
            "",
            "abc",
            "9x99x999",
            "0009-0010 / 0",
            "-1-2",
            "9223372036854775807 2",
            "1 9223372036854775808",
            "١٢ / 3",
            "8,9;10",
        ];
        List<(int, int)>?[] rules =
        [
            null,
            [],
            [(0, 1)],
            [(0, 4)],
            [(0, 1001)],
            [(2, 1)],
            [(3, 2), (1, 1)],
            [(1, 2), (1, 4), (3, 1)],
            [(0, 1), (2, 3)],
            [(1, 20)],
            [(1, int.MinValue)],
        ];
        var originalCulture = CultureInfo.CurrentCulture;
        try
        {
            foreach (var sign in new[] { "-", "1-", "-1-" })
            {
                var culture = (CultureInfo)CultureInfo.InvariantCulture.Clone();
                culture.NumberFormat.NegativeSign = sign;
                CultureInfo.CurrentCulture = culture;
                foreach (var input in inputs)
                foreach (var rule in rules)
                foreach (var add in new[] { -20, 0, 1, int.MaxValue, int.MinValue })
                {
                    var expected = Outcome(() => Legacy(input!, rule!, add));
                    var actual = Outcome(() =>
                        ExcelDataAutoInsert.StringRegPlace(input!, rule!, add)
                    );
                    Assert.True(
                        expected == actual,
                        $"input={input} add={add} sign={sign}: {expected} != {actual}"
                    );
                }
            }
        }
        finally
        {
            CultureInfo.CurrentCulture = originalCulture;
        }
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

    internal static string Legacy(string str, List<(int, int)> digit, int addValue)
    {
        var reg = "\\d+";
        var matches = Regex.Matches(str, reg);
        var matchCount = 0;
        var digitCount = 0;
        foreach (Match unused in matches)
        {
            var matches2 = Regex.Matches(str, reg);
            var match2 = matches2[matchCount];
            var numStr = match2.Value;
            var index = match2.Index;
            var num = long.Parse(numStr);
            if (digit.Any(item => item.Item1 == matchCount + 1))
            {
                var addDigit = (long)Math.Pow(10, digit[digitCount].Item2 - 1) * addValue;
                var newNum = num + addDigit;
                str = str.Substring(0, index) + newNum + str.Substring(index + numStr.Length);
                digitCount++;
            }
            else if (digit is [{ Item1: 0 } _])
            {
                if (digit[0].Item2 > 1000)
                    return "^error^";
                var addDigit = Math.Abs((long)Math.Pow(10, digit[0].Item2 - 1) * addValue);
                if (addDigit > (num + 1) * 100)
                    return "^error^";
                var newNum = num + addDigit;
                str = str.Substring(0, index) + newNum + str.Substring(index + numStr.Length);
            }
            matchCount++;
        }
        return str;
    }
}
