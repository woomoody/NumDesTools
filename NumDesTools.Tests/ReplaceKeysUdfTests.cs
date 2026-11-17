using ExcelDna.Integration;
using NumDesTools;

namespace NumDesTools.Tests;

public sealed class ReplaceKeysUdfTests
{
    [Fact]
    public void ReplaceKeys_AppliesRegexAndReplacementRangesInRowMajorOrder()
    {
        object[,] regexes =
        {
            { "foo" },
            { "bar" },
        };
        object[,] replacements =
        {
            { "甲" },
            { "乙" },
        };

        var result = ExcelUdf.ReplaceKeys("foo-bar", regexes, replacements);

        Assert.Equal("甲-乙", result);
    }

    [Fact]
    public void ReplaceKeys_UsesTwoDimensionalCoordinatesAndAllowsEmptyReplacement()
    {
        object[,] regexes =
        {
            { "a", "b" },
            { "c", "d" },
        };
        object[,] replacements =
        {
            { "1", "" },
            { "3", "4" },
        };

        var result = ExcelUdf.ReplaceKeys("abcd", regexes, replacements);

        Assert.Equal("134", result);
    }

    [Fact]
    public void ReplaceKeys_RequiresSameRangeShape()
    {
        object[,] regexes = { { "a" }, { "b" } };
        object[,] replacements = { { "1", "2" } };

        var result = ExcelUdf.ReplaceKeys("ab", regexes, replacements);

        Assert.Equal("正则范围与替换范围尺寸不一致", result);
    }

    [Fact]
    public void ReplaceKeys_SkipsPairedEmptyCellsButRejectsOneSidedEmptyPair()
    {
        object[,] emptyRegex = { { "a" }, { ExcelEmpty.Value } };
        object[,] emptyReplacement = { { "1" }, { ExcelEmpty.Value } };
        Assert.Equal("1b", ExcelUdf.ReplaceKeys("ab", emptyRegex, emptyReplacement));

        object[,] missingReplacement = { { "a" }, { "b" } };
        object[,] oneSided = { { "1" }, { ExcelEmpty.Value } };
        Assert.Equal(
            "正则范围与替换范围第2行第1列必须同时填写",
            ExcelUdf.ReplaceKeys("ab", missingReplacement, oneSided)
        );
    }

    [Fact]
    public void ReplaceKeys_ReturnsReadableMessageForInvalidRegex()
    {
        object[,] regexes = { { "[" } };
        object[,] replacements = { { "x" } };

        var result = ExcelUdf.ReplaceKeys("abc", regexes, replacements);

        Assert.StartsWith("正则表达式错误：", result);
    }
}
