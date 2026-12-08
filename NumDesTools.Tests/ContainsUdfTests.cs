using ExcelDna.Integration;
using NumDesTools;

namespace NumDesTools.Tests;

public sealed class ContainsUdfTests
{
    [Fact]
    public void Contains_ReturnsTrueForContainedText()
    {
        var method = typeof(ExcelUdf).GetMethod("Contains");
        Assert.NotNull(method);
        Assert.Equal(true, method.Invoke(null, new object[] { "hello world", "world" }));
    }

    [Theory]
    [InlineData("铁城的灯", "铁城", true)]
    [InlineData("铁城的灯", "北京", false)]
    [InlineData("Hello WORLD", "world", true)]
    [InlineData("abc", "a*c", false)]
    [InlineData("abc", "", true)]
    [InlineData("", "x", false)]
    public void Contains_UsesLiteralCaseInsensitiveSubstringMatching(
        string text,
        string search,
        bool expected
    )
    {
        Assert.Equal(expected, ExcelUdf.Contains(text, search));
    }

    [Fact]
    public void Contains_ConvertsScalarValuesAndTreatsBlankAsEmpty()
    {
        Assert.Equal(true, ExcelUdf.Contains(12345d, "234"));
        Assert.Equal(false, ExcelUdf.Contains(ExcelEmpty.Value, "x"));
        Assert.Equal(true, ExcelUdf.Contains("abc", ExcelEmpty.Value));
    }

    [Fact]
    public void Contains_PropagatesExcelErrorsAndRejectsMultiCellRanges()
    {
        Assert.Equal(ExcelError.ExcelErrorNA, ExcelUdf.Contains(ExcelError.ExcelErrorNA, "x"));
        Assert.Equal(ExcelError.ExcelErrorDiv0, ExcelUdf.Contains("x", ExcelError.ExcelErrorDiv0));
        Assert.Equal(ExcelError.ExcelErrorValue, ExcelUdf.Contains(new object[,] { { "x", "y" } }, "x"));
    }

    [Fact]
    public void Contains_IsDiscoverableAsExcelFunction()
    {
        var method = typeof(ExcelUdf).GetMethod("Contains");
        Assert.NotNull(method);
        Assert.NotNull(Attribute.GetCustomAttribute(method, typeof(ExcelFunctionAttribute)));
    }
}
