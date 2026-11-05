using System.Collections.Generic;
using Xunit;

namespace NumDesTools.Tests;

public class LteCoreUnitTests
{
    [Fact]
    public void Left_ReturnsLeftSubstring()
    {
        var dic = new Dictionary<string, string> { ["k"] = "abcdef" };
        var result = LteCore.Left(dic, "k", "3");
        Assert.Equal("abc", result);
    }

    [Fact]
    public void Right_ReturnsRightSubstring()
    {
        var dic = new Dictionary<string, string> { ["k"] = "abcdef" };
        var result = LteCore.Right(dic, "k", "2");
        Assert.Equal("ef", result);
    }

    [Fact]
    public void Set_ReplacesTailWithGiven()
    {
        var dic = new Dictionary<string, string> { ["k"] = "abcdef" };
        var result = LteCore.Set(dic, "k", "2", "99");
        Assert.Equal("abcd99", result);
    }

    [Fact]
    public void Arr_ProducesPairedList()
    {
        var dic = new Dictionary<string, string>
        {
            ["消耗量组"] = "1,2",
            ["商品编号"] = "a,b"
        };
        var result = LteCore.Arr(dic, "商品编号", "消耗量组", "消耗量组");
        Assert.Equal("[a,1],[b,2]", result);
    }

    [Fact]
    public void Get_ReturnsNthElement()
    {
        var dic = new Dictionary<string, string> { ["k"] = "a,b,c" };
        var result = LteCore.Get(dic, "k", "2", ",");
        Assert.Equal("b", result);
    }

    [Fact]
    public void AnalyzeWildcard_ReplacesStaticWildcard()
    {
        var exportWildcardData = new Dictionary<string, string> { ["X"] = "静态值" };
        var exportWildcardDyData = new Dictionary<string, string>();
        var strDic = new Dictionary<string, Dictionary<string, List<string>>>();
        var baseData = new Dictionary<string, List<string>>();
        var input = "prefix #X# suffix";

        var result = LteCore.AnalyzeWildcard(input, exportWildcardData, exportWildcardDyData, strDic, baseData, "id", "itemId");
        Assert.Equal("prefix 静态值 suffix", result);
    }

    [Fact]
    public void GetDyWildcardValue_SetsDynamicValueFromBaseData()
    {
        var baseData = new Dictionary<string, List<string>> { ["VarKey"] = new List<string> { "v0", "v1" } };
        var exportWildcardDyData = new Dictionary<string, string>();
        LteCore.GetDyWildcardValue(baseData, exportWildcardDyData, "W", "Var#VarKey", 1);
        Assert.True(exportWildcardDyData.ContainsKey("W"));
        Assert.Equal("v1", exportWildcardDyData["W"]);
    }

    [Fact]
    public void Mer_AddsOffset()
    {
        var dy = new Dictionary<string, string> { ["dep"] = "100" };
        var result = LteCore.Mer(dy, "dep", "item", "5");
        Assert.Equal("105", result);
    }

    [Fact]
    public void MerB_ReturnsCalculated()
    {
        var dy = new Dictionary<string, string> { ["dep"] = "100" };
        var result = LteCore.MerB(dy, "dep", "item", "1", "3", "10");
        // baseValue = last digit '0', baseValueTry=0, 0+1 <=3 => result = 100+1 = 101
        Assert.Equal("101", result);
    }

    [Fact]
    public void MerTry_UsesMerWhenMerBAbsent()
    {
        // 超过尾数阈值：MerB=214，Mer=204。只存在 204，且“类型”包含“链”。
        var dy = new Dictionary<string, string> { ["dep"] = "203" };
        var ids = new List<string> { "204" };
        var baseData = new Dictionary<string, List<string>> { ["类型"] = ["合成链"] };

        Assert.Equal("214", LteCore.MerB(dy, "dep", "", "1", "3", "10"));
        Assert.Equal("204", LteCore.MerTry(dy, "dep", "1", "3", "10", ids, baseData));
    }

    [Fact]
    public void MerTry_PrefersMerBWhenBothCandidatesAreChains()
    {
        var dy = new Dictionary<string, string> { ["dep"] = "203" };
        var ids = new List<string> { "204", "214" };
        var baseData = new Dictionary<string, List<string>> { ["类型"] = ["链", "链"] };

        Assert.Equal("214", LteCore.MerTry(dy, "dep", "1", "3", "10", ids, baseData));
    }

    [Theory]
    [InlineData(false, "链")]
    [InlineData(true, "地标")]
    public void MerTry_MissingOrNonChainCandidate_ReturnsFallback(bool candidateExists, string type)
    {
        var dy = new Dictionary<string, string> { ["dep"] = "203" };
        var ids = candidateExists ? new List<string> { "204" } : [];
        var baseData = new Dictionary<string, List<string>> { ["类型"] = [type] };

        Assert.Equal("11010001", LteCore.MerTry(dy, "dep", "1", "3", "10", ids, baseData));
    }

    [Fact]
    public void GetDic_ReturnsJoinedListWhenContains()
    {
        // val="100", Substring(0, 3-2)+"00" = "1"+"00" = "100" → key matches → return "100,101"
        // 字典名可自定义，不依赖源文件编码；业务字段测试使用真实中文契约。
        var strDic = new Dictionary<string, Dictionary<string, List<string>>>();
        strDic["d"] = new Dictionary<string, List<string>> { ["100"] = new List<string> { "100", "101" } };
        var dy = new Dictionary<string, string> { ["itemKey"] = "100" };
        var res = LteCore.GetDic(strDic, dy, "d", "itemKey", "2", "00");
        Assert.Equal("100,101", res);
    }

    [Theory]
    [InlineData("1", "[100,101,102]")]
    [InlineData("2", "[[[1,10,1],[2,20,2]],[[3,30,3]],[[4,40,4],[5,50,5]]]")]
    [InlineData("3", "103")]
    public void CollectRow_DefaultChineseFields_ReturnsExactRequestedMode(string mode, string expected)
    {
        var baseData = new Dictionary<string, List<string>>
        {
            ["id"] = ["100", "101", "102"],
            ["消耗ID组"] = ["1#2", "3", "4#5"],
            ["消耗量组"] = ["10#20", "30", "40#50"],
        };
        var dy = new Dictionary<string, string> { ["dep"] = "100" };
        // 空字段参数必须命中生产默认值“消耗ID组”/“消耗量组”，不能自传同一个乱码键蒙混。
        var res = LteCore.CollectRow(dy, "dep", "1", "", "", "3", mode, baseData, "id");
        Assert.Equal(expected, res);
    }

    [Fact]
    public void LoopNumber_GeneratesSequence()
    {
        var seq = LteCore.LoopNumber(2, 4);
        Assert.Equal(new List<int> { 2, 3, 4, 1 }, seq);
    }
}
