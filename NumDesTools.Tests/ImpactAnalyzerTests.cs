using NumDesTools.Scanner;
using Xunit;

namespace NumDesTools.Tests;

/// <summary>
/// 影响面分析器单元测试：引用列识别规则（不依赖真实索引/Excel 文件）。
/// </summary>
public sealed class ImpactAnalyzerTests
{
    [Theory]
    [InlineData("kitchenHelp_id", true)]
    [InlineData("spwanRepairObj_id", true)]
    [InlineData("handBook_id", true)]
    [InlineData("order_id", true)]
    [InlineData("数据编号", true)]
    [InlineData("任务编号", true)]
    [InlineData("title", false)]
    [InlineData("#备注", false)]
    [InlineData("level", false)]
    [InlineData("", false)]
    public void RefColumn_Detection(string header, bool expected)
    {
        Assert.Equal(expected, InvokeIsRefColumn(header));
    }

    // IsRefColumn 是 private static，通过反射调用保持单测不侵入生产代码
    private static bool InvokeIsRefColumn(string header)
    {
        var method = typeof(ImpactAnalyzer).GetMethod(
            "IsRefColumn",
            System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Static
        );
        Assert.NotNull(method);
        return (bool)method!.Invoke(null, [header])!;
    }
}
