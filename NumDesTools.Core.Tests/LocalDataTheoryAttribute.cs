using Xunit;

namespace NumDesTools.Core.Tests;

/// <summary>Real workbooks are opt-in even when a developer forgets the Category filter.</summary>
public sealed class LocalDataTheoryAttribute : TheoryAttribute
{
    public LocalDataTheoryAttribute()
    {
        if (Environment.GetEnvironmentVariable("NUMDESTOOLS_RUN_LOCAL_DATA") != "1")
            Skip = "真实本机数据测试未运行；人工确认后设置 NUMDESTOOLS_RUN_LOCAL_DATA=1 并选择 Category=LocalData。";
    }
}
