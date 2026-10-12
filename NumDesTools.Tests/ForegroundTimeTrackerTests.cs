namespace NumDesTools.Tests;

public class ForegroundTimeTrackerTests
{
    private static readonly TimeSpan Threshold = TimeSpan.FromMinutes(45);

    [Fact]
    public void ActiveTime_ReachesThreshold()
    {
        var tracker = new NumDesTools.ForegroundTimeTracker();

        Assert.False(tracker.Advance(TimeSpan.Zero, TimeSpan.FromMinutes(44), Threshold));
        Assert.True(tracker.Advance(TimeSpan.FromSeconds(30), TimeSpan.FromMinutes(1), Threshold));
    }

    [Fact]
    public void LongIdle_CountsAsRest_AndResets()
    {
        var tracker = new NumDesTools.ForegroundTimeTracker();

        Assert.False(tracker.Advance(TimeSpan.Zero, TimeSpan.FromMinutes(40), Threshold));
        // 离开 5 分钟 = 休息过了
        Assert.False(tracker.Advance(TimeSpan.FromMinutes(5), TimeSpan.FromSeconds(1), Threshold));
        Assert.Equal(TimeSpan.Zero, tracker.Accumulated);
        Assert.False(tracker.Advance(TimeSpan.Zero, TimeSpan.FromMinutes(10), Threshold));
    }

    [Fact]
    public void ShortIdle_StillAccumulates()
    {
        var tracker = new NumDesTools.ForegroundTimeTracker();

        Assert.False(tracker.Advance(TimeSpan.Zero, TimeSpan.FromMinutes(40), Threshold));
        Assert.True(tracker.Advance(TimeSpan.FromMinutes(4), TimeSpan.FromMinutes(5), Threshold));
    }

    [Fact]
    public void Reset_RestartsAccumulation()
    {
        var tracker = new NumDesTools.ForegroundTimeTracker();

        Assert.False(tracker.Advance(TimeSpan.Zero, TimeSpan.FromMinutes(44), Threshold));
        tracker.Reset();
        Assert.False(tracker.Advance(TimeSpan.Zero, TimeSpan.FromMinutes(44), Threshold));
        Assert.True(tracker.Advance(TimeSpan.Zero, TimeSpan.FromMinutes(1), Threshold));
    }
}

public class BlackholeSessionGuardTests
{
    // 黑洞语义：强制休息期（至少 5 分钟）内任何输入都不关；
    // 期满后一旦检测到键鼠输入（系统空闲时间很小）= 休息完毕，自动关；
    // 期满但人一直没回来（空闲很长）= 还在休息，保持开着。
    private static readonly TimeSpan MinDuration = TimeSpan.FromMinutes(5);
    private static readonly TimeSpan Active = TimeSpan.FromSeconds(30);

    [Fact]
    public void DuringMinDuration_ActiveInput_DoesNotClose()
    {
        var g = new NumDesTools.BlackholeSessionGuard(MinDuration, Active);

        // 强制休息期内怎么动鼠标都不关
        Assert.False(g.ShouldClose(TimeSpan.FromMinutes(1), TimeSpan.FromSeconds(1)));
        Assert.False(g.ShouldClose(TimeSpan.FromMinutes(4), TimeSpan.FromSeconds(3)));
        Assert.False(g.ShouldClose(TimeSpan.FromMinutes(4).Add(TimeSpan.FromSeconds(59)), TimeSpan.Zero));
    }

    [Fact]
    public void AfterMinDuration_ActiveInput_Closes()
    {
        var g = new NumDesTools.BlackholeSessionGuard(MinDuration, Active);

        Assert.True(g.ShouldClose(TimeSpan.FromMinutes(5), TimeSpan.FromSeconds(1)));
        Assert.True(g.ShouldClose(TimeSpan.FromMinutes(30), TimeSpan.FromSeconds(2)));
    }

    [Fact]
    public void AfterMinDuration_StillAway_StaysOpen()
    {
        var g = new NumDesTools.BlackholeSessionGuard(MinDuration, Active);

        // 期满但人一直没回来（空闲 ≥ 30s 无输入）：还在休息，不关
        Assert.False(g.ShouldClose(TimeSpan.FromMinutes(10), TimeSpan.FromMinutes(8)));
        Assert.False(g.ShouldClose(TimeSpan.FromHours(2), TimeSpan.FromHours(1)));
    }

    [Fact]
    public void ReturnAfterLongAway_ClosesOnFirstInput()
    {
        var g = new NumDesTools.BlackholeSessionGuard(MinDuration, Active);

        Assert.False(g.ShouldClose(TimeSpan.FromMinutes(2), TimeSpan.FromHours(1)));
        // 回来动了鼠标
        Assert.True(g.ShouldClose(TimeSpan.FromMinutes(65), TimeSpan.FromSeconds(3)));
    }

    [Fact]
    public void FreshSession_NeverCloses()
    {
        var g = new NumDesTools.BlackholeSessionGuard(MinDuration, Active);

        // 刚启动（held=0）无论输入多活跃都不关
        Assert.False(g.ShouldClose(TimeSpan.Zero, TimeSpan.Zero));
    }
}
