namespace NumDesTools.Tests;

public class ForegroundTimeTrackerTests
{
    [Fact]
    public void Background_TimeStillAccumulates()
    {
        // 2026-09-21 语义变更：Excel 后台也累计（不再清零）
        var tracker = new NumDesTools.ForegroundTimeTracker();
        var threshold = TimeSpan.FromMinutes(5);

        Assert.False(tracker.Advance(true, TimeSpan.FromMinutes(4), threshold));
        // 后台 1 分钟也要计入
        Assert.True(tracker.Advance(false, TimeSpan.FromMinutes(1), threshold));
    }

    [Fact]
    public void ForegroundTime_ReachesConfiguredThreshold()
    {
        var tracker = new NumDesTools.ForegroundTimeTracker();
        var threshold = TimeSpan.FromMinutes(5);

        Assert.False(tracker.Advance(true, TimeSpan.FromMinutes(4), threshold));
        Assert.True(tracker.Advance(true, TimeSpan.FromMinutes(1), threshold));
    }

    [Fact]
    public void Reset_RestartsAccumulation()
    {
        var tracker = new NumDesTools.ForegroundTimeTracker();
        var threshold = TimeSpan.FromMinutes(5);

        Assert.False(tracker.Advance(true, TimeSpan.FromMinutes(4), threshold));
        tracker.Reset();
        Assert.False(tracker.Advance(true, TimeSpan.FromMinutes(4), threshold));
        Assert.True(tracker.Advance(true, TimeSpan.FromMinutes(1), threshold));
    }
}
