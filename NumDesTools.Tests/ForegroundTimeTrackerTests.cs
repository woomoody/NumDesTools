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
