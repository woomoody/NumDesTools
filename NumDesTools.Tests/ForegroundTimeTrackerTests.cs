namespace NumDesTools.Tests;

public class ForegroundTimeTrackerTests
{
    [Fact]
    public void NonForeground_ResetsContinuousTime()
    {
        var tracker = new NumDesTools.ForegroundTimeTracker();
        var threshold = TimeSpan.FromMinutes(5);

        Assert.False(tracker.Advance(true, TimeSpan.FromMinutes(4), threshold));
        Assert.False(tracker.Advance(false, TimeSpan.FromSeconds(1), threshold));
        Assert.False(tracker.Advance(true, TimeSpan.FromMinutes(4), threshold));
    }

    [Fact]
    public void ForegroundTime_ReachesConfiguredThreshold()
    {
        var tracker = new NumDesTools.ForegroundTimeTracker();
        var threshold = TimeSpan.FromMinutes(5);

        Assert.False(tracker.Advance(true, TimeSpan.FromMinutes(4), threshold));
        Assert.True(tracker.Advance(true, TimeSpan.FromMinutes(1), threshold));
    }
}
