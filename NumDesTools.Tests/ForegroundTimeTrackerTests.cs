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

public class AwayReturnWatcherTests
{
    private static readonly TimeSpan Away = TimeSpan.FromMinutes(5);

    [Fact]
    public void StillAtDesk_NeverCloses()
    {
        var w = new NumDesTools.AwayReturnWatcher(Away);

        Assert.False(w.ShouldClose(TimeSpan.FromSeconds(3)));
        Assert.False(w.ShouldClose(TimeSpan.FromMinutes(2)));
        Assert.False(w.ShouldClose(TimeSpan.FromSeconds(1)));
    }

    [Fact]
    public void LeftButNotBack_StaysOpenIndefinitely()
    {
        var w = new NumDesTools.AwayReturnWatcher(Away);

        Assert.False(w.ShouldClose(TimeSpan.FromMinutes(5)));
        Assert.False(w.ShouldClose(TimeSpan.FromMinutes(30)));
        Assert.False(w.ShouldClose(TimeSpan.FromHours(3)));
    }

    [Fact]
    public void LeftThenBack_ClosesOnFirstInput()
    {
        var w = new NumDesTools.AwayReturnWatcher(Away);

        Assert.False(w.ShouldClose(TimeSpan.FromMinutes(6)));
        // 动了一下鼠标，系统空闲时间归零
        Assert.True(w.ShouldClose(TimeSpan.FromMilliseconds(200)));
    }

    [Fact]
    public void ShortBreakUnderLimit_DoesNotArmClose()
    {
        var w = new NumDesTools.AwayReturnWatcher(Away);

        Assert.False(w.ShouldClose(TimeSpan.FromMinutes(4)));
        Assert.False(w.ShouldClose(TimeSpan.FromSeconds(1)));
    }

    [Fact]
    public void Reset_ForgetsPreviousAbsence()
    {
        var w = new NumDesTools.AwayReturnWatcher(Away);

        Assert.False(w.ShouldClose(TimeSpan.FromMinutes(10)));
        w.Reset();
        Assert.False(w.ShouldClose(TimeSpan.FromSeconds(1)));
    }
}
