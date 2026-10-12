namespace NumDesTools;

/// <summary>
/// 休息提醒计时器：纯墙钟累计——从上次重置起持续累计，键鼠空闲既不清零也不暂停；
/// 唯一重置点是黑洞会话结束（<see cref="Reset"/>）。
/// </summary>
internal sealed class ForegroundTimeTracker
{
    private TimeSpan _elapsed;

    internal bool Advance(TimeSpan elapsed, TimeSpan threshold)
    {
        if (elapsed > TimeSpan.Zero)
            _elapsed += elapsed;
        return _elapsed >= threshold;
    }

    internal TimeSpan Accumulated => _elapsed;

    internal void Reset() => _elapsed = TimeSpan.Zero;
}

/// <summary>
/// 黑洞自动关闭守卫：黑洞至少持续 <c>minDuration</c>（强制休息期，期间任何输入都不关）；
/// 期满后一旦检测到键鼠输入（系统空闲时间 <c>activeIdleThreshold</c> 以下）= 休息完毕，自动关闭；
/// 期满但人一直没回来（空闲时间长）= 还在休息，保持黑洞开着。
/// </summary>
internal sealed class BlackholeSessionGuard(TimeSpan minDuration, TimeSpan activeIdleThreshold)
{
    internal bool ShouldClose(TimeSpan held, TimeSpan idle) =>
        held >= minDuration && idle < activeIdleThreshold;
}
