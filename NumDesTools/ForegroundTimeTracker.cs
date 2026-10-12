namespace NumDesTools;

/// <summary>
/// 休息提醒时长累计器：统计"连续在用电脑"的时间（全系统键鼠，不限 Excel）。
/// 键鼠连续空闲达到 <see cref="RestThreshold"/> 视为已休息，计时清零；空闲期间不累计。
/// </summary>
internal sealed class ForegroundTimeTracker
{
    internal static readonly TimeSpan RestThreshold = TimeSpan.FromMinutes(5);

    private TimeSpan _elapsed;

    internal bool Advance(TimeSpan idle, TimeSpan elapsed, TimeSpan threshold)
    {
        if (idle >= RestThreshold)
            _elapsed = TimeSpan.Zero;
        else if (elapsed > TimeSpan.Zero)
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
