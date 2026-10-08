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
/// 黑洞开着时，判断"人是不是离开过又回来了"：先离开满 <c>awayThreshold</c>，之后一旦有键鼠输入（系统空闲时间变小）就该关；
/// 一直没回来就一直不关，不会把正在休息的人的黑洞提前关掉。
/// </summary>
internal sealed class AwayReturnWatcher(TimeSpan awayThreshold)
{
    private bool _wasAway;
    private TimeSpan _lastIdle;

    internal bool ShouldClose(TimeSpan idle)
    {
        // 空闲时间比上一次小 = 中间有过键鼠输入
        var returned = _wasAway && idle < _lastIdle;
        _lastIdle = idle;
        if (idle >= awayThreshold)
            _wasAway = true;
        return returned;
    }

    internal void Reset()
    {
        _wasAway = false;
        _lastIdle = TimeSpan.Zero;
    }
}
