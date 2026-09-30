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
