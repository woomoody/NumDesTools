namespace NumDesTools;

/// <summary>
/// 休息提醒时长累计器。
/// 语义（2026-09-21 应用户要求调整）：Excel 开着就累计——无论前台后台，
/// 达到阈值即触发黑洞提醒。isForeground 参数保留但不影响累计
/// （调用方 BreakReminderController 仍传入，未来若要"仅前台"策略可恢复）。
/// </summary>
internal sealed class ForegroundTimeTracker
{
    private TimeSpan _elapsed;

    internal bool Advance(bool isForeground, TimeSpan elapsed, TimeSpan threshold)
    {
        // Excel 是否前台不再影响累计：开着就算时间（含后台）
        if (elapsed > TimeSpan.Zero)
            _elapsed += elapsed;
        return _elapsed >= threshold;
    }

    internal TimeSpan Accumulated => _elapsed;

    internal void Reset() => _elapsed = TimeSpan.Zero;
}
