namespace NumDesTools.ExcelIndex;

internal sealed partial class ExcelIndexManager
{
    private readonly Func<TimeSpan, Action, IDisposable> _scheduleDebounce;
    private long _debounceTicket;

    // Caller holds _stateLock. Each schedule owns a one-use callback; Dispose alone
    // cannot revoke a ThreadPool callback already dispatched by the previous timer.
    private void ScheduleDebounceUnderLock(TimeSpan delay)
    {
        var root = _excelsRoot;
        var generation = _generation;
        var ct = _cts.Token;
        if (root == null || !IsCurrentBuild(ct, generation, root))
            return;
        _debounceTimer?.Dispose();
        _debounceTimer = null;
        var ticket = ++_debounceTicket;
        _debounceTimer = _scheduleDebounce(
            delay,
            () =>
            {
                lock (_stateLock)
                {
                    if (ticket != _debounceTicket || !IsCurrentBuild(ct, generation, root))
                        return;
                    IncrementalRebuild();
                }
            }
        );
    }
}
