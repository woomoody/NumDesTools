namespace NumDesTools.ExcelIndex;

internal sealed partial class ExcelIndexManager
{
    private IDisposable? _buildRetry;
    private long _buildRetryTicket;

    // Memory/heavy-work retries keep their original one-minute backoff, but must be
    // owned/cancellable just like failed-file retries rather than retaining a manager
    // in an unrevokable Task.Delay continuation after the add-in has been removed.
    private void ScheduleRetry(Action rebuild, CancellationToken ct, int generation, string root)
    {
        lock (_stateLock)
        {
            if (!IsCurrentBuild(ct, generation, root) || _buildRetry != null)
                return;
            var ticket = ++_buildRetryTicket;
            _buildRetry = _scheduleFailureRetry(
                RetryDelay,
                () =>
                {
                    lock (_stateLock)
                    {
                        if (ticket != _buildRetryTicket || !IsCurrentBuild(ct, generation, root))
                            return;
                        ResetBuildRetryUnderLock();
                    }
                    rebuild();
                }
            );
        }
    }

    private void ResetBuildRetryUnderLock()
    {
        _buildRetryTicket++;
        _buildRetry?.Dispose();
        _buildRetry = null;
    }
}
