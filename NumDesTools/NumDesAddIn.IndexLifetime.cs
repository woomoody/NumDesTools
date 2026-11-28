using System.Threading;

namespace NumDesTools;

public partial class NumDesAddIn
{
    private long _indexLifetime;

    private void BeginOwnedIndexLifetime() =>
        _indexLifetime = ExcelIndex.ExcelIndexManager.Instance.BeginLifetime();

    private void QueueOwnedIndexStart(Workbook workbook)
    {
        var lifetime = Volatile.Read(ref _indexLifetime);
        if (_unloading || lifetime == 0)
            return;

        // Snapshot on Excel's STA. The getter may itself retire/reload the add-in.
        var path = workbook.Path;
        if (
            _unloading
            || lifetime != Volatile.Read(ref _indexLifetime)
            || string.IsNullOrEmpty(path)
        )
            return;

        NoteSearchProjectActivation(path);
        // Only managed strings/tickets, with no calling ExecutionContext or RCW capture.
        if (!ThreadPool.UnsafeQueueUserWorkItem(StartOwnedIndexWork, (path, lifetime), false))
            PluginLog.Write("[ExcelIndex] background start was not accepted");
    }

    private static void StartOwnedIndexWork((string Path, long Lifetime) request)
    {
        try
        {
            ExcelIndex.ExcelIndexManager.Instance.StartForPathForLifetime(
                request.Path,
                request.Lifetime
            );
        }
        catch (Exception ex)
        {
            PluginLog.Write($"[ExcelIndex] owner-bound background start failed: {ex}");
        }
    }

    private void StopOwnedIndex()
    {
        RetireDisplaySearches();
        var lifetime = Volatile.Read(ref _indexLifetime);
        if (lifetime == 0)
            return;
        ExcelIndex.ExcelIndexManager.Instance.StopLifetime(lifetime);
        Interlocked.CompareExchange(ref _indexLifetime, 0, lifetime);
    }
}
