namespace NumDesTools;

internal sealed class HistoryRefreshQueue(
    System.Action<System.Action> post,
    System.Action<IReadOnlyList<CellHistoryEntry>> render
) : IDisposable
{
    private readonly object _gate = new();
    private readonly List<CellHistoryEntry> _entries = [];
    private bool _queued;
    private int _deliveredCount;
    private System.Action<System.Action>? _post = post;
    private System.Action<IReadOnlyList<CellHistoryEntry>>? _render = render;

    private long _generation;
    private bool _disposed;

    internal long Begin()
    {
        lock (_gate)
        {
            _entries.Clear();
            _deliveredCount = 0;
            _queued = false;
            return ++_generation;
        }
    }

    internal bool IsCurrent(long generation)
    {
        lock (_gate)
            return !_disposed && generation == _generation;
    }

    internal void Publish(long generation, IReadOnlyList<CellHistoryEntry> entries)
    {
        System.Action<System.Action> post;
        lock (_gate)
        {
            if (_disposed || generation != _generation)
                return;
            for (var i = _entries.Count; i < entries.Count; i++)
                _entries.Add(entries[i]);
            if (_queued || _entries.Count <= _deliveredCount)
                return;
            _queued = true;
            post = _post!;
        }
        try
        {
            post(() => Drain(generation));
        }
        catch
        {
            lock (_gate)
            {
                if (generation == _generation)
                    _queued = false;
            }
            throw;
        }
    }

    private void Drain(long generation)
    {
        lock (_gate)
        {
            // An obsolete callback must not clear the newer generation's queued flag.
            if (_disposed || generation != _generation)
                return;
            _queued = false;
            var snapshot = _entries.ToArray();
            _deliveredCount = snapshot.Length;
            _render!(snapshot);
        }
    }

    public void Dispose()
    {
        lock (_gate)
        {
            _disposed = true;
            ++_generation;
            _queued = false;
            _entries.Clear();
            _post = null;
            _render = null;
        }
    }
}
