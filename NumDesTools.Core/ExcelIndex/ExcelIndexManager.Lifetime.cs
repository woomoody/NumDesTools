namespace NumDesTools.ExcelIndex;

internal sealed partial class ExcelIndexManager
{
    // Zero is the initial legacy lifetime. Host-owned asynchronous work must instead
    // capture a ticket from BeginLifetime on the host's initialization/STA path.
    private long _lifetime;
    private bool _lifetimeActive = true;

    /// <summary>
    /// Starts a fresh add-in ownership epoch, retiring all work from the previous owner.
    /// Call once per valid AutoOpen, before queueing background starts.
    /// </summary>
    public long BeginLifetime()
    {
        lock (_stateLock)
        {
            RetireProjectUnderLock();
            _lifetimeActive = true;
            return ++_lifetime;
        }
    }

    /// <summary>Stops only this owner; late AutoClose cannot stop a newer AutoOpen.</summary>
    public void StopLifetime(long expectedLifetime)
    {
        lock (_stateLock)
        {
            if (!IsCurrentLifetime(expectedLifetime))
                return;
            _lifetimeActive = false;
            RetireProjectUnderLock();
        }
    }

    /// <summary>Starts only for the captured owner; stale queued work is a no-op.</summary>
    public void StartForPathForLifetime(string workbookPath, long expectedLifetime)
    {
        lock (_stateLock)
            if (!IsCurrentLifetime(expectedLifetime))
                return;
        var root = FindExcelsRoot(workbookPath);
        if (root == null)
            return;

        int generation;
        CancellationToken ct;
        lock (_stateLock)
        {
            if (!IsCurrentLifetime(expectedLifetime))
                return;
            if (string.Equals(root, _excelsRoot, StringComparison.OrdinalIgnoreCase))
                return;
            RetireProjectUnderLock();
            _cts = new CancellationTokenSource();
            _excelsRoot = root;
            generation = _generation;
            ct = _cts.Token;
        }

        SetupWatcherForBuild(root, ct, generation);
        var worker = Task.Run(() => BuildIndex(ct, generation, root), ct);
        WorkerTasksForTest?.Enqueue(worker);
    }

    // Caller holds _stateLock.
    private bool IsCurrentLifetime(long expectedLifetime) =>
        _lifetimeActive && expectedLifetime == _lifetime;

    // One state transition retires the project and all its callbacks. Watcher construction
    // and activation are deliberately outside this lock and rejected at publication.
    private void RetireProjectUnderLock()
    {
        _generation++;
        _cts.Cancel();
        ResetFailureRetry();
        ResetBuildRetryUnderLock();
        _watcher?.Dispose();
        _watcher = null;
        _debounceTicket++;
        _debounceTimer?.Dispose();
        _debounceTimer = null;
        lock (_pendingLock)
            _pendingRebuild.Clear();
        _incrementalFailures.Clear();
        _ownedPendingMarkers.Clear(); // Do not delete durable records of retired work.
        _watcherMarkerWrites = 0;
        _watcherMarkerGate = new object();
        ReleaseCacheOwnerUnderLock();
        // A retired worker uses its captured gate; the new project must not wait for it.
        _buildGate = new SemaphoreSlim(1, 1);
        _knownCachePath = null;
        _index = null;
        _excelsRoot = null;
    }
}
