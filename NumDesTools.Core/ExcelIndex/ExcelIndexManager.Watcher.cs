namespace NumDesTools.ExcelIndex;

internal sealed partial class ExcelIndexManager
{
    private readonly Func<string, FileSystemWatcher> _createWatcher;
    private int _watcherGeneration;

    private void SetupWatcherForBuild(string root, CancellationToken ct, int generation)
    {
        lock (_stateLock)
            if (!IsCurrentBuild(ct, generation, root))
                return;
        if (!Directory.Exists(root))
            return;

        // Native construction/activation must not hold the lock needed by Excel's Stop.
        // Publish only after activation, then reject/dispose any candidate retired meanwhile.
        var candidate = _createWatcher(root);
        var published = false;
        try
        {
            lock (_stateLock)
                if (!IsCurrentBuild(ct, generation, root))
                    return;
            candidate.IncludeSubdirectories = true;
            candidate.NotifyFilter =
                NotifyFilters.LastWrite | NotifyFilters.Size | NotifyFilters.FileName;
            candidate.Changed += OnFileChanged;
            candidate.Created += OnFileChanged;
            candidate.Deleted += OnFileChanged;
            candidate.Error += OnWatcherError;
            candidate.Renamed += (sender, e) =>
            {
                OnFileChanged(
                    sender,
                    new FileSystemEventArgs(
                        WatcherChangeTypes.Deleted,
                        Path.GetDirectoryName(e.OldFullPath)!,
                        e.OldName!
                    )
                );
                OnFileChanged(sender, e);
            };
            candidate.EnableRaisingEvents = true;
            FileSystemWatcher? previous;
            lock (_stateLock)
            {
                if (!IsCurrentBuild(ct, generation, root))
                    return;
                previous = _watcher;
                _watcher = candidate;
                _watcherGeneration = generation;
                published = true;
            }
            previous?.Dispose();
        }
        finally
        {
            if (!published)
                candidate.Dispose();
        }
    }

    // Caller holds _stateLock; sender identity alone does not cover a project switch
    // while the next watcher's native constructor is still running.
    private bool IsCurrentWatcher(object? sender) =>
        _lifetimeActive
        && _excelsRoot != null
        && !_cts.IsCancellationRequested
        && _watcher != null
        && ReferenceEquals(sender, _watcher)
        && _watcherGeneration == _generation;
}
