namespace NumDesTools.ExcelIndex;

internal sealed partial class ExcelIndexManager
{
    // 每项目连续失败最多自动重试三次；文件变更仍走原来的 debounce/build gate。
    // 重试只读失败文件，不能每分钟重新给整个项目计算 MD5。
    private static readonly TimeSpan[] FailureRetryDelays =
    [
        TimeSpan.FromMinutes(1),
        TimeSpan.FromMinutes(2),
        TimeSpan.FromMinutes(5),
    ];
    private IDisposable? _failureRetry;
    private int _failureRetryAttempt;
    private long _failureRetryTicket;

    // 调用方持有 _stateLock。
    private void ResetFailureRetry()
    {
        _failureRetry?.Dispose();
        _failureRetry = null;
        _failureRetryAttempt = 0;
        _failureRetryTicket++;
    }

    private bool IsCurrentBuild(CancellationToken ct, int generation, string root) =>
        _lifetimeActive
        && !ct.IsCancellationRequested
        && generation == _generation
        && string.Equals(root, _excelsRoot, StringComparison.OrdinalIgnoreCase);

    private void OnIndexPublished(
        ExcelSearchIndex built,
        CancellationToken ct,
        int generation,
        string root
    )
    {
        lock (_stateLock)
        {
            if (!IsCurrentBuild(ct, generation, root) || !ReferenceEquals(built, _index))
                return;
            if (built.IsComplete)
            {
                ResetFailureRetry();
                return;
            }
            var summary = string.Join(
                "; ",
                built
                    .FailedFiles.OrderBy(p => p.Key, StringComparer.Ordinal)
                    .Take(10)
                    .Select(p =>
                        $"{p.Key} [{(p.Value.HasPreviousVersion ? "stale" : "failed")}] {p.Value.ErrorType}: {p.Value.Message}"
                    )
            );
            _reportFailure(
                $"[ExcelIndex] 索引不完整：{built.FailedFiles.Count} 个文件读取失败；{summary}"
            );
            ScheduleFileFailureRetry(ct, generation, root);
        }
    }

    // 调用方持有 _stateLock。独立于 watcher 的 1s/5s debounce，避免 finally 把退避缩成热循环。
    private void ScheduleFileFailureRetry(CancellationToken ct, int generation, string root)
    {
        if (!IsCurrentBuild(ct, generation, root) || _failureRetry != null)
            return;
        if (_failureRetryAttempt >= FailureRetryDelays.Length)
        {
            _reportFailure(
                "[ExcelIndex] 文件仍读取失败，暂停自动重试；保留失败状态，等待文件变更或重新启动索引"
            );
            return;
        }
        var delay = FailureRetryDelays[_failureRetryAttempt++];
        var ticket = ++_failureRetryTicket;
        _failureRetry = _scheduleFailureRetry(
            delay,
            () => RetryFailedFiles(ct, generation, root, ticket)
        );
    }

    private void RetryFailedFiles(CancellationToken ct, int generation, string root, long ticket)
    {
        SemaphoreSlim gate;
        lock (_stateLock)
        {
            if (!IsCurrentBuild(ct, generation, root)) return;
            gate = _buildGate;
        }
        CacheBuildLease? workerLease = null;
        try
        {
            gate.Wait(ct);
        }
        catch (OperationCanceledException)
        {
            return;
        }
        try
        {
            ExcelSearchIndex? existing;
            lock (_stateLock)
            {
                if (!IsCurrentBuild(ct, generation, root) || ticket != _failureRetryTicket)
                    return;
                _failureRetryTicket++; // 领取后立刻失效，已入队的旧 callback 不能重复领取。
                _failureRetry?.Dispose();
                _failureRetry = null;
                existing = _index;
            }
            if (existing == null || existing.IsComplete)
                return;
            var cachePath = _indexPath(root);
            lock (_stateLock)
            {
                if (!IsCurrentBuild(ct, generation, root))
                    return;
                _knownCachePath = cachePath;
                _cacheBuildLock ??= new CacheBuildLease(IndexCachePending.AcquireBuildLock(cachePath));
                workerLease = _cacheBuildLock;
                workerLease.AddWorker();
                _ownedPendingMarkers.Add(IndexCachePending.Begin(cachePath, root));
            }
            ExcelSearchIndex built;
            using (var buildCt = WaitForRoom(ct))
            {
                if (buildCt == null)
                    return;
                built = new ExcelIndexBuilder(root).RetryFailedFiles(existing, buildCt.Token);
            }
            ct.ThrowIfCancellationRequested();
            built.BuildSortedKeys();
            lock (_stateLock)
                if (!IsCurrentBuild(ct, generation, root))
                    return;
            SaveForCurrentBuild(built, cachePath, ct, generation, root);
            lock (_stateLock)
            {
                if (!IsCurrentBuild(ct, generation, root))
                    return;
                _index = built;
                ClearOwnedMarkersIfCurrent(built, ct, generation, root);
            }
            OnIndexPublished(built, ct, generation, root);
        }
        catch (OperationCanceledException) when (!ct.IsCancellationRequested)
        {
            lock (_stateLock)
                ScheduleFileFailureRetry(ct, generation, root);
        }
        catch (OperationCanceledException) { }
        catch (Exception ex)
        {
            // 后台定时器异常不逃逸到宿主；仍保留旧快照及其失败状态。
            _reportFailure(
                $"[ExcelIndex] failed-file retry error: {ex.GetType().Name}: {ex.Message}"
            );
            lock (_stateLock)
                ScheduleFileFailureRetry(ct, generation, root);
        }
        finally
        {
            lock (_stateLock) ReleaseWorkerLeaseUnderLock(workerLease);
            gate.Release();
        }
    }
}
