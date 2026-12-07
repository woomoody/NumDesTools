using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;

namespace NumDesTools.ExcelIndex;

/// <summary>
/// 搜索索引单例管理器：后台构建、FileSystemWatcher 增量更新、O(1) 精确查询。
/// </summary>
internal sealed partial class ExcelIndexManager
{
    public static readonly ExcelIndexManager Instance = new();

    private ExcelIndexManager()
        : this(
            ExcelSearchIndex.GetIndexPath,
            PluginLog.Write,
            (delay, callback) =>
                new System.Threading.Timer(_ => callback(), null, delay, Timeout.InfiniteTimeSpan)
        ) { }

    internal ExcelIndexManager(
        Func<string, string> indexPath,
        Action<string> reportFailure,
        Func<TimeSpan, Action, IDisposable> scheduleFailureRetry,
        Func<string, FileSystemWatcher>? createWatcher = null,
        Func<TimeSpan, Action, IDisposable>? scheduleDebounce = null
    )
    {
        _indexPath = indexPath;
        _reportFailure = reportFailure;
        _scheduleFailureRetry = scheduleFailureRetry;
        _createWatcher = createWatcher ?? (root => new FileSystemWatcher(root, "*.xlsx"));
        _scheduleDebounce =
            scheduleDebounce
            ?? (
                (delay, callback) =>
                    new System.Threading.Timer(
                        _ => callback(),
                        null,
                        delay,
                        Timeout.InfiniteTimeSpan
                    )
            );
    }

    private readonly Func<string, string> _indexPath;
    private readonly Action<string> _reportFailure;
    private readonly Func<TimeSpan, Action, IDisposable> _scheduleFailureRetry;
    internal ConcurrentQueue<Task>? WorkerTasksForTest;
    internal Action<string, string>? BeforePublishForTest;

    private volatile ExcelSearchIndex? _index;
    private volatile string? _excelsRoot;
    private FileSystemWatcher? _watcher;

    private readonly ConcurrentDictionary<string, byte> _pendingRebuild = new(
        StringComparer.OrdinalIgnoreCase
    );
    private IDisposable? _debounceTimer;
    private CancellationTokenSource _cts = new();
    private readonly object _stateLock = new();
    private readonly object _pendingLock = new();
    private SemaphoreSlim _buildGate = new(1, 1);
    // Do not mutate a published snapshot when the manager itself fails.
    private readonly Dictionary<string, IndexFileFailure> _incrementalFailures = new(StringComparer.OrdinalIgnoreCase);
    private readonly List<string> _ownedPendingMarkers = new();
    private string? _knownCachePath;
    private CacheBuildLease? _cacheBuildLock;
    private int _generation;
    private object _watcherMarkerGate = new();
    private int _watcherMarkerWrites;
    // At most one recovery scan per manager, including retired generations.
    private bool _recoveryRunning;
    private DateTime _nextRecoveryUtc;

    // All reference operations are protected by _stateLock. The manager owns one
    // reference and every scheduled/running worker owns another until its finally.
    private sealed class CacheBuildLease(FileStream stream)
    {
        private int _references = 1;
        public int Workers { get; private set; }
        public void AddWorker() { _references++; Workers++; }
        public void ReleaseWorker() { Workers--; Release(); }
        public void Release() { if (--_references == 0) stream.Dispose(); }
    }

    private void ReleaseCacheOwnerUnderLock()
    {
        var lease = _cacheBuildLock;
        _cacheBuildLock = null;
        lease?.Release();
    }

    private void ReleaseWorkerLeaseUnderLock(CacheBuildLease? lease)
    {
        if (lease == null) return;
        if (lease.Workers == 1 && ReferenceEquals(_cacheBuildLock, lease))
            ReleaseCacheOwnerUnderLock();
        lease.ReleaseWorker();
    }

    public bool IsReady => _index != null;
    public ExcelSearchIndex? Index => _index;
    public string? ExcelsRoot => _excelsRoot;

    /// <summary>FileSystemWatcher 检测到变化但新索引尚未建完，搜索结果可能来自旧索引。</summary>
    public bool IsOutdated { get { lock (_stateLock) return _pendingRebuild.Count > 0 || _incrementalFailures.Count > 0 || _index is { IsComplete: false }; } }

    /// <summary>Execute against one project/index pair while project switches are excluded.</summary>
    internal bool TryUseProjectIndex<T>(string workbookPath, Func<ExcelSearchIndex, string, T> operation, out T result)
    {
        var requested = FindExcelsRoot(workbookPath);
        lock (_stateLock)
        {
            result = default!;
            if (requested == null || _excelsRoot == null
                || !string.Equals(requested, _excelsRoot, StringComparison.OrdinalIgnoreCase))
                return false;
            var index = EnsureIndexLoaded();
            if (index == null)
                return false;
            if (!index.MatchesRoot(_excelsRoot))
                throw new InvalidOperationException("索引项目与当前目录不匹配，请重试。");
            result = operation(index, _excelsRoot);
            var failures = QueryFailuresUnderLock(index);
            if (failures.Count > 0)
            {
                if (result is IndexQueryResult query)
                {
                    result = (T)(object)new IndexQueryResult(IndexQueryStatus.Incomplete, query.Matches, failures);
                    return true;
                }
                // List-only UI callers may show stale matches after warning; model/writer
                // consumers get no usable output from the exception.
                throw new IncompleteIndexException(failures,
                    result as List<(string file, string sheet, int row, int col)>);
            }
            return true;
        }
    }

    // Warm snapshot searches need one probe. A cold load retains the second probe
    // after source hashing: hashing can overlap another process publishing a marker.
    internal bool TrySearchProjectIndex(string workbookPath, string value, int colFilter,
        IndexSearchMode mode, bool emptyWildcard, out IndexQueryResult result)
    {
        var requested = FindExcelsRoot(workbookPath);
        lock (_stateLock)
        {
            result = new(IndexQueryStatus.Unavailable, [], new Dictionary<string, IndexFileFailure>());
            if (requested == null || _excelsRoot == null ||
                !string.Equals(requested, _excelsRoot, StringComparison.OrdinalIgnoreCase))
                return false;
            var cold = _index == null;
            var index = EnsureIndexLoaded();
            if (index == null) return false;
            if (!index.MatchesRoot(_excelsRoot))
                throw new InvalidOperationException("索引项目与当前目录不匹配，请重试。");
            if (cold && !emptyWildcard && _knownCachePath != null)
                RecordPendingMarker(_knownCachePath, _excelsRoot);
            if (emptyWildcard)
            {
                var failures = QueryFailuresUnderLock(index);
                result = new(failures.Count == 0 ? IndexQueryStatus.Complete : IndexQueryStatus.Incomplete,
                    [], failures);
            }
            else
                result = SearchSnapshotUnderLock(index, _excelsRoot, value, colFilter, mode);
            return true;
        }
    }

    public bool IsCurrentProject(string workbookPath)
    {
        var root = FindExcelsRoot(workbookPath);
        return root != null && string.Equals(root, _excelsRoot, StringComparison.OrdinalIgnoreCase);
    }

    public void Stop()
    {
        lock (_stateLock)
        {
            _lifetimeActive = false;
            RetireProjectUnderLock();
        }
    }

    /// <summary>按 sheet 名搜索，返回 (absPath, sheetName, row=1, col=1) 列表。</summary>
    public static List<(string file, string sheet, int row, int col)> SearchSheetNameFromIndex(
        string findValue,
        bool isContains,
        ExcelSearchIndex index,
        string excelsRoot
    )
    {
        if (!index.MatchesRoot(excelsRoot))
            throw new InvalidOperationException("Index project does not match the requested root.");
        var root = excelsRoot.TrimEnd(Path.DirectorySeparatorChar) + Path.DirectorySeparatorChar;
        var result = new List<(string, string, int, int)>();

        foreach (var group in index.AllSheets.GroupBy(pair => pair.FileId))
        {
            var fid = group.Key;
            var relPath = fid < index.Files.Count ? index.Files[fid] : "";
            var absPath = root + relPath.Replace('/', Path.DirectorySeparatorChar);
            var fileName = Path.GetFileName(absPath);
            bool fileMatch = isContains ? fileName.Contains(findValue + ".xlsx") : fileName == findValue + ".xlsx";
            if (fileMatch)
            {
                result.Add((absPath, index.Sheets[group.First().SheetId], 1, 1));
                continue;
            }
            foreach (var (_, sid) in group)
            {
                var sheet = sid < index.Sheets.Count ? index.Sheets[sid] : "";
                if (!sheet.Contains('#') && (isContains ? sheet.Contains(findValue) : sheet == findValue))
                    result.Add((absPath, sheet, 1, 1));
            }
        }
        return result;
    }

    // ── 启动 ────────────────────────────────────────────────────────────────

    /// <summary>插件加载时调用，传入当前工作簿路径，后台异步构建索引。</summary>
    public void StartForPath(string workbookPath)
    {
        long lifetime;
        lock (_stateLock)
        {
            // Keep explicit legacy Stop/Start restartable. Already-entered starts still
            // carry the captured ticket and cannot cross Stop or BeginLifetime.
            if (!_lifetimeActive)
            {
                _lifetime++;
                _lifetimeActive = true;
            }
            lifetime = _lifetime;
        }
        StartForPathForLifetime(workbookPath, lifetime);
    }

    // ── 搜索 ────────────────────────────────────────────────────────────────

    /// <summary>
    /// 确保 _index 不为 null：如果内存索引为空且磁盘有缓存，从磁盘加载。
    /// 避免搜索时因索引未加载而 fallback 到全文件扫描。
    /// </summary>
    private ExcelSearchIndex? EnsureIndexLoaded()
    {
        var idx = _index;
        if (idx != null && _knownCachePath != null && _excelsRoot != null)
            RecordPendingMarker(_knownCachePath, _excelsRoot);
        if (idx != null)
            return idx;
        if (_excelsRoot == null)
            return null;

        var jsonPath = _indexPath(_excelsRoot);
        var disk = ExcelSearchIndex.LoadFromDisk(jsonPath);
        if (disk == null || !disk.MatchesRoot(_excelsRoot))
            return null;

        _knownCachePath = jsonPath;
        var markerClean = RecordPendingMarker(jsonPath, _excelsRoot);

        PluginLog.Verbose("[ExcelIndex] loaded from disk cache on search request");
        disk.BuildSortedKeys();
        _index = disk;
        if (disk.IsComplete)
        {
            // A cold snapshot is not authoritative until its source fingerprints
            // have been checked off the querying thread.
            _incrementalFailures.TryAdd(MarkerFailureKey(_excelsRoot), new IndexFileFailure(
                true, "IndexValidating", "正在后台验证索引缓存。", DateTime.UtcNow));
            if (markerClean) ScheduleRecoveryUnderLock(jsonPath, _excelsRoot, disk);
        }
        return disk;
    }

    /// <summary>
    /// 兼容入口：仅完整索引返回列表；null 表示未就绪或读取失败。
    /// 新消费端使用 SearchWithStatus 区分这两种状态，并展示过期结果/失败文件而非反复全扫。
    /// </summary>
    public List<(string file, string sheet, int row, int col)>? TrySearch(
        string value,
        int colFilter = 0
    )
    {
        var result = SearchWithStatus(value, colFilter);
        return result.Status == IndexQueryStatus.Complete ? result.Matches : null;
    }

    /// <summary>前缀查询兼容入口；不完整或未就绪返回 null。</summary>
    public List<(string file, string sheet, int row, int col)>? TrySearchPrefix(
        string prefix,
        int colFilter = 0
    )
    {
        var result = SearchWithStatus(prefix, colFilter, IndexSearchMode.Prefix);
        return result.Status == IndexQueryStatus.Complete ? result.Matches : null;
    }

    /// <summary>包含查询兼容入口（仍 cap 500）；不完整或未就绪返回 null。</summary>
    public List<(string file, string sheet, int row, int col)>? TrySearchContains(
        string keyword,
        int colFilter = 0
    )
    {
        var result = SearchWithStatus(keyword, colFilter, IndexSearchMode.Contains);
        return result.Status == IndexQueryStatus.Complete ? result.Matches : null;
    }

    /// <summary>查询同一快照的命中和完整性；Incomplete 不应触发无界全盘 fallback。</summary>
    public IndexQueryResult SearchWithStatus(
        string value,
        int colFilter = 0,
        IndexSearchMode mode = IndexSearchMode.Exact
    )
    {
        lock (_stateLock)
            return SearchWithStatusUnderLock(value, colFilter, mode);
    }

    private IndexQueryResult SearchWithStatusUnderLock(string value, int colFilter, IndexSearchMode mode)
    {
        var idx = EnsureIndexLoaded();
        var root = _excelsRoot ?? "";
        return SearchSnapshotUnderLock(idx, root, value, colFilter, mode);
    }

    // Caller owns _stateLock; index/root come from that same locked snapshot.
    private IndexQueryResult SearchSnapshotUnderLock(ExcelSearchIndex? idx, string root,
        string value, int colFilter, IndexSearchMode mode)
    {
        if (
            idx == null
            || !idx.MatchesRoot(root)
            || (mode == IndexSearchMode.Prefix && idx.SortedKeys == null && idx.IsComplete)
        )
            return new(
                IndexQueryStatus.Unavailable,
                [],
                new Dictionary<string, IndexFileFailure>()
            );

        IEnumerable<CellHit> hits = mode switch
        {
            IndexSearchMode.Exact => idx.Exact.GetValueOrDefault(value) ?? [],
            IndexSearchMode.Prefix => idx.SearchByPrefix(value),
            IndexSearchMode.Contains => idx.SearchByContains(
                value,
                StringComparison.OrdinalIgnoreCase,
                colFilter: colFilter
            ),
            _ => throw new ArgumentOutOfRangeException(nameof(mode)),
        };
        if (colFilter > 0)
            hits = hits.Where(h => h.Col == colFilter);
        var matches = hits.Select(h =>
                (
                    Path.Combine(
                        root,
                        idx.Files[h.FileId].Replace('/', Path.DirectorySeparatorChar)
                    ),
                    idx.Sheets[h.SheetId],
                    h.Row,
                    h.Col
                )
            )
            .ToList();
        var failures = QueryFailuresUnderLock(idx);
        return new(
            failures.Count == 0 ? IndexQueryStatus.Complete : IndexQueryStatus.Incomplete,
            matches,
            new System.Collections.ObjectModel.ReadOnlyDictionary<string, IndexFileFailure>(
                failures
            )
        );
    }

    // The watcher queue is part of the same state-locked snapshot as the index.
    // An unchanged hit may be shown, but it is not authoritative until rebuilt.
    private Dictionary<string, IndexFileFailure> QueryFailuresUnderLock(ExcelSearchIndex index)
    {
        var failures = new Dictionary<string, IndexFileFailure>(index.FailedFiles, StringComparer.OrdinalIgnoreCase);
        foreach (var failure in _incrementalFailures)
            failures[failure.Key] = failure.Value;
        lock (_pendingLock)
            foreach (var path in _pendingRebuild.Keys)
                if (!failures.ContainsKey(path))
                {
                    var relative = Path.GetRelativePath(index.ExcelsRoot, path).Replace('\\', '/');
                    var hasPrevious = index.Files.Contains(relative, StringComparer.OrdinalIgnoreCase);
                    failures[path] = new IndexFileFailure(hasPrevious, "IndexUpdating", "文件变更等待索引更新，已有结果可能过期。", DateTime.UtcNow);
                }
        return failures;
    }

    // ── 构建 ────────────────────────────────────────────────────────────────

    private static string CacheFailureKey(string root) => "缓存验证: " + root;
    private static string MarkerFailureKey(string root) => "缓存事务: " + root;

    // Caller holds _stateLock. Marker/read errors are incomplete, never an empty hit.
    private bool RecordPendingMarker(string path, string root)
    {
        try
        {
            IndexCachePending.EnsureClean(path);
            if (_incrementalFailures.ContainsKey(MarkerFailureKey(root)) && _index != null)
                ScheduleRecoveryUnderLock(path, root, _index);
            return true;
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            _incrementalFailures[MarkerFailureKey(root)] = new IndexFileFailure(
                true, ex.GetType().Name, ex.Message, DateTime.UtcNow);
            return false;
        }
    }

    // Caller holds _stateLock. No source enumeration or hashing occurs here.
    private void ScheduleRecoveryUnderLock(string path, string root, ExcelSearchIndex snapshot)
    {
        var key = MarkerFailureKey(root);
        if (_recoveryRunning || DateTime.UtcNow < _nextRecoveryUtc || !snapshot.IsComplete ||
            !_pendingRebuild.IsEmpty || _watcherMarkerWrites != 0 ||
            !_incrementalFailures.TryGetValue(key, out var originalFailure)) return;
        var generation = _generation;
        var ct = _cts.Token;
        var gate = _buildGate;
        _recoveryRunning = true;
        var worker = Task.Run(() =>
        {
            var acquired = false;
            try
            {
                gate.Wait(ct);
                acquired = true;
                lock (_stateLock)
                    if (!IsCurrentBuild(ct, generation, root) || !ReferenceEquals(_index, snapshot) ||
                        _pendingRebuild.Count != 0 || _watcherMarkerWrites != 0 ||
                        !_incrementalFailures.TryGetValue(key, out var beforeScan) ||
                        !ReferenceEquals(beforeScan, originalFailure)) return;
                using var room = WaitForRoom(ct);
                if (room == null) return;
                var token = room.Token;
                token.ThrowIfCancellationRequested();
                using var recoveryLock = IndexCachePending.AcquireBuildLock(path);
                IndexCachePending.EnsureClean(path);
                IndexCacheFreshness.EnsureCurrent(snapshot, token);
                token.ThrowIfCancellationRequested();
                IndexCachePending.EnsureClean(path);
                lock (_stateLock)
                {
                    if (IsCurrentBuild(ct, generation, root) && !token.IsCancellationRequested &&
                        ReferenceEquals(_index, snapshot) && _knownCachePath == path &&
                        _watcherMarkerWrites == 0 && _pendingRebuild.IsEmpty &&
                        _incrementalFailures.TryGetValue(key, out var current) &&
                        ReferenceEquals(current, originalFailure))
                        _incrementalFailures.Remove(key);
                }
            }
            catch (OperationCanceledException) when (ct.IsCancellationRequested) { }
            catch (Exception ex)
            {
                lock (_stateLock)
                {
                    if (IsCurrentBuild(ct, generation, root) && ReferenceEquals(_index, snapshot) &&
                        _incrementalFailures.TryGetValue(key, out var current) && ReferenceEquals(current, originalFailure))
                        _incrementalFailures[key] = new IndexFileFailure(true, ex.GetType().Name, ex.Message, DateTime.UtcNow);
                }
                _reportFailure($"[ExcelIndex] recovery validation failed: {ex.GetType().Name}: {ex.Message}");
            }
            finally
            {
                lock (_stateLock)
                {
                    _recoveryRunning = false;
                    // Do not turn repeated searches into repeated full scans.
                    _nextRecoveryUtc = DateTime.UtcNow + RetryDelay;
                }
                if (acquired) gate.Release();
            }
        });
        WorkerTasksForTest?.Enqueue(worker);
    }

    private static IndexFileFailure? CheckCachedSnapshot(ExcelSearchIndex index)
    {
        if (!index.IsComplete)
            return null;
        try { IndexCacheFreshness.EnsureCurrent(index); return null; }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            return new IndexFileFailure(true, ex.GetType().Name, ex.Message, DateTime.UtcNow);
        }
    }

    private void SaveForCurrentBuild(ExcelSearchIndex index, string path, CancellationToken ct, int generation, string root)
    {
        if (!index.SaveToDisk(path, (temp, target) =>
        {
            BeforePublishForTest?.Invoke(root, temp);
            lock (_stateLock)
            {
                if (!IsCurrentBuild(ct, generation, root))
                    return false;
                File.Move(temp, target, overwrite: true);
                return true;
            }
        }))
            throw new IOException("Index cache could not be saved: " + path);
    }

    private void BuildIndex(CancellationToken ct, int generation, string root)
    {
        // 与增量更新共用一把锁：两边同时建就是两份新索引同时在内存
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
                if (!IsCurrentBuild(ct, generation, root))
                    return;
                existing = _index;
            }
            var jsonPath = _indexPath(root);
            // 查询可能已加载同项目快照；再反序列化会同时留下两份旧索引。
            lock (_stateLock)
                if (IsCurrentBuild(ct, generation, root))
                {
                    _knownCachePath = jsonPath;
                    _cacheBuildLock ??= new CacheBuildLease(IndexCachePending.AcquireBuildLock(jsonPath));
                    workerLease = _cacheBuildLock;
                    workerLease.AddWorker();
                    _ownedPendingMarkers.Add(IndexCachePending.Begin(jsonPath, root));
                }
                else return;
            existing ??= ExcelSearchIndex.LoadFromDisk(jsonPath);
            if (
                existing != null
                && !existing.MatchesRoot(root)
            )
                existing = null;

            var cacheFailure = existing == null ? null : CheckCachedSnapshot(existing);

            // 构建期间用旧索引提供服务，不置 null，避免 fallback 全扫
            lock (_stateLock)
            {
                if (!IsCurrentBuild(ct, generation, root))
                    return;
                if (cacheFailure != null)
                    _incrementalFailures[CacheFailureKey(root)] = cacheFailure;
                if (existing != null && _index == null)
                    _index = existing;
            }

            PluginLog.Verbose(
                $"[ExcelIndex] building index for {root}  existing={existing != null}"
            );

            ExcelSearchIndex built;
            using (var buildCt = WaitForRoom(ct))
            {
                if (buildCt is null)
                    return;
                try
                {
                    built = new ExcelIndexBuilder(root).Build(existing, ct: buildCt.Token);
                }
                catch (OperationCanceledException) when (!ct.IsCancellationRequested)
                {
                    PluginLog.Write("[ExcelIndex] 有大操作开始，本次构建中止，稍后重来");
                    ScheduleRetry(() => BuildIndex(ct, generation, root), ct, generation, root);
                    return;
                }
            }
            if (ct.IsCancellationRequested)
                return;

            // 内容没变时 Build 原样返回 existing：只补排序，不重写 70MB 的磁盘缓存
            if (built.SortedKeys is null)
                built.BuildSortedKeys();
            // _buildGate 已串行化磁盘写入；不要持有查询/Stop 的状态锁序列化大缓存。
            lock (_stateLock)
                if (!IsCurrentBuild(ct, generation, root))
                    return;
            SaveForCurrentBuild(built, jsonPath, ct, generation, root);
            lock (_stateLock)
            {
                if (!IsCurrentBuild(ct, generation, root))
                    return;
                _index = built;
            }
            lock (_stateLock)
                if (IsCurrentBuild(ct, generation, root) && ReferenceEquals(_index, built))
                {
                    _incrementalFailures.Remove(CacheFailureKey(root));
                    ClearOwnedMarkersIfCurrent(built, ct, generation, root);
                }
            OnIndexPublished(built, ct, generation, root);
            PluginLog.Verbose(
                $"[ExcelIndex] ready  keys={built.Exact.Count}  files={built.Files.Count}"
            );
        }
        catch (OperationCanceledException) { }
        catch (OutOfMemoryException)
        {
            // 丢掉半成品、保留旧索引，把内存还给其它功能；稍后再试
            ReleaseAfterOom();
            ScheduleRetry(() => BuildIndex(ct, generation, root), ct, generation, root);
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            lock (_stateLock)
                if (IsCurrentBuild(ct, generation, root))
                    _incrementalFailures[CacheFailureKey(root)] = new IndexFileFailure(
                        _index != null, ex.GetType().Name, ex.Message, DateTime.UtcNow);
            PluginLog.Write($"[ExcelIndex] build error: {ex.Message}");
            ScheduleRetry(() => BuildIndex(ct, generation, root), ct, generation, root);
        }
        catch (Exception ex)
        {
            PluginLog.Write($"[ExcelIndex] build error: {ex.Message}");
        }
        finally
        {
            lock (_stateLock) ReleaseWorkerLeaseUnderLock(workerLease);
            gate.Release();
        }
    }

    // ── 内存保护 ────────────────────────────────────────────────────────────
    // 索引可以慢、可以暂时旧，但不能把 Excel 进程拖进 OOM。重建期间新旧两份索引同时在内存（峰值 ~2GB），
    // 所以：有大操作在跑或内存已紧张时先等；重建途中有大操作开始就中止；真 OOM 了就放弃本次、回收、稍后重来。

    private const int MemoryLoadLimitPercent = 85;
    private static readonly TimeSpan RetryDelay = TimeSpan.FromMinutes(1);

    /// <summary>等到可以构建时返回一个“大操作开始即取消”的令牌；ct 被取消返回 null。</summary>
    private static CancellationTokenSource? WaitForRoom(CancellationToken ct)
    {
        var logged = false;
        while (!ct.IsCancellationRequested)
        {
            var load = MemoryLoadPercent();
            var reason =
                HeavyWork.IsBusy ? "导出进行中"
                : load >= MemoryLoadLimitPercent ? $"系统内存占用 {load}%"
                : null;
            if (reason is null)
                return CancellationTokenSource.CreateLinkedTokenSource(ct, HeavyWork.Token);
            if (!logged)
            {
                PluginLog.Write($"[ExcelIndex] 推迟重建：{reason}");
                logged = true;
            }
            ct.WaitHandle.WaitOne(TimeSpan.FromSeconds(5));
        }
        return null;
    }

    // 系统物理内存占用百分比（GC 上次回收时的快照，够用来判断“是不是已经很紧”）
    private static int MemoryLoadPercent()
    {
        var info = GC.GetGCMemoryInfo();
        return info.TotalAvailableMemoryBytes <= 0
            ? 0
            : (int)(info.MemoryLoadBytes * 100 / info.TotalAvailableMemoryBytes);
    }

    private static void ReleaseAfterOom()
    {
        PluginLog.Write(
            $"[ExcelIndex] 构建内存不足，已放弃本次（保留旧索引），{RetryDelay.TotalMinutes:0} 分钟后重试"
        );
        GC.Collect(2, GCCollectionMode.Forced, blocking: true, compacting: true);
    }

    // ── FileSystemWatcher ────────────────────────────────────────────────────

    private void SetupWatcher(string root)
    {
        CancellationToken ct;
        int generation;
        lock (_stateLock)
        {
            ct = _cts.Token;
            generation = _generation;
        }
        SetupWatcherForBuild(root, ct, generation);
    }

    private void OnWatcherError(object? sender, ErrorEventArgs e)
    {
        string root;
        lock (_stateLock)
        {
            // 溢出说明事件已丢失，不能仅信任待办路径；原 Build 会全枚举并逐文件 MD5。
            // 已退休 watcher 的晚到错误不能污染新项目或 Stop 后的待办。
            if (!IsCurrentWatcher(sender))
                return;
            PluginLog.Write(
                $"[ExcelIndex] watcher error ({e.GetException().GetType().Name}); scheduling full content validation"
            );
            root = _excelsRoot!;
        }
        OnFileChanged(sender, new FileSystemEventArgs(WatcherChangeTypes.All, root, string.Empty));
    }

    private void OnFileChanged(object? sender, FileSystemEventArgs e)
    {
        object markerGate;
        lock (_stateLock)
        {
            if (!IsCurrentWatcher(sender))
                return;
            markerGate = _watcherMarkerGate;
        }
        // Native watcher callbacks run off the UI thread. Serialize duplicate events
        // for this generation, but do not hold the project state lock during flush.
        lock (markerGate)
        {
            string root;
            int generation;
            CancellationToken ct;
            string? path;
            CacheBuildLease? writerLease = null;
            lock (_stateLock)
            {
                if (!IsCurrentWatcher(sender)) return;
                root = _excelsRoot!;
                generation = _generation;
                ct = _cts.Token;
                path = _knownCachePath;
                lock (_pendingLock)
                {
                    var duplicate = _pendingRebuild.ContainsKey(e.FullPath);
                    _pendingRebuild[e.FullPath] = 0;
                    if (duplicate && _ownedPendingMarkers.Count != 0 && _cacheBuildLock != null)
                    {
                        ScheduleDebounceUnderLock(TimeSpan.FromSeconds(5));
                        return;
                    }
                }
                _watcherMarkerWrites++;
                if (_cacheBuildLock != null)
                {
                    writerLease = _cacheBuildLock;
                    writerLease.AddWorker();
                }
            }
            try
            {
                path ??= _indexPath(root);
                if (writerLease == null)
                {
                    FileStream? acquired = null;
                    try { acquired = IndexCachePending.AcquireBuildLock(path); }
                    catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
                    {
                        // A competing build holds the lock. A fresh uniquely named
                        // record may still be created: recovery only deletes the
                        // captured pre-build set, never a later record. An incomplete
                        // record is conservatively rejected by recovery.
                        PluginLog.Verbose($"[ExcelIndex] watcher lock unavailable: {ex.Message}");
                    }
                    if (acquired != null)
                    {
                        lock (_stateLock)
                        {
                            if (!IsCurrentBuild(ct, generation, root)) { acquired.Dispose(); return; }
                            if (_cacheBuildLock == null)
                                _cacheBuildLock = new CacheBuildLease(acquired);
                            else
                                acquired.Dispose();
                            writerLease = _cacheBuildLock;
                            writerLease.AddWorker();
                            _knownCachePath = path;
                        }
                    }
                }
                var marker = IndexCachePending.Begin(path, root);
                lock (_stateLock)
                    if (IsCurrentBuild(ct, generation, root))
                        _ownedPendingMarkers.Add(marker);
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                lock (_stateLock)
                    if (IsCurrentBuild(ct, generation, root))
                        _incrementalFailures[e.FullPath] = new IndexFileFailure(
                            _index != null, ex.GetType().Name, "持久化待办失败：" + ex.Message, DateTime.UtcNow);
                PluginLog.Write($"[ExcelIndex] watcher pending persistence error: {ex.Message}");
            }
            finally
            {
                lock (_stateLock)
                {
                    var current = IsCurrentBuild(ct, generation, root);
                    if (current)
                    {
                        _watcherMarkerWrites--;
                        ScheduleDebounceUnderLock(TimeSpan.FromSeconds(5));
                    }
                    if (writerLease != null)
                    {
                        // The manager retains its owner reference during debounce;
                        // retirement or the actual worker releases that reference.
                        if (!current) ReleaseWorkerLeaseUnderLock(writerLease);
                        else writerLease.ReleaseWorker();
                    }
                }
            }
        }
    }

    private void IncrementalRebuild()
    {
        string root;
        int generation;
        CancellationToken ct;
        string[] files;
        SemaphoreSlim gate;
        CacheBuildLease? workerLease = null;
        lock (_stateLock)
        {
            if (_excelsRoot == null || !IsCurrentBuild(_cts.Token, _generation, _excelsRoot))
                return;
            if (_watcherMarkerWrites != 0)
                return; // The marker writer schedules another debounce in its finally.
            root = _excelsRoot;
            generation = _generation;
            ct = _cts.Token;
            gate = _buildGate;
            _debounceTicket++;
            _debounceTimer?.Dispose();
            _debounceTimer = null;
            lock (_pendingLock)
            {
                files = _pendingRebuild.Keys.ToArray();
                if (files.Length != 0)
                {
                    try
                    {
                        var path = _knownCachePath ?? _indexPath(root);
                        _knownCachePath = path;
                        _cacheBuildLock ??= new CacheBuildLease(IndexCachePending.AcquireBuildLock(path));
                        _ownedPendingMarkers.Add(IndexCachePending.Begin(path, root));
                        workerLease = _cacheBuildLock;
                        workerLease.AddWorker();
                    }
                    catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
                    {
                        if (_cacheBuildLock is { Workers: 0 })
                            ReleaseCacheOwnerUnderLock();
                        foreach (var file in files)
                            _incrementalFailures[file] = new IndexFileFailure(
                                _index != null, ex.GetType().Name, ex.Message, DateTime.UtcNow);
                        ScheduleDebounceUnderLock(RetryDelay);
                        return;
                    }
                }
                _pendingRebuild.Clear();
            }
        }
        if (files.Length == 0)
            return;

        try
        {
        var worker = Task.Run(async () =>
        {
            var acquired = false;
            var requeued = false;
            try
            {
                await gate.WaitAsync().ConfigureAwait(false);
                acquired = true;
                lock (_stateLock)
                    if (!IsCurrentBuild(ct, generation, root))
                        return;
                PluginLog.Verbose($"[ExcelIndex] incremental rebuild changed={files.Length}");
                var jsonPath = _indexPath(root);
                var existing = _index ?? ExcelSearchIndex.LoadFromDisk(jsonPath);
                if (
                    existing != null
                    && !existing.MatchesRoot(root)
                )
                    existing = null;
                ExcelSearchIndex built;
                using (var buildCt = WaitForRoom(ct))
                {
                    if (buildCt is null)
                        return;
                    try
                    {
                        built = new ExcelIndexBuilder(root).Build(existing, ct: buildCt.Token);
                    }
                    catch (OperationCanceledException) when (!ct.IsCancellationRequested)
                    {
                        PluginLog.Write("[ExcelIndex] 有大操作开始，本次增量中止，稍后重来");
                        Requeue(files, ct, generation, root);
                        requeued = true;
                        return;
                    }
                }
                ct.ThrowIfCancellationRequested();
                if (ReferenceEquals(built, existing))
                {
                    PluginLog.Verbose("[ExcelIndex] incremental: 内容未变，复用现有索引");
                    SaveForCurrentBuild(built, jsonPath, ct, generation, root);
                    ClearOwnedMarkersIfCurrent(built, ct, generation, root);
                    ClearIncrementalFailures(files, ct, generation, root);
                    return;
                }
                built.BuildSortedKeys();
                lock (_stateLock)
                    if (!IsCurrentBuild(ct, generation, root))
                        return;
                SaveForCurrentBuild(built, jsonPath, ct, generation, root);
                lock (_stateLock)
                {
                    if (!IsCurrentBuild(ct, generation, root))
                        return;
                    _index = built;
                    ClearOwnedMarkersIfCurrent(built, ct, generation, root);
                }
                ClearIncrementalFailures(files, ct, generation, root);
                OnIndexPublished(built, ct, generation, root);
                PluginLog.Verbose("[ExcelIndex] incremental done");
            }
            catch (OperationCanceledException) { }
            catch (OutOfMemoryException)
            {
                ReleaseAfterOom();
                Requeue(files, ct, generation, root, RetryDelay);
                requeued = true;
            }
            catch (Exception ex)
            {
                PluginLog.Write($"[ExcelIndex] incremental error: {ex.Message}");
                lock (_stateLock)
                {
                    if (IsCurrentBuild(ct, generation, root))
                    {
                        foreach (var file in files)
                            _incrementalFailures[file] = new IndexFileFailure(
                                _index != null, ex.GetType().Name, ex.Message, DateTime.UtcNow);
                        Requeue(files, ct, generation, root, RetryDelay);
                        requeued = true;
                    }
                }
            }
            finally
            {
                try
                {
                    lock (_stateLock)
                    {
                        bool pending;
                        lock (_pendingLock)
                            pending = _pendingRebuild.Count > 0;
                        // 放回待办的已按自己的间隔排好，这里不再改成 1 秒
                        if (pending && !requeued && IsCurrentBuild(ct, generation, root))
                            ScheduleDebounceUnderLock(TimeSpan.FromSeconds(1));
                    }
                }
                finally
                {
                    // Retirement/rescheduling is part of the serialized worker, too.
                    lock (_stateLock) ReleaseWorkerLeaseUnderLock(workerLease);
                    if (acquired) gate.Release();
                }
            }
        });
        WorkerTasksForTest?.Enqueue(worker);
        }
        catch (Exception ex)
        {
            lock (_stateLock)
            {
                ReleaseWorkerLeaseUnderLock(workerLease);
                if (IsCurrentBuild(ct, generation, root))
                {
                    foreach (var file in files)
                        _incrementalFailures[file] = new IndexFileFailure(
                            _index != null, ex.GetType().Name, ex.Message, DateTime.UtcNow);
                    Requeue(files, ct, generation, root, RetryDelay);
                }
            }
        }
    }

    private void ClearOwnedMarkersIfCurrent(ExcelSearchIndex built, CancellationToken ct, int generation, string root)
    {
        lock (_stateLock)
        {
            if (!IsCurrentBuild(ct, generation, root) || !built.IsComplete)
                return;
            if (_watcherMarkerWrites != 0)
                return;
            lock (_pendingLock)
            {
                if (_pendingRebuild.Count != 0)
                    return;
                if (_cacheBuildLock is { Workers: > 1 })
                    return;
                foreach (var path in _ownedPendingMarkers)
                    File.Delete(path);
                _ownedPendingMarkers.Clear();
                _incrementalFailures.Remove(MarkerFailureKey(root));
                ReleaseCacheOwnerUnderLock();
            }
        }
    }

    private void ClearIncrementalFailures(string[] files, CancellationToken ct, int generation, string root)
    {
        lock (_stateLock)
        {
            if (!IsCurrentBuild(ct, generation, root))
                return;
            lock (_pendingLock)
                foreach (var file in files)
                    if (!_pendingRebuild.ContainsKey(file))
                        _incrementalFailures.Remove(file);
        }
    }

    // 没做成的增量放回待办，由 debounce 定时器稍后重跑
    private void Requeue(
        string[] files,
        CancellationToken ct,
        int generation,
        string root,
        TimeSpan? delay = null
    )
    {
        lock (_stateLock)
        {
            if (!IsCurrentBuild(ct, generation, root))
                return;
            lock (_pendingLock)
                foreach (var f in files)
                    _pendingRebuild[f] = 0;
            ScheduleDebounceUnderLock(delay ?? TimeSpan.FromSeconds(5));
        }
    }

    /// <summary>前缀搜索：返回所有以 prefix 开头的 cell value 的命中位置。</summary>
    public static List<(string file, string sheet, int row, int col)> SearchByPrefix(
        string prefix,
        ExcelSearchIndex index,
        string excelsRoot
    )
    {
        if (!index.MatchesRoot(excelsRoot))
            throw new InvalidOperationException("Index project does not match the requested root.");
        var hits = index.SearchByPrefix(prefix);
        var root = excelsRoot.TrimEnd(Path.DirectorySeparatorChar) + Path.DirectorySeparatorChar;
        var result = new List<(string, string, int, int)>();
        foreach (var hit in hits)
        {
            var relPath = hit.FileId < index.Files.Count ? index.Files[hit.FileId] : "";
            var absPath = root + relPath.Replace('/', Path.DirectorySeparatorChar);
            var sheet = hit.SheetId < index.Sheets.Count ? index.Sheets[hit.SheetId] : "";
            result.Add((absPath, sheet, hit.Row, hit.Col));
        }
        return result;
    }

    // ── 工具 ────────────────────────────────────────────────────────────────

    private static string? FindExcelsRoot(string path)
    {
        var dir = Directory.Exists(path) ? new DirectoryInfo(path) : new DirectoryInfo(path).Parent;
        while (dir != null)
        {
            if (dir.Name.Equals("Excels", StringComparison.OrdinalIgnoreCase))
                return dir.FullName;
            dir = dir.Parent;
        }
        return null;
    }
}
