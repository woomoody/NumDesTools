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
    private readonly SemaphoreSlim _buildGate = new(1, 1);
    private int _generation;

    public bool IsReady => _index != null;
    public ExcelSearchIndex? Index => _index;
    public string? ExcelsRoot => _excelsRoot;

    /// <summary>FileSystemWatcher 检测到变化但新索引尚未建完，搜索结果可能来自旧索引。</summary>
    public bool IsOutdated => _pendingRebuild.Count > 0 || _index is { IsComplete: false };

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
        var root = excelsRoot.TrimEnd(Path.DirectorySeparatorChar) + Path.DirectorySeparatorChar;
        var result = new List<(string, string, int, int)>();

        foreach (var (fid, sid) in index.AllSheets)
        {
            var relPath = fid < index.Files.Count ? index.Files[fid] : "";
            var sheet = sid < index.Sheets.Count ? index.Sheets[sid] : "";
            var absPath = root + relPath.Replace('/', Path.DirectorySeparatorChar);
            var fileName = Path.GetFileNameWithoutExtension(absPath);

            bool fileMatch = isContains ? fileName.Contains(findValue) : fileName == findValue;
            bool sheetMatch = isContains ? sheet.Contains(findValue) : sheet == findValue;

            if (fileMatch || sheetMatch)
                result.Add((absPath, sheet, 1, 1));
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
        if (idx != null)
            return idx;
        if (_excelsRoot == null)
            return null;

        var jsonPath = _indexPath(_excelsRoot);
        var disk = ExcelSearchIndex.LoadFromDisk(jsonPath);
        if (
            disk == null
            || !string.Equals(disk.ExcelsRoot, _excelsRoot, StringComparison.OrdinalIgnoreCase)
        )
            return null;

        PluginLog.Verbose("[ExcelIndex] loaded from disk cache on search request");
        disk.BuildSortedKeys();
        _index = disk;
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
        ExcelSearchIndex? idx;
        string root;
        lock (_stateLock)
        {
            idx = EnsureIndexLoaded();
            root = _excelsRoot ?? "";
        }
        if (
            idx == null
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
        return new(
            idx.IsComplete ? IndexQueryStatus.Complete : IndexQueryStatus.Incomplete,
            matches,
            new System.Collections.ObjectModel.ReadOnlyDictionary<string, IndexFileFailure>(
                new Dictionary<string, IndexFileFailure>(
                    idx.FailedFiles,
                    StringComparer.OrdinalIgnoreCase
                )
            )
        );
    }

    // ── 构建 ────────────────────────────────────────────────────────────────

    private void BuildIndex(CancellationToken ct, int generation, string root)
    {
        // 与增量更新共用一把锁：两边同时建就是两份新索引同时在内存
        try
        {
            _buildGate.Wait(ct);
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
            existing ??= ExcelSearchIndex.LoadFromDisk(jsonPath);
            if (
                existing != null
                && !string.Equals(existing.ExcelsRoot, root, StringComparison.OrdinalIgnoreCase)
            )
                existing = null;

            // 构建期间用旧索引提供服务，不置 null，避免 fallback 全扫
            lock (_stateLock)
            {
                if (!IsCurrentBuild(ct, generation, root))
                    return;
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
            if (!ReferenceEquals(built, existing))
                built.SaveToDisk(jsonPath);
            lock (_stateLock)
            {
                if (!IsCurrentBuild(ct, generation, root))
                    return;
                _index = built;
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
        catch (Exception ex)
        {
            PluginLog.Write($"[ExcelIndex] build error: {ex.Message}");
        }
        finally
        {
            _buildGate.Release();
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
        lock (_stateLock)
        {
            // 溢出说明事件已丢失，不能仅信任待办路径；原 Build 会全枚举并逐文件 MD5。
            // 已退休 watcher 的晚到错误不能污染新项目或 Stop 后的待办。
            if (!IsCurrentWatcher(sender))
                return;
            PluginLog.Write(
                $"[ExcelIndex] watcher error ({e.GetException().GetType().Name}); scheduling full content validation"
            );
            OnFileChanged(
                sender,
                new FileSystemEventArgs(WatcherChangeTypes.All, _excelsRoot!, string.Empty)
            );
        }
    }

    private void OnFileChanged(object? sender, FileSystemEventArgs e)
    {
        lock (_stateLock)
        {
            if (!IsCurrentWatcher(sender))
                return;
            lock (_pendingLock)
                _pendingRebuild[e.FullPath] = 0;
            // Debounce 5秒：Excel 保存时会连续触发多次事件。
            // Stop and event acceptance/timer registration use one state transition.
            ScheduleDebounceUnderLock(TimeSpan.FromSeconds(5));
        }
    }

    private void IncrementalRebuild()
    {
        string root;
        int generation;
        CancellationToken ct;
        string[] files;
        lock (_stateLock)
        {
            if (_excelsRoot == null || !IsCurrentBuild(_cts.Token, _generation, _excelsRoot))
                return;
            root = _excelsRoot;
            generation = _generation;
            ct = _cts.Token;
            _debounceTicket++;
            _debounceTimer?.Dispose();
            _debounceTimer = null;
            lock (_pendingLock)
            {
                files = _pendingRebuild.Keys.ToArray();
                _pendingRebuild.Clear();
            }
        }
        if (files.Length == 0)
            return;

        Task.Run(async () =>
        {
            await _buildGate.WaitAsync().ConfigureAwait(false);
            var requeued = false;
            try
            {
                lock (_stateLock)
                    if (!IsCurrentBuild(ct, generation, root))
                        return;
                PluginLog.Verbose($"[ExcelIndex] incremental rebuild changed={files.Length}");
                var jsonPath = _indexPath(root);
                var existing = _index ?? ExcelSearchIndex.LoadFromDisk(jsonPath);
                if (
                    existing != null
                    && !string.Equals(existing.ExcelsRoot, root, StringComparison.OrdinalIgnoreCase)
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
                    return;
                }
                built.BuildSortedKeys();
                lock (_stateLock)
                    if (!IsCurrentBuild(ct, generation, root))
                        return;
                built.SaveToDisk(jsonPath);
                lock (_stateLock)
                {
                    if (!IsCurrentBuild(ct, generation, root))
                        return;
                    _index = built;
                }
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
                    _buildGate.Release();
                }
            }
        });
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
