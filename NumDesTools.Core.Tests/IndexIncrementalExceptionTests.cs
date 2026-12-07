using System.Collections.Concurrent;
using System.Reflection;
using System.Security.AccessControl;
using System.Security.Principal;
using NumDesTools.ExcelIndex;
using OfficeOpenXml;

namespace NumDesTools.Core.Tests;

[Collection("Index CLI console")]
public sealed class IndexIncrementalExceptionTests : IDisposable
{
    private readonly string _root = Path.Combine(Path.GetTempPath(), "incremental-exception-" + Guid.NewGuid().ToString("N"), "Excels");
    private sealed class Ticket : IDisposable { public void Dispose() { } }

    [Fact]
    public async Task ManagerRecovery_QueriesAndStopDoNotWaitForBlockedValidation()
    {
        Directory.CreateDirectory(_root);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        var file = Path.Combine(_root, "data.xlsx"); Write(file, "current");
        Write(Path.Combine(_root, "second.xlsx"), "second");
        var cache = Path.Combine(Path.GetDirectoryName(_root)!, "cache.gz");
        var manager = new ExcelIndexManager(_ => cache, _ => { }, (_, _) => new Ticket());
        var workers = new ConcurrentQueue<Task>(); manager.WorkerTasksForTest = workers;
        Set(manager, "_excelsRoot", _root);
        using var entered = new ManualResetEventSlim();
        using var release = new ManualResetEventSlim();
        var hashes = 0;
        Task<IndexQueryResult>? query = null;
        try
        {
            Invoke(manager, "BuildIndex", CancellationToken.None, 0, _root);
            var marker = IndexCachePending.Begin(cache, _root);
            Assert.Equal(IndexQueryStatus.Incomplete, manager.SearchWithStatus("current").Status);
            File.Delete(marker);
            IndexCacheFreshness.FileHashing = _ =>
            {
                Interlocked.Increment(ref hashes);
                entered.Set();
                if (!release.Wait(TimeSpan.FromSeconds(10))) throw new TimeoutException();
            };
            query = Task.Run(() => manager.SearchWithStatus("current"));
            Assert.True(entered.Wait(TimeSpan.FromSeconds(5)));
            Assert.Equal(IndexQueryStatus.Incomplete, (await query.WaitAsync(TimeSpan.FromSeconds(2))).Status);
            var queries = Enumerable.Range(0, 8).Select(_ => Task.Run(() => manager.SearchWithStatus("current")));
            var results = await Task.WhenAll(queries).WaitAsync(TimeSpan.FromSeconds(2));
            Assert.All(results, result => Assert.Equal(IndexQueryStatus.Incomplete, result.Status));
            _ = Assert.Single(workers);
            Assert.Equal(1, Volatile.Read(ref hashes));
            await Task.Run(manager.Stop).WaitAsync(TimeSpan.FromSeconds(2));
            release.Set();
            await Assert.Single(workers).WaitAsync(TimeSpan.FromSeconds(10));
            Assert.Equal(1, Volatile.Read(ref hashes)); // Cancellation prevents the second file.
            Assert.False(manager.IsReady);
            // Even a canceled/retired attempt sets the manager-wide retry deadline.
            Assert.True((DateTime)Get(manager, "_nextRecoveryUtc") > DateTime.UtcNow);
        }
        finally
        {
            release.Set();
            if (query != null) await query.WaitAsync(TimeSpan.FromSeconds(10));
            manager.Stop();
            foreach (var worker in workers) await worker.WaitAsync(TimeSpan.FromSeconds(10));
            IndexCacheFreshness.FileHashing = null;
        }
    }

    [Fact]
    public async Task ManagerProbeFailure_RecoversWhenMarkerIsGoneAndSnapshotStillCurrent()
    {
        Directory.CreateDirectory(_root);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        var file = Path.Combine(_root, "data.xlsx");
        Write(file, "current");
        var cache = Path.Combine(Path.GetDirectoryName(_root)!, "cache.gz");
        var manager = new ExcelIndexManager(_ => cache, _ => { }, (_, _) => new Ticket());
        var workers = new ConcurrentQueue<Task>(); manager.WorkerTasksForTest = workers;
        Set(manager, "_excelsRoot", _root);
        try
        {
            Invoke(manager, "BuildIndex", CancellationToken.None, 0, _root);
            Assert.Equal(IndexQueryStatus.Complete, manager.SearchWithStatus("current").Status);
            var marker = IndexCachePending.Begin(cache, _root);
            Assert.Equal(IndexQueryStatus.Incomplete, manager.SearchWithStatus("current").Status);
            File.Delete(marker); // Simulate a completed external transaction with unchanged data.
            Assert.Equal(IndexQueryStatus.Incomplete, manager.SearchWithStatus("current").Status);
            await Assert.Single(workers).WaitAsync(TimeSpan.FromSeconds(10));
            var result = manager.SearchWithStatus("current");
            Assert.Equal(IndexQueryStatus.Complete, result.Status);
            Assert.Single(result.Matches);
        }
        finally { manager.Stop(); foreach (var worker in workers) await worker.WaitAsync(TimeSpan.FromSeconds(10)); }
    }

    [Fact]
    public async Task ManagerProbeFailure_RecoversAfterTransientFlushError()
    {
        Directory.CreateDirectory(_root);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        var file = Path.Combine(_root, "data.xlsx"); Write(file, "current");
        var cache = Path.Combine(Path.GetDirectoryName(_root)!, "cache.gz");
        var manager = new ExcelIndexManager(_ => cache, _ => { }, (_, _) => new Ticket());
        var workers = new ConcurrentQueue<Task>(); manager.WorkerTasksForTest = workers;
        Set(manager, "_excelsRoot", _root);
        try
        {
            Invoke(manager, "BuildIndex", CancellationToken.None, 0, _root);
            IndexCachePending.ReaderProbeFlushed = () => throw new IOException("Controlled probe failure");
            Assert.Equal(IndexQueryStatus.Incomplete, manager.SearchWithStatus("current").Status);
            IndexCachePending.ReaderProbeFlushed = null;
            Assert.Equal(IndexQueryStatus.Incomplete, manager.SearchWithStatus("current").Status);
            await Assert.Single(workers).WaitAsync(TimeSpan.FromSeconds(10));
            var recovered = manager.SearchWithStatus("current");
            Assert.Equal(IndexQueryStatus.Complete, recovered.Status);
            Assert.Single(recovered.Matches);
        }
        finally { IndexCachePending.ReaderProbeFlushed = null; manager.Stop(); foreach (var worker in workers) await worker.WaitAsync(TimeSpan.FromSeconds(10)); }
    }

    [Fact]
    public void ManagerFullBuild_LeavesUnownedPendingMarkerAndRefusesCompleteResult()
    {
        Directory.CreateDirectory(_root);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        var file = Path.Combine(_root, "data.xlsx"); Write(file, "current");
        var cache = Path.Combine(Path.GetDirectoryName(_root)!, "cache.gz");
        var marker = IndexCachePending.Begin(cache, _root);
        var manager = new ExcelIndexManager(_ => cache, _ => { }, (_, _) => new Ticket());
        Set(manager, "_excelsRoot", _root);
        try
        {
            Invoke(manager, "BuildIndex", CancellationToken.None, 0, _root);
            Assert.True(manager.Index!.IsComplete);
            Assert.True(File.Exists(marker));
            Assert.Equal(IndexQueryStatus.Incomplete, manager.SearchWithStatus("current").Status);
        }
        finally { manager.Stop(); File.Delete(marker); }
    }

    [Fact]
    public async Task ManagerProbeRecovery_RefusesWhileAnotherBuilderHoldsTheCacheLock()
    {
        Directory.CreateDirectory(_root);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        var file = Path.Combine(_root, "data.xlsx"); Write(file, "current");
        var cache = Path.Combine(Path.GetDirectoryName(_root)!, "cache.gz");
        var manager = new ExcelIndexManager(_ => cache, _ => { }, (_, _) => new Ticket());
        var workers = new ConcurrentQueue<Task>(); manager.WorkerTasksForTest = workers;
        Set(manager, "_excelsRoot", _root);
        try
        {
            Invoke(manager, "BuildIndex", CancellationToken.None, 0, _root);
            var marker = IndexCachePending.Begin(cache, _root);
            Assert.Equal(IndexQueryStatus.Incomplete, manager.SearchWithStatus("current").Status);
            File.Delete(marker);
            using (IndexCachePending.AcquireBuildLock(cache))
            {
                Assert.Equal(IndexQueryStatus.Incomplete, manager.SearchWithStatus("current").Status);
                await Assert.Single(workers).WaitAsync(TimeSpan.FromSeconds(10));
                Assert.Equal(IndexQueryStatus.Incomplete, manager.SearchWithStatus("current").Status);
                _ = Assert.Single(workers); // Failure backoff must suppress repeated scans.
            }
            Set(manager, "_nextRecoveryUtc", DateTime.MinValue); // Advance the retry window in this fixture.
            Assert.Equal(IndexQueryStatus.Incomplete, manager.SearchWithStatus("current").Status);
            await workers.Last().WaitAsync(TimeSpan.FromSeconds(10));
            Assert.Equal(IndexQueryStatus.Complete, manager.SearchWithStatus("current").Status);
        }
        finally { manager.Stop(); foreach (var worker in workers) await worker.WaitAsync(TimeSpan.FromSeconds(10)); }
    }

    [Fact]
    public async Task ManagerProbeRecovery_RejectsChangedSource()
    {
        Directory.CreateDirectory(_root);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        var file = Path.Combine(_root, "data.xlsx"); Write(file, "old");
        var cache = Path.Combine(Path.GetDirectoryName(_root)!, "cache.gz");
        var manager = new ExcelIndexManager(_ => cache, _ => { }, (_, _) => new Ticket());
        var workers = new ConcurrentQueue<Task>(); manager.WorkerTasksForTest = workers;
        Set(manager, "_excelsRoot", _root);
        try
        {
            Invoke(manager, "BuildIndex", CancellationToken.None, 0, _root);
            var marker = IndexCachePending.Begin(cache, _root);
            Assert.Equal(IndexQueryStatus.Incomplete, manager.SearchWithStatus("old").Status);
            Write(file, "new");
            File.Delete(marker);
            var result = manager.SearchWithStatus("old");
            Assert.Equal(IndexQueryStatus.Incomplete, result.Status);
            Assert.Single(result.Matches);
            await Assert.Single(workers).WaitAsync(TimeSpan.FromSeconds(10));
            Assert.Equal(IndexQueryStatus.Incomplete, manager.SearchWithStatus("old").Status);
        }
        finally { manager.Stop(); foreach (var worker in workers) await worker.WaitAsync(TimeSpan.FromSeconds(10)); }
    }

    [Fact]
    public async Task ManagerProbeRecovery_RejectsMarkerCreatedDuringFreshnessValidation()
    {
        Directory.CreateDirectory(_root);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        var file = Path.Combine(_root, "data.xlsx"); Write(file, "current");
        var cache = Path.Combine(Path.GetDirectoryName(_root)!, "cache.gz");
        var manager = new ExcelIndexManager(_ => cache, _ => { }, (_, _) => new Ticket());
        var workers = new ConcurrentQueue<Task>(); manager.WorkerTasksForTest = workers;
        Set(manager, "_excelsRoot", _root);
        string? laterMarker = null;
        try
        {
            Invoke(manager, "BuildIndex", CancellationToken.None, 0, _root);
            var marker = IndexCachePending.Begin(cache, _root);
            Assert.Equal(IndexQueryStatus.Incomplete, manager.SearchWithStatus("current").Status);
            File.Delete(marker);
            IndexCacheFreshness.FileHashing = _ => laterMarker ??= IndexCachePending.Begin(cache, _root);
            Assert.Equal(IndexQueryStatus.Incomplete, manager.SearchWithStatus("current").Status);
            await Assert.Single(workers).WaitAsync(TimeSpan.FromSeconds(10));
            Assert.NotNull(laterMarker);
            Assert.True(File.Exists(laterMarker));
            Assert.Equal(IndexQueryStatus.Incomplete, manager.SearchWithStatus("current").Status);
        }
        finally
        {
            manager.Stop();
            foreach (var worker in workers) await worker.WaitAsync(TimeSpan.FromSeconds(10));
            IndexCacheFreshness.FileHashing = null;
            if (laterMarker != null) File.Delete(laterMarker);
        }
    }

    [Theory]
    [InlineData("root")]
    [InlineData("index")]
    [InlineData("generation")]
    [InlineData("pending")]
    public async Task ManagerRecovery_DoesNotPublishForChangedState(string change)
    {
        Directory.CreateDirectory(_root);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        var file = Path.Combine(_root, "data.xlsx"); Write(file, "current");
        var cache = Path.Combine(Path.GetDirectoryName(_root)!, "cache.gz");
        var workers = new ConcurrentQueue<Task>();
        var manager = new ExcelIndexManager(_ => cache, _ => { }, (_, _) => new Ticket()) { WorkerTasksForTest = workers };
        Set(manager, "_excelsRoot", _root);
        using var entered = new ManualResetEventSlim();
        using var release = new ManualResetEventSlim();
        try
        {
            Invoke(manager, "BuildIndex", CancellationToken.None, 0, _root);
            var marker = IndexCachePending.Begin(cache, _root);
            Assert.Equal(IndexQueryStatus.Incomplete, manager.SearchWithStatus("current").Status);
            File.Delete(marker);
            IndexCacheFreshness.FileHashing = _ =>
            {
                entered.Set();
                if (!release.Wait(TimeSpan.FromSeconds(10))) throw new TimeoutException();
            };
            Assert.Equal(IndexQueryStatus.Incomplete, manager.SearchWithStatus("current").Status);
            Assert.True(entered.Wait(TimeSpan.FromSeconds(5)));
            var nextRoot = change == "root" ? Path.Combine(Path.GetDirectoryName(_root)!, "new", "Excels") : _root;
            Directory.CreateDirectory(nextRoot);
            var replacement = change is "root" or "index" ? new ExcelIndexBuilder(nextRoot).Build() : null;
            lock (Get(manager, "_stateLock"))
            {
                if (change == "root")
                {
                    Set(manager, "_excelsRoot", nextRoot);
                    Set(manager, "_generation", 1);
                    ((Dictionary<string, IndexFileFailure>)Get(manager, "_incrementalFailures"))["缓存事务: " + nextRoot] =
                        new IndexFileFailure(true, "Test", "unvalidated replacement", DateTime.UtcNow);
                }
                if (replacement != null) Set(manager, "_index", replacement);
                if (change == "generation") Set(manager, "_generation", 1);
                if (change == "pending") ((ConcurrentDictionary<string, byte>)Get(manager, "_pendingRebuild"))[file] = 0;
            }
            release.Set();
            await Assert.Single(workers).WaitAsync(TimeSpan.FromSeconds(10));
            var failures = (Dictionary<string, IndexFileFailure>)Get(manager, "_incrementalFailures");
            Assert.Contains("缓存事务: " + nextRoot, failures.Keys);
            Assert.Equal(IndexQueryStatus.Incomplete, manager.SearchWithStatus("current").Status);
        }
        finally
        {
            release.Set(); manager.Stop();
            foreach (var worker in workers) await worker.WaitAsync(TimeSpan.FromSeconds(10));
            IndexCacheFreshness.FileHashing = null;
        }
    }

    [Theory]
    [InlineData("TablesTools", false)]
    [InlineData("TablesTools", true)]
    [InlineData("nEtWoRkS", false)]
    [InlineData("nEtWoRkS", true)]
    [System.Runtime.Versioning.SupportedOSPlatform("windows")]
    public void BoundedFreshness_SkipsExcludedTreeContainingDeniedDirectory(string excludedName, bool denyRoot)
    {
        Directory.CreateDirectory(_root);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        var ordinary = Path.Combine(_root, "ordinary", "nested");
        var excludedRoot = Path.Combine(_root, "normal-parent", excludedName);
        var deniedPath = Path.Combine(excludedRoot, "denied");
        var deniedTarget = denyRoot ? excludedRoot : deniedPath;
        Directory.CreateDirectory(ordinary);
        Directory.CreateDirectory(deniedPath);
        Write(Path.Combine(ordinary, "included.xlsx"), "included");
        Write(Path.Combine(deniedPath, "excluded.xlsx"), "excluded");
        var index = new ExcelIndexBuilder(_root).Build();
        Assert.Single(index.FileMd5);
        var deniedDirectory = new DirectoryInfo(deniedTarget);
        var original = deniedDirectory.GetAccessControl();
        try
        {
            var denied = deniedDirectory.GetAccessControl();
            using var identity = WindowsIdentity.GetCurrent();
            denied.AddAccessRule(new FileSystemAccessRule(identity.User!, FileSystemRights.ListDirectory, AccessControlType.Deny));
            deniedDirectory.SetAccessControl(denied);
            Assert.Throws<UnauthorizedAccessException>(() => Directory.GetFileSystemEntries(deniedTarget));
            // The legacy collector enters excluded directories before filtering results.
            Assert.Throws<UnauthorizedAccessException>(() => new SelfExcelFileCollector(_root).GetAllExcelFilesPath());
            IndexCacheFreshness.EnsureCurrent(index, CancellationToken.None);
        }
        finally
        {
            var restored = new DirectorySecurity();
            restored.SetSecurityDescriptorSddlForm(original.GetSecurityDescriptorSddlForm(AccessControlSections.Access), AccessControlSections.Access);
            deniedDirectory.SetAccessControl(restored);
        }
        Assert.Single(Directory.GetFiles(deniedPath, "*.xlsx"));
    }

    [Fact]
    public void BoundedFreshness_VisitsExactlyTheCollectorFileSet()
    {
        Directory.CreateDirectory(_root);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        string[] included = ["root.xlsx", "normal/deep/included.xlsx", "TablesTools-extra/keep.xlsx",
            "Networks-backup/keep.xlsx", "#directory/keep.xlsx", "~directory/keep.xlsx"];
        string[] excluded = ["#ignored.xlsx", "~temp.xlsx", "normal/TablesTools/deep/drop.xlsx",
            "normal/nEtWoRkS/deep/drop.xlsx"];
        foreach (var relative in included.Concat(excluded))
        {
            var path = Path.Combine(_root, relative.Replace('/', Path.DirectorySeparatorChar));
            Directory.CreateDirectory(Path.GetDirectoryName(path)!);
            Write(path, relative);
        }
        var expected = new SelfExcelFileCollector(_root).GetAllExcelFilesPath()
            .OrderBy(path => path, StringComparer.OrdinalIgnoreCase).ToArray();
        Assert.Equal(included.Select(path => Path.Combine(_root, path.Replace('/', Path.DirectorySeparatorChar)))
            .OrderBy(path => path, StringComparer.OrdinalIgnoreCase).ToArray(), expected);
        var index = new ExcelIndexBuilder(_root).Build();
        var visited = new List<string>();
        try
        {
            IndexCacheFreshness.FileHashing = visited.Add;
            IndexCacheFreshness.EnsureCurrent(index, CancellationToken.None);
        }
        finally { IndexCacheFreshness.FileHashing = null; }
        Assert.Equal(expected, visited.OrderBy(path => path, StringComparer.OrdinalIgnoreCase).ToArray());
    }

    [Fact]
    [System.Runtime.Versioning.SupportedOSPlatform("windows")]
    public void BoundedFreshness_RejectsDeniedOrdinarySubtree()
    {
        Directory.CreateDirectory(_root);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        var ordinary = Path.Combine(_root, "ordinary", "denied");
        Directory.CreateDirectory(ordinary);
        Write(Path.Combine(ordinary, "included.xlsx"), "included");
        var index = new ExcelIndexBuilder(_root).Build();
        Assert.Single(index.FileMd5);
        var deniedDirectory = new DirectoryInfo(ordinary);
        var original = deniedDirectory.GetAccessControl();
        try
        {
            var denied = deniedDirectory.GetAccessControl();
            using var identity = WindowsIdentity.GetCurrent();
            denied.AddAccessRule(new FileSystemAccessRule(identity.User!, FileSystemRights.ListDirectory, AccessControlType.Deny));
            deniedDirectory.SetAccessControl(denied);
            Assert.Throws<UnauthorizedAccessException>(() => Directory.GetFileSystemEntries(ordinary));
            Assert.Throws<UnauthorizedAccessException>(() => new SelfExcelFileCollector(_root).GetAllExcelFilesPath());
            Assert.Throws<UnauthorizedAccessException>(() => IndexCacheFreshness.EnsureCurrent(index, CancellationToken.None));
        }
        finally
        {
            var restored = new DirectorySecurity();
            restored.SetSecurityDescriptorSddlForm(original.GetSecurityDescriptorSddlForm(AccessControlSections.Access), AccessControlSections.Access);
            deniedDirectory.SetAccessControl(restored);
        }
        Assert.Single(Directory.GetFiles(ordinary, "*.xlsx"));
    }

    [Fact]
    public void BoundedFreshness_PreservesCollectorExclusionsAndHonorsCancellation()
    {
        Directory.CreateDirectory(_root);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        Write(Path.Combine(_root, "valid.xlsx"), "valid");
        Write(Path.Combine(_root, "#ignored.xlsx"), "ignored");
        Write(Path.Combine(_root, "~temp.xlsx"), "ignored");
        var excluded = Path.Combine(_root, "TablesTools", "nested");
        Directory.CreateDirectory(excluded);
        Write(Path.Combine(excluded, "ignored.xlsx"), "ignored");
        var index = new ExcelIndexBuilder(_root).Build();
        Assert.Single(index.FileMd5);
        IndexCacheFreshness.EnsureCurrent(index);
        IndexCacheFreshness.EnsureCurrent(index, CancellationToken.None);
        using var canceled = new CancellationTokenSource();
        canceled.Cancel();
        Assert.Throws<OperationCanceledException>(() => IndexCacheFreshness.EnsureCurrent(index, canceled.Token));
    }

    [Fact]
    public async Task ScannerBuild_ChangeArrivingAfterRecoveryCapture_CannotReportSuccess()
    {
        Directory.CreateDirectory(_root);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        var file = Path.Combine(_root, "data.xlsx"); Write(file, "unchanged");
        var source = File.ReadAllBytes(file);
        var cache = Path.Combine(Path.GetDirectoryName(_root)!, "cache.gz");
        var callbacks = new ConcurrentQueue<Action>();
        var manager = new ExcelIndexManager(_ => cache, _ => { }, (_, _) => new Ticket(),
            scheduleDebounce: (_, action) => { callbacks.Enqueue(action); return new Ticket(); });
        Set(manager, "_excelsRoot", _root); Invoke(manager, "BuildIndex", CancellationToken.None, 0, _root);
        var gate = (SemaphoreSlim)Get(manager, "_buildGate");
        using var watcher = new FileSystemWatcher(_root, "*.xlsx"); Set(manager, "_watcher", watcher);
        using var captured = new ManualResetEventSlim();
        using var release = new ManualResetEventSlim();
        Task<int>? build = null;
        try
        {
            NumDesTools.Scanner.IndexBuilder.RecoveryCapturedForTest = () =>
            {
                captured.Set();
                if (!release.Wait(TimeSpan.FromSeconds(10))) throw new TimeoutException();
            };
            build = Task.Run(() => NumDesTools.Scanner.IndexBuilder.Run(["--build-index", _root], cache));
            Assert.True(captured.Wait(TimeSpan.FromSeconds(10)));
            Invoke(manager, "OnFileChanged", watcher, new FileSystemEventArgs(WatcherChangeTypes.Changed, _root, "data.xlsx"));
            Assert.Equal(IndexQueryStatus.Incomplete, manager.SearchWithStatus("missing").Status);
            Assert.Equal(source, File.ReadAllBytes(file));
            Assert.Equal(2, Directory.GetFiles(Path.GetDirectoryName(cache)!, "cache.gz.pending.*").Length);
            release.Set();
            Assert.NotEqual(0, await build.WaitAsync(TimeSpan.FromSeconds(10)));
            Assert.Single(Directory.GetFiles(Path.GetDirectoryName(cache)!, "cache.gz.pending.*"));
            Assert.NotEqual(0, NumDesTools.Scanner.ImpactAnalyzer.Run(["--impact", "missing", "--root", _root], cache));
            Assert.True(callbacks.TryDequeue(out var retry)); retry!();
            var deadline = DateTime.UtcNow.AddSeconds(10);
            while (manager.SearchWithStatus("missing").Status != IndexQueryStatus.Complete && DateTime.UtcNow < deadline) await Task.Delay(20);
            Assert.Equal(IndexQueryStatus.Complete, manager.SearchWithStatus("missing").Status);
            Assert.Equal(0, NumDesTools.Scanner.ImpactAnalyzer.Run(["--impact", "missing", "--root", _root], cache));
        }
        finally
        {
            release.Set();
            if (build != null) await build.WaitAsync(TimeSpan.FromSeconds(10));
            NumDesTools.Scanner.IndexBuilder.RecoveryCapturedForTest = null;
            manager.Stop(); await gate.WaitAsync().WaitAsync(TimeSpan.FromSeconds(10)); gate.Release();
        }
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task WatcherCreateOrDelete_RepeatedEventsRemainIncompleteUntilLatestDebounce(bool create)
    {
        Directory.CreateDirectory(_root);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        var file = Path.Combine(_root, "data.xlsx");
        if (!create) Write(file, "value");
        var cache = Path.Combine(Path.GetDirectoryName(_root)!, "cache.gz");
        var callbacks = new ConcurrentQueue<Action>();
        var manager = new ExcelIndexManager(_ => cache, _ => { }, (_, _) => new Ticket(),
            scheduleDebounce: (_, action) => { callbacks.Enqueue(action); return new Ticket(); });
        Set(manager, "_excelsRoot", _root);
        Invoke(manager, "BuildIndex", CancellationToken.None, 0, _root);
        var gate = (SemaphoreSlim)Get(manager, "_buildGate");
        using var watcher = new FileSystemWatcher(_root, "*.xlsx");
        Set(manager, "_watcher", watcher);
        try
        {
            if (create) Write(file, "value"); else File.Delete(file);
            var e = new FileSystemEventArgs(create ? WatcherChangeTypes.Created : WatcherChangeTypes.Deleted, _root, "data.xlsx");
            Invoke(manager, "OnFileChanged", watcher, e);
            Invoke(manager, "OnFileChanged", watcher, e);
            var query = manager.SearchWithStatus("value");
            Assert.Equal(IndexQueryStatus.Incomplete, query.Status);
            Assert.Equal(create ? 0 : 1, query.Matches.Count);
            Assert.Equal(!create, query.FailedFiles[file].HasPreviousVersion);
            Assert.True(callbacks.TryDequeue(out var oldCallback));
            oldCallback!();
            Assert.Equal(IndexQueryStatus.Incomplete, manager.SearchWithStatus("value").Status);
            Assert.True(callbacks.TryDequeue(out var rebuild));
            rebuild!();
            var deadline = DateTime.UtcNow.AddSeconds(10);
            while (manager.SearchWithStatus("value").Status != IndexQueryStatus.Complete && DateTime.UtcNow < deadline)
                await Task.Delay(20);
            var final = manager.SearchWithStatus("value");
            Assert.Equal(IndexQueryStatus.Complete, final.Status);
            Assert.Equal(create ? 1 : 0, final.Matches.Count);
        }
        finally { manager.Stop(); await gate.WaitAsync().WaitAsync(TimeSpan.FromSeconds(10)); gate.Release(); }
    }

    [Fact]
    public async Task WatcherEventDuringRebuild_RemainsPendingUntilSecondBuild()
    {
        Directory.CreateDirectory(_root);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        var file = Path.Combine(_root, "data.xlsx");
        Write(file, "old");
        var cache = Path.Combine(Path.GetDirectoryName(_root)!, "cache.gz");
        var callbacks = new ConcurrentQueue<Action>();
        using var entered = new ManualResetEventSlim();
        using var release = new ManualResetEventSlim();
        var block = false;
        var manager = new ExcelIndexManager(_ =>
        {
            if (block) { entered.Set(); if (!release.Wait(TimeSpan.FromSeconds(10))) throw new TimeoutException(); }
            return cache;
        }, _ => { }, (_, _) => new Ticket(), scheduleDebounce: (_, action) => { callbacks.Enqueue(action); return new Ticket(); });
        Set(manager, "_excelsRoot", _root);
        Invoke(manager, "BuildIndex", CancellationToken.None, 0, _root);
        var gate = (SemaphoreSlim)Get(manager, "_buildGate");
        using var watcher = new FileSystemWatcher(_root, "*.xlsx");
        Set(manager, "_watcher", watcher);
        try
        {
            Write(file, "first");
            var e = new FileSystemEventArgs(WatcherChangeTypes.Changed, _root, "data.xlsx");
            Invoke(manager, "OnFileChanged", watcher, e);
            Assert.True(callbacks.TryDequeue(out var first));
            block = true; first!();
            Assert.True(entered.Wait(TimeSpan.FromSeconds(10)));
            Write(file, "second");
            Invoke(manager, "OnFileChanged", watcher, e);
            Assert.Equal(IndexQueryStatus.Incomplete, manager.SearchWithStatus("old").Status);
            block = false; release.Set();
            await gate.WaitAsync().WaitAsync(TimeSpan.FromSeconds(10)); gate.Release();
            Assert.Equal(IndexQueryStatus.Incomplete, manager.SearchWithStatus("second").Status);
            // The first worker may replace the second debounce ticket with its own.
            while (callbacks.TryDequeue(out var next)) next();
            var deadline = DateTime.UtcNow.AddSeconds(10);
            while (manager.SearchWithStatus("second").Status != IndexQueryStatus.Complete && DateTime.UtcNow < deadline)
                await Task.Delay(20);
            var final = manager.SearchWithStatus("second");
            Assert.Equal(IndexQueryStatus.Complete, final.Status);
            Assert.Single(final.Matches);
        }
        finally { release.Set(); manager.Stop(); await gate.WaitAsync().WaitAsync(TimeSpan.FromSeconds(10)); gate.Release(); }
    }

    [Fact]
    public void WatcherPending_WhenCacheBuildLockHeld_StillBlocksIndependentScanner()
    {
        Directory.CreateDirectory(_root);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        var file = Path.Combine(_root, "data.xlsx"); Write(file, "old");
        var cache = Path.Combine(Path.GetDirectoryName(_root)!, "cache.gz");
        var manager = new ExcelIndexManager(_ => cache, _ => { }, (_, _) => new Ticket(), scheduleDebounce: (_, _) => new Ticket());
        Set(manager, "_excelsRoot", _root);
        Invoke(manager, "BuildIndex", CancellationToken.None, 0, _root);
        using var watcher = new FileSystemWatcher(_root, "*.xlsx"); Set(manager, "_watcher", watcher);
        try
        {
            using var held = new FileStream(cache + ".buildlock", FileMode.Open, FileAccess.ReadWrite, FileShare.None);
            Invoke(manager, "OnFileChanged", watcher, new FileSystemEventArgs(WatcherChangeTypes.Changed, _root, "data.xlsx"));
            Assert.Equal(IndexQueryStatus.Incomplete, manager.SearchWithStatus("missing").Status);
            Assert.NotEmpty(Directory.GetFiles(Path.GetDirectoryName(cache)!, "cache.gz.pending.*"));
            Assert.NotEqual(0, NumDesTools.Scanner.ImpactAnalyzer.Run(["--impact", "missing", "--root", _root], cache));
        }
        finally { manager.Stop(); }
    }

    [Fact]
    public void WatcherPending_UnchangedSource_IndependentScannerMustNotReturnSuccess()
    {
        Directory.CreateDirectory(_root);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        var file = Path.Combine(_root, "data.xlsx"); Write(file, "old");
        var cache = Path.Combine(Path.GetDirectoryName(_root)!, "cache.gz");
        var manager = new ExcelIndexManager(_ => cache, _ => { }, (_, _) => new Ticket(),
            scheduleDebounce: (_, _) => new Ticket());
        Set(manager, "_excelsRoot", _root);
        Invoke(manager, "BuildIndex", CancellationToken.None, 0, _root);
        using var watcher = new FileSystemWatcher(_root, "*.xlsx"); Set(manager, "_watcher", watcher);
        try
        {
            Invoke(manager, "OnFileChanged", watcher, new FileSystemEventArgs(WatcherChangeTypes.Changed, _root, "data.xlsx"));
            Assert.Equal(IndexQueryStatus.Incomplete, manager.SearchWithStatus("missing").Status);
            Assert.NotEqual(0, NumDesTools.Scanner.ImpactAnalyzer.Run(["--impact", "missing", "--root", _root], cache));
        }
        finally { manager.Stop(); }
    }

    [Fact]
    public async Task WatcherChange_FailedWorkerRetainsIncompleteUntilScheduledRetry()
    {
        Directory.CreateDirectory(_root);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        var file = Path.Combine(_root, "data.xlsx"); Write(file, "old");
        var cache = Path.Combine(Path.GetDirectoryName(_root)!, "cache.gz");
        var callbacks = new ConcurrentQueue<Action>();
        using var entered = new ManualResetEventSlim();
        var fail = false;
        var manager = new ExcelIndexManager(_ =>
        {
            if (fail) { entered.Set(); throw new IOException("injected failure"); }
            return cache;
        }, _ => { }, (_, _) => new Ticket(), scheduleDebounce: (_, action) => { callbacks.Enqueue(action); return new Ticket(); });
        Set(manager, "_excelsRoot", _root);
        Invoke(manager, "BuildIndex", CancellationToken.None, 0, _root);
        var gate = (SemaphoreSlim)Get(manager, "_buildGate");
        using var watcher = new FileSystemWatcher(_root, "*.xlsx"); Set(manager, "_watcher", watcher);
        try
        {
            Write(file, "new");
            Invoke(manager, "OnFileChanged", watcher, new FileSystemEventArgs(WatcherChangeTypes.Changed, _root, "data.xlsx"));
            Assert.Equal(IndexQueryStatus.Incomplete, manager.SearchWithStatus("new").Status);
            Assert.True(callbacks.TryDequeue(out var first)); fail = true; first!();
            Assert.True(entered.Wait(TimeSpan.FromSeconds(10)));
            await gate.WaitAsync().WaitAsync(TimeSpan.FromSeconds(10)); gate.Release();
            var stale = manager.SearchWithStatus("old");
            Assert.Equal(IndexQueryStatus.Incomplete, stale.Status); Assert.Single(stale.Matches);
            Assert.True(callbacks.TryDequeue(out var retry)); fail = false; retry!();
            var deadline = DateTime.UtcNow.AddSeconds(10);
            while (manager.SearchWithStatus("new").Status != IndexQueryStatus.Complete && DateTime.UtcNow < deadline) await Task.Delay(20);
            var recovered = manager.SearchWithStatus("new");
            Assert.Equal(IndexQueryStatus.Complete, recovered.Status); Assert.Single(recovered.Matches);
        }
        finally { manager.Stop(); await gate.WaitAsync().WaitAsync(TimeSpan.FromSeconds(10)); gate.Release(); }
    }

    [Fact]
    public async Task SwitchedProject_OldWorkerAndCallbacksCannotClearNewWatcherPending()
    {
        Directory.CreateDirectory(_root);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        var fileA = Path.Combine(_root, "a.xlsx");
        Write(fileA, "old-a");
        var parent = Path.GetDirectoryName(_root)!;
        var rootB = Path.Combine(parent, "other", "Excels");
        Directory.CreateDirectory(rootB);
        var fileB = Path.Combine(rootB, "b.xlsx");
        Write(fileB, "old-b");
        var callbacks = new ConcurrentQueue<Action>();
        using var entered = new ManualResetEventSlim();
        using var release = new ManualResetEventSlim();
        var blockA = false;
        var manager = new ExcelIndexManager(root =>
        {
            if (root == _root && blockA) { entered.Set(); if (!release.Wait(TimeSpan.FromSeconds(15))) throw new TimeoutException(); }
            return Path.Combine(parent, root == _root ? "a.gz" : "b.gz");
        }, _ => { }, (_, _) => new Ticket(), scheduleDebounce: (_, action) => { callbacks.Enqueue(action); return new Ticket(); });
        Set(manager, "_excelsRoot", _root);
        Invoke(manager, "BuildIndex", CancellationToken.None, 0, _root);
        var oldGate = (SemaphoreSlim)Get(manager, "_buildGate");
        using var oldWatcher = new FileSystemWatcher(_root, "*.xlsx");
        Set(manager, "_watcher", oldWatcher);
        SemaphoreSlim? newGate = null;
        try
        {
            Write(fileA, "new-a");
            var oldEvent = new FileSystemEventArgs(WatcherChangeTypes.Changed, _root, "a.xlsx");
            Invoke(manager, "OnFileChanged", oldWatcher, oldEvent);
            Invoke(manager, "OnFileChanged", oldWatcher, oldEvent);
            Assert.True(callbacks.TryDequeue(out var staleCallback));
            Assert.True(callbacks.TryDequeue(out var oldBuild));
            blockA = true; oldBuild!();
            Assert.True(entered.Wait(TimeSpan.FromSeconds(10)));
            manager.StartForPath(fileB);
            newGate = (SemaphoreSlim)Get(manager, "_buildGate");
            var deadline = DateTime.UtcNow.AddSeconds(10);
            while (manager.Index?.MatchesRoot(rootB) != true && DateTime.UtcNow < deadline) await Task.Delay(20);
            Assert.True(manager.Index?.MatchesRoot(rootB) == true);
            var newWatcher = (FileSystemWatcher)Get(manager, "_watcher");
            newWatcher.EnableRaisingEvents = false;
            Write(fileB, "new-b");
            Invoke(manager, "OnFileChanged", newWatcher, new FileSystemEventArgs(WatcherChangeTypes.Changed, rootB, "b.xlsx"));
            staleCallback!();
            Invoke(manager, "OnFileChanged", oldWatcher, oldEvent);
            release.Set();
            await oldGate.WaitAsync().WaitAsync(TimeSpan.FromSeconds(10)); oldGate.Release();
            var stale = manager.SearchWithStatus("old-b");
            Assert.Equal(IndexQueryStatus.Incomplete, stale.Status);
            Assert.Single(stale.Matches);
            Assert.Contains(fileB, stale.FailedFiles.Keys);
            while (callbacks.TryDequeue(out var next)) next();
            deadline = DateTime.UtcNow.AddSeconds(10);
            while (manager.SearchWithStatus("new-b").Status != IndexQueryStatus.Complete && DateTime.UtcNow < deadline) await Task.Delay(20);
            Assert.Single(manager.SearchWithStatus("new-b").Matches);
            Assert.Equal(IndexQueryStatus.Complete, manager.SearchWithStatus("new-b").Status);
        }
        finally
        {
            release.Set(); manager.Stop();
            await oldGate.WaitAsync().WaitAsync(TimeSpan.FromSeconds(10)); oldGate.Release();
            if (newGate != null) { await newGate.WaitAsync().WaitAsync(TimeSpan.FromSeconds(10)); newGate.Release(); }
        }
    }

    [Fact]
    public async Task WatcherPendingBeforeDebounce_RealSearchRetainsStaleHitsButIsIncomplete()
    {
        Directory.CreateDirectory(_root);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        var file = Path.Combine(_root, "data.xlsx");
        Write(file, "old-value");
        var cache = Path.Combine(Path.GetDirectoryName(_root)!, "cache.gz");
        var scheduled = new ConcurrentQueue<Action>();
        var manager = new ExcelIndexManager(_ => cache, _ => { }, (_, _) => new Ticket(),
            scheduleDebounce: (_, action) => { scheduled.Enqueue(action); return new Ticket(); });
        Set(manager, "_excelsRoot", _root);
        Invoke(manager, "BuildIndex", CancellationToken.None, 0, _root);
        var gate = (SemaphoreSlim)Get(manager, "_buildGate");
        using var watcher = new FileSystemWatcher(_root, "*.xlsx");
        Set(manager, "_watcher", watcher);
        try
        {
            Assert.Equal(IndexQueryStatus.Complete, manager.SearchWithStatus("old-value").Status);
            Write(file, "new-value");
            Invoke(manager, "OnFileChanged", watcher, new FileSystemEventArgs(WatcherChangeTypes.Changed, _root, "data.xlsx"));
            Assert.Single(scheduled);
            var stale = manager.SearchWithStatus("old-value");
            Assert.Equal(IndexQueryStatus.Incomplete, stale.Status);
            Assert.Single(stale.Matches);
            Assert.NotEmpty(stale.FailedFiles);
            var absent = manager.SearchWithStatus("new-value");
            Assert.Equal(IndexQueryStatus.Incomplete, absent.Status);
            Assert.Empty(absent.Matches);
            Assert.NotEqual(0, NumDesTools.Scanner.ImpactAnalyzer.Run(["--impact", "new-value", "--root", _root], cache));
            var readInput = false;
            Assert.NotEqual(0, NumDesTools.Scanner.SearchTui.Run(["--search", "--index", cache], _root, null,
                () => { readInput = true; return new ConsoleKeyInfo('\0', ConsoleKey.Escape, false, false, false); },
                (_, _, _, _, _, _) => { }, () => { }));
            Assert.False(readInput);
            Assert.Throws<IncompleteIndexException>(() => manager.TryUseProjectIndex(file,
                (index, root) => ExcelIndexManager.SearchSheetNameFromIndex("missing", false, index, root), out _));
            Assert.True(scheduled.TryDequeue(out var rebuild));
            rebuild!();
            var until = DateTime.UtcNow.AddSeconds(10);
            while (manager.SearchWithStatus("new-value").Status != IndexQueryStatus.Complete && DateTime.UtcNow < until)
                await Task.Delay(20);
            Assert.Single(manager.SearchWithStatus("new-value").Matches);
            Assert.Equal(IndexQueryStatus.Complete, manager.SearchWithStatus("new-value").Status);
            Assert.Empty(manager.SearchWithStatus("old-value").Matches);
        }
        finally { manager.Stop(); await gate.WaitAsync().WaitAsync(TimeSpan.FromSeconds(10)); gate.Release(); }
    }

    [Fact]
    public async Task OrdinaryManagerFailure_RetainsPendingAndIncompleteUntilRetryRecovers()
    {
        Directory.CreateDirectory(_root);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        var file = Path.Combine(_root, "data.xlsx");
        Write(file, "old-value");
        var cache = Path.Combine(Path.GetDirectoryName(_root)!, "cache.gz");
        var fail = false;
        using var entered = new ManualResetEventSlim();
        var scheduled = new ConcurrentQueue<Action>();
        var manager = new ExcelIndexManager(_ =>
        {
            if (fail) { entered.Set(); throw new IOException("controlled cache path failure"); }
            return cache;
        }, _ => { }, (_, _) => new Ticket(), scheduleDebounce: (_, action) => { scheduled.Enqueue(action); return new Ticket(); });
        Set(manager, "_excelsRoot", _root);
        Invoke(manager, "BuildIndex", CancellationToken.None, 0, _root);
        Assert.Equal(IndexQueryStatus.Complete, manager.SearchWithStatus("old-value").Status);
        var pending = (ConcurrentDictionary<string, byte>)Get(manager, "_pendingRebuild");
        var gate = (SemaphoreSlim)Get(manager, "_buildGate");
        try
        {
            Write(file, "new-value");
            fail = true;
            pending[file] = 0;
            Invoke(manager, "IncrementalRebuild");
            Assert.True(entered.Wait(TimeSpan.FromSeconds(10)));
            await gate.WaitAsync().WaitAsync(TimeSpan.FromSeconds(10));
            gate.Release();
            var stale = manager.SearchWithStatus("old-value");
            Assert.Equal(IndexQueryStatus.Incomplete, stale.Status);
            Assert.Single(stale.Matches);
            Assert.NotEmpty(stale.FailedFiles);
            Assert.True(manager.IsOutdated);
            var sheetError = Assert.Throws<IncompleteIndexException>(() =>
                manager.TryUseProjectIndex(file, (index, root) =>
                    ExcelIndexManager.SearchSheetNameFromIndex("Data", false, index, root), out _));
            Assert.Single(sheetError.Matches);
            Assert.True(pending.ContainsKey(file));
            // The real disk-consuming CLI must not present a stale miss as success.
            var oldDisk = Assert.IsType<ExcelSearchIndex>(ExcelSearchIndex.LoadFromDisk(cache));
            var restarted = new ExcelIndexManager(_ => cache, _ => { }, (_, _) => new Ticket());
            try
            {
                Set(restarted, "_excelsRoot", _root);
                Assert.Equal(IndexQueryStatus.Incomplete, restarted.SearchWithStatus("new-value").Status);
            }
            finally { restarted.Stop(); }
            var originalConsole = Spectre.Console.AnsiConsole.Console;
            using var output = new StringWriter();
            try
            {
                Spectre.Console.AnsiConsole.Console = Spectre.Console.AnsiConsole.Create(
                    new Spectre.Console.AnsiConsoleSettings
                    {
                        Ansi = Spectre.Console.AnsiSupport.No,
                        Interactive = Spectre.Console.InteractionSupport.No,
                        Out = new Spectre.Console.AnsiConsoleOutput(output),
                    });
                var code = NumDesTools.Scanner.ImpactAnalyzer.Run(["--impact", "new-value", "--root", _root], cache);
                Assert.NotEqual(0, code);
                Assert.DoesNotContain("索引中无精确命中", output.ToString());
                var inputRead = false;
                var search = NumDesTools.Scanner.SearchTui.Run(["--search", "--index", cache], _root,
                    Path.GetDirectoryName(cache), () => { inputRead = true; return new ConsoleKeyInfo('\0', ConsoleKey.Escape, false, false, false); },
                    (_, _, _, _, _, _) => { }, () => { });
                Assert.NotEqual(0, search);
                Assert.False(inputRead);
            }
            finally { Spectre.Console.AnsiConsole.Console = originalConsole; }
            Assert.True(scheduled.TryDequeue(out var retry));
            fail = false;
            retry!();
            var deadline = DateTime.UtcNow.AddSeconds(10);
            while (manager.SearchWithStatus("new-value").Status != IndexQueryStatus.Complete && DateTime.UtcNow < deadline)
                await Task.Delay(20);
            var recovered = manager.SearchWithStatus("new-value");
            Assert.Equal(IndexQueryStatus.Complete, recovered.Status);
            Assert.Single(recovered.Matches);
            Assert.Empty(manager.SearchWithStatus("old-value").Matches);
            Assert.Equal(0, NumDesTools.Scanner.ImpactAnalyzer.Run(["--impact", "new-value", "--root", _root], cache));
        }
        finally { manager.Stop(); await gate.WaitAsync().WaitAsync(TimeSpan.FromSeconds(10)); gate.Release(); }
    }

    [Fact]
    public async Task OrdinaryFailure_UnchangedSource_MustStillBlockDiskReaders()
    {
        Directory.CreateDirectory(_root);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        var file = Path.Combine(_root, "data.xlsx");
        Write(file, "old-value");
        var cache = Path.Combine(Path.GetDirectoryName(_root)!, "cache.gz");
        using var entered = new ManualResetEventSlim();
        var fail = false;
        var scheduled = new ConcurrentQueue<Action>();
        var manager = new ExcelIndexManager(_ =>
        {
            if (fail) { entered.Set(); throw new IOException("controlled failure"); }
            return cache;
        }, _ => { }, (_, _) => new Ticket(), scheduleDebounce: (_, callback) => { scheduled.Enqueue(callback); return new Ticket(); });
        Set(manager, "_excelsRoot", _root);
        Invoke(manager, "BuildIndex", CancellationToken.None, 0, _root);
        var pending = (ConcurrentDictionary<string, byte>)Get(manager, "_pendingRebuild");
        var gate = (SemaphoreSlim)Get(manager, "_buildGate");
        try
        {
            fail = true;
            pending[file] = 0;
            Invoke(manager, "IncrementalRebuild");
            Assert.True(entered.Wait(TimeSpan.FromSeconds(10)));
            await gate.WaitAsync().WaitAsync(TimeSpan.FromSeconds(10));
            gate.Release();
            Assert.Equal(IndexQueryStatus.Incomplete, manager.SearchWithStatus("missing").Status);
            Assert.NotEqual(0, NumDesTools.Scanner.ImpactAnalyzer.Run(["--impact", "missing", "--root", _root], cache));
            var inputRead = false;
            Assert.NotEqual(0, NumDesTools.Scanner.SearchTui.Run(["--search", "--index", cache], _root, null,
                () => { inputRead = true; return new ConsoleKeyInfo('\0', ConsoleKey.Escape, false, false, false); },
                (_, _, _, _, _, _) => { }, () => { }));
            Assert.False(inputRead);
            var restarted = new ExcelIndexManager(_ => cache, _ => { }, (_, _) => new Ticket());
            try
            {
                Set(restarted, "_excelsRoot", _root);
                Assert.Equal(IndexQueryStatus.Incomplete, restarted.SearchWithStatus("missing").Status);
            }
            finally { restarted.Stop(); }
            // The failed worker has actually exited, so an explicit locked rebuild
            // may now take over; the original manager stays incomplete until retry.
            Assert.Equal(0, NumDesTools.Scanner.IndexBuilder.Run(["--build-index", _root], cache));
            Assert.Equal(IndexQueryStatus.Incomplete, manager.SearchWithStatus("missing").Status);
            Assert.True(scheduled.TryDequeue(out var retry));
            fail = false;
            retry!();
            var deadline = DateTime.UtcNow.AddSeconds(10);
            while (manager.SearchWithStatus("missing").Status != IndexQueryStatus.Complete && DateTime.UtcNow < deadline)
                await Task.Delay(20);
            Assert.Equal(IndexQueryStatus.Complete, manager.SearchWithStatus("missing").Status);
            Assert.Equal(0, NumDesTools.Scanner.ImpactAnalyzer.Run(["--impact", "missing", "--root", _root], cache));
        }
        finally { manager.Stop(); await gate.WaitAsync().WaitAsync(TimeSpan.FromSeconds(10)); gate.Release(); }
    }

    [Fact]
    public async Task RetiredGeneration_CannotClearItsPendingMarker()
    {
        Directory.CreateDirectory(_root);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        var file = Path.Combine(_root, "data.xlsx");
        Write(file, "old-value");
        var baseDir = Path.GetDirectoryName(_root)!;
        var other = Path.Combine(baseDir, "other", "Excels");
        Directory.CreateDirectory(other);
        var cache = Path.Combine(baseDir, "cache.gz");
        using var entered = new ManualResetEventSlim();
        using var release = new ManualResetEventSlim();
        var block = false;
        var manager = new ExcelIndexManager(root =>
        {
            if (root == _root && block)
            {
                entered.Set();
                if (!release.Wait(TimeSpan.FromSeconds(10))) throw new TimeoutException();
            }
            return root == _root ? cache : Path.Combine(baseDir, "other.gz");
        }, _ => { }, (_, _) => new Ticket(), scheduleDebounce: (_, _) => new Ticket());
        Set(manager, "_excelsRoot", _root);
        Invoke(manager, "BuildIndex", CancellationToken.None, 0, _root);
        var gate = (SemaphoreSlim)Get(manager, "_buildGate");
        try
        {
            block = true;
            ((ConcurrentDictionary<string, byte>)Get(manager, "_pendingRebuild"))[file] = 0;
            Invoke(manager, "IncrementalRebuild");
            Assert.True(entered.Wait(TimeSpan.FromSeconds(10)));
            var marker = Assert.Single(Directory.GetFiles(baseDir, "cache.gz.pending.*"));
            manager.StartForPath(other);
            release.Set();
            await gate.WaitAsync().WaitAsync(TimeSpan.FromSeconds(10));
            gate.Release();
            Assert.True(File.Exists(marker));
            Assert.NotEqual(0, NumDesTools.Scanner.ImpactAnalyzer.Run(["--impact", "missing", "--root", _root], cache));
        }
        finally { release.Set(); manager.Stop(); await gate.WaitAsync().WaitAsync(TimeSpan.FromSeconds(10)); gate.Release(); }
    }

    [Fact]
    public async Task LockedMarker_CannotClearOnRetry_ThenRecoversAfterUnlock()
    {
        Directory.CreateDirectory(_root);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        var file = Path.Combine(_root, "data.xlsx");
        Write(file, "old-value");
        var cache = Path.Combine(Path.GetDirectoryName(_root)!, "cache.gz");
        using var entered = new ManualResetEventSlim();
        var fail = false;
        var scheduled = new ConcurrentQueue<Action>();
        var manager = new ExcelIndexManager(_ =>
        {
            if (fail) { entered.Set(); throw new IOException("controlled failure"); }
            return cache;
        }, _ => { }, (_, _) => new Ticket(), scheduleDebounce: (_, action) => { scheduled.Enqueue(action); return new Ticket(); });
        Set(manager, "_excelsRoot", _root);
        Invoke(manager, "BuildIndex", CancellationToken.None, 0, _root);
        var gate = (SemaphoreSlim)Get(manager, "_buildGate");
        try
        {
            fail = true;
            ((ConcurrentDictionary<string, byte>)Get(manager, "_pendingRebuild"))[file] = 0;
            Invoke(manager, "IncrementalRebuild");
            Assert.True(entered.Wait(TimeSpan.FromSeconds(10)));
            await gate.WaitAsync().WaitAsync(TimeSpan.FromSeconds(10));
            gate.Release();
            Assert.True(scheduled.TryDequeue(out var retry));
            var marker = Assert.Single(Directory.GetFiles(Path.GetDirectoryName(cache)!, "cache.gz.pending.*"));
            fail = false;
            using (var locked = new FileStream(marker, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
            {
                retry!();
                var deadline = DateTime.UtcNow.AddSeconds(10);
                while (scheduled.IsEmpty && DateTime.UtcNow < deadline) await Task.Delay(20);
                Assert.False(scheduled.IsEmpty);
                Assert.Equal(IndexQueryStatus.Incomplete, manager.SearchWithStatus("missing").Status);
                Assert.NotEqual(0, NumDesTools.Scanner.ImpactAnalyzer.Run(["--impact", "missing", "--root", _root], cache));
            }
            Assert.True(scheduled.TryDequeue(out var retryAfterUnlock));
            retryAfterUnlock!();
            var until = DateTime.UtcNow.AddSeconds(10);
            while (manager.SearchWithStatus("missing").Status != IndexQueryStatus.Complete && DateTime.UtcNow < until)
                await Task.Delay(20);
            Assert.Equal(IndexQueryStatus.Complete, manager.SearchWithStatus("missing").Status);
            Assert.Equal(0, NumDesTools.Scanner.ImpactAnalyzer.Run(["--impact", "missing", "--root", _root], cache));
        }
        finally { manager.Stop(); await gate.WaitAsync().WaitAsync(TimeSpan.FromSeconds(10)); gate.Release(); }
    }

    [Fact]
    public async Task FailedWorkerWithNoSuccessor_ReleasesLockWithoutStoppingManager()
    {
        Directory.CreateDirectory(_root);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        var file = Path.Combine(_root, "data.xlsx");
        Write(file, "value");
        var cache = Path.Combine(Path.GetDirectoryName(_root)!, "cache.gz");
        using var entered = new ManualResetEventSlim();
        var fail = false;
        var manager = new ExcelIndexManager(_ =>
        {
            if (fail) { entered.Set(); throw new IOException("controlled failure"); }
            return cache;
        }, _ => { }, (_, _) => new Ticket(), scheduleDebounce: (_, _) => new Ticket());
        Set(manager, "_excelsRoot", _root);
        Invoke(manager, "BuildIndex", CancellationToken.None, 0, _root);
        var gate = (SemaphoreSlim)Get(manager, "_buildGate");
        try
        {
            fail = true;
            ((ConcurrentDictionary<string, byte>)Get(manager, "_pendingRebuild"))[file] = 0;
            Invoke(manager, "IncrementalRebuild");
            Assert.True(entered.Wait(TimeSpan.FromSeconds(10)));
            await gate.WaitAsync().WaitAsync(TimeSpan.FromSeconds(10));
            gate.Release();
            Assert.NotEmpty(Directory.GetFiles(Path.GetDirectoryName(cache)!, "cache.gz.pending.*"));
            Assert.Equal(0, NumDesTools.Scanner.IndexBuilder.Run(["--build-index", _root], cache));
            Assert.Empty(Directory.GetFiles(Path.GetDirectoryName(cache)!, "cache.gz.pending.*"));
        }
        finally { manager.Stop(); await gate.WaitAsync().WaitAsync(TimeSpan.FromSeconds(10)); gate.Release(); }
    }

    [Fact]
    public void InitialBuild_LockedCacheSchedulesRetryAndRecoversAfterRelease()
    {
        Directory.CreateDirectory(_root);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        Write(Path.Combine(_root, "data.xlsx"), "value");
        var cache = Path.Combine(Path.GetDirectoryName(_root)!, "cache.gz");
        var callbacks = new Queue<Action>();
        var manager = new ExcelIndexManager(_ => cache, _ => { }, (_, action) => { callbacks.Enqueue(action); return new Ticket(); });
        Set(manager, "_excelsRoot", _root);
        try
        {
            using (var held = new FileStream(cache + ".buildlock", FileMode.OpenOrCreate, FileAccess.ReadWrite, FileShare.None))
            {
                Invoke(manager, "BuildIndex", CancellationToken.None, 0, _root);
                Assert.Single(callbacks);
                Assert.False(File.Exists(cache));
            }
            callbacks.Dequeue()();
            Assert.NotNull(manager.Index);
            Assert.True(File.Exists(cache));
            Assert.Equal(IndexQueryStatus.Complete, manager.SearchWithStatus("value").Status);
        }
        finally { manager.Stop(); }
    }

    [Fact]
    public async Task SwitchingProjects_DoesNotWaitForRetiredWorkerOnDifferentCache()
    {
        Directory.CreateDirectory(_root);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        var file = Path.Combine(_root, "data.xlsx");
        Write(file, "old-value");
        var baseDir = Path.GetDirectoryName(_root)!;
        var otherRoot = Path.Combine(baseDir, "other", "Excels");
        Directory.CreateDirectory(otherRoot);
        var otherFile = Path.Combine(otherRoot, "other.xlsx");
        Write(otherFile, "new-project-value");
        using var entered = new ManualResetEventSlim();
        using var release = new ManualResetEventSlim();
        var block = false;
        var manager = new ExcelIndexManager(root =>
        {
            if (root == _root && block) { entered.Set(); if (!release.Wait(TimeSpan.FromSeconds(15))) throw new TimeoutException(); }
            return Path.Combine(baseDir, root == _root ? "old.gz" : "new.gz");
        }, _ => { }, (_, _) => new Ticket(), scheduleDebounce: (_, _) => new Ticket());
        Set(manager, "_excelsRoot", _root);
        Invoke(manager, "BuildIndex", CancellationToken.None, 0, _root);
        var oldGate = (SemaphoreSlim)Get(manager, "_buildGate");
        try
        {
            block = true;
            ((ConcurrentDictionary<string, byte>)Get(manager, "_pendingRebuild"))[file] = 0;
            Invoke(manager, "IncrementalRebuild");
            Assert.True(entered.Wait(TimeSpan.FromSeconds(10)));
            manager.StartForPath(otherFile);
            var deadline = DateTime.UtcNow.AddSeconds(4);
            while (manager.Index?.MatchesRoot(otherRoot) != true && DateTime.UtcNow < deadline)
                await Task.Delay(20);
            Assert.True(manager.Index?.MatchesRoot(otherRoot) == true, "New project did not finish while old worker remained blocked.");
            Assert.False(release.IsSet);
        }
        finally { release.Set(); manager.Stop(); await oldGate.WaitAsync().WaitAsync(TimeSpan.FromSeconds(10)); oldGate.Release(); }
    }

    [Fact]
    public async Task RetiredButStillRunningWorker_MustHoldCacheLockUntilItExits()
    {
        Directory.CreateDirectory(_root);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        var file = Path.Combine(_root, "data.xlsx");
        Write(file, "old-value");
        var cache = Path.Combine(Path.GetDirectoryName(_root)!, "cache.gz");
        using var entered = new ManualResetEventSlim();
        using var release = new ManualResetEventSlim();
        var block = false;
        var manager = new ExcelIndexManager(_ =>
        {
            if (block) { entered.Set(); if (!release.Wait(TimeSpan.FromSeconds(10))) throw new TimeoutException(); }
            return cache;
        }, _ => { }, (_, _) => new Ticket(), scheduleDebounce: (_, _) => new Ticket());
        Set(manager, "_excelsRoot", _root);
        Invoke(manager, "BuildIndex", CancellationToken.None, 0, _root);
        var gate = (SemaphoreSlim)Get(manager, "_buildGate");
        try
        {
            block = true;
            ((ConcurrentDictionary<string, byte>)Get(manager, "_pendingRebuild"))[file] = 0;
            Invoke(manager, "IncrementalRebuild");
            Assert.True(entered.Wait(TimeSpan.FromSeconds(10)));
            manager.Stop();
            Assert.NotEqual(0, NumDesTools.Scanner.IndexBuilder.Run(["--build-index", _root], cache));
            Assert.NotEmpty(Directory.GetFiles(Path.GetDirectoryName(cache)!, "cache.gz.pending.*"));
        }
        finally { release.Set(); manager.Stop(); await gate.WaitAsync().WaitAsync(TimeSpan.FromSeconds(10)); gate.Release(); }
    }

    [Fact]
    public async Task RetiredManager_DirtyMarkerSurvivesAndCanBeRecoveredByControlledRebuild()
    {
        Directory.CreateDirectory(_root);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        var file = Path.Combine(_root, "data.xlsx");
        Write(file, "old-value");
        var cache = Path.Combine(Path.GetDirectoryName(_root)!, "cache.gz");
        using var entered = new ManualResetEventSlim();
        var fail = false;
        var manager = new ExcelIndexManager(_ =>
        {
            if (fail) { entered.Set(); throw new IOException("controlled failure"); }
            return cache;
        }, _ => { }, (_, _) => new Ticket(), scheduleDebounce: (_, _) => new Ticket());
        Set(manager, "_excelsRoot", _root);
        Invoke(manager, "BuildIndex", CancellationToken.None, 0, _root);
        var gate = (SemaphoreSlim)Get(manager, "_buildGate");
        try
        {
            fail = true;
            ((ConcurrentDictionary<string, byte>)Get(manager, "_pendingRebuild"))[file] = 0;
            Invoke(manager, "IncrementalRebuild");
            Assert.True(entered.Wait(TimeSpan.FromSeconds(10)));
            await gate.WaitAsync().WaitAsync(TimeSpan.FromSeconds(10));
            gate.Release();
            manager.Stop(); // Revokes the manager; marker must outlive it like a crash.
            Assert.NotEqual(0, NumDesTools.Scanner.ImpactAnalyzer.Run(["--impact", "missing", "--root", _root], cache));
            Assert.Equal(0, NumDesTools.Scanner.IndexBuilder.Run(["--build-index", _root], cache));
            Assert.Equal(0, NumDesTools.Scanner.ImpactAnalyzer.Run(["--impact", "missing", "--root", _root], cache));
        }
        finally { manager.Stop(); await gate.WaitAsync().WaitAsync(TimeSpan.FromSeconds(10)); gate.Release(); }
    }

    [Fact]
    [System.Runtime.Versioning.SupportedOSPlatform("windows")]
    public async Task WatcherMarkerWriteDenied_PreservesPendingAndRetriesAfterAclRestored()
    {
        Directory.CreateDirectory(_root);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        var file = Path.Combine(_root, "data.xlsx"); Write(file, "old");
        var directory = new DirectoryInfo(Path.GetDirectoryName(_root)!);
        var cache = Path.Combine(directory.FullName, "cache.gz");
        var callbacks = new ConcurrentQueue<Action>();
        var manager = new ExcelIndexManager(_ => cache, _ => { }, (_, _) => new Ticket(),
            scheduleDebounce: (_, action) => { callbacks.Enqueue(action); return new Ticket(); });
        Set(manager, "_excelsRoot", _root); Invoke(manager, "BuildIndex", CancellationToken.None, 0, _root);
        var gate = (SemaphoreSlim)Get(manager, "_buildGate");
        using var watcher = new FileSystemWatcher(_root, "*.xlsx"); Set(manager, "_watcher", watcher);
        var original = directory.GetAccessControl();
        try
        {
            var denied = directory.GetAccessControl();
            using var identity = WindowsIdentity.GetCurrent();
            denied.AddAccessRule(new FileSystemAccessRule(identity.User!, FileSystemRights.CreateFiles, AccessControlType.Deny));
            directory.SetAccessControl(denied);
            Invoke(manager, "OnFileChanged", watcher, new FileSystemEventArgs(WatcherChangeTypes.Changed, _root, "data.xlsx"));
            var result = manager.SearchWithStatus("old");
            Assert.Equal(IndexQueryStatus.Incomplete, result.Status);
            Assert.Contains(result.FailedFiles.Values, failure => failure.Message.Contains("持久化待办失败"));
            Assert.True(((ConcurrentDictionary<string, byte>)Get(manager, "_pendingRebuild")).ContainsKey(file));
            Assert.NotEqual(0, NumDesTools.Scanner.ImpactAnalyzer.Run(["--impact", "missing", "--root", _root], cache));
            var restored = new DirectorySecurity();
            restored.SetSecurityDescriptorSddlForm(original.GetSecurityDescriptorSddlForm(AccessControlSections.Access), AccessControlSections.Access);
            directory.SetAccessControl(restored);
            Assert.True(callbacks.TryDequeue(out var retry)); retry!();
            var deadline = DateTime.UtcNow.AddSeconds(10);
            while (manager.SearchWithStatus("old").Status != IndexQueryStatus.Complete && DateTime.UtcNow < deadline) await Task.Delay(20);
            Assert.Equal(IndexQueryStatus.Complete, manager.SearchWithStatus("old").Status);
        }
        finally
        {
            var restored = new DirectorySecurity();
            restored.SetSecurityDescriptorSddlForm(original.GetSecurityDescriptorSddlForm(AccessControlSections.Access), AccessControlSections.Access);
            directory.SetAccessControl(restored);
            manager.Stop(); await gate.WaitAsync().WaitAsync(TimeSpan.FromSeconds(10)); gate.Release();
        }
    }

    [Fact]
    [System.Runtime.Versioning.SupportedOSPlatform("windows")]
    public void MarkerCreationDenied_OldReadableCacheMustNotReturnSuccess()
    {
        Directory.CreateDirectory(_root);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        var file = Path.Combine(_root, "data.xlsx");
        Write(file, "old-value");
        var directory = new DirectoryInfo(Path.GetDirectoryName(_root)!);
        var cache = Path.Combine(directory.FullName, "cache.gz");
        var manager = new ExcelIndexManager(_ => cache, _ => { }, (_, _) => new Ticket(),
            scheduleDebounce: (_, _) => new Ticket());
        Set(manager, "_excelsRoot", _root);
        Invoke(manager, "BuildIndex", CancellationToken.None, 0, _root);
        var original = directory.GetAccessControl();
        try
        {
            var denied = directory.GetAccessControl();
            using var identity = WindowsIdentity.GetCurrent();
            denied.AddAccessRule(new FileSystemAccessRule(identity.User!, FileSystemRights.CreateFiles, AccessControlType.Deny));
            directory.SetAccessControl(denied);
            Assert.Throws<UnauthorizedAccessException>(() => File.WriteAllText(Path.Combine(directory.FullName, "probe"), "x"));
            var pending = (ConcurrentDictionary<string, byte>)Get(manager, "_pendingRebuild");
            pending[file] = 0;
            Invoke(manager, "IncrementalRebuild");
            Assert.True(pending.ContainsKey(file));
            Assert.Equal(IndexQueryStatus.Incomplete, manager.SearchWithStatus("missing").Status);
            Assert.NotEqual(0, NumDesTools.Scanner.ImpactAnalyzer.Run(["--impact", "missing", "--root", _root], cache));
        }
        finally
        {
            var restored = new DirectorySecurity();
            restored.SetSecurityDescriptorSddlForm(original.GetSecurityDescriptorSddlForm(AccessControlSections.Access), AccessControlSections.Access);
            directory.SetAccessControl(restored);
            manager.Stop();
        }
    }

    [Fact]
    public void SearchAutoBuild_RefusesWhenAnotherBuilderOwnsCacheLock()
    {
        Directory.CreateDirectory(_root);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        Write(Path.Combine(_root, "data.xlsx"), "value");
        var indexDir = Path.GetDirectoryName(_root)!;
        var cache = Path.Combine(indexDir, Path.GetFileName(ExcelSearchIndex.GetIndexPath(_root)));
        using var held = new FileStream(cache + ".buildlock", FileMode.OpenOrCreate, FileAccess.ReadWrite, FileShare.None);
        var read = false;
        var code = NumDesTools.Scanner.SearchTui.Run(["--search"], _root, indexDir,
            () => { read = true; return new ConsoleKeyInfo('\0', ConsoleKey.Escape, false, false, false); },
            (_, _, _, _, _, _) => { }, () => { });
        Assert.NotEqual(0, code);
        Assert.False(read);
        Assert.False(File.Exists(cache));
    }

    [Fact]
    public void SearchTwoUnchangedWorkbooks_TwoQueries_RecordsActualValidationIo()
    {
        Directory.CreateDirectory(_root);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        Write(Path.Combine(_root, "one.xlsx"), "one");
        Write(Path.Combine(_root, "two.xlsx"), "two");
        var cache = Path.Combine(Path.GetDirectoryName(_root)!, "cache.gz");
        new ExcelIndexBuilder(_root).Build().SaveToDisk(cache);
        var hashes = 0;
        var flushes = 0;
        var keys = new Queue<ConsoleKeyInfo>(new[] {
            new ConsoleKeyInfo('x', ConsoleKey.X, false, false, false),
            new ConsoleKeyInfo('\r', ConsoleKey.Enter, false, false, false),
            new ConsoleKeyInfo('y', ConsoleKey.Y, false, false, false),
            new ConsoleKeyInfo('\r', ConsoleKey.Enter, false, false, false),
            new ConsoleKeyInfo('\0', ConsoleKey.Escape, false, false, false),
        });
        try
        {
            IndexCacheFreshness.FileHashing = _ => hashes++;
            IndexCachePending.ReaderProbeFlushed = () => flushes++;
            var code = NumDesTools.Scanner.SearchTui.Run(["--search", "--index", cache], _root, null,
                () => keys.Dequeue(), (_, _, _, _, _, _) => { }, () => { });
            Assert.Equal(0, code);
            Assert.Equal(6, hashes);  // two workbooks: load + each of two searches
            Assert.Equal(3, flushes); // load + each of two searches
        }
        finally
        {
            IndexCacheFreshness.FileHashing = null;
            IndexCachePending.ReaderProbeFlushed = null;
        }
    }

    [Fact]
    public void RunningSearch_RefusesWhenWorkbookChangesAfterStartup()
    {
        Directory.CreateDirectory(_root);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        var file = Path.Combine(_root, "data.xlsx");
        Write(file, "old-value");
        var cache = Path.Combine(Path.GetDirectoryName(_root)!, "cache.gz");
        new ExcelIndexBuilder(_root).Build().SaveToDisk(cache);
        var calls = 0;
        var result = NumDesTools.Scanner.SearchTui.Run(["--search", "--index", cache], _root, null,
            () =>
            {
                if (calls++ == 0) { Write(file, "new-value"); return new ConsoleKeyInfo('\r', ConsoleKey.Enter, false, false, false); }
                return new ConsoleKeyInfo('\0', ConsoleKey.Escape, false, false, false);
            }, (_, _, _, _, _, _) => { }, () => { });
        Assert.NotEqual(0, result);
    }

    [Fact]
    public void LockedWorkbook_ImpactAndSearchRejectCachedSnapshot()
    {
        Directory.CreateDirectory(_root);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        var file = Path.Combine(_root, "data.xlsx");
        Write(file, "old-value");
        var cache = Path.Combine(Path.GetDirectoryName(_root)!, "cache.gz");
        new ExcelIndexBuilder(_root).Build().SaveToDisk(cache);
        using var locked = new FileStream(file, FileMode.Open, FileAccess.ReadWrite, FileShare.None);
        Assert.NotEqual(0, NumDesTools.Scanner.ImpactAnalyzer.Run(["--impact", "missing", "--root", _root], cache));
        var inputRead = false;
        var result = NumDesTools.Scanner.SearchTui.Run(["--search", "--index", cache], _root, null,
            () => { inputRead = true; return new ConsoleKeyInfo('\0', ConsoleKey.Escape, false, false, false); },
            (_, _, _, _, _, _) => { }, () => { });
        Assert.NotEqual(0, result);
        Assert.False(inputRead);
    }

    [Fact]
    public async Task IncrementalCacheWriteFailure_CannotPublishCompleteAndLosingRetry()
    {
        Directory.CreateDirectory(_root);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        var file = Path.Combine(_root, "data.xlsx");
        Write(file, "old-value");
        var cache = Path.Combine(Path.GetDirectoryName(_root)!, "cache.gz");
        using var entered = new ManualResetEventSlim();
        var watching = false;
        var scheduled = new ConcurrentQueue<Action>();
        var manager = new ExcelIndexManager(_ => { if (watching) entered.Set(); return cache; },
            _ => { }, (_, _) => new Ticket(), scheduleDebounce: (_, action) => { scheduled.Enqueue(action); return new Ticket(); });
        Set(manager, "_excelsRoot", _root);
        Invoke(manager, "BuildIndex", CancellationToken.None, 0, _root);
        var pending = (ConcurrentDictionary<string, byte>)Get(manager, "_pendingRebuild");
        var gate = (SemaphoreSlim)Get(manager, "_buildGate");
        try
        {
            Write(file, "new-value");
            using (var locked = new FileStream(cache + ".tmp", FileMode.Create, FileAccess.ReadWrite, FileShare.None))
            {
                watching = true;
                pending[file] = 0;
                Invoke(manager, "IncrementalRebuild");
                Assert.True(entered.Wait(TimeSpan.FromSeconds(10)));
                await gate.WaitAsync().WaitAsync(TimeSpan.FromSeconds(10));
                gate.Release();
            }
            Assert.Equal(IndexQueryStatus.Incomplete, manager.SearchWithStatus("old-value").Status);
            Assert.True(pending.ContainsKey(file));
            Assert.True(scheduled.TryDequeue(out var retry));
            retry!();
            var deadline = DateTime.UtcNow.AddSeconds(10);
            while (manager.SearchWithStatus("new-value").Status != IndexQueryStatus.Complete && DateTime.UtcNow < deadline)
                await Task.Delay(20);
            Assert.Single(manager.SearchWithStatus("new-value").Matches);
            var persisted = Assert.IsType<ExcelSearchIndex>(ExcelSearchIndex.LoadFromDisk(cache));
            Assert.Contains("new-value", persisted.Exact.Keys);
        }
        finally { manager.Stop(); await gate.WaitAsync().WaitAsync(TimeSpan.FromSeconds(10)); gate.Release(); }
    }

    private static void Write(string file, string value)
    {
        using var book = new ExcelPackage();
        book.Workbook.Worksheets.Add("Data").Cells[4, 2].Value = value;
        book.SaveAs(new FileInfo(file));
    }
    private static object Get(object obj, string name) => obj.GetType().GetField(name, BindingFlags.Instance | BindingFlags.NonPublic)!.GetValue(obj)!;
    private static void Set(object obj, string name, object value) => obj.GetType().GetField(name, BindingFlags.Instance | BindingFlags.NonPublic)!.SetValue(obj, value);
    private static object? Invoke(object obj, string name, params object[] args) => obj.GetType().GetMethod(name, BindingFlags.Instance | BindingFlags.NonPublic)!.Invoke(obj, args);
    public void Dispose() => Directory.Delete(Path.GetDirectoryName(_root)!, true);
}
