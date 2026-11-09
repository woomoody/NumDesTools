using System.Collections.Concurrent;
using System.Diagnostics;
using System.Text.Json;
using NumDesTools.ExcelIndex;
using OfficeOpenXml;
using Xunit.Abstractions;

namespace NumDesTools.Core.Tests;

/// <summary>只用秒级临时 EPPlus fixture；不读取用户项目或真实缓存。</summary>
public sealed class IndexPerformanceTests : IDisposable
{
    private readonly ITestOutputHelper _output;
    private readonly string _root = Path.Combine(
        Path.GetTempPath(),
        "ndt-index-perf-" + Guid.NewGuid().ToString("N"),
        "Excels"
    );

    public IndexPerformanceTests(ITestOutputHelper output)
    {
        _output = output;
        Directory.CreateDirectory(_root);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
    }

    [Fact]
    public void OneChangedFile_SharesUntouchedHitListsWithoutMutatingPreviousSnapshot()
    {
        var healthy = Workbook("healthy.xlsx", "retained", "shared");
        var changed = Workbook("changed.xlsx", "old", "shared");
        var builder = Builder(healthy, changed);
        var previous = builder.Build();
        var retained = previous.Exact["retained"];
        var shared = previous.Exact["shared"].ToArray();
        var before = Resolve(previous);
        Workbook("changed.xlsx", "new", "shared");
        var scans = new ConcurrentBag<string>();
        ObserveScans(builder, scans);

        var updated = builder.Build(previous);

        Assert.Same(retained, updated.Exact["retained"]);
        Assert.NotSame(previous.Exact["shared"], updated.Exact["shared"]);
        Assert.Equal(shared, previous.Exact["shared"]);
        Assert.Equal(before, Resolve(previous));
        Assert.Equal(new[] { "changed.xlsx" }, scans.ToArray());
        Assert.DoesNotContain("old", updated.Exact.Keys);
        Assert.Equal(Resolve(Builder(healthy, changed).Build()), Resolve(updated));
    }

    [Fact]
    public void SameKeySet_ChangedPositionsReuseSortedKeysAndRepeatedPreparationDoesNotAllocateAnotherArray()
    {
        var file = Workbook("data.xlsx", "z-value", "a-value", "中文");
        var builder = Builder(file);
        var previous = builder.Build();
        previous.BuildSortedKeys();
        var sorted = previous.SortedKeys;
        Workbook("data.xlsx", "a-value", "中文", "z-value");

        var updated = builder.Build(previous);
        updated.BuildSortedKeys();
        Assert.Same(sorted, updated.SortedKeys);
        updated.BuildSortedKeys();
        Assert.Same(sorted, updated.SortedKeys);
        Assert.Equal(new[] { "a-value", "z-value", "中文" }, updated.SortedKeys);
        Assert.Equal(4, updated.SearchByPrefix("a-").Single().Row);
        Assert.Equal(6, updated.SearchByContains("z-", StringComparison.Ordinal).Single().Row);
        Assert.Equal(4, previous.SearchByPrefix("z-").Single().Row);
    }

    [Fact]
    public void ChangedKeySet_PreparesOrdinalDeltaWithoutAnotherFullSortAtPublication()
    {
        var file = Workbook("data.xlsx", "z-old", "a-keep", "m-keep");
        var builder = Builder(file);
        var previous = builder.Build();
        previous.BuildSortedKeys();
        Workbook("data.xlsx", "a-new", "a-keep", "m-keep", "中文");

        var updated = builder.Build(previous);

        Assert.Equal(new[] { "a-keep", "a-new", "m-keep", "中文" }, updated.SortedKeys);
        Assert.Equal(new[] { 5, 4 }, updated.SearchByPrefix("a-").Select(h => h.Row));
        Assert.Equal(new[] { "a-keep", "m-keep", "z-old" }, previous.SortedKeys);
        var sorted = updated.SortedKeys;
        updated.BuildSortedKeys();
        Assert.Same(sorted, updated.SortedKeys);
        // 兼容公开 Exact 的调用方：同数量换 key 仍须被显式重建发现。
        updated.Exact.Remove("m-keep");
        updated.Exact["b-new"] = [new CellHit(0, 0, 9, 2)];
        updated.BuildSortedKeys();
        Assert.Equal(new[] { "a-keep", "a-new", "b-new", "中文" }, updated.SortedKeys);
    }

    [Fact]
    public void ChangedFile_HashWorkloadKeepsFullProjectContentDetectionAndTwoScanVersions()
    {
        var healthy = Workbook("healthy.xlsx", "retained");
        var changed = Workbook("changed.xlsx", "old");
        var builder = Builder(healthy, changed);
        var previous = builder.Build();
        Workbook("changed.xlsx", "new");
        var hashes = new ConcurrentBag<string>();
        builder.HashingFile = path => hashes.Add(Path.GetFileName(path));

        var updated = builder.Build(previous);

        Assert.Equal(1, hashes.Count(path => path == "healthy.xlsx"));
        // 发现内容变化时的完整指纹就是扫描前版本；扫描后仍重新计算 MD5。
        Assert.Equal(2, hashes.Count(path => path == "changed.xlsx"));
        Assert.True(updated.IsComplete);
        Assert.Contains("new", updated.Exact.Keys);
    }

    [Fact]
    public void InitialBuild_WithPublishedSnapshotDoesNotDeserializeOrRewriteTheCacheAgain()
    {
        Workbook("data.xlsx", "retained");
        var previous = new ExcelIndexBuilder(_root).Build();
        previous.BuildSortedKeys();
        var cache = Path.Combine(_root, "startup-cache.json");
        previous.SaveToDisk(cache);
        var bytes = File.ReadAllBytes(cache);
        var manager = new ExcelIndexManager(_ => cache, _ => { }, (_, _) => new EmptyDisposable());
        try
        {
            SetField(manager, "_excelsRoot", _root);
            SetField(manager, "_index", previous);
            Invoke(manager, "BuildIndex", CancellationToken.None, 0, _root);
            Assert.Same(previous, manager.Index);
            Assert.Equal(bytes, File.ReadAllBytes(cache));
        }
        finally
        {
            manager.Stop();
        }
    }

    [Fact]
    public async Task WatcherOverflow_QueuesFullContentValidationAndRetiredWatcherCannotQueueAnotherProject()
    {
        var file = Workbook("external.xlsx", "old");
        var previous = new ExcelIndexBuilder(_root).Build();
        previous.BuildSortedKeys();
        Workbook("external.xlsx", "external-new");
        var cache = Path.Combine(_root, "watcher-cache.json");
        var manager = new ExcelIndexManager(_ => cache, _ => { }, (_, _) => new EmptyDisposable());
        FileSystemWatcher? watcher = null;
        try
        {
            SetField(manager, "_excelsRoot", _root);
            SetField(manager, "_index", previous);
            Invoke(manager, "SetupWatcher", _root);
            watcher = (FileSystemWatcher)
                typeof(ExcelIndexManager)
                    .GetField(
                        "_watcher",
                        System.Reflection.BindingFlags.Instance
                            | System.Reflection.BindingFlags.NonPublic
                    )!
                    .GetValue(manager)!;
            typeof(FileSystemWatcher)
                .GetMethod(
                    "OnError",
                    System.Reflection.BindingFlags.Instance
                        | System.Reflection.BindingFlags.NonPublic
                )!
                .Invoke(watcher, [new ErrorEventArgs(new InternalBufferOverflowException())]);
            Assert.True(manager.IsOutdated);
            Invoke(manager, "IncrementalRebuild");
            for (var i = 0; i < 200 && ReferenceEquals(previous, manager.Index); i++)
                await Task.Delay(10);
            var gate = (SemaphoreSlim)
                typeof(ExcelIndexManager)
                    .GetField(
                        "_buildGate",
                        System.Reflection.BindingFlags.Instance
                            | System.Reflection.BindingFlags.NonPublic
                    )!
                    .GetValue(manager)!;
            await gate.WaitAsync();
            gate.Release();
            Assert.NotSame(previous, manager.Index);
            Assert.True(manager.Index!.IsComplete);
            Assert.Contains("external-new", manager.Index.Exact.Keys);
            Assert.DoesNotContain("old", manager.Index.Exact.Keys);
            Assert.Contains("external-new", ExcelSearchIndex.LoadFromDisk(cache)!.Exact.Keys);
            manager.Stop();
            Assert.False(manager.IsOutdated);
            typeof(FileSystemWatcher)
                .GetMethod(
                    "OnError",
                    System.Reflection.BindingFlags.Instance
                        | System.Reflection.BindingFlags.NonPublic
                )!
                .Invoke(watcher, [new ErrorEventArgs(new InternalBufferOverflowException())]);
            Assert.False(manager.IsOutdated);
        }
        finally
        {
            manager.Stop();
        }
    }

    private sealed class EmptyDisposable : IDisposable
    {
        public void Dispose() { }
    }

    private static void SetField(ExcelIndexManager manager, string name, object value) =>
        typeof(ExcelIndexManager)
            .GetField(
                name,
                System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic
            )!
            .SetValue(manager, value);

    private static object? Invoke(ExcelIndexManager manager, string name, params object[] args) =>
        typeof(ExcelIndexManager)
            .GetMethod(
                name,
                System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic
            )!
            .Invoke(manager, args);

    [Fact]
    public void SameTimestampAndLengthExternalEdit_IsDetectedByFullContentHash()
    {
        var file = Workbook("data.xlsx", "old");
        using (var stream = File.OpenWrite(file))
            stream.SetLength(16384);
        var timestamp = File.GetLastWriteTimeUtc(file);
        var builder = Builder(file);
        var previous = builder.Build();
        Workbook("data.xlsx", "new");
        using (var stream = File.OpenWrite(file))
            stream.SetLength(16384);
        File.SetLastWriteTimeUtc(file, timestamp);
        Assert.Equal(16384, new FileInfo(file).Length);
        Assert.Equal(timestamp, File.GetLastWriteTimeUtc(file));

        var updated = builder.Build(previous);

        Assert.True(updated.IsComplete);
        Assert.Contains("new", updated.Exact.Keys);
        Assert.DoesNotContain("old", updated.Exact.Keys);
        Assert.NotEqual(previous.FileMd5["data.xlsx"], updated.FileMd5["data.xlsx"]);
    }

    [Fact]
    public void NewFileAppendingAnExistingValue_DetachesOnlyThatSharedList()
    {
        var healthy = Workbook("healthy.xlsx", "retained", "untouched");
        var previous = Builder(healthy).Build();
        var added = Workbook("added.xlsx", "retained");
        var updated = Builder(healthy, added).Build(previous);

        Assert.Single(previous.Exact["retained"]);
        Assert.Equal(2, updated.Exact["retained"].Count);
        Assert.NotSame(previous.Exact["retained"], updated.Exact["retained"]);
        Assert.Same(previous.Exact["untouched"], updated.Exact["untouched"]);
        Assert.Equal(Resolve(Builder(healthy, added).Build()), Resolve(updated));
    }

    [Fact]
    public void DeletedFile_CompactsPathIdsWithoutChangingThePreviousSnapshot()
    {
        var deleted = Workbook("deleted.xlsx", "deleted", "shared");
        var kept = Workbook("kept.xlsx", "retained", "shared");
        var previous = Builder(deleted, kept).Build();
        var before = Resolve(previous);
        File.Delete(deleted);
        var updated = Builder(kept).Build(previous);

        Assert.Equal(new[] { "kept.xlsx" }, updated.Files);
        Assert.Single(updated.Exact["shared"]);
        Assert.Equal(before, Resolve(previous));
        Assert.Equal(Resolve(Builder(kept).Build()), Resolve(updated));
        Assert.All(
            updated.AllSheets,
            pair => Assert.Equal("kept.xlsx", updated.Files[pair.FileId])
        );
    }

    [Fact]
    public void FailedRetry_HashesOnlyFailedFileAndKeepsUntouchedListsShared()
    {
        var healthy = Workbook("healthy.xlsx", "retained");
        var failed = Workbook("failed.xlsx", "recoverable");
        var builder = Builder(healthy, failed);
        var previous = builder.Build();
        ExcelSearchIndex incomplete;
        using (
            var locked = new FileStream(failed, FileMode.Open, FileAccess.ReadWrite, FileShare.None)
        )
            incomplete = builder.Build(previous);
        Assert.False(incomplete.IsComplete);
        Assert.Same(previous.Exact["retained"], incomplete.Exact["retained"]);
        Assert.True(incomplete.FailedFiles["failed.xlsx"].HasPreviousVersion);
        var hashes = new ConcurrentBag<string>();
        builder.HashingFile = path => hashes.Add(Path.GetFileName(path));
        builder.FileListOverride = () =>
            throw new InvalidOperationException("No enumeration during retry");
        using var healthyLock = new FileStream(
            healthy,
            FileMode.Open,
            FileAccess.ReadWrite,
            FileShare.None
        );

        var recovered = builder.RetryFailedFiles(incomplete);

        Assert.True(recovered.IsComplete);
        Assert.Equal(2, hashes.Count);
        Assert.All(hashes, path => Assert.Equal("failed.xlsx", path));
        Assert.Same(incomplete.Exact["retained"], recovered.Exact["retained"]);
        Assert.Equal(incomplete.FileMd5["failed.xlsx"], recovered.FileMd5["failed.xlsx"]);
    }

    [Fact]
    public void CancellationAndEditDuringScan_DoNotMutateSharedSnapshot()
    {
        var healthy = Workbook("healthy.xlsx", "retained");
        var file = Workbook("changing.xlsx", "old");
        var builder = Builder(healthy, file);
        var previous = builder.Build();
        var before = Resolve(previous);
        Workbook("changing.xlsx", "new");
        var scans = new ConcurrentBag<string>();
        ObserveScans(builder, scans);
        var scan = builder.ScanOverride!;
        builder.ScanOverride = (path, bag) =>
        {
            scan(path, bag);
            Workbook("changing.xlsx", "edited-during-scan");
        };
        var failed = builder.Build(previous);
        Assert.False(failed.IsComplete);
        Assert.Equal(before, Resolve(failed));
        Assert.Same(previous.Exact["retained"], failed.Exact["retained"]);
        using var cancelled = new CancellationTokenSource();
        builder.ScanOverride = (path, bag) =>
        {
            scan(path, bag);
            cancelled.Cancel();
        };
        Assert.ThrowsAny<OperationCanceledException>(() =>
            builder.Build(previous, ct: cancelled.Token)
        );
        Assert.Equal(before, Resolve(previous));
    }

    [Fact]
    public void CommittedFileBuffers_AreReleasedBeforeSortingOrPersistence()
    {
        var file = Workbook("data.xlsx", "value", "other");
        var builder = Builder(file);
        var scans = new ConcurrentBag<string>();
        ObserveScans(builder, scans);
        var scan = builder.ScanOverride!;
        ConcurrentBag<(string, string, string, int, int, string)>? buffer = null;
        builder.ScanOverride = (path, bag) =>
        {
            buffer = bag;
            scan(path, bag);
        };

        var index = builder.Build();

        Assert.NotNull(buffer);
        Assert.Empty(buffer);
        Assert.Equal(2, index.Exact.Count);
        Assert.True(index.IsComplete);
    }

    [Fact]
    public void SmallFixture_UpdateBenchmark_ReportsActualScanSortPersistWork()
    {
        const int fileCount = 8;
        const int valuesPerFile = 1200;
        var files = Enumerable
            .Range(0, fileCount)
            .Select(i =>
                Workbook(
                    $"bench-{i}.xlsx",
                    Enumerable.Range(0, valuesPerFile).Select(n => $"value-{i}-{n:D5}").ToArray()
                )
            )
            .ToArray();
        var builder = Builder(files);
        var previous = builder.Build();
        previous.BuildSortedKeys();
        var cache = Path.Combine(_root, "bench-cache.json");
        previous.SaveToDisk(cache);
        var samples = new List<object>();
        for (var run = 0; run < 6; run++)
        {
            using (var package = new ExcelPackage(new FileInfo(files[0])))
            {
                package.Workbook.Worksheets[0].Cells[4, 2].Value = "changed-" + run;
                package.Save();
            }
            var liveBefore = GC.GetTotalMemory(forceFullCollection: true);
            var allocated = GC.GetTotalAllocatedBytes(precise: true);
            var timer = Stopwatch.StartNew();
            var updated = builder.Build(previous);
            var buildMs = timer.Elapsed.TotalMilliseconds;
            updated.BuildSortedKeys();
            var sortMs = timer.Elapsed.TotalMilliseconds - buildMs;
            updated.SaveToDisk(cache);
            timer.Stop();
            var allocationDelta = GC.GetTotalAllocatedBytes(precise: true) - allocated;
            var liveAfter = GC.GetTotalMemory(forceFullCollection: true);
            GC.KeepAlive(previous); // 只记录 GC 净变化；受 Debug JIT 局部存活影响，不是索引大小或进程峰值。
            samples.Add(
                new
                {
                    run,
                    buildMs,
                    sortMs,
                    totalMs = timer.Elapsed.TotalMilliseconds,
                    allocatedBytes = allocationDelta,
                    managedHeapDeltaBytes = liveAfter - liveBefore,
                    keys = updated.Exact.Count,
                    hits = updated.Exact.Values.Sum(h => h.Count),
                    sharedHitLists = updated.Exact.Count(p =>
                        previous.Exact.TryGetValue(p.Key, out var hits)
                        && ReferenceEquals(hits, p.Value)
                    ),
                    cacheBytes = new FileInfo(cache).Length,
                }
            );
            Assert.True(updated.IsComplete);
            Assert.Equal(fileCount * valuesPerFile, updated.Exact.Values.Sum(h => h.Count));
            var loaded = Assert.IsType<ExcelSearchIndex>(ExcelSearchIndex.LoadFromDisk(cache));
            Assert.Equal(Resolve(updated), Resolve(loaded));
            previous = updated;
            // Debug JIT 会把循环内局部保活到下一轮；释放回读验证对象，避免把它算作更新存活量。
            loaded = null!;
            updated = null!;
        }
        _output.WriteLine("INDEX_BENCHMARK " + JsonSerializer.Serialize(samples));
    }

    private ExcelIndexBuilder Builder(params string[] files) =>
        new(_root) { FileListOverride = () => files };

    private void ObserveScans(ExcelIndexBuilder builder, ConcurrentBag<string> scans) =>
        builder.ScanOverride = (path, bag) =>
        {
            scans.Add(Path.GetFileName(path));
            FastIndexScan.Scan(
                path,
                sheet => !sheet.Contains('#') && !(sheet.Contains("Sheet") && sheet != "Sheet1"),
                (sheet, value, row, col) =>
                {
                    if (row >= 4 && col >= 2)
                        bag.Add((Path.GetFileName(path), sheet, value, row, col, "observed"));
                }
            );
        };

    private string Workbook(string name, params string[] values)
    {
        var path = Path.Combine(_root, name);
        using var package = new ExcelPackage();
        var sheet = package.Workbook.Worksheets.Add("c_data");
        sheet.Cells[1, 1].Value = "header";
        for (var i = 0; i < values.Length; i++)
            sheet.Cells[i + 4, 2].Value = values[i];
        package.SaveAs(new FileInfo(path));
        return path;
    }

    private static string[] Resolve(ExcelSearchIndex index) =>
        index
            .Exact.SelectMany(p =>
                p.Value.Select(h =>
                    $"{p.Key}|{index.Files[h.FileId]}|{index.Sheets[h.SheetId]}|{h.Row}|{h.Col}"
                )
            )
            .OrderBy(value => value, StringComparer.Ordinal)
            .ToArray();

    public void Dispose() => Directory.Delete(Path.GetDirectoryName(_root)!, recursive: true);
}
