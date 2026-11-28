using System.Collections.Concurrent;
using System.IO.Compression;
using System.Security.Cryptography;
using NumDesTools.ExcelIndex;
using OfficeOpenXml;

namespace NumDesTools.Core.Tests;

public sealed class IndexFailureSafetyTests : IDisposable
{
    private readonly string _root = Path.Combine(
        Path.GetTempPath(),
        "ndt-index-safety-" + Guid.NewGuid().ToString("N"),
        "Excels"
    );

    public IndexFailureSafetyTests()
    {
        Directory.CreateDirectory(_root);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
    }

    [Fact]
    public void BrokenSecondSheet_PreservesEntirePreviousFileVersion()
    {
        var file = Workbook("data.xlsx", "old-first", "old-second");
        var builder = Builder(file);
        var previous = builder.Build();
        var previousMd5 = previous.FileMd5["data.xlsx"];
        Assert.Contains("old-second", previous.Exact.Keys);

        Workbook("data.xlsx", "partial-new-first", "new-second");
        CorruptSecondSheet(file);
        var result = builder.Build(previous);

        Assert.Contains("old-second", result.Exact.Keys);
        Assert.Contains("old-first", result.Exact.Keys);
        Assert.DoesNotContain("partial-new-first", result.Exact.Keys);
        Assert.Equal(previousMd5, result.FileMd5["data.xlsx"]);
    }

    [Fact]
    public void FileChangedDuringScan_DiscardsMixedVersion()
    {
        var file = Workbook("data.xlsx", "old");
        var previous = Builder(file).Build();
        Workbook("data.xlsx", "scan-version");
        var builder = Builder(file);
        builder.ScanOverride = (path, bag) =>
        {
            builder.ScanFileMiniExcel(path, bag);
            Workbook("data.xlsx", "changed-during-scan");
        };

        var result = builder.Build(previous);

        Assert.Contains("old", result.Exact.Keys);
        Assert.DoesNotContain("scan-version", result.Exact.Keys);
        Assert.DoesNotContain("changed-during-scan", result.Exact.Keys);
        Assert.Equal(previous.FileMd5["data.xlsx"], result.FileMd5["data.xlsx"]);
    }

    [Fact]
    public void ValidEmptyFile_CommitsFingerprintAndIsReusable()
    {
        var file = Workbook("empty.xlsx", null);
        var builder = Builder(file);
        var result = builder.Build();

        Assert.Empty(result.Exact);
        Assert.True(result.FileMd5.TryGetValue("empty.xlsx", out var md5));
        Assert.Equal(Fingerprint(file), md5);
        builder.ScanOverride = (_, _) =>
            throw new InvalidOperationException("Unchanged empty file must not rescan");
        Assert.Same(result, builder.Build(result));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void BrokenFile_ReportsIncompleteOrStaleAcrossDiskRoundTrip(bool hasPreviousVersion)
    {
        var file = Workbook("data.xlsx", "first", "second");
        var builder = Builder(file);
        var previous = hasPreviousVersion ? builder.Build() : null;
        CorruptSecondSheet(file);

        var result = builder.Build(previous);
        Assert.Equal(hasPreviousVersion ? 2 : 0, result.Exact.Count);
        var state = System.Text.Json.JsonSerializer.SerializeToElement(result);
        Assert.True(
            state.TryGetProperty("FailedFiles", out var failures),
            "File failure state must be persisted, not hidden as an empty successful index"
        );
        Assert.Equal(
            hasPreviousVersion,
            failures.GetProperty("data.xlsx").GetProperty("HasPreviousVersion").GetBoolean()
        );
        Assert.False(state.GetProperty("IsComplete").GetBoolean());

        var cache = Path.Combine(_root, "index.json");
        result.SaveToDisk(cache);
        var loaded = Assert.IsType<ExcelSearchIndex>(ExcelSearchIndex.LoadFromDisk(cache));
        Assert.Equal(
            state.GetProperty("FailedFiles").ToString(),
            System
                .Text.Json.JsonSerializer.SerializeToElement(loaded)
                .GetProperty("FailedFiles")
                .ToString()
        );
    }

    [Fact]
    public void LockedUnchangedFile_RetriesAfterUnlockInsteadOfReusingStaleState()
    {
        var file = Workbook("locked.xlsx", "stable-value");
        var builder = Builder(file);
        var previous = builder.Build();
        ExcelSearchIndex failed;
        using (
            var handle = new FileStream(file, FileMode.Open, FileAccess.ReadWrite, FileShare.None)
        )
        {
            failed = builder.Build(previous);
            Assert.False(failed.IsComplete);
            Assert.True(failed.FailedFiles["locked.xlsx"].HasPreviousVersion);
            Assert.Contains("stable-value", failed.Exact.Keys);
            Assert.Equal(previous.FileMd5["locked.xlsx"], failed.FileMd5["locked.xlsx"]);
        }
        var scans = 0;
        builder.ScanOverride = (path, bag) =>
        {
            Interlocked.Increment(ref scans);
            builder.ScanFileMiniExcel(path, bag);
        };
        var recovered = builder.Build(failed);

        Assert.Equal(1, scans);
        Assert.True(recovered.IsComplete);
        Assert.Empty(recovered.FailedFiles);
        Assert.Equal(Fingerprint(file), recovered.FileMd5["locked.xlsx"]);
        Assert.Same(recovered, builder.Build(recovered));
    }

    [Fact]
    public void CancelledUnchangedBuild_DoesNotReturnSuccessfulCache()
    {
        var file = Workbook("data.xlsx", "same");
        var builder = Builder(file);
        var previous = builder.Build();
        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();

        Assert.ThrowsAny<OperationCanceledException>(() =>
            builder.Build(previous, ct: cancellation.Token)
        );
        Assert.Contains("same", previous.Exact.Keys);
    }

    [Theory]
    [InlineData("exact")]
    [InlineData("prefix")]
    [InlineData("contains")]
    public void LegacyManagerQueries_DoNotReportIncompleteIndexAsAnAuthoritativeMiss(string kind)
    {
        var file = Workbook("bad.xlsx", "first", "second");
        CorruptSecondSheet(file);
        var index = Builder(file).Build();
        index.BuildSortedKeys();
        var manager = Manager(index);
        try
        {
            var result = kind switch
            {
                "prefix" => manager.TrySearchPrefix("missing"),
                "contains" => manager.TrySearchContains("missing"),
                _ => manager.TrySearch("missing"),
            };
            Assert.Null(result);
            Assert.True(manager.IsOutdated);
        }
        finally
        {
            manager.Stop();
        }
    }

    [Theory]
    [InlineData("Exact")]
    [InlineData("Prefix")]
    [InlineData("Contains")]
    public void QuerySnapshot_DistinguishesEmptyMatchFromFailureAndKeepsStaleHits(string kind)
    {
        var file = Workbook("data.xlsx", "retained");
        var index = Builder(file).Build();
        index.BuildSortedKeys();
        index.FailedFiles["data.xlsx"] = new(true, "IOException", "locked", DateTime.UtcNow);
        var manager = Manager(index);
        try
        {
            var mode = Enum.Parse<IndexSearchMode>(kind);
            var failed = manager.SearchWithStatus("absent", 0, mode);
            Assert.Equal(IndexQueryStatus.Incomplete, failed.Status);
            Assert.Empty(failed.Matches);
            Assert.Single(failed.FailedFiles);
            var stale = manager.SearchWithStatus("retained", 0, mode);
            Assert.Single(stale.Matches);
            index.FailedFiles.Clear();
            var complete = manager.SearchWithStatus("absent", 0, mode);
            Assert.Equal(IndexQueryStatus.Complete, complete.Status);
            Assert.Empty(complete.Matches);
            manager.Stop();
            Assert.Equal(
                IndexQueryStatus.Unavailable,
                manager.SearchWithStatus("absent", 0, mode).Status
            );
        }
        finally
        {
            manager.Stop();
        }
    }

    [Fact]
    public void FailureRetry_DoesNotEnumerateOrReadHealthyFiles()
    {
        var healthy = Workbook("healthy.xlsx", "healthy");
        var bad = Workbook("bad.xlsx", "first", "second");
        CorruptSecondSheet(bad);
        var builder = Builder(healthy, bad);
        var previous = builder.Build();
        Assert.False(previous.IsComplete);
        Workbook("bad.xlsx", "recovered-first", "recovered-second");
        builder.FileListOverride = () =>
            throw new InvalidOperationException("Retry must not enumerate the project");
        using var lockedHealthy = new FileStream(
            healthy,
            FileMode.Open,
            FileAccess.ReadWrite,
            FileShare.None
        );

        var result = builder.RetryFailedFiles(previous);
        Assert.True(result.IsComplete);
        Assert.Contains("healthy", result.Exact.Keys);
        Assert.Contains("recovered-first", result.Exact.Keys);
        Assert.Contains("recovered-second", result.Exact.Keys);
        Assert.Equal(previous.FileMd5["healthy.xlsx"], result.FileMd5["healthy.xlsx"]);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ManagerPublication_ReportsFailuresAndSchedulesBoundedTargetedRetries(bool recover)
    {
        var healthy = Workbook("healthy.xlsx", "healthy");
        var bad = Workbook("bad.xlsx", "first", "second");
        CorruptSecondSheet(bad);
        var scheduled = new List<ScheduledRetry>();
        var messages = new List<string>();
        var cache = Path.Combine(_root, "index.json");
        var manager = IsolatedManager(cache, messages, scheduled);
        try
        {
            SetManagerField(manager, "_excelsRoot", _root);
            typeof(ExcelIndexManager)
                .GetMethod(
                    "BuildIndex",
                    System.Reflection.BindingFlags.Instance
                        | System.Reflection.BindingFlags.NonPublic
                )!
                .Invoke(manager, [CancellationToken.None, 0, _root]);
            Assert.False(manager.Index!.IsComplete);
            Assert.Contains(
                messages,
                message => message.Contains("bad.xlsx") && message.Contains("XmlException")
            );
            Assert.Single(scheduled);
            Assert.True(scheduled[0].Delay >= TimeSpan.FromSeconds(30));

            using var lockedHealthy = new FileStream(
                healthy,
                FileMode.Open,
                FileAccess.ReadWrite,
                FileShare.None
            );
            if (recover)
                Workbook("bad.xlsx", "recovered");
            scheduled[0].Callback();
            Assert.DoesNotContain("healthy.xlsx", manager.Index!.FailedFiles.Keys);
            if (recover)
            {
                Assert.True(manager.Index.IsComplete);
                Assert.Contains("recovered", manager.Index.Exact.Keys);
                Assert.Single(scheduled);
                Assert.False(ExcelSearchIndex.LoadFromDisk(cache)!.FailedFiles.Any());
                Assert.Empty(Directory.GetFiles(_root, "index.json.pending.*"));
            }
            else
            {
                Assert.Equal(2, scheduled.Count);
                scheduled[0].Callback(); // 已出队/已替换的旧 timer 即使晚到也不增加重试。
                Assert.Equal(2, scheduled.Count);
                Assert.True(scheduled[1].Delay > scheduled[0].Delay);
                scheduled[1].Callback();
                Assert.Equal(3, scheduled.Count);
                Assert.True(scheduled[2].Delay > scheduled[1].Delay);
                scheduled[2].Callback();
                Assert.Equal(3, scheduled.Count);
                Assert.True(manager.IsOutdated);
                Assert.Contains(messages, message => message.Contains("暂停自动重试"));
            }
        }
        finally
        {
            manager.Stop();
        }
        Assert.All(scheduled, retry => Assert.True(retry.Disposed));
    }

    [Fact]
    public async Task IncrementalPublication_ReportsFailureAndSchedulesRetry()
    {
        var file = Workbook("data.xlsx", "first", "second");
        var scheduled = new List<ScheduledRetry>();
        var messages = new List<string>();
        var manager = IsolatedManager(Path.Combine(_root, "index.json"), messages, scheduled);
        try
        {
            SetManagerField(manager, "_excelsRoot", _root);
            InvokeInitialBuild(manager);
            var previous = manager.Index;
            CorruptSecondSheet(file);
            var pending =
                (ConcurrentDictionary<string, byte>)
                    typeof(ExcelIndexManager)
                        .GetField(
                            "_pendingRebuild",
                            System.Reflection.BindingFlags.Instance
                                | System.Reflection.BindingFlags.NonPublic
                        )!
                        .GetValue(manager)!;
            pending[file] = 0;
            typeof(ExcelIndexManager)
                .GetMethod(
                    "IncrementalRebuild",
                    System.Reflection.BindingFlags.Instance
                        | System.Reflection.BindingFlags.NonPublic
                )!
                .Invoke(manager, null);
            var gate = (SemaphoreSlim)
                typeof(ExcelIndexManager)
                    .GetField(
                        "_buildGate",
                        System.Reflection.BindingFlags.Instance
                            | System.Reflection.BindingFlags.NonPublic
                    )!
                    .GetValue(manager)!;
            for (var i = 0; i < 200 && ReferenceEquals(previous, manager.Index); i++)
                await Task.Delay(10);
            await gate.WaitAsync();
            gate.Release();
            Assert.NotSame(previous, manager.Index);
            Assert.False(manager.Index!.IsComplete);
            Assert.Single(scheduled);
            Assert.Contains(messages, message => message.Contains("data.xlsx"));
        }
        finally
        {
            manager.Stop();
        }
    }

    private void InvokeInitialBuild(ExcelIndexManager manager) =>
        typeof(ExcelIndexManager)
            .GetMethod(
                "BuildIndex",
                System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic
            )!
            .Invoke(manager, [CancellationToken.None, 0, _root]);

    [Fact]
    public void DeletedFirstTimeFailure_IsRemovedOnNextFullBuild()
    {
        var file = Workbook("bad.xlsx", "first", "second");
        CorruptSecondSheet(file);
        var failed = Builder(file).Build();
        File.Delete(file);

        var result = Builder().Build(failed);
        Assert.True(result.IsComplete);
        Assert.Empty(result.FailedFiles);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ObsoleteInitialBuild_DoesNotReadOrWriteCache(bool differentRoot)
    {
        Workbook("data.xlsx", "value");
        var cache = Path.Combine(_root, "index.json");
        File.WriteAllText(cache, "cache-must-not-be-touched");
        var manager = IsolatedManager(cache, [], []);
        try
        {
            SetManagerField(
                manager,
                "_excelsRoot",
                differentRoot ? Path.Combine(_root, "other") : _root
            );
            SetManagerField(manager, "_generation", differentRoot ? 0 : 1);
            InvokeInitialBuild(manager);
            Assert.Equal("cache-must-not-be-touched", File.ReadAllText(cache));
            Assert.Null(manager.Index);
        }
        finally
        {
            manager.Stop();
        }
    }

    [Fact]
    public void QueryCacheFromAnotherRoot_IsNotPublished()
    {
        var file = Workbook("data.xlsx", "foreign");
        var cached = Builder(file).Build();
        cached.ExcelsRoot = Path.Combine(_root, "foreign-project");
        var cache = Path.Combine(_root, "index.json");
        cached.SaveToDisk(cache);
        var manager = IsolatedManager(cache, [], []);
        try
        {
            SetManagerField(manager, "_excelsRoot", _root);
            Assert.Equal(IndexQueryStatus.Unavailable, manager.SearchWithStatus("foreign").Status);
            Assert.Null(manager.Index);
        }
        finally
        {
            manager.Stop();
        }
    }

    [Fact]
    public void CancellationDuringFileCollection_DoesNotReturnUnchangedCache()
    {
        var file = Workbook("same.xlsx", "same");
        var builder = Builder(file);
        var previous = builder.Build();
        using var cancellation = new CancellationTokenSource();
        builder.FileListOverride = () =>
        {
            cancellation.Cancel();
            return [file];
        };

        Assert.ThrowsAny<OperationCanceledException>(() =>
            builder.Build(previous, ct: cancellation.Token)
        );
    }

    [Fact]
    public void LegacyCacheWithoutTransactionalScanContract_IsRebuiltNotTrusted()
    {
        var file = Workbook("data.xlsx", "value");
        var index = Builder(file).Build();
        var legacy = System.Text.Json.JsonSerializer.SerializeToNode(index)!.AsObject();
        legacy.Remove("FormatVersion");
        legacy.Remove("FailedFiles");
        var cache = Path.Combine(_root, "legacy.json");
        using (var output = File.Create(cache))
        using (var compressed = new GZipStream(output, CompressionMode.Compress))
            System.Text.Json.JsonSerializer.Serialize(compressed, legacy);

        Assert.Null(ExcelSearchIndex.LoadFromDisk(cache));
        index.SaveToDisk(cache);
        Assert.True(ExcelSearchIndex.LoadFromDisk(cache)!.IsComplete);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void RetiredFailureRetry_CannotPublishOrWriteCache(bool stopped)
    {
        var file = Workbook("bad.xlsx", "first", "second");
        CorruptSecondSheet(file);
        var cache = Path.Combine(_root, "index.json");
        var scheduled = new List<ScheduledRetry>();
        var manager = IsolatedManager(cache, [], scheduled);
        try
        {
            SetManagerField(manager, "_excelsRoot", _root);
            InvokeInitialBuild(manager);
            Assert.Single(scheduled);
            var before = File.ReadAllBytes(cache);
            var previous = manager.Index;
            if (stopped)
                manager.Stop();
            else
                SetManagerField(manager, "_generation", 1);
            Workbook("bad.xlsx", "recovered");
            scheduled[0].Callback();
            Assert.Equal(before, File.ReadAllBytes(cache));
            Assert.Same(stopped ? null : previous, manager.Index);
            Assert.Single(scheduled);
        }
        finally
        {
            manager.Stop();
        }
    }

    [Fact]
    public void CancellationDuringScan_DoesNotPublishPartialFileOrMutatePreviousIndex()
    {
        var file = Workbook("data.xlsx", "old");
        var builder = Builder(file);
        var previous = builder.Build();
        Workbook("data.xlsx", "new");
        using var cancellation = new CancellationTokenSource();
        builder.ScanOverride = (path, bag) =>
        {
            builder.ScanFileMiniExcel(path, bag);
            cancellation.Cancel();
        };
        Assert.ThrowsAny<OperationCanceledException>(() =>
            builder.Build(previous, ct: cancellation.Token)
        );
        Assert.Contains("old", previous.Exact.Keys);
        Assert.DoesNotContain("new", previous.Exact.Keys);
        Assert.True(previous.IsComplete);
    }

    [Fact]
    public void SyntheticMixedValues_PreserveMiniExcelValueAndSheetFilteringSemantics()
    {
        var file = Workbook("types.xlsx", "001");
        using (var package = new ExcelPackage(new FileInfo(file)))
        {
            var sheet = package.Workbook.Worksheets[0];
            sheet.Cells[4, 1].Value = "excluded-column";
            sheet.Cells[4, 3].Value = true;
            sheet.Cells[4, 4].Value = 123.25;
            sheet.Cells[5, 2].Value = "中\\n文_x0041_";
            sheet.Cells[5, 3].Value = new DateTime(2024, 2, 3);
            sheet.Cells[5, 3].Style.Numberformat.Format = "yyyy-mm-dd";
            package.Workbook.Worksheets.Add("#excluded").Cells[4, 2].Value = "excluded-sheet";
            package.Workbook.Worksheets.Add("Sheet2").Cells[4, 2].Value = "excluded-sheet";
            package.Save();
        }
        var builder = Builder(file);
        var mini = new ConcurrentBag<(string, string, string, int, int, string)>();
        builder.ScanFileMiniExcel(file, mini);
        var index = builder.Build();
        var actual = index
            .Exact.SelectMany(p =>
                p.Value.Select(hit => (index.Sheets[hit.SheetId], p.Key, hit.Row, hit.Col))
            )
            .OrderBy(x => x.Item1)
            .ThenBy(x => x.Row)
            .ThenBy(x => x.Col)
            .ToArray();
        var expected = mini.Select(hit => (hit.Item2, hit.Item3, hit.Item4, hit.Item5))
            .OrderBy(x => x.Item1)
            .ThenBy(x => x.Item3)
            .ThenBy(x => x.Item4)
            .ToArray();
        Assert.Equal(expected, actual);
        Assert.DoesNotContain("excluded-column", index.Exact.Keys);
        Assert.DoesNotContain("excluded-sheet", index.Exact.Keys);
        Assert.True(index.IsComplete);
    }

    [Fact]
    public void IncompletePrefixSnapshot_RemainsFailureWhileSortedKeysAreNotReady()
    {
        var file = Workbook("bad.xlsx", "first", "second");
        CorruptSecondSheet(file);
        var index = Builder(file).Build();
        Assert.Null(index.SortedKeys);
        var manager = Manager(index);
        try
        {
            var result = manager.SearchWithStatus("missing", mode: IndexSearchMode.Prefix);
            Assert.Equal(IndexQueryStatus.Incomplete, result.Status);
            Assert.Single(result.FailedFiles);
            Assert.Empty(result.Matches);
        }
        finally
        {
            manager.Stop();
        }
    }

    private ExcelIndexManager IsolatedManager(
        string cache,
        List<string> messages,
        List<ScheduledRetry> scheduled
    )
    {
        Func<TimeSpan, Action, IDisposable> schedule = (delay, callback) =>
        {
            var retry = new ScheduledRetry(delay, callback);
            scheduled.Add(retry);
            return retry;
        };
        return new ExcelIndexManager(_ => cache, messages.Add, schedule);
    }

    private sealed class ScheduledRetry(TimeSpan delay, Action callback) : IDisposable
    {
        public TimeSpan Delay { get; } = delay;
        public Action Callback { get; } = callback;
        public bool Disposed { get; private set; }

        public void Dispose() => Disposed = true;
    }

    private static void SetManagerField(ExcelIndexManager manager, string name, object value) =>
        typeof(ExcelIndexManager)
            .GetField(
                name,
                System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic
            )!
            .SetValue(manager, value);

    private ExcelIndexManager Manager(ExcelSearchIndex index)
    {
        var manager = (ExcelIndexManager)
            Activator.CreateInstance(typeof(ExcelIndexManager), nonPublic: true)!;
        typeof(ExcelIndexManager)
            .GetField(
                "_index",
                System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic
            )!
            .SetValue(manager, index);
        typeof(ExcelIndexManager)
            .GetField(
                "_excelsRoot",
                System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic
            )!
            .SetValue(manager, _root);
        return manager;
    }

    private ExcelIndexBuilder Builder(params string[] files) =>
        new(_root) { FileListOverride = () => files };

    private string Workbook(string name, string? first, string? second = null)
    {
        var path = Path.Combine(_root, name);
        using var package = new ExcelPackage();
        var sheet = package.Workbook.Worksheets.Add("c_first");
        sheet.Cells[1, 1].Value = "header";
        sheet.Cells[4, 2].Value = first;
        if (second != null)
        {
            var other = package.Workbook.Worksheets.Add("c_second");
            other.Cells[1, 1].Value = "header";
            other.Cells[4, 2].Value = second;
        }
        package.SaveAs(new FileInfo(path));
        return path;
    }

    private static void CorruptSecondSheet(string path)
    {
        using var archive = ZipFile.Open(path, ZipArchiveMode.Update);
        var entry = archive.GetEntry("xl/worksheets/sheet2.xml")!;
        entry.Delete();
        using var writer = new StreamWriter(archive.CreateEntry("xl/worksheets/sheet2.xml").Open());
        writer.Write("<worksheet><sheetData><row>");
    }

    private static string Fingerprint(string path) =>
        Convert.ToHexString(MD5.HashData(File.ReadAllBytes(path)));

    public void Dispose() => Directory.Delete(_root, recursive: true);
}
