using NumDesTools.ExcelIndex;
using OfficeOpenXml;

namespace NumDesTools.Tests;

[CollectionDefinition("Index consumer singleton", DisableParallelization = true)]
public sealed class IndexConsumerSingletonCollection { }

[Collection("Index consumer singleton")]
public sealed class IndexConsumerSafetyTests : IDisposable
{
    private readonly string _root = Path.Combine(
        Path.GetTempPath(),
        "ndt-index-consumer-" + Guid.NewGuid().ToString("N"),
        "Excels"
    );

    public IndexConsumerSafetyTests()
    {
        Directory.CreateDirectory(Path.Combine(_root, "Tables"));
        ExcelIndexManager.Instance.Stop();
    }

    [Fact]
    public void RealPluginConsumers_PendingWatcherChangeDoesNotReportEmptySuccess()
    {
        OfficeOpenXml.ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        var file = Path.Combine(_root, "Tables", "data.xlsx");
        WriteWorkbook(file, "old-value");
        var index = new ExcelIndexBuilder(_root).Build();
        index.BuildSortedKeys();
        var cache = Path.Combine(Path.GetDirectoryName(_root)!, "cache.gz");
        index.SaveToDisk(cache);
        var manager = ExcelIndexManager.Instance;
        manager.BeginLifetime();
        SetManager("_cts", new CancellationTokenSource());
        SetManager("_excelsRoot", _root);
        SetManager("_index", index);
        SetManager("_knownCachePath", cache);
        using var watcher = new FileSystemWatcher(_root, "*.xlsx");
        SetManager("_watcher", watcher);
        SetManager("_watcherGeneration", GetManager("_generation"));
        WriteWorkbook(file, "new-value");
        typeof(ExcelIndexManager).GetMethod("OnFileChanged", System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Instance)!
            .Invoke(manager, [watcher, new FileSystemEventArgs(WatcherChangeTypes.Changed, Path.GetDirectoryName(file)!, Path.GetFileName(file))]);
        var retained = Assert.Throws<IncompleteIndexException>(() => PubMetToExcelFunc.SearchKeyFromExcel(_root, "old-value"));
        Assert.Single(retained.Matches);
        var missing = Assert.Throws<IncompleteIndexException>(() => PubMetToExcelFunc.SearchKeyFromExcel(_root, "new-value"));
        Assert.Empty(missing.Matches);
        Assert.Throws<IncompleteIndexException>(() => PubMetToExcelFunc.SearchSheetNameFromExcel(_root, "missing"));
        Assert.Throws<IncompleteIndexException>(() => PubMetToExcelFunc.SearchModelKeyMiniExcelMulti(["old-value"], [file], false));
    }

    [Theory]
    [InlineData("old-value", 1)]
    [InlineData("missing", 0)]
    [InlineData("*x*", 0)]
    public void RealPluginWarmCellSearch_PerOperationFlushesAtMostOnce(string query, int expected)
    {
        OfficeOpenXml.ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        var file = Path.Combine(_root, "Tables", "data.xlsx");
        WriteWorkbook(file, "old-value");
        var index = new ExcelIndexBuilder(_root).Build();
        index.BuildSortedKeys();
        var cache = Path.Combine(Path.GetDirectoryName(_root)!, "cache.gz");
        index.SaveToDisk(cache);
        var manager = ExcelIndexManager.Instance;
        manager.BeginLifetime();
        SetManager("_cts", new CancellationTokenSource());
        SetManager("_excelsRoot", _root);
        SetManager("_index", index);
        SetManager("_knownCachePath", cache);
        var flushes = 0;
        try
        {
            IndexCachePending.ReaderProbeFlushed = () => flushes++;
            Assert.Equal(expected, PubMetToExcelFunc.SearchKeyFromExcel(_root, query).Count);
            Assert.Equal(1, flushes);
        }
        finally { IndexCachePending.ReaderProbeFlushed = null; }
    }

    [Theory]
    [InlineData("old-value", 1)]
    [InlineData("missing", 0)]
    public void RealPluginCellSearch_MarkerAppearingDuringProbeCannotBecomeComplete(string query, int expected)
    {
        var (file, cache) = InstallCompleteWorkbook();
        string? marker = null;
        var flushes = 0;
        try
        {
            IndexCachePending.ReaderProbeFlushed = () =>
            {
                flushes++;
                marker ??= IndexCachePending.Begin(cache, _root);
            };
            var error = Assert.Throws<IncompleteIndexException>(() => PubMetToExcelFunc.SearchKeyFromExcel(_root, query));
            Assert.Equal(expected, error.Matches.Count);
            Assert.Equal(1, flushes);
            Assert.True(File.Exists(marker));
        }
        finally
        {
            IndexCachePending.ReaderProbeFlushed = null;
            if (marker != null) File.Delete(marker);
        }
    }

    [Fact]
    public void RealPluginCellSearch_LockedPendingRecordCannotBeIgnored()
    {
        var (_, cache) = InstallCompleteWorkbook();
        var marker = IndexCachePending.Begin(cache, _root);
        try
        {
            using var held = new FileStream(marker, FileMode.Open, FileAccess.ReadWrite, FileShare.None);
            var error = Assert.Throws<IncompleteIndexException>(() => PubMetToExcelFunc.SearchKeyFromExcel(_root, "missing"));
            Assert.Empty(error.Matches);
        }
        finally { File.Delete(marker); }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void RealPluginColdCellSearch_RevalidatesAfterHashing(bool markerDuringHash)
    {
        var (_, cache) = InstallCompleteWorkbook();
        var originalPath = GetManager("_indexPath");
        SetManager("_indexPath", (Func<string, string>)(_ => cache));
        SetManager("_index", null);
        var flushes = 0;
        string? marker = null;
        try
        {
            IndexCachePending.ReaderProbeFlushed = () => flushes++;
            IndexCacheFreshness.FileHashing = _ =>
            {
                if (markerDuringHash && marker == null) marker = IndexCachePending.Begin(cache, _root);
            };
            if (markerDuringHash)
            {
                var error = Assert.Throws<IncompleteIndexException>(() => PubMetToExcelFunc.SearchKeyFromExcel(_root, "old-value"));
                Assert.Single(error.Matches);
                Assert.Equal(1, flushes); // post-hash check detects marker before a second probe
            }
            else
            {
                Assert.Single(PubMetToExcelFunc.SearchKeyFromExcel(_root, "old-value"));
                Assert.Equal(2, flushes); // cold deserialization and source hashing require recheck
            }
        }
        finally
        {
            IndexCachePending.ReaderProbeFlushed = null; IndexCacheFreshness.FileHashing = null;
            if (marker != null) File.Delete(marker);
            SetManager("_indexPath", originalPath);
        }
    }

    [Fact]
    public void RealPluginCellSearch_NewQueryRepeatsProbeAndDetectsNewMarker()
    {
        var (_, cache) = InstallCompleteWorkbook();
        var flushes = 0;
        string? marker = null;
        try
        {
            IndexCachePending.ReaderProbeFlushed = () => flushes++;
            Assert.Single(PubMetToExcelFunc.SearchKeyFromExcel(_root, "old-value"));
            Assert.Empty(PubMetToExcelFunc.SearchKeyFromExcel(_root, "missing"));
            Assert.Equal(2, flushes);
            marker = IndexCachePending.Begin(cache, _root);
            Assert.Throws<IncompleteIndexException>(() => PubMetToExcelFunc.SearchKeyFromExcel(_root, "missing"));
        }
        finally { IndexCachePending.ReaderProbeFlushed = null; if (marker != null) File.Delete(marker); }
    }

    [Fact]
    public async Task RealPluginCellSearch_ProjectSwitchWaitsForSameSnapshotAndUsesNewProject()
    {
        var (_, cacheA) = InstallCompleteWorkbook();
        var rootB = Path.Combine(Path.GetDirectoryName(_root)!, "other", "Excels");
        Directory.CreateDirectory(rootB);
        var fileB = Path.Combine(rootB, "other.xlsx"); WriteWorkbook(fileB, "other-value");
        var cacheB = Path.Combine(Path.GetDirectoryName(_root)!, "other.gz");
        var manager = ExcelIndexManager.Instance;
        var originalPath = GetManager("_indexPath");
        SetManager("_indexPath", (Func<string, string>)(root => root == _root ? cacheA : cacheB));
        using var entered = new ManualResetEventSlim();
        using var release = new ManualResetEventSlim();
        Task<List<(string, string, int, int)>>? search = null;
        Task? switching = null;
        try
        {
            IndexCachePending.ReaderProbeFlushed = () => { entered.Set(); if (!release.Wait(TimeSpan.FromSeconds(10))) throw new TimeoutException(); };
            search = Task.Run(() => PubMetToExcelFunc.SearchKeyFromExcel(_root, "old-value"));
            Assert.True(entered.Wait(TimeSpan.FromSeconds(10)));
            switching = Task.Run(() => manager.StartForPath(fileB));
            await Task.Delay(100);
            Assert.False(switching.IsCompleted);
            release.Set();
            Assert.Single(await search.WaitAsync(TimeSpan.FromSeconds(10)));
            IndexCachePending.ReaderProbeFlushed = null;
            await switching.WaitAsync(TimeSpan.FromSeconds(10));
            var deadline = DateTime.UtcNow.AddSeconds(10);
            while (manager.Index?.MatchesRoot(rootB) != true && DateTime.UtcNow < deadline) await Task.Delay(20);
            Assert.True(manager.Index?.MatchesRoot(rootB) == true);
            Assert.Single(PubMetToExcelFunc.SearchKeyFromExcel(rootB, "other-value"));
            Assert.Empty(PubMetToExcelFunc.SearchKeyFromExcel(rootB, "old-value"));
        }
        finally
        {
            release.Set(); IndexCachePending.ReaderProbeFlushed = null;
            if (search != null) await search.WaitAsync(TimeSpan.FromSeconds(10));
            if (switching != null) await switching.WaitAsync(TimeSpan.FromSeconds(10));
            manager.Stop(); SetManager("_indexPath", originalPath);
        }
    }

    [Fact]
    public void RealPluginCellSearch_CachedFormulaValueMatchesIndexSnapshot()
    {
        OfficeOpenXml.ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        var file = Path.Combine(_root, "Tables", "formula.xlsx");
        using (var book = new OfficeOpenXml.ExcelPackage())
        {
            var sheet = book.Workbook.Worksheets.Add("Data");
            sheet.Cells[4, 2].Formula = "20+22";
            book.Workbook.Calculate();
            book.SaveAs(new FileInfo(file));
        }
        var index = new ExcelIndexBuilder(_root).Build(); index.BuildSortedKeys();
        Assert.True(index.IsComplete);
        Assert.Contains("42", index.Exact.Keys);
        var cache = Path.Combine(Path.GetDirectoryName(_root)!, "formula.gz"); index.SaveToDisk(cache);
        ExcelIndexManager.Instance.BeginLifetime(); SetManager("_cts", new CancellationTokenSource());
        SetManager("_excelsRoot", _root); SetManager("_index", index); SetManager("_knownCachePath", cache);
        var values = PubMetToExcelFunc.SearchKeyFromExcel(_root, "42");
        Assert.Single(values);
        Assert.Equal(("Data", 4, 2), (values[0].Item2, values[0].Item3, values[0].Item4));
        Assert.Empty(PubMetToExcelFunc.SearchKeyFromExcel(_root, "20+22"));
    }

    [Fact]
    [System.Runtime.Versioning.SupportedOSPlatform("windows")]
    public void RealPluginCellSearch_DeniedProbeRemainsIncompleteUntilRebuild()
    {
        var (_, cache) = InstallCompleteWorkbook();
        var directory = new DirectoryInfo(Path.GetDirectoryName(cache)!);
        var original = directory.GetAccessControl();
        try
        {
            var denied = directory.GetAccessControl();
            using var identity = System.Security.Principal.WindowsIdentity.GetCurrent();
            denied.AddAccessRule(new System.Security.AccessControl.FileSystemAccessRule(identity.User!,
                System.Security.AccessControl.FileSystemRights.CreateFiles, System.Security.AccessControl.AccessControlType.Deny));
            directory.SetAccessControl(denied);
            var error = Assert.Throws<IncompleteIndexException>(() => PubMetToExcelFunc.SearchKeyFromExcel(_root, "missing"));
            Assert.Empty(error.Matches);
            Assert.Contains("UnauthorizedAccessException", error.Message);
        }
        finally
        {
            var restored = new System.Security.AccessControl.DirectorySecurity();
            restored.SetSecurityDescriptorSddlForm(original.GetSecurityDescriptorSddlForm(System.Security.AccessControl.AccessControlSections.Access),
                System.Security.AccessControl.AccessControlSections.Access);
            directory.SetAccessControl(restored);
        }
        Assert.Throws<IncompleteIndexException>(() => PubMetToExcelFunc.SearchKeyFromExcel(_root, "missing"));
    }

    private (string File, string Cache) InstallCompleteWorkbook()
    {
        OfficeOpenXml.ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        var file = Path.Combine(_root, "Tables", "data.xlsx"); WriteWorkbook(file, "old-value");
        var index = new ExcelIndexBuilder(_root).Build(); index.BuildSortedKeys();
        var cache = Path.Combine(Path.GetDirectoryName(_root)!, "cache.gz"); index.SaveToDisk(cache);
        ExcelIndexManager.Instance.BeginLifetime();
        SetManager("_cts", new CancellationTokenSource());
        SetManager("_excelsRoot", _root); SetManager("_index", index); SetManager("_knownCachePath", cache);
        return (file, cache);
    }

    private static void WriteWorkbook(string path, string value)
    {
        using var book = new OfficeOpenXml.ExcelPackage();
        book.Workbook.Worksheets.Add("Data").Cells[4, 2].Value = value;
        book.SaveAs(new FileInfo(path));
    }

    private static void SetManager(string name, object? value) =>
        typeof(ExcelIndexManager).GetField(name, System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic)!.SetValue(ExcelIndexManager.Instance, value);

    private static object GetManager(string name) =>
        typeof(ExcelIndexManager).GetField(name, System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic)!.GetValue(ExcelIndexManager.Instance)!;

    [Fact]
    public void ModelConsumer_RejectsMismatchedRootInsteadOfRelabelingIndexHits()
    {
        OfficeOpenXml.ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        var other = Path.Combine(Path.GetDirectoryName(_root)!, "other", "Excels");
        Directory.CreateDirectory(other);
        using (var book = new OfficeOpenXml.ExcelPackage())
        {
            book.Workbook.Worksheets.Add("c_data").Cells[4, 2].Value = "foreign";
            book.SaveAs(new FileInfo(Path.Combine(_root, "Tables", "data.xlsx")));
        }
        var index = new ExcelIndexBuilder(_root).Build();
        Assert.NotEmpty(PubMetToExcelFunc.BuildModelResultFromIndex(["foreign"], index, _root));
        Assert.Throws<InvalidOperationException>(() =>
            PubMetToExcelFunc.BuildModelResultFromIndex(["foreign"], index, other));
    }

    [Theory]
    [InlineData("1001", false)]
    [InlineData("1001*", false)]
    [InlineData("*1001*", false)]
    [InlineData("1001", true)]
    public void CellSearch_PreservesMatchesAndReportsIncompleteWithoutFullScan(
        string query,
        bool empty
    )
    {
        InstallIndex(empty);

        var error = Assert.Throws<IncompleteIndexException>(() =>
            PubMetToExcelFunc.SearchKeyFromExcel(Path.Combine(_root, "Tables"), query)
        );

        Assert.Contains("broken.xlsx", error.Message);
        Assert.Equal(empty ? 0 : 1, error.Matches.Count);
        if (!empty)
            Assert.Equal(5, error.Matches[0].row);
    }

    [Fact]
    public void SheetSearch_ReportsIncompleteInsteadOfAuthoritativeEmpty()
    {
        InstallIndex(true);
        var error = Assert.Throws<IncompleteIndexException>(() =>
            PubMetToExcelFunc.SearchSheetNameFromExcel(Path.Combine(_root, "Tables"), "absent")
        );
        Assert.Empty(error.Matches);
        Assert.Contains("broken.xlsx", error.Message);
    }

    private void InstallIndex(bool empty)
    {
        var index = new ExcelSearchIndex { ExcelsRoot = _root };
        index.Files.Add("Tables/broken.xlsx");
        index.Sheets.Add("Data");
        index.AllSheets.Add((0, 0));
        if (!empty)
            index.Exact["1001"] = [new CellHit(0, 0, 5, 2)];
        index.FailedFiles["Tables/broken.xlsx"] = new IndexFileFailure(
            true,
            "IOException",
            "Synthetic unreadable workbook",
            DateTime.UnixEpoch
        );
        index.BuildSortedKeys();
        foreach (
            var (name, value) in new (string, object)[]
            {
                ("_excelsRoot", _root),
                ("_index", index),
            }
        )
        {
            typeof(ExcelIndexManager)
                .GetField(
                    name,
                    System.Reflection.BindingFlags.Instance
                        | System.Reflection.BindingFlags.NonPublic
                )!
                .SetValue(ExcelIndexManager.Instance, value);
        }
    }

    public void Dispose()
    {
        ExcelIndexManager.Instance.Stop();
        Directory.Delete(Path.GetDirectoryName(_root)!, recursive: true);
    }

    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    public void Display_ReportsIncompleteAndNeverCallsEmptyPartialResultNoMatch(int count)
    {
        var matches = new List<(string, string, int, int)>();
        if (count > 0)
            matches.Add(("broken.xlsx", "Data", 5, 2));
        var failures = new Dictionary<string, IndexFileFailure>
        {
            ["broken.xlsx"] = new(true, "IOException", "synthetic", DateTime.UnixEpoch),
        };
        var warnings = new List<string>();
        var display = NumDesAddIn.TrySearchForDisplay(
            () => throw new IncompleteIndexException(failures, matches),
            out var retained,
            warnings.Add
        );

        Assert.Equal(count > 0, display);
        Assert.Same(matches, retained);
        Assert.Single(warnings);
        Assert.Contains("索引不完整", warnings[0]);
    }

    [Theory]
    [InlineData("1001")]
    [InlineData("1001*")]
    public void ModelGeneration_StopsOnIncompleteIndexInsteadOfSlowScan(string id)
    {
        InstallIndex(false);
        Assert.Throws<IncompleteIndexException>(() =>
            PubMetToExcelFunc.SearchModelKeyMiniExcelMulti(
                [id],
                [Path.Combine(_root, "Tables", "broken.xlsx")],
                false
            )
        );
    }

    [Fact]
    public void ModelSearch_RejectsIncompleteIndexBeforeProducingTemplateData()
    {
        var index = new ExcelSearchIndex { ExcelsRoot = Path.GetTempPath() };
        index.FailedFiles["broken.xlsx"] = new IndexFileFailure(
            true,
            "IOException",
            "Synthetic unreadable workbook",
            DateTime.UnixEpoch
        );

        var error = Assert.Throws<IncompleteIndexException>(() =>
            PubMetToExcelFunc.BuildModelResultFromIndex(["1001"], index, Path.GetTempPath())
        );

        Assert.Contains("索引不完整", error.Message);
        Assert.Contains("broken.xlsx", error.Message);
    }
}
