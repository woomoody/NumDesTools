using NumDesTools.ExcelIndex;
using NumDesTools.Scanner;
using OfficeOpenXml;

namespace NumDesTools.Core.Tests;

[Collection("Index CLI console")]
public sealed class IndexProjectIdentityTests : IDisposable
{
    private readonly string _base = Path.GetDirectoryName(TestEnvironment.UniquePath("cache.json"))!;

    [Fact]
    public void IncrementalBuild_DoesNotReuseAnotherProjectEvenWithIdenticalFileBytes()
    {
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        var a = Path.Combine(_base, "a", "shared", "project", "Excels");
        var b = Path.Combine(_base, "b", "shared", "project", "Excels");
        Directory.CreateDirectory(a);
        Directory.CreateDirectory(b);
        using (var book = new ExcelPackage())
        {
            var sheet = book.Workbook.Worksheets.Add("c_data");
            sheet.Cells[1, 1].Value = "header";
            sheet.Cells[4, 2].Value = "project-value";
            book.SaveAs(new FileInfo(Path.Combine(a, "table.xlsx")));
        }
        File.Copy(Path.Combine(a, "table.xlsx"), Path.Combine(b, "table.xlsx"));
        var cache = Path.Combine(_base, "legacy.json");
        new ExcelIndexBuilder(a).Build().SaveToDisk(cache);
        var old = Assert.IsType<ExcelSearchIndex>(ExcelSearchIndex.LoadFromDisk(cache));

        var result = new ExcelIndexBuilder(b).Build(old);

        Assert.Equal(b, result.ExcelsRoot);
        Assert.NotSame(old, result);
        Assert.Contains("project-value", result.Exact.Keys);
    }

    [Fact]
    public void CachePaths_UseWholeNormalizedRoot()
    {
        var a = Path.Combine(_base, "a", "shared", "project", "Excels");
        var b = Path.Combine(_base, "b", "shared", "project", "Excels");
        Assert.NotEqual(ExcelSearchIndex.GetIndexPath(a), ExcelSearchIndex.GetIndexPath(b));
        Assert.Equal(ExcelSearchIndex.GetIndexPath(a), ExcelSearchIndex.GetIndexPath(a.ToUpperInvariant() + Path.DirectorySeparatorChar));
    }

    [Fact]
    public void Search_AutoDiscovery_RejectsMismatchedCacheBeforeConsoleInput()
    {
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        var a = Path.Combine(_base, "a", "shared", "project", "Excels");
        var b = Path.Combine(_base, "b", "shared", "project", "Excels");
        Directory.CreateDirectory(a);
        Directory.CreateDirectory(b);
        var file = Path.Combine(a, "locked.xlsx");
        using (var book = new ExcelPackage())
        {
            book.Workbook.Worksheets.Add("c_data").Cells[4, 2].Value = "other";
            book.SaveAs(new FileInfo(file));
        }
        using var locked = new FileStream(file, FileMode.Open, FileAccess.ReadWrite, FileShare.None);
        var wrong = new ExcelIndexBuilder(a).Build();
        Assert.False(wrong.IsComplete); // The old path must refuse before ReadKey too.
        var cache = Path.Combine(_base, Path.GetFileName(ExcelSearchIndex.GetIndexPath(b)));
        wrong.SaveToDisk(cache);
        var original = Spectre.Console.AnsiConsole.Console;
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
            Assert.NotEqual(0, SearchTui.Run(["--search"], b, _base));
            Assert.Contains("项目", output.ToString());
            Assert.Contains("不匹配", output.ToString());
        }
        finally { Spectre.Console.AnsiConsole.Console = original; }
    }

    [Fact]
    public void Search_MergeIndexes_RejectsMultipleProjectRootsButAcceptsExplicitSingleIndex()
    {
        var a = Path.Combine(_base, "a", "shared", "project", "Excels");
        var b = Path.Combine(_base, "b", "shared", "project", "Excels");
        Directory.CreateDirectory(a);
        Directory.CreateDirectory(b);
        var indexA = new ExcelIndexBuilder(a).Build();
        var indexB = new ExcelIndexBuilder(b).Build();
        var pa = Path.Combine(_base, "a.json");
        var pb = Path.Combine(_base, "b.json");
        indexA.SaveToDisk(pa);
        indexB.SaveToDisk(pb);
        var la = ExcelSearchIndex.LoadFromDisk(pa);
        var lb = ExcelSearchIndex.LoadFromDisk(pb);
        Assert.NotNull(SearchTui.MergeIndexes([(pa, la)]).Index);
        var result = SearchTui.MergeIndexes([(pa, la), (pb, lb)]);
        Assert.Null(result.Index);
        Assert.NotNull(result.Error);
    }

    [Fact]
    public void BuildCli_RefusesToOverwriteAnotherProjectsCache()
    {
        var a = Path.Combine(_base, "a", "shared", "project", "Excels");
        var b = Path.Combine(_base, "b", "shared", "project", "Excels");
        Directory.CreateDirectory(a);
        Directory.CreateDirectory(b);
        var cache = Path.Combine(_base, "cache.json");
        new ExcelIndexBuilder(a).Build().SaveToDisk(cache);
        var bytes = File.ReadAllBytes(cache);
        Assert.NotEqual(0, IndexBuilder.Run(["--build-index", b], cache));
        Assert.Equal(bytes, File.ReadAllBytes(cache));
    }

    [Fact]
    public async Task Manager_LoadsSameRootCacheWithTrailingSeparator()
    {
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        var root = Path.Combine(_base, "project", "Excels");
        Directory.CreateDirectory(root);
        using (var book = new ExcelPackage())
        {
            book.Workbook.Worksheets.Add("c_data").Cells[4, 2].Value = "cache-value";
            book.SaveAs(new FileInfo(Path.Combine(root, "table.xlsx")));
        }
        var cache = Path.Combine(_base, "cache.json");
        var index = new ExcelIndexBuilder(root).Build();
        index.ExcelsRoot = root.ToUpperInvariant() + Path.DirectorySeparatorChar;
        index.SaveToDisk(cache);
        ExcelIndexManager? manager = null;
        SemaphoreSlim? gate = null;
        var held = false;
        manager = new ExcelIndexManager(_ => cache, _ => { }, (_, _) => new DummyDisposable(),
            createWatcher: path =>
            {
                var field = typeof(ExcelIndexManager).GetField("_buildGate", System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic)!;
                gate = (SemaphoreSlim)field.GetValue(manager)!;
                gate.Wait(); held = true;
                return new FileSystemWatcher(path, "*.xlsx");
            });
        var workers = new System.Collections.Concurrent.ConcurrentQueue<Task>(); manager.WorkerTasksForTest = workers;
        try
        {
            manager.StartForPath(root);
            var result = manager.SearchWithStatus("cache-value");
            Assert.Equal(IndexQueryStatus.Incomplete, result.Status);
            Assert.Single(result.Matches);
            gate!.Release(); held = false;
            await Task.WhenAll(workers.ToArray()).WaitAsync(TimeSpan.FromSeconds(10));
            var recovered = manager.SearchWithStatus("cache-value");
            Assert.Equal(IndexQueryStatus.Complete, recovered.Status);
            Assert.Single(recovered.Matches);
        }
        finally
        {
            manager.Stop();
            if (held) gate!.Release();
            await Task.WhenAll(workers.ToArray()).WaitAsync(TimeSpan.FromSeconds(10));
        }
    }

    private sealed class DummyDisposable : IDisposable { public void Dispose() { } }

    [Fact]
    public void RetryFailedFiles_RejectsAnotherProjectsIndex()
    {
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        var a = Path.Combine(_base, "a", "shared", "project", "Excels");
        var b = Path.Combine(_base, "b", "shared", "project", "Excels");
        Directory.CreateDirectory(a);
        Directory.CreateDirectory(b);
        var file = Path.Combine(a, "locked.xlsx");
        using (var book = new ExcelPackage())
        {
            book.Workbook.Worksheets.Add("c_data").Cells[4, 2].Value = "value";
            book.SaveAs(new FileInfo(file));
        }
        using var locked = new FileStream(file, FileMode.Open, FileAccess.ReadWrite, FileShare.None);
        var failed = new ExcelIndexBuilder(a).Build();
        Assert.False(failed.IsComplete);
        Assert.Throws<ArgumentException>(() => new ExcelIndexBuilder(b).RetryFailedFiles(failed));
    }

    [Fact]
    public void Search_Preflight_RejectsCompleteForeignIndexButExplicitIndexRemainsUsable()
    {
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        var a = Path.Combine(_base, "a", "shared", "project", "Excels");
        var b = Path.Combine(_base, "b", "shared", "project", "Excels");
        Directory.CreateDirectory(a);
        Directory.CreateDirectory(b);
        using (var book = new ExcelPackage())
        {
            book.Workbook.Worksheets.Add("c_data").Cells[4, 2].Value = "foreign-value";
            book.SaveAs(new FileInfo(Path.Combine(a, "table.xlsx")));
        }
        var cache = Path.Combine(_base, "cache.json");
        new ExcelIndexBuilder(a).Build().SaveToDisk(cache);
        var index = Assert.IsType<ExcelSearchIndex>(ExcelSearchIndex.LoadFromDisk(cache));
        Assert.True(index.IsComplete);
        var refused = SearchTui.MergeIndexes([(cache, index)], b);
        Assert.Null(refused.Index);
        Assert.NotNull(refused.Error);
        var allowed = SearchTui.MergeIndexes([(cache, index)]);
        Assert.Same(index, allowed.Index);
        Assert.Single(SearchTui.DoSearch(index, "foreign-value", false));
    }

    [Fact]
    public void SheetConsumer_RejectsMismatchedIndexAndRootInsteadOfRetargetingHits()
    {
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        var a = Path.Combine(_base, "a", "Excels");
        var b = Path.Combine(_base, "b", "Excels");
        Directory.CreateDirectory(a);
        Directory.CreateDirectory(b);
        using (var book = new ExcelPackage())
        {
            book.Workbook.Worksheets.Add("c_data").Cells[4, 2].Value = "value";
            book.SaveAs(new FileInfo(Path.Combine(a, "table.xlsx")));
        }
        var index = new ExcelIndexBuilder(a).Build();
        Assert.Single(ExcelIndexManager.SearchSheetNameFromIndex("c_data", false, index, a));
        Assert.Throws<InvalidOperationException>(() =>
            ExcelIndexManager.SearchSheetNameFromIndex("c_data", false, index, b));
    }

    [Fact]
    public async Task Manager_OldBuildCannotWriteSharedCacheAfterProjectSwitch()
    {
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        var a = Path.Combine(_base, "a", "Excels");
        var b = Path.Combine(_base, "b", "Excels");
        Directory.CreateDirectory(a);
        Directory.CreateDirectory(b);
        foreach (var (root, value) in new[] { (a, "old-project"), (b, "new-project") })
        {
            using var book = new ExcelPackage();
            book.Workbook.Worksheets.Add("c_data").Cells[4, 2].Value = value;
            book.SaveAs(new FileInfo(Path.Combine(root, "table.xlsx")));
        }
        var cache = Path.Combine(_base, "shared.json");
        new ExcelIndexBuilder(b).Build().SaveToDisk(cache);
        Assert.True(File.Exists(cache));
        var originalBytes = File.ReadAllBytes(cache);
        using var stagedA = new ManualResetEventSlim();
        using var releaseA = new ManualResetEventSlim();
        using var enteredB = new ManualResetEventSlim();
        using var releaseB = new ManualResetEventSlim();
        var workers = new System.Collections.Concurrent.ConcurrentQueue<Task>();
        var manager = new ExcelIndexManager(root =>
        {
            if (root == b)
            {
                enteredB.Set();
                if (!releaseB.Wait(TimeSpan.FromSeconds(10))) throw new TimeoutException();
            }
            return cache;
        }, _ => { }, (_, _) => new DummyDisposable());
        manager.WorkerTasksForTest = workers;
        manager.BeforePublishForTest = (root, temp) =>
        {
            if (root != a) return;
            Assert.True(File.Exists(temp));
            stagedA.Set();
            if (!releaseA.Wait(TimeSpan.FromSeconds(10))) throw new TimeoutException();
        };
        try
        {
            manager.StartForPath(a);
            var oldWorker = workers.Single();
            Assert.True(stagedA.Wait(TimeSpan.FromSeconds(10)), "A must reach the actual staged publication boundary");
            var staged = Assert.IsType<ExcelSearchIndex>(ExcelSearchIndex.LoadFromDisk(cache + ".tmp"));
            Assert.True(staged.MatchesRoot(a));
            Assert.Contains("old-project", staged.Exact.Keys);
            Assert.Equal(originalBytes, File.ReadAllBytes(cache));
            manager.StartForPath(b);
            Assert.True(enteredB.Wait(TimeSpan.FromSeconds(10)));
            var newWorker = workers.Last();
            Assert.NotSame(oldWorker, newWorker);
            Assert.Null(manager.Index);
            Assert.Equal(originalBytes, File.ReadAllBytes(cache));
            releaseA.Set();
            await oldWorker.WaitAsync(TimeSpan.FromSeconds(10));
            Assert.Equal(originalBytes, File.ReadAllBytes(cache));
            Assert.Null(manager.Index);
            releaseB.Set();
            await newWorker.WaitAsync(TimeSpan.FromSeconds(10));
            var current = Assert.IsType<ExcelSearchIndex>(manager.Index);
            Assert.True(current.MatchesRoot(b));
            Assert.Contains("new-project", current.Exact.Keys);
            Assert.DoesNotContain("old-project", current.Exact.Keys);
            var persisted = Assert.IsType<ExcelSearchIndex>(ExcelSearchIndex.LoadFromDisk(cache));
            Assert.True(persisted.MatchesRoot(b));
            Assert.Contains("new-project", persisted.Exact.Keys);
            Assert.DoesNotContain("old-project", persisted.Exact.Keys);
        }
        finally
        {
            releaseA.Set();
            releaseB.Set();
            manager.Stop();
            foreach (var worker in workers)
            {
                try { await worker.WaitAsync(TimeSpan.FromSeconds(10)); }
                catch (OperationCanceledException) when (worker.IsCanceled) { }
            }
        }
    }

    [Fact]
    public void CacheLoad_LockedFileIsReadFailureNotMissingOrDeleted()
    {
        var root = Path.Combine(_base, "project", "Excels");
        Directory.CreateDirectory(root);
        var cache = Path.Combine(_base, "cache.json");
        new ExcelIndexBuilder(root).Build().SaveToDisk(cache);
        var bytes = File.ReadAllBytes(cache);
        using (var locked = new FileStream(cache, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
            Assert.ThrowsAny<IOException>(() => ExcelSearchIndex.LoadFromDisk(cache));
        Assert.Equal(bytes, File.ReadAllBytes(cache));
    }

    [Fact]
    public void Search_Run_LockedCacheReportsFailureWithoutRebuild()
    {
        var root = Path.Combine(_base, "project", "Excels");
        Directory.CreateDirectory(root);
        var cache = Path.Combine(_base, Path.GetFileName(ExcelSearchIndex.GetIndexPath(root)));
        new ExcelIndexBuilder(root).Build().SaveToDisk(cache);
        var bytes = File.ReadAllBytes(cache);
        var original = Spectre.Console.AnsiConsole.Console;
        using var output = new StringWriter();
        try
        {
            Spectre.Console.AnsiConsole.Console = Spectre.Console.AnsiConsole.Create(
                new Spectre.Console.AnsiConsoleSettings { Ansi = Spectre.Console.AnsiSupport.No, Interactive = Spectre.Console.InteractionSupport.No, Out = new Spectre.Console.AnsiConsoleOutput(output) });
            using (var locked = new FileStream(cache, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
                Assert.NotEqual(0, SearchTui.Run(["--search"], root, _base));
            Assert.Contains("读取", output.ToString());
            Assert.DoesNotContain("索引就绪", output.ToString());
            Assert.Equal(bytes, File.ReadAllBytes(cache));
        }
        finally { Spectre.Console.AnsiConsole.Console = original; }
    }

    [Fact]
    public void BuildCli_UnwritableCacheCannotClaimSuccess()
    {
        var root = Path.Combine(_base, "project", "Excels");
        Directory.CreateDirectory(root);
        var cache = Path.Combine(_base, "cache.json");
        using var locked = new FileStream(cache + ".tmp", FileMode.Create, FileAccess.ReadWrite, FileShare.None);
        Assert.NotEqual(0, IndexBuilder.Run(["--build-index", root], cache));
        Assert.False(File.Exists(cache));
    }

    [Fact]
    public void Manager_QueryRejectsMixedIndexAndRootInsteadOfReturningWrongProjectOrEmpty()
    {
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        var a = Path.Combine(_base, "a", "Excels");
        var b = Path.Combine(_base, "b", "Excels");
        Directory.CreateDirectory(a);
        Directory.CreateDirectory(b);
        using (var book = new ExcelPackage())
        {
            book.Workbook.Worksheets.Add("c_data").Cells[4, 2].Value = "foreign";
            book.SaveAs(new FileInfo(Path.Combine(a, "table.xlsx")));
        }
        var index = new ExcelIndexBuilder(a).Build();
        index.BuildSortedKeys();
        var manager = new ExcelIndexManager(_ => Path.Combine(_base, "unused"), _ => { }, (_, _) => new DummyDisposable());
        foreach (var (field, value) in new (string, object)[] { ("_excelsRoot", b), ("_index", index) })
            typeof(ExcelIndexManager).GetField(field, System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic)!.SetValue(manager, value);
        try
        {
            Assert.Equal(IndexQueryStatus.Unavailable, manager.SearchWithStatus("foreign").Status);
            Assert.Equal(IndexQueryStatus.Unavailable, manager.SearchWithStatus("absent").Status);
        }
        finally { manager.Stop(); }
    }

    [Fact]
    public void Search_Run_CompleteForeignAutoCacheRefusedButExplicitCacheIsUsable()
    {
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        var a = Path.Combine(_base, "a", "shared", "project", "Excels");
        var b = Path.Combine(_base, "b", "shared", "project", "Excels");
        Directory.CreateDirectory(a);
        Directory.CreateDirectory(b);
        using (var book = new ExcelPackage())
        {
            book.Workbook.Worksheets.Add("c_data").Cells[4, 2].Value = "foreign";
            book.SaveAs(new FileInfo(Path.Combine(a, "table.xlsx")));
        }
        var cache = Path.Combine(_base, Path.GetFileName(ExcelSearchIndex.GetIndexPath(b)));
        new ExcelIndexBuilder(a).Build().SaveToDisk(cache);
        Assert.True(ExcelSearchIndex.LoadFromDisk(cache)!.IsComplete);
        var original = Spectre.Console.AnsiConsole.Console;
        using var output = new StringWriter();
        var reads = 0;
        ConsoleKeyInfo Escape() { reads++; return new ConsoleKeyInfo('\0', ConsoleKey.Escape, false, false, false); }
        try
        {
            Spectre.Console.AnsiConsole.Console = Spectre.Console.AnsiConsole.Create(
                new Spectre.Console.AnsiConsoleSettings { Ansi = Spectre.Console.AnsiSupport.No, Interactive = Spectre.Console.InteractionSupport.No, Out = new Spectre.Console.AnsiConsoleOutput(output) });
            Assert.NotEqual(0, SearchTui.Run(["--search"], b, _base, Escape));
            Assert.Equal(0, reads);
            Assert.Contains("不匹配", output.ToString());
            var explicitCode = SearchTui.Run(["--search", "--index", cache], b, _base, Escape,
                (_, _, _, _, _, _) => { }, () => { });
            Assert.True(explicitCode == 0, output.ToString());
            Assert.Equal(1, reads);
        }
        finally { Spectre.Console.AnsiConsole.Console = original; }
    }

    [Fact]
    public void Search_LegacyCollision_RebuildWarnsAndPreservesOldCacheOnFailure()
    {
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        var a = Path.Combine(_base, "a", "shared", "project", "Excels");
        var b = Path.Combine(_base, "b", "shared", "project", "Excels");
        Directory.CreateDirectory(a);
        Directory.CreateDirectory(b);
        var old = Path.Combine(_base, "excel_index_shared_project.json");
        new ExcelIndexBuilder(a).Build().SaveToDisk(old);
        var oldBytes = File.ReadAllBytes(old);
        var file = Path.Combine(b, "locked.xlsx");
        using (var book = new ExcelPackage())
        {
            book.Workbook.Worksheets.Add("c_data").Cells[4, 2].Value = "new";
            book.SaveAs(new FileInfo(file));
        }
        using var locked = new FileStream(file, FileMode.Open, FileAccess.ReadWrite, FileShare.None);
        var original = Spectre.Console.AnsiConsole.Console;
        using var output = new StringWriter();
        try
        {
            Spectre.Console.AnsiConsole.Console = Spectre.Console.AnsiConsole.Create(
                new Spectre.Console.AnsiConsoleSettings { Ansi = Spectre.Console.AnsiSupport.No, Interactive = Spectre.Console.InteractionSupport.No, Out = new Spectre.Console.AnsiConsoleOutput(output) });
            Assert.NotEqual(0, SearchTui.Run(["--search"], b, _base, () => throw new Exception("input must not be read")));
            Assert.Contains("旧", output.ToString());
            Assert.Contains("重建", output.ToString());
            Assert.Contains("不完整", output.ToString());
            Assert.Equal(oldBytes, File.ReadAllBytes(old));
            var built = ExcelSearchIndex.LoadFromDisk(Path.Combine(_base, Path.GetFileName(ExcelSearchIndex.GetIndexPath(b))));
            Assert.NotNull(built);
            Assert.False(built.IsComplete);
        }
        finally { Spectre.Console.AnsiConsole.Console = original; }
    }

    [Fact]
    public async Task Manager_ProjectSwitchCannotMixSnapshotDuringConsumerCallback()
    {
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        var a = Path.Combine(_base, "a", "Excels");
        var b = Path.Combine(_base, "b", "Excels");
        Directory.CreateDirectory(a);
        Directory.CreateDirectory(b);
        foreach (var (root, value) in new[] { (a, "old-value"), (b, "new-value") })
        {
            using var book = new ExcelPackage();
            book.Workbook.Worksheets.Add("c_data").Cells[4, 2].Value = value;
            book.SaveAs(new FileInfo(Path.Combine(root, "table.xlsx")));
        }
        var manager = new ExcelIndexManager(root => Path.Combine(_base, root == a ? "a.json" : "b.json"), _ => { }, (_, _) => new DummyDisposable());
        var gate = (SemaphoreSlim)typeof(ExcelIndexManager).GetField("_buildGate", System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic)!.GetValue(manager)!;
        using var entered = new ManualResetEventSlim();
        using var release = new ManualResetEventSlim();
        Task? switchTask = null;
        try
        {
            manager.StartForPath(a);
            var deadline = DateTime.UtcNow.AddSeconds(10);
            while (manager.Index == null && DateTime.UtcNow < deadline) await Task.Delay(20);
            Assert.NotNull(manager.Index);
            var query = Task.Run(() => manager.TryUseProjectIndex(a, (index, root) =>
            {
                entered.Set();
                if (!release.Wait(TimeSpan.FromSeconds(10))) throw new TimeoutException();
                Assert.True(index.MatchesRoot(root));
                return index.Exact.ContainsKey("old-value");
            }, out var oldHit) && oldHit);
            Assert.True(entered.Wait(TimeSpan.FromSeconds(5)));
            switchTask = Task.Run(() => manager.StartForPath(b));
            await Task.Delay(100);
            Assert.False(switchTask.IsCompleted);
            release.Set();
            Assert.True(await query.WaitAsync(TimeSpan.FromSeconds(5)));
            await switchTask.WaitAsync(TimeSpan.FromSeconds(5));
            deadline = DateTime.UtcNow.AddSeconds(10);
            while ((manager.Index == null || !manager.Index.MatchesRoot(b)) && DateTime.UtcNow < deadline) await Task.Delay(20);
            Assert.True(manager.TryUseProjectIndex(b, (index, root) => index.MatchesRoot(root) && index.Exact.ContainsKey("new-value"), out var newHit));
            Assert.True(newHit);
            Assert.False(manager.TryUseProjectIndex(a, (index, root) => true, out _));
        }
        finally
        {
            release.Set();
            if (switchTask != null) await switchTask.WaitAsync(TimeSpan.FromSeconds(10));
            manager.Stop();
            await gate.WaitAsync().WaitAsync(TimeSpan.FromSeconds(10));
            gate.Release();
        }
    }

    [Fact]
    public void Impact_LockedCacheReturnsFailureRatherThanEscapingOrEmptySuccess()
    {
        var root = Path.Combine(_base, "project", "Excels");
        Directory.CreateDirectory(root);
        var cache = Path.Combine(_base, "cache.json");
        new ExcelIndexBuilder(root).Build().SaveToDisk(cache);
        var bytes = File.ReadAllBytes(cache);
        using (var locked = new FileStream(cache, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
            Assert.NotEqual(0, ImpactAnalyzer.Run(["--impact", "absent", "--root", root], cache));
        Assert.Equal(bytes, File.ReadAllBytes(cache));
    }

    [Fact]
    public void BuildCli_LockedExistingCacheReturnsFailureWithoutOverwrite()
    {
        var root = Path.Combine(_base, "project", "Excels");
        Directory.CreateDirectory(root);
        var cache = Path.Combine(_base, "cache.json");
        new ExcelIndexBuilder(root).Build().SaveToDisk(cache);
        var bytes = File.ReadAllBytes(cache);
        using (var locked = new FileStream(cache, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
            Assert.NotEqual(0, IndexBuilder.Run(["--build-index", root], cache));
        Assert.Equal(bytes, File.ReadAllBytes(cache));
    }

    [Fact]
    public void PrefixConsumer_RejectsMismatchedRoot()
    {
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        var a = Path.Combine(_base, "a", "Excels");
        var b = Path.Combine(_base, "b", "Excels");
        Directory.CreateDirectory(a);
        Directory.CreateDirectory(b);
        using (var book = new ExcelPackage())
        {
            book.Workbook.Worksheets.Add("c_data").Cells[4, 2].Value = "foreign-value";
            book.SaveAs(new FileInfo(Path.Combine(a, "table.xlsx")));
        }
        var index = new ExcelIndexBuilder(a).Build();
        index.BuildSortedKeys();
        Assert.Single(ExcelIndexManager.SearchByPrefix("foreign", index, a));
        Assert.Throws<InvalidOperationException>(() => ExcelIndexManager.SearchByPrefix("foreign", index, b));
    }

    [Fact]
    public void Build_RelativeRootIsPersistedAsAbsoluteProjectIdentity()
    {
        var root = Path.Combine(_base, "project", "Excels");
        Directory.CreateDirectory(root);
        var relative = Path.GetRelativePath(Environment.CurrentDirectory, root);
        var cache = Path.Combine(_base, "cache.json");
        new ExcelIndexBuilder(relative).Build().SaveToDisk(cache);
        var loaded = Assert.IsType<ExcelSearchIndex>(ExcelSearchIndex.LoadFromDisk(cache));
        Assert.True(Path.IsPathFullyQualified(loaded.ExcelsRoot));
        Assert.True(loaded.MatchesRoot(root));
    }

    [Fact]
    public void LegacyRelativeRootCannotBeTreatedAsProjectIdentity()
    {
        var root = Path.Combine(_base, "project", "Excels");
        Directory.CreateDirectory(root);
        var index = new ExcelIndexBuilder(root).Build();
        index.ExcelsRoot = Path.GetRelativePath(Environment.CurrentDirectory, root);
        var cache = Path.Combine(_base, "legacy.json");
        index.SaveToDisk(cache);
        var loaded = Assert.IsType<ExcelSearchIndex>(ExcelSearchIndex.LoadFromDisk(cache));
        Assert.False(loaded.MatchesRoot(root));
    }

    [Fact]
    public void Impact_RejectsWrongProjectEvenWhenQueryWouldBeEmpty()
    {
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        var a = Path.Combine(_base, "a", "shared", "project", "Excels");
        var b = Path.Combine(_base, "b", "shared", "project", "Excels");
        Directory.CreateDirectory(a);
        Directory.CreateDirectory(b);
        using (var book = new ExcelPackage())
        {
            book.Workbook.Worksheets.Add("c_data").Cells[4, 2].Value = "other-project";
            book.SaveAs(new FileInfo(Path.Combine(a, "table.xlsx")));
        }
        var cache = Path.Combine(_base, "cache.json");
        new ExcelIndexBuilder(a).Build().SaveToDisk(cache);
        var before = File.ReadAllBytes(cache);
        Assert.NotEqual(0, ImpactAnalyzer.Run(["--impact", "absent", "--root", b], cache));
        Assert.Equal(before, File.ReadAllBytes(cache));
    }

    public void Dispose() => Directory.Delete(_base, recursive: true);
}
