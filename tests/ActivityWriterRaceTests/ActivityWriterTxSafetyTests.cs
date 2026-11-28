using System.Diagnostics;
using System.IO.Compression;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Xml.Linq;
using Microsoft.Win32.SafeHandles;
using Newtonsoft.Json;
using NumDesTools.Scanner;
using OfficeOpenXml;
using Xunit;

namespace NumDesTools.Tests;

// All targets are newly generated under the test process's isolated TEMP directory.
[Collection("ActivityWriterRace")]
public sealed class ActivityWriterTxSafetyTests : IDisposable
{
    private readonly string _root = Path.Combine(Path.GetTempPath(), "activity-txf-" + Guid.NewGuid().ToString("N"));
    private readonly string _book;
    private readonly string _plan;

    public ActivityWriterTxSafetyTests()
    {
        Directory.CreateDirectory(_root);
        _book = Path.Combine(_root, "target.xlsx");
        _plan = Path.Combine(_root, "plan.json");
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools.Tests");
        using var package = new ExcelPackage();
        var sheet = package.Workbook.Worksheets.Add("table");
        sheet.Cells[1, 1].Value = "#";
        sheet.Cells[2, 2].Value = "id";
        sheet.Cells[2, 3].Value = "value";
        sheet.Cells[2, 4].Value = "formula";
        sheet.Cells[5, 2].Value = "seed";
        sheet.Cells[5, 3].Value = "original";
        sheet.Cells[5, 3].Style.Font.Bold = true;
        sheet.Cells[5, 4].Formula = "1+2";
        package.SaveAs(new FileInfo(_book));
        File.WriteAllText(_plan, JsonConvert.SerializeObject(new WritePlan { Operations = [new() { ExcelFile = _book, RefId = "seed", NewId = "new", Overrides = new() { ["id"] = "new" } }] }));
    }

    [StructLayout(LayoutKind.Sequential)] private struct FileTime { public uint Low, High; }
    [StructLayout(LayoutKind.Sequential)] private struct FileInfoByHandle
    {
        public uint Attributes; public FileTime Creation, Access, Write;
        public uint Volume, SizeHigh, SizeLow, Links, IndexHigh, IndexLow;
    }
    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern bool GetFileInformationByHandle(SafeFileHandle handle, out FileInfoByHandle info);
    private static (uint Volume, uint High, uint Low) Identity(string path)
    {
        using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
        Assert.True(GetFileInformationByHandle(stream.SafeFileHandle, out var info));
        Assert.True(info.Volume != 0 && (info.IndexHigh != 0 || info.IndexLow != 0));
        return (info.Volume, info.IndexHigh, info.IndexLow);
    }
    private static byte[] ReadShared(string path)
    {
        using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
        using var data = new MemoryStream(); stream.CopyTo(data); return data.ToArray();
    }
    private Process Child(string mode, string path)
    {
        var info = new ProcessStartInfo("dotnet") { UseShellExecute = false, RedirectStandardOutput = true, RedirectStandardError = true, CreateNoWindow = true, WorkingDirectory = _root };
        info.ArgumentList.Add(typeof(ActivityWriterTxSafetyTests).Assembly.Location);
        info.ArgumentList.Add(mode); info.ArgumentList.Add(path);
        return Process.Start(info)!;
    }
    private string RunChild(string mode, string path)
    {
        using var process = Child(mode, path);
        try
        {
            Assert.True(process.WaitForExit(15000), "owned child timed out");
            string output = process.StandardOutput.ReadToEnd(); string error = process.StandardError.ReadToEnd();
            Assert.True(process.ExitCode == 0, error);
            return output.Trim();
        }
        finally { if (!process.HasExited) { process.Kill(true); process.WaitForExit(15000); } }
    }
    private async Task<(int Exit, string Log)> Dispatch()
    {
        var method = Assembly.Load("NumDesTools.Scanner").GetType("NumDesTools.Scanner.Program")!.GetMethod("Dispatch", BindingFlags.NonPublic | BindingFlags.Static)!;
        var original = Console.Out; using var captured = new StringWriter();
        try { Console.SetOut(captured); int exit = await (Task<int>)method.Invoke(null, [new[] { "--write-activity", _plan, "--non-interactive" }, false, (Func<bool, bool>)(_ => true)])!; return (exit, captured.ToString()); }
        finally { Console.SetOut(original); }
    }

    [Fact]
    public async Task SameBytesForeignIdentityAfterRead_IsNotOverwritten()
    {
        var before = File.ReadAllBytes(_book); var originalId = Identity(_book);
        File.Copy(_book, _book + ".incoming");
        File.SetLastWriteTimeUtc(_book + ".incoming", File.GetLastWriteTimeUtc(_book));
        var incomingId = Identity(_book + ".incoming");
        Assert.NotEqual(originalId, incomingId); Assert.Equal(before, File.ReadAllBytes(_book + ".incoming"));
        bool done = false, sameBytes = false, differentId = false; (uint, uint, uint) externalId = default;
        ActivityWriter.TestBoundary = (point, path) =>
        {
            if (point != "AfterStage") return;
            Assert.Equal("REPLACEMENT_FINISHED", RunChild("replace-identical", path)); done = true;
            externalId = Identity(path); differentId = externalId == incomingId && externalId != originalId;
            sameBytes = File.ReadAllBytes(path).SequenceEqual(before);
            Assert.True(differentId); Assert.True(sameBytes);
        };
        var (exit, log) = await Dispatch();
        var finalBytes = File.ReadAllBytes(_book); var finalId = Identity(_book);
        Assert.True(done && differentId && sameBytes, $"replacement was not completed: {log}");
        Assert.True(exit != 0, $"foreign bytes overwritten: exit={exit}; bytesPreserved={before.SequenceEqual(finalBytes)}; identityPreserved={externalId == finalId}");
        Assert.Contains("[FAIL]", log); Assert.DoesNotContain("[OK]", log);
        Assert.Equal(externalId, finalId); Assert.Equal(before, finalBytes);
        using var disk = new ExcelPackage(new FileInfo(_book)); Assert.Equal(5, disk.Workbook.Worksheets[0].Dimension.End.Row);
    }

    [Fact]
    public async Task ExternalWriterAtFinalBoundary_IsRejectedOrItsBytesArePreserved()
    {
        File.Copy(_book, _book + ".outside");
        using (var p = new ExcelPackage(new FileInfo(_book + ".outside"))) { p.Workbook.Worksheets[0].Cells[5, 3].Value = "external"; p.Save(); }
        var external = File.ReadAllBytes(_book + ".outside");
        string control = Path.Combine(_root, "control.xlsx"); File.Copy(_book, control); File.Copy(_book + ".outside", control + ".outside");
        Assert.Equal("WRITER_WROTE", RunChild("external-copy", control)); Assert.Equal(external, File.ReadAllBytes(control));
        string? outcome = null; byte[]? actualExternal = null;
        ActivityWriter.TestBoundary = (point, path) =>
        {
            if (point != "AfterVersionCheck") return;
            outcome = RunChild("external-copy", path);
            if (outcome == "WRITER_WROTE") actualExternal = ReadShared(path);
        };
        var (exit, log) = await Dispatch(); Assert.NotNull(outcome);
        if (outcome == "WRITER_WROTE")
        {
            Assert.Equal(external, actualExternal);
            Assert.True(exit != 0, $"external write was lost; exit={exit}; preserved={external.SequenceEqual(File.ReadAllBytes(_book))}");
            Assert.Equal(external, File.ReadAllBytes(_book)); Assert.Contains("[FAIL]", log);
        }
        else
        {
            Assert.Equal("WRITER_REJECTED", outcome); Assert.Equal(0, exit); Assert.Contains("[OK]", log);
            using var disk = new ExcelPackage(new FileInfo(_book)); Assert.Equal("new", disk.Workbook.Worksheets[0].Cells[6, 2].Value);
        }
    }

    [Fact]
    public async Task ExistingWriterLock_RejectsAndPreservesOriginal()
    {
        byte[] before = File.ReadAllBytes(_book); int exit; string log;
        using (new FileStream(_book, FileMode.Open, FileAccess.ReadWrite, FileShare.Read)) (exit, log) = await Dispatch();
        Assert.Equal(1, exit); Assert.Contains("[FAIL]", log); Assert.DoesNotContain("[OK]", log); Assert.Equal(before, File.ReadAllBytes(_book));
        using var disk = new ExcelPackage(new FileInfo(_book)); Assert.Equal("original", disk.Workbook.Worksheets[0].Cells[5, 3].Value);
    }

    [Fact]
    public async Task KilledDuringChangedPartialTransaction_OriginalBytesReopen()
    {
        var original = File.ReadAllBytes(_book); using var child = Child("interrupt-dispatch", _plan); bool ready = false;
        try
        {
            var clock = Stopwatch.StartNew();
            while (clock.ElapsedMilliseconds < 15000)
            {
                string? line = await child.StandardOutput.ReadLineAsync().WaitAsync(TimeSpan.FromSeconds(15));
                if (line is null) break;
                if (line == "TX_HALF_WRITTEN_DIFFERENT") { ready = true; break; }
            }
            Assert.True(ready, "child did not reach a confirmed changed partial transaction write");
            Assert.Equal(original, ReadShared(_book));
            child.Kill(true); Assert.True(child.WaitForExit(15000));
        }
        finally { if (!child.HasExited) { child.Kill(true); child.WaitForExit(15000); } }
        for (int i = 0; i < 100; i++) { try { if (original.SequenceEqual(File.ReadAllBytes(_book))) break; } catch (IOException) { } await Task.Delay(50); }
        Assert.Equal(original, File.ReadAllBytes(_book));
        using var disk = new ExcelPackage(new FileInfo(_book)); var sheet = disk.Workbook.Worksheets[0];
        Assert.Equal("seed", sheet.Cells[5, 2].Value); Assert.Equal("original", sheet.Cells[5, 3].Value); Assert.Equal("1+2", sheet.Cells[5, 4].Formula); Assert.True(sheet.Cells[5, 3].Style.Font.Bold);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task TargetMissingOrForeignBeforeTransaction_IsNotRecreatedOrOverwritten(bool foreign)
    {
        byte[] original = File.ReadAllBytes(_book); byte[]? external = null; (uint, uint, uint) externalId = default;
        if (foreign)
        {
            File.Copy(_book, _book + ".incoming");
            using (var p = new ExcelPackage(new FileInfo(_book + ".incoming"))) { p.Workbook.Worksheets[0].Cells[5, 3].Value = "foreign"; p.Save(); }
            external = File.ReadAllBytes(_book + ".incoming"); externalId = Identity(_book + ".incoming");
        }
        bool actionDone = false;
        ActivityWriter.TestBoundary = (point, path) =>
        {
            if (point != "AfterStage") return;
            if (foreign) Assert.Equal("REPLACEMENT_FINISHED", RunChild("replace-identical", path));
            else File.Move(path, path + ".previous");
            actionDone = true;
        };
        var (exit, log) = await Dispatch(); Assert.True(actionDone); Assert.Equal(1, exit);
        Assert.Contains("[FAIL]", log); Assert.DoesNotContain("[OK]", log); Assert.Equal(original, File.ReadAllBytes(_book + ".previous"));
        if (foreign) { Assert.Equal(external, File.ReadAllBytes(_book)); Assert.Equal(externalId, Identity(_book)); }
        else Assert.False(File.Exists(_book));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task UnrelatedStageNamedSibling_IsNotPublishedOrDeleted(bool failWrite)
    {
        string sibling = _book + ".foreign.xlsx"; byte[] foreign = [0x54, 0x41, 0x4d, 0x50];
        File.WriteAllBytes(sibling, foreign); byte[] original = File.ReadAllBytes(_book);
        if (failWrite) ActivityWriterPerformancePersistence.TestTxFailure = "write";
        try
        {
            var (exit, log) = await Dispatch();
            Assert.Equal(failWrite ? 1 : 0, exit); Assert.Contains(failWrite ? "[FAIL]" : "[OK]", log);
            Assert.True(File.Exists(sibling)); Assert.Equal(foreign, File.ReadAllBytes(sibling));
            if (failWrite) Assert.Equal(original, File.ReadAllBytes(_book));
            else { using var disk = new ExcelPackage(new FileInfo(_book)); Assert.Equal("new", disk.Workbook.Worksheets[0].Cells[6, 2].Value); }
        }
        finally { ActivityWriterPerformancePersistence.TestTxFailure = null; }
    }

    [Fact]
    public async Task HardLinkAttemptDuringTransaction_CannotSplitPaths()
    {
        byte[] before = File.ReadAllBytes(_book); string? outcome = null;
        ActivityWriter.TestBoundary = (point, path) => { if (point == "AfterVersionCheck") outcome = RunChild("create-hardlink", path); };
        var (exit, log) = await Dispatch();
        Assert.NotNull(outcome);
        if (outcome == "HARDLINK_CREATED")
        {
            Assert.True(File.Exists(_book + ".alias"));
            var target = File.ReadAllBytes(_book); var alias = File.ReadAllBytes(_book + ".alias");
            Assert.Equal(target, alias);
            if (exit != 0) { Assert.Equal(before, target); Assert.Contains("[FAIL]", log); }
        }
        else
        {
            Assert.Equal("HARDLINK_REJECTED", outcome); Assert.False(File.Exists(_book + ".alias"));
            Assert.Equal(0, exit); Assert.Contains("[OK]", log);
        }
    }

    [Fact]
    public async Task ConcurrentRealDispatchDuringTransaction_CannotLoseCommittedRows()
    {
        var childPlan = Path.Combine(_root, "child.json");
        File.WriteAllText(childPlan, JsonConvert.SerializeObject(new WritePlan { Operations = [new() { ExcelFile = _book, RefId = "seed", NewId = "child", Overrides = new() { ["id"] = "child" } }] }));
        int? childExit = null; byte[]? beforeChild = null, afterChild = null; string? childOutput = null;
        ActivityWriter.TestBoundary = (point, path) =>
        {
            if (point != "AfterVersionCheck") return;
            beforeChild = ReadShared(path);
            var info = new ProcessStartInfo("dotnet") { UseShellExecute = false, RedirectStandardOutput = true, RedirectStandardError = true, CreateNoWindow = true, WorkingDirectory = _root };
            info.ArgumentList.Add(typeof(ActivityWriterTxSafetyTests).Assembly.Location); info.ArgumentList.Add(childPlan);
            using var child = Process.Start(info)!;
            try
            {
                Assert.True(child.WaitForExit(15000), "owned competing dispatch timed out");
                childExit = child.ExitCode; childOutput = child.StandardOutput.ReadToEnd() + child.StandardError.ReadToEnd();
            }
            finally { if (!child.HasExited) { child.Kill(true); child.WaitForExit(15000); } }
            afterChild = ReadShared(path);
        };
        var (exit, log) = await Dispatch();
        Assert.NotNull(childExit); Assert.NotEqual(0, childExit); Assert.Contains("[FAIL]", childOutput);
        Assert.NotNull(beforeChild); Assert.Equal(beforeChild, afterChild); Assert.Equal(0, exit); Assert.Contains("[OK]", log);
        using var disk = new ExcelPackage(new FileInfo(_book)); Assert.Equal("new", disk.Workbook.Worksheets[0].Cells[6, 2].Value);
    }

    [Theory]
    [InlineData("unsupported")]
    [InlineData("create")]
    [InlineData("open")]
    [InlineData("write")]
    [InlineData("commit")]
    public async Task SimulatedTransactionFailure_RejectsWithoutLegacyFallback(string point)
    {
        byte[] before = File.ReadAllBytes(_book); var identity = Identity(_book); int fallbackCalls = 0;
        var save = ActivityWriterPerformancePersistence.Save;
        ActivityWriterPerformancePersistence.Save = _ => { fallbackCalls++; throw new IOException("unsafe fallback called"); };
        ActivityWriterPerformancePersistence.TestTxFailure = point;
        try
        {
            var (exit, log) = await Dispatch();
            Assert.Equal(1, exit); Assert.Contains("[FAIL]", log); Assert.DoesNotContain("[OK]", log);
            Assert.Contains(point == "create" ? "模拟 CreateTransaction" : "simulated TxF failure: " + point, log);
            Assert.Equal(0, fallbackCalls); Assert.Equal(before, File.ReadAllBytes(_book)); Assert.Equal(identity, Identity(_book));
        }
        finally { ActivityWriterPerformancePersistence.TestTxFailure = null; ActivityWriterPerformancePersistence.Save = save; }
        var (retry, retryLog) = await Dispatch(); Assert.Equal(0, retry); Assert.Contains("[OK]", retryLog);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task IdentityUnavailable_RefusesAndReleasesResources(bool atTransaction)
    {
        byte[] before = File.ReadAllBytes(_book); var identity = Identity(_book);
        if (atTransaction) ActivityWriterPerformancePersistence.TestTransactionIdentityUnavailable = true;
        else ActivityWriterFileIdentity.TestMetadataUnavailable = true;
        try
        {
            var (exit, log) = await Dispatch(); Assert.Equal(1, exit); Assert.Contains("[FAIL]", log);
            Assert.DoesNotContain("[OK]", log); Assert.Equal(before, File.ReadAllBytes(_book)); Assert.Equal(identity, Identity(_book));
        }
        finally { ActivityWriterPerformancePersistence.TestTransactionIdentityUnavailable = false; ActivityWriterFileIdentity.TestMetadataUnavailable = false; }
        var (retry, retryLog) = await Dispatch(); Assert.Equal(0, retry); Assert.Contains("[OK]", retryLog);
    }

    [Fact]
    public async Task LockAcquiredBeforeTransactionOpen_ReportsErrorAndNeverFallsBack()
    {
        byte[] before = File.ReadAllBytes(_book); var identity = Identity(_book); FileStream? held = null; int fallbackCalls = 0;
        var save = ActivityWriterPerformancePersistence.Save;
        ActivityWriterPerformancePersistence.Save = _ => { fallbackCalls++; throw new IOException("unsafe fallback called"); };
        ActivityWriter.TestBoundary = (point, path) => { if (point == "AfterStage") held = new FileStream(path, FileMode.Open, FileAccess.ReadWrite, FileShare.Read); };
        try
        {
            var (exit, log) = await Dispatch(); Assert.NotNull(held); Assert.Equal(1, exit); Assert.Contains("[FAIL]", log);
            Assert.DoesNotContain("[OK]", log); Assert.Contains("事务文件", log); Assert.Contains("Win32", log); Assert.Equal(0, fallbackCalls);
        }
        finally { held?.Dispose(); ActivityWriter.TestBoundary = null; ActivityWriterPerformancePersistence.Save = save; }
        Assert.Equal(before, File.ReadAllBytes(_book)); Assert.Equal(identity, Identity(_book));
    }

    [Fact]
    public async Task Snapshot_A_B_A_DoesNotCommitPlanFromBOverA()
    {
        byte[] a = File.ReadAllBytes(_book); DateTime timestamp = File.GetLastWriteTimeUtc(_book);
        File.WriteAllBytes(_book + ".saved", a); File.Copy(_book, _book + ".source");
        using (var p = new ExcelPackage(new FileInfo(_book + ".source"))) { p.Workbook.Worksheets[0].Cells[5, 3].Value = "foreign-B"; p.Save(); }
        byte[] b = File.ReadAllBytes(_book + ".source"); Assert.NotEqual(a, b);
        bool wroteB = false, restoredA = false, checkedA = false;
        ActivityWriter.TestBoundary = (point, path) =>
        {
            if (point == "AfterBaselineHash")
            {
                Assert.Equal("OVERWRITE_DONE", RunChild("overwrite-shared", path));
                Assert.Equal(b, ReadShared(path)); wroteB = true;
            }
            else if (point == "AfterPackageOpen")
            {
                File.Copy(path + ".saved", path + ".source", true);
                Assert.Equal("OVERWRITE_DONE", RunChild("overwrite-shared", path));
                File.SetLastWriteTimeUtc(path, timestamp);
                Assert.Equal(a, ReadShared(path)); restoredA = true;
            }
            else if (point == "AfterVersionCheck") { Assert.Equal(a, ReadShared(path)); checkedA = true; }
        };
        var (exit, log) = await Dispatch();
        Assert.True(wroteB && restoredA && checkedA, $"controlled ABA did not reach all boundaries: {log}");
        Assert.Equal(0, exit); Assert.DoesNotContain("[FAIL]", log);
        using var disk = new ExcelPackage(new FileInfo(_book)); var sheet = disk.Workbook.Worksheets[0];
        Assert.Equal("original", sheet.Cells[5, 3].Value); Assert.Equal("original", sheet.Cells[6, 3].Value);
        Assert.Equal("1+2", sheet.Cells[5, 4].Formula); Assert.True(sheet.Cells[6, 3].Style.Font.Bold);
    }

    private sealed class CommitReportFailWriter : StringWriter
    {
        public string Prefix = ""; public string Path = ""; public int Attempts; public bool Visible; public bool FailPermanently;
        public override void WriteLine(string? value)
        {
            if (Attempts > 0 && FailPermanently) throw new IOException("stdout unavailable");
            if (value is not null && value.TrimStart().StartsWith(Prefix, StringComparison.Ordinal) && Attempts == 0)
            {
                Attempts++; using var p = new ExcelPackage(new FileInfo(Path)); Visible = (string?)p.Workbook.Worksheets[0].Cells[6, 2].Value == "new";
                throw new IOException("controlled report failure");
            }
            base.WriteLine(value);
        }
    }
    private sealed class BrokenWriter : StringWriter { public override void WriteLine(string? value) => throw new IOException("stderr unavailable"); }

    [Theory]
    [InlineData("[OK]", false)]
    [InlineData("[INFO] 完成", false)]
    [InlineData("[OK]", true)]
    public async Task ReportFailureAfterRealCommit_DoesNotReturnWriteFailure(string prefix, bool bothChannelsBroken)
    {
        var method = Assembly.Load("NumDesTools.Scanner").GetType("NumDesTools.Scanner.Program")!.GetMethod("Dispatch", BindingFlags.NonPublic | BindingFlags.Static)!;
        var oldOut = Console.Out; var oldErr = Console.Error; using var sink = new CommitReportFailWriter { Prefix = prefix, Path = _book, FailPermanently = bothChannelsBroken };
        using var err = bothChannelsBroken ? new BrokenWriter() : new StringWriter(); int exit = -100; Exception? escaped = null;
        try { Console.SetOut(sink); Console.SetError(err); try { exit = await (Task<int>)method.Invoke(null, [new[] { "--write-activity", _plan, "--non-interactive" }, false, (Func<bool, bool>)(_ => true)])!; } catch (Exception ex) { escaped = ex; } }
        finally { Console.SetOut(oldOut); Console.SetError(oldErr); }
        Assert.Equal(1, sink.Attempts); Assert.True(sink.Visible); using (var disk = new ExcelPackage(new FileInfo(_book))) Assert.Equal("new", disk.Workbook.Worksheets[0].Cells[6, 2].Value);
        Assert.True(exit == 0 && escaped is null, $"commit was reported as failed or escaped: exit={exit}, exception={escaped?.GetType().Name}, log={sink}");
        Assert.DoesNotContain("[FAIL]", sink.ToString());
        if (!bothChannelsBroken) Assert.Contains("请勿重试", sink.ToString() + err.ToString());
    }

    [Theory]
    [InlineData("commit-result-uncertain")]
    [InlineData("rollback-result-uncertain")]
    public async Task UncertainTransactionResult_StopsRemainingPlan(string point)
    {
        File.WriteAllText(_plan, JsonConvert.SerializeObject(new WritePlan { Operations = [
            new() { ExcelFile = _book, RefId = "seed", NewId = "one", Overrides = new() { ["id"] = "one" } },
            new() { ExcelFile = _book, RefId = "seed", NewId = "two", Overrides = new() { ["id"] = "two" } }
        ] }));
        byte[] before = File.ReadAllBytes(_book); int stageCount = 0;
        ActivityWriter.TestBoundary = (stage, _) => { if (stage == "AfterStage") stageCount++; };
        ActivityWriterPerformancePersistence.TestTxFailure = point;
        try
        {
            var (exit, log) = await Dispatch(); Assert.Equal(1, exit); Assert.Equal(1, stageCount);
            Assert.Contains("停止", log); Assert.Contains("核查", log); Assert.Contains("可能已提交", log); Assert.Contains("勿盲目重试", log); Assert.DoesNotContain("[OK]", log);
            Assert.Equal(before, File.ReadAllBytes(_book));
        }
        finally { ActivityWriterPerformancePersistence.TestTxFailure = null; ActivityWriter.TestBoundary = null; }
    }

    [Theory]
    [InlineData("test-real-commit-result-lost", true)]
    [InlineData("test-real-rollback-result-lost", false)]
    public async Task RealTransactionOutcome_ThenSimulatedLostResult_StopsAndWarns(string mode, bool actuallyCommitted)
    {
        File.WriteAllText(_plan, JsonConvert.SerializeObject(new WritePlan { Operations = [
            new() { ExcelFile = _book, RefId = "seed", NewId = "one", Overrides = new() { ["id"] = "one" } },
            new() { ExcelFile = _book, RefId = "seed", NewId = "two", Overrides = new() { ["id"] = "two" } }
        ] }));
        byte[] original = File.ReadAllBytes(_book); int stages = 0;
        ActivityWriter.TestBoundary = (stage, _) => { if (stage == "TxBeforeCommit") stages++; };
        ActivityWriterPerformancePersistence.TestTxFailure = mode;
        try
        {
            var (exit, log) = await Dispatch(); Assert.Equal(1, exit); Assert.Equal(1, stages);
            Assert.Contains("[FAIL]", log); Assert.DoesNotContain("[OK]", log);
            if (actuallyCommitted)
            {
                Assert.NotEqual(original, File.ReadAllBytes(_book));
                using var disk = new ExcelPackage(new FileInfo(_book)); var sheet = disk.Workbook.Worksheets[0];
                Assert.Equal("one", sheet.Cells[6, 2].Value); Assert.Equal("original", sheet.Cells[5, 3].Value); Assert.Equal(6, sheet.Dimension.End.Row);
            }
            else
            {
                Assert.Equal(original, File.ReadAllBytes(_book));
                using var disk = new ExcelPackage(new FileInfo(_book)); Assert.Equal(5, disk.Workbook.Worksheets[0].Dimension.End.Row);
            }
            Assert.Contains("可能已提交", log); Assert.Contains("勿盲目重试", log); Assert.Contains("停止", log); Assert.Contains("核查", log);
        }
        finally { ActivityWriterPerformancePersistence.TestTxFailure = null; ActivityWriter.TestBoundary = null; }
        if (!actuallyCommitted)
        {
            // The fixture knows rollback succeeded; a real user with an uncertain result does not.
            var (retry, log) = await Dispatch(); Assert.Equal(0, retry); Assert.Contains("[OK]", log);
        }
    }

    [Fact]
    public async Task UncertainResult_WithBothOutputChannelsBroken_StillReturnsFailureAndStops()
    {
        var method = Assembly.Load("NumDesTools.Scanner").GetType("NumDesTools.Scanner.Program")!.GetMethod("Dispatch", BindingFlags.NonPublic | BindingFlags.Static)!;
        var oldOut = Console.Out; var oldErr = Console.Error; int stages = 0; int exit = -100; Exception? escaped = null;
        using var sink = new CommitReportFailWriter { Prefix = "[FAIL]", Path = _book, FailPermanently = true }; using var err = new BrokenWriter();
        ActivityWriter.TestBoundary = (stage, _) => { if (stage == "AfterStage") stages++; };
        ActivityWriterPerformancePersistence.TestTxFailure = "commit-result-uncertain";
        try
        {
            Console.SetOut(sink); Console.SetError(err);
            try { exit = await (Task<int>)method.Invoke(null, [new[] { "--write-activity", _plan, "--non-interactive" }, false, (Func<bool, bool>)(_ => true)])!; }
            catch (Exception ex) { escaped = ex; }
        }
        finally { Console.SetOut(oldOut); Console.SetError(oldErr); ActivityWriterPerformancePersistence.TestTxFailure = null; ActivityWriter.TestBoundary = null; }
        Assert.Equal(1, stages); Assert.Equal(1, sink.Attempts);
        Assert.True(exit == 1 && escaped is null, $"exit={exit}, escaped={escaped?.GetType().Name}");
    }

    [Fact]
    public async Task UncertainSecondOperation_KeepsFirstCommitAndStopsThird()
    {
        File.WriteAllText(_plan, JsonConvert.SerializeObject(new WritePlan { Operations = [
            new() { ExcelFile = _book, RefId = "seed", NewId = "one", Overrides = new() { ["id"] = "one" } },
            new() { ExcelFile = _book, RefId = "one", NewId = "two", Overrides = new() { ["id"] = "two" } },
            new() { ExcelFile = _book, RefId = "seed", NewId = "three", Overrides = new() { ["id"] = "three" } }
        ] }));
        int commitsReached = 0, stageCount = 0;
        ActivityWriter.TestBoundary = (stage, _) =>
        {
            if (stage == "AfterStage") stageCount++;
            if (stage == "TxBeforeCommit" && ++commitsReached == 2) ActivityWriterPerformancePersistence.TestTxFailure = "commit-result-uncertain";
        };
        try
        {
            var (exit, log) = await Dispatch();
            Assert.Equal(1, exit); Assert.Equal(2, stageCount); Assert.Equal(2, commitsReached);
            Assert.Contains("[OK]", log); Assert.Contains("停止", log); Assert.Contains("核查", log);
            using var disk = new ExcelPackage(new FileInfo(_book)); var sheet = disk.Workbook.Worksheets[0];
            Assert.Equal("one", sheet.Cells[6, 2].Value); Assert.Equal(6, sheet.Dimension.End.Row);
        }
        finally { ActivityWriterPerformancePersistence.TestTxFailure = null; ActivityWriter.TestBoundary = null; }
    }

    [Fact]
    public async Task MacroWorkbook_RealDispatch_MatchesFrozenLegacyPublisher()
    {
        string originalPath = Path.Combine(_root, "synthetic-original.xlsm");
        string legacyPath = Path.Combine(_root, "synthetic-legacy.xlsm");
        string txPath = Path.Combine(_root, "synthetic-txf.xlsm");
        using (var created = new ExcelPackage())
        {
            var sheet = created.Workbook.Worksheets.Add("table");
            sheet.Cells[1, 1].Value = "#"; sheet.Cells[2, 2].Value = "id";
            sheet.Cells[2, 3].Value = "value"; sheet.Cells[2, 4].Value = "formula";
            sheet.Cells[5, 2].Value = "seed"; sheet.Cells[5, 3].Value = "original";
            sheet.Cells[5, 3].Style.Font.Bold = true; sheet.Cells[5, 4].Formula = "1+2";
            created.Workbook.CreateVBAProject();
            created.Workbook.VbaProject.Modules.AddModule("InertFixture").Code = "Option Explicit\r\n";
            created.SaveAs(new FileInfo(originalPath));
        }

        static Dictionary<string, byte[]> Entries(string path)
        {
            using var zip = ZipFile.OpenRead(path);
            return zip.Entries.Where(e => !e.FullName.EndsWith('/')).ToDictionary(e => e.FullName, e =>
            {
                using var source = e.Open(); using var buffer = new MemoryStream(); source.CopyTo(buffer); return buffer.ToArray();
            }, StringComparer.Ordinal);
        }
        static string Hash(byte[] bytes) => Convert.ToHexString(SHA256.HashData(bytes));
        static string WorkbookType(Dictionary<string, byte[]> entries)
        {
            var xml = XDocument.Parse(System.Text.Encoding.UTF8.GetString(entries["[Content_Types].xml"]));
            XNamespace ns = "http://schemas.openxmlformats.org/package/2006/content-types";
            return xml.Root!.Elements(ns + "Override").Single(e => (string?)e.Attribute("PartName") == "/xl/workbook.xml").Attribute("ContentType")!.Value;
        }
        var input = Entries(originalPath);
        const string vbaPart = "xl/vbaProject.bin";
        const string macroWorkbook = "application/vnd.ms-excel.sheet.macroEnabled.main+xml";
        Assert.True(input.ContainsKey(vbaPart)); Assert.True(input[vbaPart].Length > 512);
        Assert.Equal(new byte[] { 0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1 }, input[vbaPart][..8]);
        Assert.Equal(macroWorkbook, WorkbookType(input));
        var relations = XDocument.Parse(System.Text.Encoding.UTF8.GetString(input["xl/_rels/workbook.xml.rels"]));
        XNamespace relNs = "http://schemas.openxmlformats.org/package/2006/relationships";
        var vbaRelation = relations.Root!.Elements(relNs + "Relationship").Single(e => ((string?)e.Attribute("Type"))?.EndsWith("/vbaProject", StringComparison.Ordinal) == true);
        Assert.Equal("/xl/vbaProject.bin", (string?)vbaRelation.Attribute("Target"));
        Assert.Null(vbaRelation.Attribute("TargetMode"));
        using (var reopened = new ExcelPackage(new FileInfo(originalPath)))
        {
            Assert.NotNull(reopened.Workbook.VbaProject);
            Assert.Contains("Option Explicit", reopened.Workbook.VbaProject.Modules["InertFixture"].Code);
        }
        File.Copy(originalPath, legacyPath); File.Copy(originalPath, txPath);
        Assert.Equal(File.ReadAllBytes(legacyPath), File.ReadAllBytes(txPath));

        File.WriteAllText(_plan, JsonConvert.SerializeObject(new WritePlan { Operations = [new() {
            ExcelFile = txPath, RefId = "seed", NewId = "new", Overrides = new() { ["id"] = "new" }
        }] }));
        var (exit, log) = await Dispatch();
        Assert.Equal(0, exit); Assert.Contains("[OK]", log); Assert.DoesNotContain("[FAIL]", log);

        // Frozen pre-TxF disk-stage + File.Replace publisher and save adapter, with
        // the same row operation against the identical input; no legacy Dispatch is claimed.
        var legacyBefore = SHA256.HashData(File.ReadAllBytes(legacyPath));
        using (var legacy = new ExcelPackage(new FileInfo(legacyPath)))
        {
            var sheet = legacy.Workbook.Worksheets[0];
            for (int col = 1; col <= 4; col++)
            {
                sheet.Cells[6, col].Value = sheet.Cells[5, col].Value;
                sheet.Cells[6, col].StyleID = sheet.Cells[5, col].StyleID;
            }
            sheet.Cells[6, 2].Value = "new";
            FrozenLegacyStagePublisher.Publish(legacy, legacyPath,
                () => Assert.Equal(legacyBefore, SHA256.HashData(File.ReadAllBytes(legacyPath))),
                () => { }, () => { }, _ => { });
        }
        var oldOutput = Entries(legacyPath); var txOutput = Entries(txPath);
        string inputHash = Hash(input[vbaPart]), legacyHash = Hash(oldOutput[vbaPart]), txHash = Hash(txOutput[vbaPart]);
        var names = input.Keys.Union(oldOutput.Keys).Union(txOutput.Keys).OrderBy(x => x, StringComparer.Ordinal).ToArray();
        Console.WriteLine($"Synthetic macro VBA SHA-256 input={inputHash} legacy={legacyHash} txf={txHash}");
        foreach (string name in names)
        {
            string before = input.TryGetValue(name, out var a) ? Hash(a) : "absent";
            string old = oldOutput.TryGetValue(name, out var b) ? Hash(b) : "absent";
            string tx = txOutput.TryGetValue(name, out var c) ? Hash(c) : "absent";
            Console.WriteLine($"ZIP member {name}: input={before} legacy={old} txf={tx}");
        }
        Assert.Equal(macroWorkbook, WorkbookType(oldOutput)); Assert.Equal(macroWorkbook, WorkbookType(txOutput));
        Assert.Equal(inputHash, legacyHash); Assert.Equal(legacyHash, txHash);
        Assert.Equal(input.Keys.OrderBy(x => x, StringComparer.Ordinal), oldOutput.Keys.OrderBy(x => x, StringComparer.Ordinal));
        Assert.Equal(oldOutput.Keys.OrderBy(x => x, StringComparer.Ordinal), txOutput.Keys.OrderBy(x => x, StringComparer.Ordinal));
        foreach (string name in oldOutput.Keys) Assert.True(oldOutput[name].SequenceEqual(txOutput[name]), $"Legacy/TxF ZIP member differs: {name}");
        foreach (string path in new[] { legacyPath, txPath })
        {
            using var reopened = new ExcelPackage(new FileInfo(path));
            Assert.NotNull(reopened.Workbook.VbaProject);
            Assert.Contains("Option Explicit", reopened.Workbook.VbaProject.Modules["InertFixture"].Code);
            var sheet = reopened.Workbook.Worksheets[0];
            Assert.Equal("seed", sheet.Cells[5, 2].Value); Assert.Equal("new", sheet.Cells[6, 2].Value);
            Assert.Equal("original", sheet.Cells[6, 3].Value); Assert.True(sheet.Cells[5, 3].Style.Font.Bold); Assert.True(sheet.Cells[6, 3].Style.Font.Bold);
            Assert.Equal("1+2", sheet.Cells[5, 4].Formula); Assert.True(string.IsNullOrEmpty(sheet.Cells[6, 4].Formula));
            Assert.Equal(6, sheet.Dimension.End.Row);
        }
    }

    [Fact]
    public async Task CleanupWarningOutputFailure_StillReportsSavedAndStops()
    {
        File.WriteAllText(_plan, JsonConvert.SerializeObject(new WritePlan { Operations = [
            new() { ExcelFile = _book, RefId = "seed", NewId = "new", Overrides = new() { ["id"] = "new" } },
            new() { ExcelFile = _book, RefId = "new", NewId = "two", Overrides = new() { ["id"] = "two" } }
        ] }));
        var method = Assembly.Load("NumDesTools.Scanner").GetType("NumDesTools.Scanner.Program")!.GetMethod("Dispatch", BindingFlags.NonPublic | BindingFlags.Static)!;
        var oldOut = Console.Out; using var sink = new CommitReportFailWriter { Prefix = "[WARN]", Path = _book };
        bool armed = false, fired = false; int stages = 0, exit;
        ActivityWriter.TestBoundary = (point, _) => { if (point == "AfterStage") stages++; if (point == "TxBeforeCommit") armed = true; };
        ActivityWriter.TestLifecycle = point => { if (point == "SessionReset" && armed && !fired) { fired = true; throw new IOException("controlled-cleanup"); } };
        try { Console.SetOut(sink); exit = await (Task<int>)method.Invoke(null, [new[] { "--write-activity", _plan, "--non-interactive" }, false, (Func<bool, bool>)(_ => true)])!; }
        finally { Console.SetOut(oldOut); ActivityWriter.TestLifecycle = null; ActivityWriter.TestBoundary = null; }
        Assert.True(fired); Assert.Equal(1, sink.Attempts); Assert.True(sink.Visible); Assert.Equal(1, stages); Assert.Equal(1, exit);
        Assert.Contains("已保存", sink.ToString()); Assert.Contains("停止", sink.ToString()); Assert.Contains("勿盲目重试", sink.ToString());
        using var disk = new ExcelPackage(new FileInfo(_book)); Assert.Equal(6, disk.Workbook.Worksheets[0].Dimension.End.Row);
    }

    [Theory]
    [InlineData("LeaseRelease")]
    [InlineData("SessionReset")]
    public async Task CommittedThenControlledCleanupFailure_StopsPlanAndReportsSaved(string fault)
    {
        File.WriteAllText(_plan, JsonConvert.SerializeObject(new WritePlan { Operations = [
            new() { ExcelFile = _book, RefId = "seed", NewId = "one", Overrides = new() { ["id"] = "one" } },
            new() { ExcelFile = _book, RefId = "one", NewId = "two", Overrides = new() { ["id"] = "two" } }
        ] }));
        int stages = 0, fired = 0; bool atCommit = false, committedVisible = false;
        HashSet<string> attempts = [];
        ActivityWriter.TestBoundary = (point, _) => { if (point == "AfterStage") stages++; if (point == "TxBeforeCommit") atCommit = true; };
        ActivityWriter.TestLifecycle = point =>
        {
            attempts.Add(point);
            if (point != fault || !atCommit || fired != 0) return;
            using (var disk = new ExcelPackage(new FileInfo(_book)))
                committedVisible = (string?)disk.Workbook.Worksheets[0].Cells[6, 2].Value == "one";
            fired++; throw new IOException("controlled-cleanup-" + fault);
        };
        try
        {
            var (exit, log) = await Dispatch();
            Assert.Equal(1, fired); Assert.True(committedVisible);
            using (var disk = new ExcelPackage(new FileInfo(_book)))
                Assert.Equal("one", disk.Workbook.Worksheets[0].Cells[6, 2].Value);
            Assert.Equal(1, stages); Assert.Equal(1, exit);
            Assert.Contains("LeaseDispose", attempts); Assert.Contains("SessionIdentityDispose", attempts);
            Assert.Contains("SessionPackageDispose", attempts); Assert.Contains("SessionSnapshotDispose", attempts);
            Assert.Contains("已保存", log); Assert.Contains("清理", log); Assert.Contains("停止", log); Assert.Contains("勿盲目重试", log);
            using (var disk = new ExcelPackage(new FileInfo(_book))) Assert.Equal(6, disk.Workbook.Worksheets[0].Dimension.End.Row);
        }
        finally { ActivityWriter.TestLifecycle = null; ActivityWriter.TestBoundary = null; }
        Assert.Equal("MUTEX_AVAILABLE", RunChild("probe-writer-mutex", _book));
    }

    [Theory]
    [InlineData("LeaseRelease")]
    [InlineData("SessionReset")]
    public async Task TransactionExceptionThenControlledCleanupFailure_PreservesPrimaryAndStops(string fault)
    {
        File.WriteAllText(_plan, JsonConvert.SerializeObject(new WritePlan { Operations = [
            new() { ExcelFile = _book, RefId = "seed", NewId = "one", Overrides = new() { ["id"] = "one" } },
            new() { ExcelFile = _book, RefId = "seed", NewId = "two", Overrides = new() { ["id"] = "two" } }
        ] }));
        byte[] original = File.ReadAllBytes(_book); int stages = 0, fired = 0; bool armed = false;
        HashSet<string> attempts = [];
        ActivityWriter.TestBoundary = (point, _) => { if (point == "AfterStage") stages++; if (point == "TxBeforeCommit") armed = true; };
        ActivityWriter.TestLifecycle = point =>
        {
            attempts.Add(point);
            if (point == fault && armed && fired++ == 0) throw new IOException("controlled-cleanup-" + fault);
        };
        ActivityWriterPerformancePersistence.TestTxFailure = "commit-result-uncertain";
        try
        {
            var (exit, log) = await Dispatch();
            Assert.True(fired >= 1); Assert.Equal(original, File.ReadAllBytes(_book));
            Assert.Equal(1, stages); Assert.Equal(1, exit);
            Assert.Contains("LeaseDispose", attempts); Assert.Contains("SessionIdentityDispose", attempts);
            Assert.Contains("SessionPackageDispose", attempts); Assert.Contains("SessionSnapshotDispose", attempts);
            Assert.Contains("模拟事务提交结果不确定", log); Assert.Contains("controlled-cleanup-" + fault, log);
            Assert.Contains("停止", log); Assert.Contains("勿盲目重试", log);
        }
        finally { ActivityWriter.TestLifecycle = null; ActivityWriter.TestBoundary = null; ActivityWriterPerformancePersistence.TestTxFailure = null; }
        Assert.Equal("MUTEX_AVAILABLE", RunChild("probe-writer-mutex", _book));
    }

    private sealed class NoticeFailWriter : StringWriter
    {
        public string Path = ""; public int Attempts; public bool CommitVisible;
        public override void WriteLine(string? value)
        {
            if (value is not null && value.StartsWith("以下大表", StringComparison.Ordinal))
            {
                Attempts++; using var p = new ExcelPackage(new FileInfo(Path));
                CommitVisible = (string?)p.Workbook.Worksheets[0].Cells[6, 2].Value == "new";
                throw new IOException("controlled notice failure");
            }
            base.WriteLine(value);
        }
    }
    [Fact]
    public async Task NoticeFailureAfterCommit_DoesNotReportWriteFailure()
    {
        using (var package = new ExcelPackage(new FileInfo(_book)))
        {
            var sheet = package.Workbook.Worksheets[0]; sheet.ConditionalFormatting.AddDuplicateValues(sheet.Cells["B5:B6"]);
            var payload = package.Workbook.Worksheets.Add("synthetic-payload"); var random = new Random(12345); const string chars = "abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789";
            for (int row = 1; row <= 65; row++) { var text = new char[30000]; for (int i = 0; i < text.Length; i++) text[i] = chars[random.Next(chars.Length)]; payload.Cells[row, 1].Value = new string(text); }
            package.Save();
        }
        Assert.InRange(new FileInfo(_book).Length, 1_200_000, 2_097_152);
        using (var p = new ExcelPackage(new FileInfo(_book))) Assert.True(p.Workbook.Worksheets[0].ConditionalFormatting.Count > 0);
        var method = Assembly.Load("NumDesTools.Scanner").GetType("NumDesTools.Scanner.Program")!.GetMethod("Dispatch", BindingFlags.NonPublic | BindingFlags.Static)!;
        var old = Console.Out; using var sink = new NoticeFailWriter { Path = _book }; int exit;
        try { Console.SetOut(sink); exit = await (Task<int>)method.Invoke(null, [new[] { "--write-activity", _plan, "--non-interactive" }, false, (Func<bool, bool>)(_ => true)])!; }
        finally { Console.SetOut(old); }
        string log = sink.ToString(); Assert.Equal(1, sink.Attempts); Assert.True(sink.CommitVisible);
        using (var disk = new ExcelPackage(new FileInfo(_book))) Assert.Equal("new", disk.Workbook.Worksheets[0].Cells[6, 2].Value);
        Assert.True(exit == 0, $"committed write reported failed: exit={exit}; failReported={log.Contains("[FAIL]")}");
        Assert.DoesNotContain("[FAIL]", log); Assert.Contains("[OK]", log); Assert.Contains("[WARN]", log); Assert.Contains("请勿重试", log);
    }

    public void Dispose() { ActivityWriter.TestLifecycle = null; ActivityWriter.TestBoundary = null; Directory.Delete(_root, true); }
}
