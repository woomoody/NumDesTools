using System.Diagnostics;
using System.Reflection;
using LibGit2Sharp;
using OfficeOpenXml;

namespace NumDesTools.Tests;

[CollectionDefinition("Batch summary process state", DisableParallelization = true)]
public sealed class BatchSummaryCollection { }

[Collection("Batch summary process state")]
public sealed class BatchSummarySafetyTests : IDisposable
{
    private readonly string root = Path.Combine(Path.GetTempPath(), "batch-" + Guid.NewGuid().ToString("N"));
    private const string Name = "failed.xlsx";
    private string Target => Path.Combine(root, Name);
    private string Index => Path.Combine(root, ".git", "index");

    public BatchSummarySafetyTests()
    {
        Directory.CreateDirectory(root);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools.Tests");
        Repository.Init(root);
        using var repo = new Repository(root);
        Blob MakeBlob(string value)
        {
            using var book = new ExcelPackage();
            var sheet = book.Workbook.Worksheets.Add("Sheet1");
            sheet.Cells[2, 2].Value = "id"; sheet.Cells[2, 3].Value = "value";
            sheet.Cells[5, 2].Value = "1"; sheet.Cells[5, 3].Value = value;
            book.Workbook.Worksheets.Add("#notes").Cells[1, 1].Value = value;
            using var data = new MemoryStream(book.GetAsByteArray());
            return repo.ObjectDatabase.CreateBlob(data);
        }
        var a = MakeBlob("base"); var o = MakeBlob("ours"); var t = MakeBlob("theirs");
        using (var input = o.GetContentStream()) using (var output = File.Create(Target)) input.CopyTo(output);
        var psi = new ProcessStartInfo("git") { WorkingDirectory = root, UseShellExecute = false, CreateNoWindow = true, RedirectStandardInput = true, RedirectStandardError = true };
        psi.ArgumentList.Add("update-index"); psi.ArgumentList.Add("--index-info");
        using var process = Process.Start(psi)!;
        process.StandardInput.Write($"100644 {a.Id.Sha} 1\t{Name}\n100644 {o.Id.Sha} 2\t{Name}\n100644 {t.Id.Sha} 3\t{Name}\n");
        process.StandardInput.Close(); var error = process.StandardError.ReadToEnd(); process.WaitForExit();
        Assert.True(process.ExitCode == 0, error);
    }

    [Fact]
    public void Cli_LockedFileIsCountedAsOneFailureNotNegativeSuccess()
    {
        var before = File.ReadAllBytes(Target); var index = File.ReadAllBytes(Index);
        var cwd = Environment.CurrentDirectory; var stdout = Console.Out; var stderr = Console.Error;
        using var output = new StringWriter(); using var errors = new StringWriter();
        try
        {
            Environment.CurrentDirectory = root;
            Console.SetOut(output); Console.SetError(errors);
            using (var locked = new FileStream(Target, FileMode.Open, FileAccess.Read, FileShare.None))
            {
                var code = RunScanner(["--auto-resolve", "--quiet"]);
                Assert.Equal(1, code);
            }
        }
        finally { Environment.CurrentDirectory = cwd; Console.SetOut(stdout); Console.SetError(stderr); }
        Assert.Contains("自动解决 0，剩余待处理 1（其中失败 1）", output.ToString());
        Assert.Equal(before, File.ReadAllBytes(Target)); Assert.Equal(index, File.ReadAllBytes(Index));
        using var repo = new Repository(root); Assert.NotNull(repo.Index.Conflicts[Name]);
    }

    [Fact]
    public void Cli_MixedSuccessAndFailureReportsBothWithoutDoubleCounting()
    {
        const string success = "success.xlsx";
        using (var repo = new Repository(root))
        {
            var conflict = repo.Index.Conflicts[Name];
            var ancestor = conflict.Ancestor.Id; var theirs = conflict.Theirs.Id;
            using (var data = repo.Lookup<Blob>(ancestor).GetContentStream())
            using (var target = File.Create(Path.Combine(root, success))) data.CopyTo(target);
            var psi = new ProcessStartInfo("git") { WorkingDirectory = root, UseShellExecute = false, CreateNoWindow = true, RedirectStandardInput = true, RedirectStandardError = true };
            psi.ArgumentList.Add("update-index"); psi.ArgumentList.Add("--index-info");
            using var p = Process.Start(psi)!;
            p.StandardInput.Write($"100644 {ancestor.Sha} 1\t{success}\n100644 {ancestor.Sha} 2\t{success}\n100644 {theirs.Sha} 3\t{success}\n");
            p.StandardInput.Close(); var error = p.StandardError.ReadToEnd(); p.WaitForExit();
            Assert.True(p.ExitCode == 0, error);
        }
        var failedBytes = File.ReadAllBytes(Target);
        string[] failedStages;
        using (var snapshot = new Repository(root))
        {
            var c = snapshot.Index.Conflicts[Name];
            failedStages = [c.Ancestor.Id.Sha, c.Ours.Id.Sha, c.Theirs.Id.Sha];
        }
        var cwd = Environment.CurrentDirectory; var stdout = Console.Out; var stderr = Console.Error;
        using var output = new StringWriter(); using var errors = new StringWriter();
        try
        {
            Environment.CurrentDirectory = root; Console.SetOut(output); Console.SetError(errors);
            using var locked = new FileStream(Target, FileMode.Open, FileAccess.Read, FileShare.None);
            var code = RunScanner(["--auto-resolve", "--quiet"]);
            Assert.Equal(1, code);
        }
        finally { Environment.CurrentDirectory = cwd; Console.SetOut(stdout); Console.SetError(stderr); }
        Assert.Contains("自动解决 1，剩余待处理 1（其中失败 1）", output.ToString());
        Assert.Equal(failedBytes, File.ReadAllBytes(Target));
        using var reopened = new Repository(root);
        Assert.NotNull(reopened.Index.Conflicts[Name]); Assert.Null(reopened.Index.Conflicts[success]);
        var remaining = reopened.Index.Conflicts[Name];
        Assert.Equal(failedStages, new[] { remaining.Ancestor.Id.Sha, remaining.Ours.Id.Sha, remaining.Theirs.Id.Sha });
        using var workbook = new ExcelPackage(new FileInfo(Path.Combine(root, success)));
        Assert.Equal("theirs", workbook.Workbook.Worksheets["Sheet1"]!.Cells[5, 3].Text);
        Assert.Equal("base", workbook.Workbook.Worksheets["#notes"]!.Cells[1, 1].Text);
    }

    [Fact]
    public void Cli_AllAutomaticThenNoConflictsAreSuccessful()
    {
        using (var repo = new Repository(root))
        {
            var c = repo.Index.Conflicts[Name]; var a = c.Ancestor.Id; var t = c.Theirs.Id;
            using (var data = repo.Lookup<Blob>(a).GetContentStream())
            using (var file = File.Create(Target)) data.CopyTo(file);
            var psi = new ProcessStartInfo("git") { WorkingDirectory = root, UseShellExecute = false, CreateNoWindow = true, RedirectStandardInput = true, RedirectStandardError = true };
            psi.ArgumentList.Add("update-index"); psi.ArgumentList.Add("--index-info");
            using var p = Process.Start(psi)!;
            p.StandardInput.Write($"100644 {a.Sha} 1\t{Name}\n100644 {a.Sha} 2\t{Name}\n100644 {t.Sha} 3\t{Name}\n");
            p.StandardInput.Close(); var error = p.StandardError.ReadToEnd(); p.WaitForExit();
            Assert.True(p.ExitCode == 0, error);
        }
        var cwd = Environment.CurrentDirectory; var stdout = Console.Out; var stderr = Console.Error;
        using var output = new StringWriter(); using var errors = new StringWriter();
        try
        {
            Environment.CurrentDirectory = root; Console.SetOut(output); Console.SetError(errors);
            var code = RunScanner(["--auto-resolve", "--quiet"]);
            Assert.Equal(0, code);
            Assert.Contains("自动解决 1，剩余待处理 0（其中失败 0）", output.ToString());
            output.GetStringBuilder().Clear();
            code = RunScanner(["--auto-resolve", "--interactive"], interactive: true);
            Assert.Equal(0, code); Assert.Contains("无 xlsx 冲突", output.ToString());
        }
        finally { Environment.CurrentDirectory = cwd; Console.SetOut(stdout); Console.SetError(stderr); }
        using var repo2 = new Repository(root); Assert.Null(repo2.Index.Conflicts[Name]);
        using var workbook = new ExcelPackage(new FileInfo(Target));
        Assert.Equal("theirs", workbook.Workbook.Worksheets["Sheet1"]!.Cells[5, 3].Text);
        Assert.Equal("base", workbook.Workbook.Worksheets["#notes"]!.Cells[1, 1].Text);
    }

    [Fact]
    public void BatchLedger_SeparatesFailuresFromAlreadyAbsentConflicts()
    {
        var before = File.ReadAllBytes(Target); var index = File.ReadAllBytes(Index);
        NumDesTools.ConflictResolver.ExcelConflictEntry.BatchAutoResolveResult result;
        using (var locked = new FileStream(Target, FileMode.Open, FileAccess.Read, FileShare.None))
            result = NumDesTools.ConflictResolver.ExcelConflictEntry.BatchAutoResolveDetailed(root, [Name, "gone.xlsx"]);
        Assert.Empty(result.Resolved);
        Assert.Equal(new[] { Name }, result.Manual);
        Assert.Single(result.Errors);
        Assert.Equal(new[] { "gone.xlsx" }, result.Skipped);
        Assert.Equal(before, File.ReadAllBytes(Target)); Assert.Equal(index, File.ReadAllBytes(Index));
    }

    [Fact]
    public void Cli_ManualPresenterCancelLeavesFileAndIndexUnresolved()
    {
        var before = File.ReadAllBytes(Target); var index = File.ReadAllBytes(Index);
        var type = Assembly.Load("NumDesTools.Scanner").GetType("NumDesTools.Scanner.AutoResolve")!;
        var presenter = type.GetProperty("ConflictGuiPresenter", BindingFlags.Static | BindingFlags.NonPublic)!;
        var called = false;
        Func<string[], int> cancel = args =>
        {
            called = true;
            Assert.Equal("--conflict-gui", args[0]);
            Assert.True(File.Exists(args[1])); Assert.True(File.Exists(args[2]));
            Assert.Equal(Target, args[Array.IndexOf(args, "--merged") + 1]);
            return 1;
        };
        var cwd = Environment.CurrentDirectory; var stdout = Console.Out; var stderr = Console.Error;
        using var output = new StringWriter(); using var error = new StringWriter();
        try
        {
            presenter.SetValue(null, cancel); Environment.CurrentDirectory = root;
            Console.SetOut(output); Console.SetError(error);
            var code = RunScanner(["--auto-resolve", "--interactive"], interactive: true);
            Assert.Equal(1, code); Assert.True(called);
        }
        finally { presenter.SetValue(null, null); Environment.CurrentDirectory = cwd; Console.SetOut(stdout); Console.SetError(stderr); }
        Assert.Contains("自动解决 0，剩余待处理 1（其中失败 0）", output.ToString());
        Assert.Contains("unresolved: " + Name, error.ToString());
        Assert.Equal(before, File.ReadAllBytes(Target)); Assert.Equal(index, File.ReadAllBytes(Index));
        using var repo = new Repository(root); Assert.NotNull(repo.Index.Conflicts[Name]);
    }

    [Fact]
    public void Picker_AllResolvedClosesWithoutError()
    {
        using (var repo = new Repository(root))
        {
            var c = repo.Index.Conflicts[Name]; var a = c.Ancestor.Id; var t = c.Theirs.Id;
            using (var data = repo.Lookup<Blob>(a).GetContentStream()) using (var file = File.Create(Target)) data.CopyTo(file);
            var psi = new ProcessStartInfo("git") { WorkingDirectory = root, UseShellExecute = false, CreateNoWindow = true, RedirectStandardInput = true, RedirectStandardError = true };
            psi.ArgumentList.Add("update-index"); psi.ArgumentList.Add("--index-info");
            using var p = Process.Start(psi)!;
            p.StandardInput.Write($"100644 {a.Sha} 1\t{Name}\n100644 {a.Sha} 2\t{Name}\n100644 {t.Sha} 3\t{Name}\n");
            p.StandardInput.Close(); var error = p.StandardError.ReadToEnd(); p.WaitForExit(); Assert.True(p.ExitCode == 0, error);
        }
        Exception? failure = null;
        var thread = new Thread(() =>
        {
            try
            {
                System.Threading.SynchronizationContext.SetSynchronizationContext(
                    new System.Windows.Threading.DispatcherSynchronizationContext(System.Windows.Threading.Dispatcher.CurrentDispatcher));
                var window = new NumDesTools.UI.GitConflictPickerWindow([Name], false, root, true);
                bool closed = false; var messages = new List<string>(); var frame = new System.Windows.Threading.DispatcherFrame();
                window.Closed += (_, _) => { closed = true; frame.Continue = false; };
                window.BatchMessagePresenter = (message, _) => { messages.Add(message); frame.Continue = false; };
                typeof(NumDesTools.UI.GitConflictPickerWindow).GetMethod("BatchAuto_Click", BindingFlags.Instance | BindingFlags.NonPublic)!
                    .Invoke(window, [window, new System.Windows.RoutedEventArgs()]);
                var timer = new System.Windows.Threading.DispatcherTimer { Interval = TimeSpan.FromSeconds(10) };
                timer.Tick += (_, _) => { frame.Continue = false; timer.Stop(); };
                timer.Start(); System.Windows.Threading.Dispatcher.PushFrame(frame); timer.Stop();
                Assert.True(closed); Assert.Empty(messages);
            }
            catch (Exception ex) { failure = ex; }
        });
        thread.SetApartmentState(ApartmentState.STA); thread.Start();
        Assert.True(thread.Join(TimeSpan.FromSeconds(20)), "WPF callback timed out"); Assert.Null(failure);
        using var repo2 = new Repository(root); Assert.Null(repo2.Index.Conflicts[Name]);
        using var workbook = new ExcelPackage(new FileInfo(Target));
        Assert.Equal("theirs", workbook.Workbook.Worksheets["Sheet1"]!.Cells[5, 3].Text);
        Assert.Equal("base", workbook.Workbook.Worksheets["#notes"]!.Cells[1, 1].Text);
    }

    [Fact]
    public void Picker_MixedBatchKeepsFailedFileVisibleAndReportsSuccessOnce()
    {
        const string success = "success.xlsx";
        using (var repo = new Repository(root))
        {
            var conflict = repo.Index.Conflicts[Name]; var a = conflict.Ancestor.Id; var t = conflict.Theirs.Id;
            using (var data = repo.Lookup<Blob>(a).GetContentStream())
            using (var file = File.Create(Path.Combine(root, success))) data.CopyTo(file);
            var psi = new ProcessStartInfo("git") { WorkingDirectory = root, UseShellExecute = false, CreateNoWindow = true, RedirectStandardInput = true, RedirectStandardError = true };
            psi.ArgumentList.Add("update-index"); psi.ArgumentList.Add("--index-info");
            using var p = Process.Start(psi)!;
            p.StandardInput.Write($"100644 {a.Sha} 1\t{success}\n100644 {a.Sha} 2\t{success}\n100644 {t.Sha} 3\t{success}\n");
            p.StandardInput.Close(); var error = p.StandardError.ReadToEnd(); p.WaitForExit(); Assert.True(p.ExitCode == 0, error);
        }
        var before = File.ReadAllBytes(Target); Exception? failure = null;
        using (var locked = new FileStream(Target, FileMode.Open, FileAccess.Read, FileShare.None))
        {
            var thread = new Thread(() =>
            {
                try
                {
                    System.Threading.SynchronizationContext.SetSynchronizationContext(
                        new System.Windows.Threading.DispatcherSynchronizationContext(System.Windows.Threading.Dispatcher.CurrentDispatcher));
                    var window = new NumDesTools.UI.GitConflictPickerWindow([Name, success], false, root, true);
                    var messages = new List<string>(); bool closed = false;
                    window.Closed += (_, _) => closed = true;
                    var frame = new System.Windows.Threading.DispatcherFrame();
                    window.BatchMessagePresenter = (message, _) =>
                    {
                        messages.Add(message);
                        window.Dispatcher.BeginInvoke(new Action(() => frame.Continue = false), System.Windows.Threading.DispatcherPriority.Background);
                    };
                    typeof(NumDesTools.UI.GitConflictPickerWindow).GetMethod("BatchAuto_Click", BindingFlags.Instance | BindingFlags.NonPublic)!
                        .Invoke(window, [window, new System.Windows.RoutedEventArgs()]);
                    var timer = new System.Windows.Threading.DispatcherTimer { Interval = TimeSpan.FromSeconds(10) };
                    timer.Tick += (_, _) => { frame.Continue = false; timer.Stop(); };
                    timer.Start(); System.Windows.Threading.Dispatcher.PushFrame(frame); timer.Stop();
                    Assert.False(closed);
                    Assert.Single(messages); Assert.Contains("已自动解决 1 个文件", messages[0]);
                    Assert.Contains("剩余 1 个文件", messages[0]); Assert.Contains("1 个文件处理出错", messages[0]);
                    var current = (List<string>)typeof(NumDesTools.UI.GitConflictPickerWindow).GetField("_currentFiles", BindingFlags.Instance | BindingFlags.NonPublic)!.GetValue(window)!;
                    Assert.Equal(new[] { Name }, current);
                    window.Close();
                }
                catch (Exception ex) { failure = ex; }
            });
            thread.SetApartmentState(ApartmentState.STA); thread.Start();
            Assert.True(thread.Join(TimeSpan.FromSeconds(20)), "WPF callback timed out"); Assert.Null(failure);
        }
        Assert.Equal(before, File.ReadAllBytes(Target));
        using var reopened = new Repository(root);
        Assert.NotNull(reopened.Index.Conflicts[Name]); Assert.Null(reopened.Index.Conflicts[success]);
        using var workbook = new ExcelPackage(new FileInfo(Path.Combine(root, success)));
        Assert.Equal("theirs", workbook.Workbook.Worksheets["Sheet1"]!.Cells[5, 3].Text);
        Assert.Equal("base", workbook.Workbook.Worksheets["#notes"]!.Cells[1, 1].Text);
    }

    [Fact]
    public void Picker_WhenBatchThrows_ShowsErrorAndKeepsTheOriginalListOpen()
    {
        var before = File.ReadAllBytes(Target); var index = File.ReadAllBytes(Index);
        var savedTemp = Environment.GetEnvironmentVariable("TEMP");
        var savedTmp = Environment.GetEnvironmentVariable("TMP");
        var ownTemp = Path.Combine(Path.GetTempPath(), "ui-temp-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(ownTemp);
        Environment.SetEnvironmentVariable("TEMP", ownTemp);
        Environment.SetEnvironmentVariable("TMP", ownTemp);
        var tempBlocker = Path.Combine(ownTemp, "NumDesExcelDiff");
        File.WriteAllText(tempBlocker, "block temp directory");
        Exception? failure = null;
        var thread = new Thread(() =>
        {
            try
            {
                System.Threading.SynchronizationContext.SetSynchronizationContext(
                    new System.Windows.Threading.DispatcherSynchronizationContext(System.Windows.Threading.Dispatcher.CurrentDispatcher));
                var window = new NumDesTools.UI.GitConflictPickerWindow([Name], false, root, true);
                var messages = new List<string>(); bool closed = false;
                window.Closed += (_, _) => closed = true;
                var frame = new System.Windows.Threading.DispatcherFrame();
                window.BatchMessagePresenter = (message, title) =>
                {
                    messages.Add(message);
                    window.Dispatcher.BeginInvoke(new Action(() => frame.Continue = false), System.Windows.Threading.DispatcherPriority.Background);
                };
                typeof(NumDesTools.UI.GitConflictPickerWindow).GetMethod("BatchAuto_Click", BindingFlags.Instance | BindingFlags.NonPublic)!
                    .Invoke(window, [window, new System.Windows.RoutedEventArgs()]);
                var timer = new System.Windows.Threading.DispatcherTimer { Interval = TimeSpan.FromSeconds(10) };
                timer.Tick += (_, _) => { frame.Continue = false; timer.Stop(); };
                timer.Start(); System.Windows.Threading.Dispatcher.PushFrame(frame); timer.Stop();
                Assert.Contains(messages, m => m.Contains("批量自动解决失败"));
                Assert.False(closed);
                var current = (List<string>)typeof(NumDesTools.UI.GitConflictPickerWindow).GetField("_currentFiles", BindingFlags.Instance | BindingFlags.NonPublic)!.GetValue(window)!;
                Assert.Equal(new[] { Name }, current);
                window.Close();
            }
            catch (Exception ex) { failure = ex; }
        });
        thread.SetApartmentState(ApartmentState.STA); thread.Start();
        try { Assert.True(thread.Join(TimeSpan.FromSeconds(20)), "WPF callback timed out"); Assert.Null(failure); }
        finally
        {
            Environment.SetEnvironmentVariable("TEMP", savedTemp);
            Environment.SetEnvironmentVariable("TMP", savedTmp);
            File.Delete(tempBlocker);
            Directory.Delete(ownTemp, true);
        }
        Assert.Equal(before, File.ReadAllBytes(Target)); Assert.Equal(index, File.ReadAllBytes(Index));
        using var repo = new Repository(root); Assert.NotNull(repo.Index.Conflicts[Name]);
    }

    private static int RunScanner(string[] args, bool interactive = false)
    {
        var program = Assembly.Load("NumDesTools.Scanner").GetType("NumDesTools.Scanner.Program")!;
        var dispatch = program.GetMethod("Dispatch", BindingFlags.Static | BindingFlags.NonPublic)!;
        Func<bool, bool> authorize = _ => true;
        var result = (Task<int>)dispatch.Invoke(null, [args, interactive, authorize])!;
        return result.GetAwaiter().GetResult();
    }

    public void Dispose()
    {
        if (!Directory.Exists(root)) return;
        foreach (var path in Directory.EnumerateFiles(root, "*", SearchOption.AllDirectories)) File.SetAttributes(path, FileAttributes.Normal);
        Directory.Delete(root, true);
    }
}
