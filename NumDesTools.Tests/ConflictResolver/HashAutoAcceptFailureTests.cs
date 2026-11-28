using System.Diagnostics;
using System.Reflection;
using System.Security.AccessControl;
using System.Security.Principal;
using LibGit2Sharp;
using OfficeOpenXml;
using Spectre.Console;

namespace NumDesTools.Tests;

[CollectionDefinition("Hash TUI Console", DisableParallelization = true)]
public sealed class HashTuiConsoleCollection { }

[Collection("Hash TUI Console")]
public sealed class HashAutoAcceptFailureTests : IDisposable
{
    private readonly string root = Path.Combine(Path.GetTempPath(), "hash-" + Guid.NewGuid().ToString("N"));
    private const string Name = "#fixture.xlsx";
    private string Target => Path.Combine(root, Name);
    private string Index => Path.Combine(root, ".git", "index");

    public HashAutoAcceptFailureTests()
    {
        Directory.CreateDirectory(root);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools.Tests");
        Repository.Init(root);
        using var repo = new Repository(root);
        Blob MakeBlob(string value)
        {
            using var p = new ExcelPackage();
            var s = p.Workbook.Worksheets.Add("Sheet1");
            s.Cells[2, 2].Value = "id";
            s.Cells[2, 3].Value = "value";
            s.Cells[5, 2].Value = "1";
            s.Cells[5, 3].Value = value;
            using var stream = new MemoryStream(p.GetAsByteArray());
            return repo.ObjectDatabase.CreateBlob(stream);
        }
        var ancestor = MakeBlob("base");
        var ours = MakeBlob("ours");
        var theirs = MakeBlob("theirs");
        var tree = new TreeDefinition();
        tree.Add(Name, theirs, Mode.NonExecutableFile);
        var sig = new Signature("fixture", "fixture@example.invalid", DateTimeOffset.UnixEpoch);
        var commit = repo.ObjectDatabase.CreateCommit(sig, sig, "fixture", repo.ObjectDatabase.CreateTree(tree), [], false);
        File.WriteAllText(Path.Combine(repo.Info.Path, "MERGE_HEAD"), commit.Id.Sha);
        using (var stream = ours.GetContentStream()) using (var file = File.Create(Target)) stream.CopyTo(file);
        var psi = new ProcessStartInfo("git") { WorkingDirectory = root, UseShellExecute = false, CreateNoWindow = true, RedirectStandardInput = true, RedirectStandardError = true };
        psi.ArgumentList.Add("update-index"); psi.ArgumentList.Add("--index-info");
        psi.Environment["GIT_CONFIG_NOSYSTEM"] = "1";
        var emptyGitConfig = Path.Combine(root, "empty-gitconfig");
        File.WriteAllText(emptyGitConfig, string.Empty);
        psi.Environment["GIT_CONFIG_GLOBAL"] = emptyGitConfig;
        psi.Environment["GIT_TERMINAL_PROMPT"] = "0";
        psi.Environment["HOME"] = root;
        using var process = Process.Start(psi)!;
        process.StandardInput.Write($"100644 {ancestor.Id.Sha} 1\t{Name}\n100644 {ours.Id.Sha} 2\t{Name}\n100644 {theirs.Id.Sha} 3\t{Name}\n");
        process.StandardInput.Close();
        var error = process.StandardError.ReadToEnd(); process.WaitForExit();
        Assert.True(process.ExitCode == 0, error);
    }

    [Fact]
    public void Tui_WhenTargetCannotBeReplaced_ReturnsFailureAndLeavesConflict()
    {
        var before = File.ReadAllBytes(Target);
        var index = File.ReadAllBytes(Index);
        using (var locked = new FileStream(Target, FileMode.Open, FileAccess.Read, FileShare.Read))
        {
            var (code, output) = RunTui();
            Assert.Equal(1, code);
            Assert.Contains("自动接受失败", output);
            Assert.Contains(Name, output);
        }
        Assert.Equal(before, File.ReadAllBytes(Target));
        Assert.Equal(index, File.ReadAllBytes(Index));
        using var repo = new Repository(root);
        Assert.NotNull(repo.Index.Conflicts[Name]);
    }

    [Fact]
    public void Tui_WhenGitIndexIsLocked_ReportsFailureWithoutChangingTargetOrIndex()
    {
        var before = File.ReadAllBytes(Target);
        var index = File.ReadAllBytes(Index);
        using (var locked = new FileStream(Index + ".lock", FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None))
        {
            var (code, output) = RunTui();
            Assert.Equal(1, code);
            Assert.Contains("自动接受失败", output);
            Assert.Contains(Name, output);
        }
        Assert.Equal(before, File.ReadAllBytes(Target));
        Assert.Equal(index, File.ReadAllBytes(Index));
        using var repo = new Repository(root);
        Assert.NotNull(repo.Index.Conflicts[Name]);
    }

    [Fact]
    public void Tui_WhenDirectoryDeniesCreation_ReportsFailureAndLeavesConflict()
    {
        var before = File.ReadAllBytes(Target);
        var index = File.ReadAllBytes(Index);
        var directory = new DirectoryInfo(root);
        var original = directory.GetAccessControl(AccessControlSections.Access)
            .GetSecurityDescriptorSddlForm(AccessControlSections.Access);
        var acl = directory.GetAccessControl(AccessControlSections.Access);
        var sid = WindowsIdentity.GetCurrent().User!;
        acl.AddAccessRule(new FileSystemAccessRule(sid, FileSystemRights.CreateFiles,
            InheritanceFlags.None, PropagationFlags.None, AccessControlType.Deny));
        try
        {
            directory.SetAccessControl(acl);
            var (code, output) = RunTui();
            Assert.Equal(1, code);
            Assert.Contains("自动接受失败", output);
            Assert.Contains(Name, output);
        }
        finally
        {
            var restore = new DirectorySecurity();
            restore.SetSecurityDescriptorSddlForm(original, AccessControlSections.Access);
            directory.SetAccessControl(restore);
        }
        Assert.Equal(before, File.ReadAllBytes(Target));
        Assert.Equal(index, File.ReadAllBytes(Index));
        using var repo = new Repository(root);
        Assert.NotNull(repo.Index.Conflicts[Name]);
    }

    [Fact]
    public void AutoAccept_SuccessStagesTheirsAndResolvesConflict()
    {
        using var repo = new Repository(root);
        var sha = File.ReadAllText(Path.Combine(repo.Info.Path, "MERGE_HEAD"));
        var blob = (Blob)repo.Lookup<Commit>(sha)[Name].Target;
        using var stream = blob.GetContentStream();
        using var expected = new MemoryStream();
        stream.CopyTo(expected);
        Assert.Null(NumDesTools.ConflictResolver.ExcelConflictEntry.AutoAcceptTheirs(repo, root, Name));
        Assert.Equal(expected.ToArray(), File.ReadAllBytes(Target));
        using var reopened = new Repository(root);
        Assert.Null(reopened.Index.Conflicts[Name]);
        Assert.Equal(blob.Id, reopened.Index[Name].Id);
    }

    [Fact]
    public void AutoAccept_MissingMergeHeadReportsErrorWithoutTouchingFileOrIndex()
    {
        File.Delete(Path.Combine(root, ".git", "MERGE_HEAD"));
        var before = File.ReadAllBytes(Target);
        var index = File.ReadAllBytes(Index);
        using var repo = new Repository(root);
        var error = NumDesTools.ConflictResolver.ExcelConflictEntry.AutoAcceptTheirs(repo, root, Name);
        Assert.Contains("无法确定", error);
        Assert.Equal(before, File.ReadAllBytes(Target));
        Assert.Equal(index, File.ReadAllBytes(Index));
        Assert.NotNull(repo.Index.Conflicts[Name]);
    }

    private (int code, string output) RunTui()
    {
        using var writer = new StringWriter();
        var original = AnsiConsole.Console;
        try
        {
            AnsiConsole.Console = AnsiConsole.Create(new AnsiConsoleSettings
            {
                Ansi = AnsiSupport.No,
                ColorSystem = ColorSystemSupport.NoColors,
                Out = new AnsiConsoleOutput(writer),
            });
            var type = Assembly.Load("NumDesTools.Scanner").GetType("NumDesTools.Scanner.ConflictManagerTui")!;
            var code = (int)type.GetMethod("Run", BindingFlags.Public | BindingFlags.Static)!.Invoke(null, [new[] { "--git-root", root }])!;
            return (code, writer.ToString());
        }
        finally { AnsiConsole.Console = original; }
    }

    public void Dispose()
    {
        if (!Directory.Exists(root)) return;
        foreach (var file in Directory.EnumerateFiles(root, "*", SearchOption.AllDirectories))
            File.SetAttributes(file, FileAttributes.Normal);
        Directory.Delete(root, true);
    }
}
