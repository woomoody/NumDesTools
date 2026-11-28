using System.Diagnostics;
using LibGit2Sharp;
using NumDesTools.ConflictResolver;
using OfficeOpenXml;

namespace NumDesTools.Tests;

public sealed class ConflictAutomaticSafetyTests : IDisposable
{
    private readonly string _root = Path.Combine(Path.GetTempPath(), "ConflictAutomatic-" + Guid.NewGuid().ToString("N"));
    public ConflictAutomaticSafetyTests()
    {
        Directory.CreateDirectory(_root);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools.Tests");
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void UnsafeInput_RefusesBatchAndSemanticStagingWithoutChangingFileOrIndex(bool ambiguous)
    {
        var ancestor = Workbook("base.xlsx", ambiguous, "base", true);
        var ours = Workbook("ours.xlsx", ambiguous, "modified", true);
        var theirs = Workbook("theirs.xlsx", ambiguous, "base", ambiguous);
        Repository.Init(_root);
        using (var repo = new Repository(_root))
        {
            string Blob(string path) { using var input = File.OpenRead(path); return repo.ObjectDatabase.CreateBlob(input).Id.Sha; }
            using var process = Process.Start(new ProcessStartInfo("git", "update-index --index-info")
            {
                WorkingDirectory = _root, UseShellExecute = false, CreateNoWindow = true,
                RedirectStandardInput = true, RedirectStandardError = true,
            })!;
            process.StandardInput.Write($"100644 {Blob(ancestor)} 1\tconfig.xlsx\n100644 {Blob(ours)} 2\tconfig.xlsx\n100644 {Blob(theirs)} 3\tconfig.xlsx\n");
            process.StandardInput.Close();
            var error = process.StandardError.ReadToEnd();
            process.WaitForExit();
            Assert.True(process.ExitCode == 0, error);
        }
        var target = Path.Combine(_root, "config.xlsx");
        File.Copy(ours, target);
        var bytes = File.ReadAllBytes(target);
        var indexPath = Path.Combine(_root, ".git", "index");
        var index = File.ReadAllBytes(indexPath);
        Assert.False(ConflictApplier.TryResolveSemanticNoOp(_root, "config.xlsx"));
        Assert.Equal(bytes, File.ReadAllBytes(target));
        Assert.Equal(index, File.ReadAllBytes(indexPath));
        var batch = ExcelConflictEntry.BatchAutoResolve(_root, ["config.xlsx"]);
        Assert.Contains("config.xlsx", batch.manual);
        Assert.Equal(bytes, File.ReadAllBytes(target));
        Assert.Equal(index, File.ReadAllBytes(indexPath));
        if (ambiguous)
        {
            using var repo = new Repository(_root);
            var tree = new TreeDefinition();
            tree.Add("config.xlsx", repo.Lookup<Blob>(repo.Index.Conflicts["config.xlsx"].Theirs.Id), Mode.NonExecutableFile);
            var signature = new Signature("fixture", "fixture@example.invalid", DateTimeOffset.UnixEpoch);
            var commit = repo.ObjectDatabase.CreateCommit(signature, signature, "fixture", repo.ObjectDatabase.CreateTree(tree), [], false);
            File.WriteAllText(Path.Combine(repo.Info.Path, "MERGE_HEAD"), commit.Id.Sha);
            ExcelConflictEntry.AutoAcceptTheirs(repo, _root, "config.xlsx");
            Assert.Equal(bytes, File.ReadAllBytes(target));
            Assert.Equal(index, File.ReadAllBytes(indexPath));
        }
        using var reopened = new ExcelPackage(new FileInfo(target));
        var sheet = reopened.Workbook.Worksheets["Sheet1"]!;
        Assert.Equal("1", sheet.Cells[5, 2].Text);
        Assert.Equal("modified", sheet.Cells[5, 3].Text);
    }

    [Fact]
    public void ConflictAdd_RejectsAmbiguousIdWithoutChangingIndex()
    {
        var target = Workbook("config.xlsx", false, "initial", true);
        Repository.Init(_root);
        using (var repo = new Repository(_root)) { repo.Index.Add("config.xlsx"); repo.Index.Write(); }
        using (var workbook = new ExcelPackage(new FileInfo(target)))
        {
            workbook.Workbook.Worksheets["Sheet1"]!.Cells[2, 4].Value = "ID";
            workbook.Workbook.Worksheets["Sheet1"]!.Cells[5, 4].Value = "2";
            workbook.Save();
        }
        var bytes = File.ReadAllBytes(target);
        var indexPath = Path.Combine(_root, ".git", "index");
        var index = File.ReadAllBytes(indexPath);
        var tui = System.Reflection.Assembly.Load("NumDesTools.Scanner").GetType("NumDesTools.Scanner.ConflictTui")!;
        tui.GetMethod("RunConflictAdd")!.Invoke(null, [new[] { "--conflict-add", _root }]);
        Assert.Equal(bytes, File.ReadAllBytes(target));
        Assert.Equal(index, File.ReadAllBytes(indexPath));
    }

    private string Workbook(string name, bool ambiguous, string value, bool hasRow)
    {
        var path = Path.Combine(_root, name);
        using var package = new ExcelPackage();
        var sheet = package.Workbook.Worksheets.Add("Sheet1");
        sheet.Cells[2, 2].Value = "id";
        sheet.Cells[2, 3].Value = "value";
        if (ambiguous) sheet.Cells[2, 4].Value = "ID";
        if (hasRow)
        {
            sheet.Cells[5, 2].Value = "1";
            sheet.Cells[5, 3].Value = value;
            if (ambiguous) sheet.Cells[5, 4].Value = "2";
        }
        package.SaveAs(new FileInfo(path));
        return path;
    }

    public void Dispose()
    {
        if (!Directory.Exists(_root)) return;
        foreach (var file in Directory.EnumerateFiles(_root, "*", SearchOption.AllDirectories))
            File.SetAttributes(file, FileAttributes.Normal);
        Directory.Delete(_root, true);
    }
}
