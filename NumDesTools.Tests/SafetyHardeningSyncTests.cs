using System.Diagnostics;
using System.Reflection;
using LibGit2Sharp;
using NumDesTools.ConflictResolver;
using NumDesTools.Sync;
using OfficeOpenXml;

namespace NumDesTools.Tests;

public sealed class SafetyHardeningSyncTests : IDisposable
{
    private readonly string _root = Path.Combine(
        Path.GetTempPath(),
        "SafetyHardeningSync-" + Guid.NewGuid().ToString("N")
    );

    public SafetyHardeningSyncTests()
    {
        Directory.CreateDirectory(_root);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools.Tests");
    }

    [Theory]
    [InlineData(true, true)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    [InlineData(false, false)]
    public void RowSync_DuplicateKeysRejectBeforePreviewOrMutation(
        bool sourceDuplicate,
        bool preview
    )
    {
        var source = Workbook(
            "source.xlsx",
            ("1001", "删除"),
            (sourceDuplicate ? "1001" : "1002", "删除")
        );
        var target = Workbook(
            "target.xlsx",
            ("1001", "keep"),
            (sourceDuplicate ? "1002" : "1001", "neighbour")
        );
        using var src = new ExcelPackage(new FileInfo(source));
        using var dst = new ExcelPackage(new FileInfo(target));
        src.Workbook.Worksheets[0].Cells[5, 1].Value = "删除";
        src.Workbook.Worksheets[0].Cells[6, 1].Value = "删除";
        var bytes = File.ReadAllBytes(target);
        var before = dst.Workbook.Worksheets[0].Cells[5, 2, 6, 3].Value;
        var error = Record.Exception(() =>
            XlsxCrossSync.ExecuteSync(
                src.Workbook.Worksheets[0],
                dst.Workbook.Worksheets[0],
                "id",
                6,
                ["value"],
                preview
            )
        );
        Assert.IsType<InvalidOperationException>(error);
        Assert.Equal(before, dst.Workbook.Worksheets[0].Cells[5, 2, 6, 3].Value);
        Assert.Equal(bytes, File.ReadAllBytes(target));
    }

    [Theory]
    [InlineData("CountMatchingRows", true)]
    [InlineData("CountMatchingRows", false)]
    [InlineData("ApplyColumnSync", true)]
    [InlineData("ApplyColumnSync", false)]
    public void ColumnSync_DuplicateKeysRejectBeforePreviewOrMutation(
        string method,
        bool sourceDuplicate
    )
    {
        var source = Workbook(
            "source.xlsx",
            ("1001", "one"),
            (sourceDuplicate ? "1001" : "1002", "two")
        );
        var target = Workbook(
            "target.xlsx",
            ("1001", "keep"),
            (sourceDuplicate ? "1002" : "1001", "neighbour")
        );
        using var src = new ExcelPackage(new FileInfo(source));
        using var dst = new ExcelPackage(new FileInfo(target));
        var sourceSheet = src.Workbook.Worksheets[0];
        var targetSheet = dst.Workbook.Worksheets[0];
        var invoke = typeof(XlsxCrossSync).GetMethod(
            method,
            BindingFlags.Static | BindingFlags.NonPublic
        )!;
        object[] args =
            method == "CountMatchingRows"
                ? [sourceSheet, targetSheet, 2, 2]
                : [sourceSheet, targetSheet, new List<int> { 3 }, new List<string> { "value" }];
        var error = Record.Exception(() => invoke.Invoke(null, args));
        Assert.IsType<InvalidOperationException>(
            Assert.IsType<TargetInvocationException>(error).InnerException
        );
        Assert.Equal(3, targetSheet.Dimension.End.Column);
    }

    [Fact]
    public void BatchAutoResolve_CapturesRealOutputBeforeDiff()
    {
        var target = ConflictFixture(duplicate: false);
        var result = ExcelConflictEntry.BatchAutoResolve(_root, ["config.xlsx"]);
        Assert.Empty(result.errors);
        Assert.Empty(result.manual);
        using var pkg = new ExcelPackage(new FileInfo(target));
        Assert.Equal("B", pkg.Workbook.Worksheets[0].Cells[5, 3].Text);
        using var repo = new Repository(_root);
        Assert.Empty(repo.Index.Conflicts);
    }

    [Fact]
    public void BatchAutoResolve_DuplicateRejectsWithoutChangingTargetOrIndex()
    {
        var target = ConflictFixture(duplicate: true);
        var bytes = File.ReadAllBytes(target);
        var index = File.ReadAllBytes(Path.Combine(_root, ".git", "index"));
        var result = ExcelConflictEntry.BatchAutoResolve(_root, ["config.xlsx"]);
        Assert.Contains("config.xlsx", result.manual);
        Assert.Equal(bytes, File.ReadAllBytes(target));
        Assert.Equal(index, File.ReadAllBytes(Path.Combine(_root, ".git", "index")));
    }

    [Fact]
    public void BatchAutoResolve_ChangedTargetAfterDiffRejectsWithoutStaging()
    {
        var target = ConflictFixture(duplicate: false);
        byte[]? changed = null;
        var index = File.ReadAllBytes(Path.Combine(_root, ".git", "index"));
        var result = ExcelConflictEntry.BatchAutoResolve(
            _root,
            ["config.xlsx"],
            new InlineProgress(p =>
            {
                if (p.file != "config.xlsx")
                    return;
                Workbook("config.xlsx", ("1001", "external"), ("2002", "new-row"));
                changed = File.ReadAllBytes(target);
            })
        );
        Assert.Contains("config.xlsx", result.manual);
        Assert.NotNull(changed);
        Assert.Equal(changed, File.ReadAllBytes(target));
        Assert.Equal(index, File.ReadAllBytes(Path.Combine(_root, ".git", "index")));
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    [InlineData(true, true)]
    public void FileSync_ChangedAfterPreviewRejectsWithoutWriting(bool reverse, bool changeSource)
    {
        var source = Workbook("source.xlsx", ("1001", "new"));
        var target = Workbook("target.xlsx", ("1001", "old"));
        if (reverse)
        {
            using var pkg = new ExcelPackage(new FileInfo(source));
            pkg.Workbook.Worksheets[0].Cells[2, 4].Value = "extra";
            pkg.Workbook.Worksheets[0].Cells[5, 4].Value = "extra-value";
            pkg.Save();
        }
        byte[]? expected = null;
        var method = typeof(XlsxCrossSync).GetMethod(
            "ExecuteAutoSync",
            BindingFlags.Static | BindingFlags.NonPublic
        )!;
        var scope = Activator.CreateInstance(method.GetParameters()[3].ParameterType);
        Func<string, bool> confirm = _ =>
        {
            Workbook(
                changeSource ? "source.xlsx" : "target.xlsx",
                ("1001", "external"),
                ("2002", "new-row")
            );
            expected = File.ReadAllBytes(target);
            return true;
        };
        var error = Record.Exception(() =>
            method.Invoke(
                null,
                [source, target, reverse, scope, confirm, (Action<string>)(_ => { })]
            )
        );
        Assert.NotNull(expected);
        Assert.Equal(expected, File.ReadAllBytes(target));
        Assert.IsType<InvalidOperationException>(
            Assert.IsType<TargetInvocationException>(error).InnerException
        );
    }

    [Fact]
    public void FinishGitAdd_WithoutPreviewEvidenceMustNotStageConflict()
    {
        var target = ConflictFixture(duplicate: false);
        Workbook("config.xlsx", ("1001", "external"), ("1001", "duplicate"));
        var bytes = File.ReadAllBytes(target);
        var index = File.ReadAllBytes(Path.Combine(_root, ".git", "index"));
        ExcelConflictEntry.FinishGitAdd(_root, "config.xlsx");
        Assert.Equal(bytes, File.ReadAllBytes(target));
        Assert.Equal(index, File.ReadAllBytes(Path.Combine(_root, ".git", "index")));
    }

    [Fact]
    public void AutoAcceptTheirs_DuplicateInputMustNotOverwriteOrStage()
    {
        var target = ConflictFixture(duplicate: true);
        using var repo = new Repository(_root);
        var definition = new TreeDefinition();
        definition.Add(
            "config.xlsx",
            repo.Lookup<Blob>(repo.Index.Conflicts["config.xlsx"].Theirs.Id),
            Mode.NonExecutableFile
        );
        var tree = repo.ObjectDatabase.CreateTree(definition);
        var signature = new Signature(
            "fixture",
            "fixture@example.invalid",
            DateTimeOffset.UnixEpoch
        );
        var commit = repo.ObjectDatabase.CreateCommit(
            signature,
            signature,
            "fixture",
            tree,
            [],
            false
        );
        File.WriteAllText(Path.Combine(repo.Info.Path, "MERGE_HEAD"), commit.Id.Sha);
        var bytes = File.ReadAllBytes(target);
        var index = File.ReadAllBytes(Path.Combine(_root, ".git", "index"));
        ExcelConflictEntry.AutoAcceptTheirs(repo, _root, "config.xlsx");
        Assert.Equal(bytes, File.ReadAllBytes(target));
        Assert.Equal(index, File.ReadAllBytes(Path.Combine(_root, ".git", "index")));
    }

    [Fact]
    public void ConflictAdd_DuplicateWorkingFileDoesNotReachIndex()
    {
        var target = Workbook("config.xlsx", ("1001", "initial"));
        Repository.Init(_root);
        using (var repo = new Repository(_root))
        {
            repo.Index.Add("config.xlsx");
            repo.Index.Write();
        }
        Workbook("config.xlsx", ("1001", "duplicate-A"), ("1001", "duplicate-B"));
        var bytes = File.ReadAllBytes(target);
        var index = File.ReadAllBytes(Path.Combine(_root, ".git", "index"));
        var tui = Assembly.Load("NumDesTools.Scanner").GetType("NumDesTools.Scanner.ConflictTui")!;
        tui.GetMethod("RunConflictAdd")!.Invoke(null, [new[] { "--conflict-add", _root }]);
        Assert.Equal(bytes, File.ReadAllBytes(target));
        Assert.Equal(index, File.ReadAllBytes(Path.Combine(_root, ".git", "index")));
    }

    [Fact]
    public void TuiNoDiff_ChangedTargetCannotFallThroughToStaging()
    {
        var ours = Workbook("ours.xlsx", ("1001", "A"));
        var theirs = Workbook("theirs.xlsx", ("1001", "A"));
        var target = Workbook("target.xlsx", ("1001", "A"));
        var diff = ExcelConflictDiffer.Diff(ours, theirs, targetPath: target);
        Assert.False(diff.HasChanges);
        Repository.Init(_root);
        using (var repo = new Repository(_root))
        {
            repo.Index.Add("target.xlsx");
            repo.Index.Write();
        }
        Workbook("target.xlsx", ("1001", "external"), ("2002", "new-row"));
        var bytes = File.ReadAllBytes(target);
        var index = File.ReadAllBytes(Path.Combine(_root, ".git", "index"));
        var tui = Assembly.Load("NumDesTools.Scanner").GetType("NumDesTools.Scanner.ConflictTui")!;
        var resolve = tui.GetMethods(BindingFlags.Static | BindingFlags.NonPublic)
            .Single(m =>
                m.Name == "ResolveInteractive"
                && m.GetParameters()[0].ParameterType == typeof(FileDiff)
            );
        var error = Assert.Throws<TargetInvocationException>(() =>
            resolve.Invoke(null, [diff, target, true, null, null])
        );
        Assert.IsType<InvalidOperationException>(error.InnerException);
        Assert.Equal(bytes, File.ReadAllBytes(target));
        Assert.Equal(index, File.ReadAllBytes(Path.Combine(_root, ".git", "index")));
    }

    private sealed class InlineProgress(Action<(int done, int total, string file)> report)
        : IProgress<(int done, int total, string file)>
    {
        public void Report((int done, int total, string file) value) => report(value);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SemanticNoOp_StagesOnlyStructurallySafeInputs(bool duplicate)
    {
        var target = ConflictFixture(duplicate, sameSides: true);
        var bytes = File.ReadAllBytes(target);
        var index = File.ReadAllBytes(Path.Combine(_root, ".git", "index"));
        Assert.Equal(!duplicate, ConflictApplier.TryResolveSemanticNoOp(_root, "config.xlsx"));
        Assert.Equal(bytes, File.ReadAllBytes(target));
        if (duplicate)
            Assert.Equal(index, File.ReadAllBytes(Path.Combine(_root, ".git", "index")));
        using var repo = new Repository(_root);
        Assert.Equal(duplicate, repo.Index.Conflicts.Any());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void FileSync_UnchangedPreviewPublishesExpectedWorkbook(bool reverse)
    {
        var source = Workbook("source.xlsx", ("1001", "new"));
        var target = Workbook("target.xlsx", ("1001", "old"));
        if (reverse)
        {
            using var sourcePkg = new ExcelPackage(new FileInfo(source));
            sourcePkg.Workbook.Worksheets[0].Cells[2, 4].Value = "extra";
            sourcePkg.Workbook.Worksheets[0].Cells[5, 4].Value = "extra-value";
            sourcePkg.Save();
        }
        var method = typeof(XlsxCrossSync).GetMethod(
            "ExecuteAutoSync",
            BindingFlags.Static | BindingFlags.NonPublic
        )!;
        var scope = Activator.CreateInstance(method.GetParameters()[3].ParameterType);
        method.Invoke(
            null,
            [
                source,
                target,
                reverse,
                scope,
                (Func<string, bool>)(_ => true),
                (Action<string>)(_ => { }),
            ]
        );
        using var pkg = new ExcelPackage(new FileInfo(target));
        Assert.Equal(
            reverse ? "extra-value" : "new",
            pkg.Workbook.Worksheets[0].Cells[5, reverse ? 4 : 3].Text
        );
    }

    private string ConflictFixture(bool duplicate, bool sameSides = false)
    {
        var ancestor = Workbook("base.xlsx", ("1001", "A"));
        var ours = Workbook("ours.xlsx", ("1001", sameSides ? "B" : "A"));
        var theirs = duplicate
            ? Workbook("theirs.xlsx", ("1001", "B"), ("1001", sameSides ? "B" : "C"))
            : Workbook("theirs.xlsx", ("1001", "B"));
        Repository.Init(_root);
        using var repo = new Repository(_root);
        string Blob(string path)
        {
            using var stream = File.OpenRead(path);
            return repo.ObjectDatabase.CreateBlob(stream).Id.Sha;
        }
        using var proc = Process.Start(
            new ProcessStartInfo("git", "update-index --index-info")
            {
                WorkingDirectory = _root,
                UseShellExecute = false,
                CreateNoWindow = true,
                RedirectStandardInput = true,
                RedirectStandardError = true,
            }
        )!;
        proc.StandardInput.Write(
            $"100644 {Blob(ancestor)} 1\tconfig.xlsx\n100644 {Blob(ours)} 2\tconfig.xlsx\n100644 {Blob(theirs)} 3\tconfig.xlsx\n"
        );
        proc.StandardInput.Close();
        var error = proc.StandardError.ReadToEnd();
        proc.WaitForExit();
        Assert.True(proc.ExitCode == 0, error);
        var target = Path.Combine(_root, "config.xlsx");
        File.Copy(ours, target);
        return target;
    }

    private string Workbook(string name, params (string Key, string Value)[] rows)
    {
        var path = Path.Combine(_root, name);
        using var pkg = new ExcelPackage();
        var sheet = pkg.Workbook.Worksheets.Add("Sheet1");
        sheet.Cells[2, 1].Value = "#note";
        sheet.Cells[2, 2].Value = "id";
        sheet.Cells[2, 3].Value = "value";
        for (var i = 0; i < rows.Length; i++)
        {
            sheet.Cells[i + 5, 2].Value = rows[i].Key;
            sheet.Cells[i + 5, 3].Value = rows[i].Value;
        }
        pkg.SaveAs(new FileInfo(path));
        return path;
    }

    public void Dispose()
    {
        try
        {
            foreach (var file in Directory.EnumerateFiles(_root, "*", SearchOption.AllDirectories))
                File.SetAttributes(file, FileAttributes.Normal);
            Directory.Delete(_root, true);
        }
        catch (IOException) { }
    }
}
