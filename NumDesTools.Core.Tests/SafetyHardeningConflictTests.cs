using LibGit2Sharp;
using NumDesTools.ConflictResolver;
using NumDesTools.Scanner;
using OfficeOpenXml;

namespace NumDesTools.Tests;

public sealed class SafetyHardeningConflictTests : IDisposable
{
    private readonly string _root = Path.Combine(
        Path.GetTempPath(),
        "SafetyHardening-" + Guid.NewGuid().ToString("N")
    );

    public SafetyHardeningConflictTests()
    {
        Directory.CreateDirectory(_root);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools.Tests");
    }

    [Theory]
    [InlineData("ours")]
    [InlineData("theirs")]
    [InlineData("base")]
    public void DuplicateKeys_AreUnresolvedEvenAfterExplicitChoices(string side)
    {
        var ours = Workbook("ours.xlsx", ("1001", "A"));
        var theirs = Workbook("theirs.xlsx", ("1001", "B"));
        var ancestor = Workbook("base.xlsx", ("1001", "A"));
        Workbook(side + ".xlsx", ("1001", side == "theirs" ? "B" : "A"), ("1001", "duplicate"));
        var diff = ExcelConflictDiffer.Diff(ours, theirs, ancestor);
        foreach (var row in diff.Sheets.SelectMany(s => s.Rows))
            row.SetAllCells(ConflictChoice.Theirs);
        Assert.True(diff.HasUnresolved);
    }

    [Fact]
    public void DuplicateTheirs_RejectsApplyWithoutChangingTargetOrIndex()
    {
        var ours = Workbook("ours.xlsx", ("1001", "A"));
        var theirs = Workbook("theirs.xlsx", ("1001", "B"), ("1001", "C"));
        var ancestor = Workbook("base.xlsx", ("1001", "A"));
        var target = Workbook("target.xlsx", ("1001", "untouched"));
        Repository.Init(_root);
        using (var repo = new Repository(_root))
        {
            repo.Index.Add("target.xlsx");
            repo.Index.Write();
        }
        var bytes = File.ReadAllBytes(target);
        var index = File.ReadAllBytes(Path.Combine(_root, ".git", "index"));
        var diff = ExcelConflictDiffer.Diff(ours, theirs, ancestor);
        var error = Record.Exception(() => ConflictApplier.Apply(diff, target, gitAdd: true));
        Assert.Equal(bytes, File.ReadAllBytes(target));
        Assert.Equal(index, File.ReadAllBytes(Path.Combine(_root, ".git", "index")));
        Assert.IsType<InvalidOperationException>(error);
    }

    [Fact]
    public void DuplicateAddedSheet_IsUnresolvedBeforeCopyingWholeSheet()
    {
        var ours = Workbook("ours.xlsx", ("1001", "A"));
        var ancestor = Workbook("base.xlsx", ("1001", "A"));
        var theirs = Workbook("theirs.xlsx", ("1001", "A"));
        using (var pkg = new ExcelPackage(new FileInfo(theirs)))
        {
            var extra = pkg.Workbook.Worksheets.Add("Extra", pkg.Workbook.Worksheets["Sheet1"]);
            extra.Cells[6, 2].Value = "1001";
            extra.Cells[6, 3].Value = "duplicate";
            pkg.Save();
        }
        var diff = ExcelConflictDiffer.Diff(
            ours,
            theirs,
            ancestor,
            logicalFileName: "$config.xlsx"
        );
        Assert.True(diff.HasUnresolved);
        Assert.Throws<InvalidOperationException>(() => ConflictApplier.Apply(diff, ours, false));
    }

    [Theory]
    [InlineData("ours")]
    [InlineData("theirs")]
    [InlineData("base")]
    public void SemanticNoOp_DuplicateInputIsNeverSafe(string side)
    {
        var ours = Workbook("ours.xlsx", ("1001", "A"));
        var theirs = Workbook("theirs.xlsx", ("1001", "A"));
        var ancestor = Workbook("base.xlsx", ("1001", "A"));
        Workbook(side + ".xlsx", ("1001", "A"), ("1001", "A"));
        Assert.False(ExcelConflictDiffer.IsSemanticNoOp(ancestor, theirs, ours));
    }

    [Fact]
    public void MergeDriver_DuplicateKeysReturnsFailureWithoutWriting()
    {
        var ours = Workbook("ours.xlsx", ("1001", "A"));
        var theirs = Workbook("theirs.xlsx", ("1001", "B"), ("1001", "C"));
        var ancestor = Workbook("base.xlsx", ("1001", "A"));
        var bytes = File.ReadAllBytes(ours);
        var result = XlsxMergeDriver.Resolve(ancestor, ours, theirs);
        Assert.False(result.Success);
        Assert.NotEmpty(result.Conflicts);
        Assert.Equal(bytes, File.ReadAllBytes(ours));
    }

    [Fact]
    public void Apply_ChangedOursAfterDiffRejectsWithoutWritingOrStaging()
    {
        var ours = Workbook("ours.xlsx", ("1001", "A"));
        var theirs = Workbook("theirs.xlsx", ("1001", "B"));
        var ancestor = Workbook("base.xlsx", ("1001", "A"));
        var diff = ExcelConflictDiffer.Diff(ours, theirs, ancestor);
        Workbook("ours.xlsx", ("1001", "new-user-value"), ("2002", "new-row"));
        Repository.Init(_root);
        using (var repo = new Repository(_root))
        {
            repo.Index.Add("ours.xlsx");
            repo.Index.Write();
        }
        var bytes = File.ReadAllBytes(ours);
        var index = File.ReadAllBytes(Path.Combine(_root, ".git", "index"));
        var error = Record.Exception(() => ConflictApplier.Apply(diff, ours, true));
        Assert.Equal(bytes, File.ReadAllBytes(ours));
        Assert.Equal(index, File.ReadAllBytes(Path.Combine(_root, ".git", "index")));
        Assert.IsType<InvalidOperationException>(error);
    }

    [Fact]
    public void Apply_DifferentExistingTargetWithoutPreviewVersionRejects()
    {
        var ours = Workbook("ours.xlsx", ("1001", "A"));
        var theirs = Workbook("theirs.xlsx", ("1001", "A"));
        var target = Workbook("target.xlsx", ("1001", "untouched"));
        var diff = ExcelConflictDiffer.Diff(ours, theirs);
        var bytes = File.ReadAllBytes(target);
        var error = Record.Exception(() => ConflictApplier.Apply(diff, target, false));
        Assert.Equal(bytes, File.ReadAllBytes(target));
        Assert.IsType<InvalidOperationException>(error);
    }

    [Fact]
    public void Apply_SaveFailurePreservesExistingTargetAndIndex()
    {
        var ours = Workbook("ours.xlsx", ("1001", "A"));
        var theirs = Workbook("theirs.xlsx", ("1001", "A"));
        var target = Workbook("target.xlsx", ("1001", "untouched"));
        var diff = ExcelConflictDiffer.Diff(ours, theirs, targetPath: target);
        diff.SheetChanges.Add(
            new SheetChange { SheetName = "Sheet1", Decision = SheetDecision.Delete }
        );
        Repository.Init(_root);
        using (var repo = new Repository(_root))
        {
            repo.Index.Add("target.xlsx");
            repo.Index.Write();
        }
        var bytes = File.ReadAllBytes(target);
        var index = File.ReadAllBytes(Path.Combine(_root, ".git", "index"));
        var error = Record.Exception(() => ConflictApplier.Apply(diff, target, true));
        Assert.NotNull(error);
        Assert.True(File.Exists(target), "save failure must not delete the original target");
        Assert.Equal(bytes, File.ReadAllBytes(target));
        Assert.Equal(index, File.ReadAllBytes(Path.Combine(_root, ".git", "index")));
    }

    [Fact]
    public void AtomicPublication_RejectsTargetChangedDuringPreparation()
    {
        var target = Workbook("target.xlsx", ("1001", "original"));
        var newer = File.ReadAllBytes(Workbook("newer.xlsx", ("1001", "external-change")));
        var result = NumDesTools.XlsxEditor.AtomicFileWriter.Write(
            target,
            temp =>
            {
                File.WriteAllBytes(temp, File.ReadAllBytes(target));
                File.WriteAllBytes(target, newer);
            }
        );
        Assert.False(result.Succeeded);
        Assert.Equal(newer, File.ReadAllBytes(target));
    }

    [Fact]
    public void DuplicatePhysicalColumnB_IsBlockedEvenWithoutColumnAHeader()
    {
        var ours = Workbook("ours.xlsx", ("1001", "A"));
        var theirs = Workbook("theirs.xlsx", ("1001", "B"), ("1001", "C"));
        foreach (var path in new[] { ours, theirs })
        {
            using var pkg = new ExcelPackage(new FileInfo(path));
            pkg.Workbook.Worksheets[0].Cells[2, 1].Value = null;
            pkg.Save();
        }
        var diff = ExcelConflictDiffer.Diff(ours, theirs);
        foreach (var row in diff.Sheets.SelectMany(s => s.Rows))
            row.SetAllCells(ConflictChoice.Theirs);
        Assert.True(diff.HasUnresolved);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Apply_ExplicitOutputVersionRejectsLaterCreationOrEdit(bool targetExisted)
    {
        var ours = Workbook("ours.xlsx", ("1001", "A"));
        var theirs = Workbook("theirs.xlsx", ("1001", "B"));
        var ancestor = Workbook("base.xlsx", ("1001", "A"));
        var target = Path.Combine(_root, "target.xlsx");
        if (targetExisted)
            Workbook("target.xlsx", ("1001", "initial"));
        var diff = ExcelConflictDiffer.Diff(ours, theirs, ancestor, targetPath: target);
        Workbook("target.xlsx", ("1001", "external"), ("2002", "new-row"));
        var bytes = File.ReadAllBytes(target);
        Assert.Throws<InvalidOperationException>(() => ConflictApplier.Apply(diff, target, false));
        Assert.Equal(bytes, File.ReadAllBytes(target));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Apply_UnchangedExplicitOutputOrNewSaveAsSucceeds(bool targetExisted)
    {
        var ours = Workbook("ours.xlsx", ("1001", "A"));
        var theirs = Workbook("theirs.xlsx", ("1001", "B"));
        var ancestor = Workbook("base.xlsx", ("1001", "A"));
        var target = Path.Combine(_root, "target.xlsx");
        if (targetExisted)
            Workbook("target.xlsx", ("1001", "initial"));
        var diff = ExcelConflictDiffer.Diff(
            ours,
            theirs,
            ancestor,
            targetPath: targetExisted ? target : null
        );
        Assert.False(diff.HasUnresolved); // normal one-sided three-way preselection remains valid
        ConflictApplier.Apply(diff, target, false);
        using var pkg = new ExcelPackage(new FileInfo(target));
        Assert.Equal("B", pkg.Workbook.Worksheets[0].Cells[5, 3].Text);
    }

    [Fact]
    public void Apply_ChangedTheirsIsSourceFailureNotTargetFailure()
    {
        var ours = Workbook("ours.xlsx", ("1001", "A"));
        var theirs = Workbook("theirs.xlsx", ("1001", "B"));
        var ancestor = Workbook("base.xlsx", ("1001", "A"));
        var diff = ExcelConflictDiffer.Diff(ours, theirs, ancestor);
        Workbook("theirs.xlsx", ("1001", "C"));
        var bytes = File.ReadAllBytes(ours);
        var ex = Assert.Throws<InvalidOperationException>(() =>
            ConflictApplier.Apply(diff, ours, false)
        );
        Assert.Contains("来源", ex.Message);
        Assert.Equal(bytes, File.ReadAllBytes(ours));
    }

    [Fact]
    public void Diff_CapturesTargetBeforeReadingNotAfterComparison()
    {
        var ours = Workbook("ours.xlsx", ("1001", "changed"));
        var theirs = Workbook("theirs.xlsx", ("1001", "base"));
        var ancestor = Workbook("base.xlsx", ("1001", "base"));
        var target = Workbook("target.xlsx", ("1001", "initial"));
        Assert.Throws<InvalidOperationException>(() =>
            ExcelConflictDiffer.Diff(
                ours,
                theirs,
                ancestor,
                theirsHistoryProbe: (_, _, _, _) =>
                {
                    Workbook("target.xlsx", ("1001", "during-diff"));
                    return false;
                },
                targetPath: target
            )
        );
    }

    [Fact]
    public void Apply_KeyNormalizationCollisionRejectsPublication()
    {
        var ours = Workbook("ours.xlsx", ("1", "original"));
        var ancestor = Workbook("base.xlsx", ("1", "original"));
        var theirs = Workbook("theirs.xlsx", ("1", "original"), (" 1 ", "new"));
        var diff = ExcelConflictDiffer.Diff(ours, theirs, ancestor);
        var bytes = File.ReadAllBytes(ours);
        var error = Record.Exception(() => ConflictApplier.Apply(diff, ours, false));
        Assert.Equal(bytes, File.ReadAllBytes(ours));
        Assert.IsType<InvalidOperationException>(error);
    }

    [Fact]
    public void MergeDriver_UnsafeResultReturnsFailureInsteadOfThrowing()
    {
        var ours = Workbook("ours.xlsx", ("1", "original"));
        var ancestor = Workbook("base.xlsx", ("1", "original"));
        var theirs = Workbook("theirs.xlsx", ("1", "original"), (" 1 ", "new"));
        var bytes = File.ReadAllBytes(ours);
        var result = XlsxMergeDriver.Resolve(ancestor, ours, theirs);
        Assert.False(result.Success);
        Assert.NotEmpty(result.Conflicts);
        Assert.Equal(bytes, File.ReadAllBytes(ours));
    }

    [Theory]
    [InlineData(false, 0)]
    [InlineData(true, 1)]
    public void MergeDriver_RunReturnsRealExitCodeWithoutStaging(bool duplicate, int expectedExit)
    {
        var ours = Workbook("ours.xlsx", ("1001", "A"));
        var ancestor = Workbook("base.xlsx", ("1001", "A"));
        var theirs = duplicate
            ? Workbook("theirs.xlsx", ("1001", "B"), ("1001", "C"))
            : Workbook("theirs.xlsx", ("1001", "B"));
        var bytes = File.ReadAllBytes(ours);
        Assert.Equal(
            expectedExit,
            XlsxMergeDriver.Run(["--merge-driver", ancestor, ours, theirs, "SafetyHardening.xlsx"])
        );
        if (duplicate)
            Assert.Equal(bytes, File.ReadAllBytes(ours));
        else
        {
            using var pkg = new ExcelPackage(new FileInfo(ours));
            Assert.Equal("B", pkg.Workbook.Worksheets[0].Cells[5, 3].Text);
        }
    }

    [Fact]
    public void Apply_ChangedBaseAfterDiffRejectsWithoutWriting()
    {
        var ours = Workbook("ours.xlsx", ("1001", "A"));
        var theirs = Workbook("theirs.xlsx", ("1001", "B"));
        var ancestor = Workbook("base.xlsx", ("1001", "A"));
        var diff = ExcelConflictDiffer.Diff(ours, theirs, ancestor);
        Workbook("base.xlsx", ("1001", "new-base"), ("1001", "duplicate"));
        var bytes = File.ReadAllBytes(ours);
        var error = Record.Exception(() => ConflictApplier.Apply(diff, ours, false));
        Assert.Equal(bytes, File.ReadAllBytes(ours));
        Assert.IsType<InvalidOperationException>(error);
    }

    private string Workbook(string name, params (string Key, string Value)[] rows)
    {
        var path = Path.Combine(_root, name);
        using var pkg = new ExcelPackage();
        var sheet = pkg.Workbook.Worksheets.Add("Sheet1");
        sheet.Cells[2, 1].Value = "#note";
        sheet.Cells[2, 2].Value = "id";
        sheet.Cells[2, 3].Value = "value";
        sheet.Cells[3, 2].Value = "int";
        sheet.Cells[3, 3].Value = "string";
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
            Directory.Delete(_root, recursive: true);
        }
        catch (IOException) { }
    }
}
