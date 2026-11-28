using System.Diagnostics;
using LibGit2Sharp;
using NumDesTools.ConflictResolver;
using NumDesTools.Scanner;
using OfficeOpenXml;

namespace NumDesTools.Tests;

public sealed class ConflictReviewFollowupTests : IDisposable
{
    private readonly string root = Path.Combine(Path.GetTempPath(), "ConflictReviewFollowup-" + Guid.NewGuid().ToString("N"));
    public ConflictReviewFollowupTests()
    {
        Directory.CreateDirectory(root);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools.Tests");
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void NewColumnAfterCaseVariantId_PreservesPhysicalKeyAndAllRows(bool useDriver)
    {
        var ancestor = Workbook("base.xlsx", "ID", false);
        var ours = Workbook("ours.xlsx", "ID", false);
        var theirs = Workbook("theirs.xlsx", "id", true);
        if (useDriver)
        {
            var merge = XlsxMergeDriver.Resolve(ancestor, ours, theirs, "config.xlsx");
            Assert.True(merge.Success, string.Join(";", merge.Conflicts));
        }
        else
        {
            var diff = ExcelConflictDiffer.Diff(ours, theirs, ancestor, true);
            Assert.False(diff.HasUnresolved);
            ConflictApplier.Apply(diff, ours, false);
        }
        using var result = new ExcelPackage(new FileInfo(ours));
        var s = result.Workbook.Worksheets["Sheet1"]!;
        Assert.Equal(new[] { "#comment", "ID", "extra", "value" }, Enumerable.Range(1, 4).Select(c => s.Cells[2,c].Text).ToArray());
        Assert.Equal(new[] { "comment1", "1", "extra1", "old1", "comment2", "2", "extra2", "old2" },
            Enumerable.Range(5, 2).SelectMany(r => Enumerable.Range(1, 4).Select(c => s.Cells[r,c].Text)).ToArray());
    }

    [Fact]
    public void MissingKeyHeader_RejectsApplyDriverAndSemanticStageWithoutChangingBytes()
    {
        var ancestor = MissingKeyWorkbook("base.xlsx");
        var ours = MissingKeyWorkbook("ours.xlsx");
        var theirs = MissingKeyWorkbook("theirs.xlsx");
        var before = File.ReadAllBytes(ours);
        var diff = ExcelConflictDiffer.Diff(ours, theirs, ancestor, true);
        Assert.True(diff.HasUnsafeKeyConflicts);
        Assert.NotEmpty(ExcelConflictDiffer.GetStructuralConflicts(ours));
        Assert.Throws<InvalidOperationException>(() => ConflictApplier.Apply(diff, ours, false));
        Assert.Equal(before, File.ReadAllBytes(ours));
        Assert.False(XlsxMergeDriver.Resolve(ancestor, ours, theirs, "config.xlsx").Success);
        Assert.Equal(before, File.ReadAllBytes(ours));
        var target = ConflictIndex(ancestor, ours, theirs);
        var workingBytes = File.ReadAllBytes(target);
        var indexPath = Path.Combine(root, ".git", "index");
        var indexBytes = File.ReadAllBytes(indexPath);
        Assert.False(ConflictApplier.TryResolveSemanticNoOp(root, "config.xlsx"));
        Assert.Equal(workingBytes, File.ReadAllBytes(target));
        Assert.Equal(indexBytes, File.ReadAllBytes(indexPath));
    }

    [Fact]
    public void WhitespaceOnlyKeyHeaderWithoutId_IsUnsafe()
    {
        var ancestor = Workbook("base.xlsx", "   ", false);
        var ours = Workbook("ours.xlsx", "   ", false);
        var theirs = Workbook("theirs.xlsx", "   ", false);
        var bytes = File.ReadAllBytes(ours);
        var diff = ExcelConflictDiffer.Diff(ours, theirs, ancestor, true);
        Assert.True(diff.HasUnsafeKeyConflicts);
        Assert.Throws<InvalidOperationException>(() => ConflictApplier.Apply(diff, ours, false));
        Assert.Equal(bytes, File.ReadAllBytes(ours));
    }

    [Theory]
    [InlineData("base")]
    [InlineData("ours")]
    [InlineData("theirs")]
    public void MissingKeyHeader_OnAnyInput_RejectsBeforeDirectApply(string badSide)
    {
        string Make(string side) => side == badSide ? MissingKeyWorkbook(side + ".xlsx") : Workbook(side + ".xlsx", "id", false);
        var ancestor = Make("base");
        var ours = Make("ours");
        var theirs = Make("theirs");
        var bytes = File.ReadAllBytes(ours);
        var diff = ExcelConflictDiffer.Diff(ours, theirs, ancestor, true);
        Assert.True(diff.HasUnsafeKeyConflicts);
        Assert.Throws<InvalidOperationException>(() => ConflictApplier.Apply(diff, ours, false));
        Assert.Equal(bytes, File.ReadAllBytes(ours));
    }

    [Fact]
    public void SemanticNoOp_MismatchedCrossVersionKeyHeadersDoesNotWriteOrStage()
    {
        var ancestor = Workbook("base.xlsx", "leftKey", false);
        var ours = Workbook("ours.xlsx", "rightKey", false);
        var theirs = Workbook("theirs.xlsx", "leftKey", false);
        Assert.True(ExcelConflictDiffer.Diff(ours, theirs, ancestor, true).HasUnsafeKeyConflicts);
        var target = ConflictIndex(ancestor, ours, theirs);
        var workingBytes = File.ReadAllBytes(target);
        var indexPath = Path.Combine(root, ".git", "index");
        var indexBytes = File.ReadAllBytes(indexPath);
        Assert.False(ConflictApplier.TryResolveSemanticNoOp(root, "config.xlsx"));
        Assert.Equal(workingBytes, File.ReadAllBytes(target));
        Assert.Equal(indexBytes, File.ReadAllBytes(indexPath));
    }

    [Fact]
    public void IgnoredHashSheetWithoutKey_IsRetainedFromOurs()
    {
        var ancestor = Workbook("base.xlsx", "id", false);
        var ours = Workbook("ours.xlsx", "id", false);
        var theirs = Workbook("theirs.xlsx", "id", true);
        foreach (var (file, text) in new[] { (ancestor, "base"), (ours, "ours"), (theirs, "theirs") })
        {
            using var p = new ExcelPackage(new FileInfo(file));
            var note = p.Workbook.Worksheets.Add("#note");
            note.Cells[2,3].Value = "value";
            note.Cells[5,3].Value = text;
            p.Save();
        }
        var diff = ExcelConflictDiffer.Diff(ours, theirs, ancestor, true, "$config.xlsx");
        Assert.False(diff.HasUnsafeKeyConflicts);
        Assert.False(diff.HasUnresolved);
        ConflictApplier.Apply(diff, ours, false);
        using var result = new ExcelPackage(new FileInfo(ours));
        Assert.Equal("ours", result.Workbook.Worksheets["#note"]!.Cells[5,3].Text);
        Assert.Equal(new[] { "1", "2" }, Enumerable.Range(5, 2).Select(r => result.Workbook.Worksheets["Sheet1"]!.Cells[r,2].Text).ToArray());
    }

    private string MissingKeyWorkbook(string name)
    {
        var path = Path.Combine(root, name);
        using var p = new ExcelPackage();
        var s = p.Workbook.Worksheets.Add("Sheet1");
        s.Cells[2,1].Value = "#comment";
        s.Cells[2,3].Value = "value";
        s.Cells[5,2].Value = "1"; s.Cells[5,3].Value = "first";
        s.Cells[6,2].Value = "2"; s.Cells[6,3].Value = "second";
        p.SaveAs(new FileInfo(path));
        return path;
    }

    private string ConflictIndex(string ancestor, string ours, string theirs)
    {
        Repository.Init(root);
        using var repo = new Repository(root);
        string Blob(string file) { using var stream = File.OpenRead(file); return repo.ObjectDatabase.CreateBlob(stream).Id.Sha; }
        using var process = Process.Start(new ProcessStartInfo("git", "update-index --index-info")
        {
            WorkingDirectory = root, UseShellExecute = false, CreateNoWindow = true,
            RedirectStandardInput = true, RedirectStandardError = true,
        })!;
        process.StandardInput.Write($"100644 {Blob(ancestor)} 1\tconfig.xlsx\n100644 {Blob(ours)} 2\tconfig.xlsx\n100644 {Blob(theirs)} 3\tconfig.xlsx\n");
        process.StandardInput.Close();
        var error = process.StandardError.ReadToEnd();
        process.WaitForExit();
        Assert.True(process.ExitCode == 0, error);
        var target = Path.Combine(root, "config.xlsx");
        File.Copy(ours, target);
        return target;
    }

    private string Workbook(string name, string keyHeader, bool extra)
    {
        var path = Path.Combine(root, name);
        using var p = new ExcelPackage();
        var s = p.Workbook.Worksheets.Add("Sheet1");
        s.Cells[2,1].Value = "#comment";
        s.Cells[2,2].Value = keyHeader;
        if (extra) s.Cells[2,3].Value = "extra";
        s.Cells[2,extra ? 4 : 3].Value = "value";
        for (var i = 1; i <= 2; i++)
        {
            var r = i + 4;
            s.Cells[r,1].Value = "comment" + i;
            s.Cells[r,2].Value = i.ToString();
            if (extra) s.Cells[r,3].Value = "extra" + i;
            s.Cells[r,extra ? 4 : 3].Value = "old" + i;
        }
        p.SaveAs(new FileInfo(path));
        return path;
    }

    public void Dispose()
    {
        if (!Directory.Exists(root)) return;
        foreach (var file in Directory.EnumerateFiles(root, "*", SearchOption.AllDirectories)) File.SetAttributes(file, FileAttributes.Normal);
        Directory.Delete(root, true);
    }
}
