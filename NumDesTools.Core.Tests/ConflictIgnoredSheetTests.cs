using NumDesTools.ConflictResolver;
using NumDesTools.Scanner;
using OfficeOpenXml;

namespace NumDesTools.Tests;

public sealed class ConflictIgnoredSheetTests : IDisposable
{
    private readonly string _root = Path.Combine(Path.GetTempPath(), "IgnoredSheets-" + Guid.NewGuid().ToString("N"));

    public ConflictIgnoredSheetTests()
    {
        Directory.CreateDirectory(_root);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools.Tests");
    }

    [Fact]
    public void DollarWorkbook_IgnoresHashSheetDuplicatesAndKeepsOursOnApply()
    {
        var basePath = Workbook("base.xlsx", "base", "base note", true);
        var ours = Workbook("ours.xlsx", "base", "our note", true);
        var theirs = Workbook("theirs.xlsx", "theirs", "their note", true);
        var output = Path.Combine(_root, "out.xlsx");
        var diff = ExcelConflictDiffer.Diff(ours, theirs, basePath, true, "$config.xlsx");

        Assert.Empty(ExcelConflictDiffer.GetStructuralConflicts(ours));
        Assert.False(diff.HasUnsafeKeyConflicts);
        Assert.False(diff.HasUnresolved);
        Assert.DoesNotContain(diff.Sheets, sheet => sheet.SheetName.StartsWith('#'));
        Assert.DoesNotContain(diff.SheetChanges, sheet => sheet.SheetName.StartsWith('#'));
        ConflictApplier.Apply(diff, output, false);
        using var package = new ExcelPackage(new FileInfo(output));
        Assert.Equal("theirs", package.Workbook.Worksheets["Sheet1"]!.Cells[5, 3].Text);
        Assert.Equal("our note", package.Workbook.Worksheets["#note"]!.Cells[5, 3].Text);
        Assert.Equal("duplicate", package.Workbook.Worksheets["#note"]!.Cells[6, 2].Text);
    }

    [Theory]
    [InlineData(false, true)]
    [InlineData(true, false)]
    public void HashSheetPresence_KeepsOursWithoutCopyOrDelete(bool oursHasSheet, bool theirsHasSheet)
    {
        var ancestor = Workbook("base.xlsx", "same", "base", true);
        var ours = Workbook("ours.xlsx", "same", "ours", oursHasSheet);
        var theirs = Workbook("theirs.xlsx", "same", "theirs", theirsHasSheet);
        var diff = ExcelConflictDiffer.Diff(ours, theirs, ancestor, true, "$config.xlsx");
        var output = Path.Combine(_root, "out.xlsx");

        Assert.False(diff.HasUnresolved);
        Assert.DoesNotContain(diff.SheetChanges, sheet => sheet.SheetName.StartsWith('#'));
        ConflictApplier.Apply(diff, output, false);
        using var package = new ExcelPackage(new FileInfo(output));
        Assert.Equal(oursHasSheet, package.Workbook.Worksheets["#note"] != null);
    }

    [Fact]
    public void SemanticNoOp_IgnoresChangesInHashSheet()
    {
        var ancestor = Workbook("base.xlsx", "same", "base", true);
        var source = Workbook("source.xlsx", "same", "changed", true);
        var target = Workbook("target.xlsx", "same", "target", true);
        Assert.True(ExcelConflictDiffer.IsSemanticNoOp(ancestor, source, target));
    }

    [Fact]
    public void MergeDriver_KeepsOursHashSheetWhenTheirsModifiesIt()
    {
        var ancestor = Workbook("base.xlsx", "base", "base", true);
        var ours = Workbook("ours.xlsx", "base", "ours", true);
        var theirs = Workbook("theirs.xlsx", "changed", "theirs", true);
        var result = XlsxMergeDriver.Resolve(ancestor, ours, theirs, "$config.xlsx");
        Assert.True(result.Success, string.Join("; ", result.Conflicts));
        using var package = new ExcelPackage(new FileInfo(ours));
        Assert.Equal("changed", package.Workbook.Worksheets["Sheet1"]!.Cells[5, 3].Text);
        Assert.Equal("ours", package.Workbook.Worksheets["#note"]!.Cells[5, 3].Text);
    }

    private string Workbook(string name, string value, string note, bool hashSheet)
    {
        var path = Path.Combine(_root, name);
        using var package = new ExcelPackage();
        var sheet = package.Workbook.Worksheets.Add("Sheet1");
        sheet.Cells[2, 1].Value = "#comment";
        sheet.Cells[2, 2].Value = "id";
        sheet.Cells[2, 3].Value = "value";
        sheet.Cells[5, 2].Value = "1";
        sheet.Cells[5, 3].Value = value;
        if (hashSheet)
        {
            var ignored = package.Workbook.Worksheets.Add("#note");
            ignored.Cells[2, 2].Value = "id";
            ignored.Cells[2, 3].Value = "value";
            ignored.Cells[5, 2].Value = "duplicate";
            ignored.Cells[6, 2].Value = "duplicate";
            ignored.Cells[5, 3].Value = note;
        }
        package.SaveAs(new FileInfo(path));
        return path;
    }

    public void Dispose()
    {
        if (Directory.Exists(_root)) Directory.Delete(_root, true);
    }
}
