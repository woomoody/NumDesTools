using NumDesTools.ConflictResolver;
using NumDesTools.Scanner;
using OfficeOpenXml;

namespace NumDesTools.Tests;

public sealed class ConflictSafetyRegressionTests : IDisposable
{
    private readonly string _root = Path.Combine(Path.GetTempPath(), "ConflictSafety-" + Guid.NewGuid().ToString("N"));
    public ConflictSafetyRegressionTests()
    {
        Directory.CreateDirectory(_root);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools.Tests");
    }

    [Fact]
    public void CaseOnlyIdHeaders_DoNotDeleteRowsOnDirectApply()
    {
        var ancestor = Workbook("base.xlsx", "ID", ("1", "old"), ("2", "keep"));
        var ours = Workbook("ours.xlsx", "ID", ("1", "old"), ("2", "keep"));
        var theirs = Workbook("theirs.xlsx", "id", ("2", "keep"), ("1", "new"));
        var diff = ExcelConflictDiffer.Diff(ours, theirs, ancestor, true);
        Assert.False(diff.HasUnresolved);
        ConflictApplier.Apply(diff, ours, false);
        using var result = new ExcelPackage(new FileInfo(ours));
        var sheet = result.Workbook.Worksheets["Sheet1"]!;
        Assert.Equal(6, sheet.Dimension.End.Row);
        Assert.Equal("1", sheet.Cells[5, 2].Text);
        Assert.Equal("new", sheet.Cells[5, 3].Text);
        Assert.Equal("2", sheet.Cells[6, 2].Text);
        Assert.Equal("keep", sheet.Cells[6, 3].Text);
    }

    [Fact]
    public void CaseOnlyNonIdKeyHeaders_DoNotDeleteRowsOnDirectApply()
    {
        var ancestor = Workbook("base.xlsx", "Key", ("1", "old"), ("2", "keep"));
        var ours = Workbook("ours.xlsx", "Key", ("1", "old"), ("2", "keep"));
        var theirs = Workbook("theirs.xlsx", "key", ("2", "keep"), ("1", "new"));
        var diff = ExcelConflictDiffer.Diff(ours, theirs, ancestor, true);
        Assert.False(diff.HasUnresolved);
        ConflictApplier.Apply(diff, ours, false);
        using var result = new ExcelPackage(new FileInfo(ours));
        var sheet = result.Workbook.Worksheets["Sheet1"]!;
        Assert.Equal(6, sheet.Dimension.End.Row);
        Assert.Equal(new[] { "1", "2" }, Enumerable.Range(5, 2).Select(r => sheet.Cells[r, 2].Text).ToArray());
        Assert.Equal(new[] { "new", "keep" }, Enumerable.Range(5, 2).Select(r => sheet.Cells[r, 3].Text).ToArray());
    }

    [Fact]
    public void DifferentPhysicalKeyHeaders_RejectInsteadOfTreatingThemAsDataColumns()
    {
        var ancestor = Workbook("base.xlsx", "leftKey", ("1", "old"));
        var ours = Workbook("ours.xlsx", "leftKey", ("1", "old"));
        var theirs = Workbook("theirs.xlsx", "rightKey", ("1", "new"));
        var before = File.ReadAllBytes(ours);
        var diff = ExcelConflictDiffer.Diff(ours, theirs, ancestor, true);
        Assert.True(diff.HasUnsafeKeyConflicts);
        Assert.Throws<InvalidOperationException>(() => ConflictApplier.Apply(diff, ours, false));
        Assert.Equal(before, File.ReadAllBytes(ours));
    }

    [Fact]
    public void CaseEquivalentPhysicalKeyAndOtherHeader_RejectsBeforeApply()
    {
        var ancestor = Workbook("base.xlsx", "key", ("1", "old"));
        var ours = Workbook("ours.xlsx", "key", ("1", "old"));
        var theirs = Workbook("theirs.xlsx", "key", ("1", "new"));
        using (var package = new ExcelPackage(new FileInfo(theirs)))
        {
            var sheet = package.Workbook.Worksheets["Sheet1"]!;
            sheet.Cells[2, 1].Value = "KEY";
            sheet.Cells[5, 1].Value = "other";
            package.Save();
        }
        var before = File.ReadAllBytes(ours);
        var diff = ExcelConflictDiffer.Diff(ours, theirs, ancestor, true);
        Assert.True(diff.HasUnsafeKeyConflicts);
        Assert.Throws<InvalidOperationException>(() => ConflictApplier.Apply(diff, ours, false));
        Assert.Equal(before, File.ReadAllBytes(ours));
        Assert.False(ExcelConflictDiffer.IsSemanticNoOp(ancestor, theirs, ours));
    }

    [Theory]
    [InlineData("base")]
    [InlineData("ours")]
    [InlineData("theirs")]
    public void AmbiguousIdHeaders_RejectApplyAndDriverWithoutChangingBytes(string unsafeSide)
    {
        var ancestor = unsafeSide == "base" ? AmbiguousWorkbook("base.xlsx") : Workbook("base.xlsx", "id", ("1", "first"), ("2", "second"));
        var ours = unsafeSide == "ours" ? AmbiguousWorkbook("ours.xlsx") : Workbook("ours.xlsx", "id", ("1", "first"), ("2", "second"));
        var theirs = unsafeSide == "theirs" ? AmbiguousWorkbook("theirs.xlsx") : Workbook("theirs.xlsx", "id", ("1", "first"), ("2", "second"));
        var before = File.ReadAllBytes(ours);
        var diff = ExcelConflictDiffer.Diff(ours, theirs, ancestor, true);
        Assert.True(diff.HasUnsafeKeyConflicts);
        Assert.Throws<InvalidOperationException>(() => ConflictApplier.Apply(diff, ours, false));
        Assert.Equal(before, File.ReadAllBytes(ours));
        Assert.False(ExcelConflictDiffer.IsSemanticNoOp(ancestor, theirs, ours));
        Assert.False(XlsxMergeDriver.Resolve(ancestor, ours, theirs, "table.xlsx").Success);
        Assert.Equal(before, File.ReadAllBytes(ours));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void DeleteVersusModify_RequiresDecisionAndRefusesAutomaticWrite(bool oursDeletes)
    {
        var ancestor = Workbook("base.xlsx", "id", ("1", "base"), ("2", "keep"));
        var ours = oursDeletes
            ? Workbook("ours.xlsx", "id", ("2", "keep"))
            : Workbook("ours.xlsx", "id", ("1", "modified"), ("2", "keep"));
        var theirs = oursDeletes
            ? Workbook("theirs.xlsx", "id", ("1", "modified"), ("2", "keep"))
            : Workbook("theirs.xlsx", "id", ("2", "keep"));
        var before = File.ReadAllBytes(ours);
        var diff = ExcelConflictDiffer.Diff(ours, theirs, ancestor, true);
        var row = diff.Sheets.Single().Rows.Single(r => r.RowKey == "1");
        Assert.False(row.IsResolved);
        Assert.False(row.RowChoiceOurs);
        Assert.False(row.RowChoiceTheirs);
        Assert.Contains("需", row.DiffTypeBadge);
        Assert.Throws<InvalidOperationException>(() => ConflictApplier.Apply(diff, ours, false));
        Assert.Equal(before, File.ReadAllBytes(ours));
        var driver = XlsxMergeDriver.Resolve(ancestor, ours, theirs, "table.xlsx");
        Assert.False(driver.Success);
        Assert.True(driver.ManualRows > 0);
        Assert.Contains(driver.Conflicts, conflict => conflict.Contains("1"));
        Assert.Equal(before, File.ReadAllBytes(ours));
        row.RowChoice = oursDeletes ? ConflictChoice.Theirs : ConflictChoice.Ours;
        ConflictApplier.Apply(diff, ours, false);
        using var package = new ExcelPackage(new FileInfo(ours));
        var sheet = package.Workbook.Worksheets["Sheet1"]!;
        Assert.Equal(6, sheet.Dimension.End.Row);
        Assert.Equal(new[] { "1", "2" }, Enumerable.Range(5, 2).Select(r => sheet.Cells[r, 2].Text).ToArray());
        Assert.Equal(new[] { "modified", "keep" }, Enumerable.Range(5, 2).Select(r => sheet.Cells[r, 3].Text).ToArray());
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void DeleteVersusUnchanged_AutomaticallyDeletesOnlyThatRow(bool oursDeletes)
    {
        var ancestor = Workbook("base.xlsx", "id", ("1", "base"), ("2", "keep"));
        var ours = oursDeletes ? Workbook("ours.xlsx", "id", ("2", "keep"))
            : Workbook("ours.xlsx", "id", ("1", "base"), ("2", "keep"));
        var theirs = oursDeletes ? Workbook("theirs.xlsx", "id", ("1", "base"), ("2", "keep"))
            : Workbook("theirs.xlsx", "id", ("2", "keep"));
        var result = XlsxMergeDriver.Resolve(ancestor, ours, theirs, "table.xlsx");
        Assert.True(result.Success, string.Join(";", result.Conflicts));
        using var package = new ExcelPackage(new FileInfo(ours));
        var sheet = package.Workbook.Worksheets["Sheet1"]!;
        Assert.Equal(5, sheet.Dimension.End.Row);
        Assert.Equal("2", sheet.Cells[5, 2].Text);
        Assert.Equal("keep", sheet.Cells[5, 3].Text);
    }

    private string AmbiguousWorkbook(string file)
    {
        var path = Path.Combine(_root, file);
        using var package = new ExcelPackage();
        var sheet = package.Workbook.Worksheets.Add("Sheet1");
        sheet.Cells[2, 1].Value = "id";
        sheet.Cells[2, 2].Value = "#comment";
        sheet.Cells[2, 3].Value = "ID";
        sheet.Cells[2, 4].Value = "value";
        sheet.Cells[5, 1].Value = "1"; sheet.Cells[5, 3].Value = "2"; sheet.Cells[5, 4].Value = "first";
        sheet.Cells[6, 1].Value = "2"; sheet.Cells[6, 3].Value = "1"; sheet.Cells[6, 4].Value = "second";
        package.SaveAs(new FileInfo(path));
        return path;
    }

    private string Workbook(string file, string header, params (string id, string value)[] rows)
    {
        var path = Path.Combine(_root, file);
        using var package = new ExcelPackage();
        var sheet = package.Workbook.Worksheets.Add("Sheet1");
        sheet.Cells[2, 2].Value = header;
        sheet.Cells[2, 3].Value = "value";
        for (var i = 0; i < rows.Length; i++)
        {
            sheet.Cells[5 + i, 2].Value = rows[i].id;
            sheet.Cells[5 + i, 3].Value = rows[i].value;
        }
        package.SaveAs(new FileInfo(path));
        return path;
    }

    public void Dispose() { if (Directory.Exists(_root)) Directory.Delete(_root, true); }
}
