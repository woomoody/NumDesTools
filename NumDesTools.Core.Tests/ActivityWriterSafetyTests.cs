using NumDesTools.Scanner;
using OfficeOpenXml;

namespace NumDesTools.Core.Tests;

public sealed class ActivityWriterSafetyTests : IDisposable
{
    private readonly string _root = Path.Combine(Path.GetTempPath(), nameof(ActivityWriterSafetyTests), Guid.NewGuid().ToString("N"));

    public ActivityWriterSafetyTests()
    {
        Directory.CreateDirectory(_root);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
    }

    private string Fixture()
    {
        var path = Path.Combine(_root, "table.xlsx");
        using var package = new ExcelPackage();
        var sheet = package.Workbook.Worksheets.Add("first");
        sheet.Cells[1, 1].Value = "#";
        sheet.Cells[2, 2].Value = "id";
        sheet.Cells[2, 3].Value = "value";
        sheet.Cells[5, 2].Value = "seed";
        sheet.Cells[5, 3].Value = "original";
        package.Workbook.Worksheets.Add("other").Cells[1, 1].Value = "untouched";
        package.SaveAs(new FileInfo(path));
        return path;
    }

    private static WriteOperation Op(string path, string id) => new()
    {
        ExcelFile = path, RefId = "seed", NewId = id,
        Overrides = new() { ["id"] = id },
    };

    [Fact]
    public void ExplicitMissingSheet_FailsWithoutChangingWorkbook()
    {
        var path = Fixture();
        var before = File.ReadAllBytes(path);
        var operation = Op(path, "new");
        operation.SheetName = "missing";
        var lines = new List<string>();
        ActivityWriter.Run(new() { Operations = [operation] }, new(), p => p.Save(), lines.Add);
        Assert.Contains(lines, line => line.Contains("[FAIL]"));
        Assert.Equal(before, File.ReadAllBytes(path));
        using var reopened = new ExcelPackage(new FileInfo(path));
        Assert.Equal("seed", Assert.IsType<string>(reopened.Workbook.Worksheets[0].Cells[5, 2].Value));
        Assert.Equal(5, reopened.Workbook.Worksheets[0].Dimension.End.Row);
        Assert.Equal("untouched", reopened.Workbook.Worksheets[1].Cells[1, 1].Value);
    }

    [Fact]
    public void FinalIdMustMatchRequestedNewId_BeforeSave()
    {
        var path = Fixture();
        var before = File.ReadAllBytes(path);
        var operation = Op(path, "desired");
        operation.Overrides["id"] = "different";
        var lines = new List<string>();
        ActivityWriter.Run(new() { Operations = [operation] }, new(), p => p.Save(), lines.Add);
        Assert.Contains(lines, line => line.Contains("[FAIL]"));
        Assert.Equal(before, File.ReadAllBytes(path));
        using var reopened = new ExcelPackage(new FileInfo(path));
        Assert.Equal(5, reopened.Workbook.Worksheets[0].Dimension.End.Row);
        Assert.Equal("seed", Assert.IsType<string>(reopened.Workbook.Worksheets[0].Cells[5, 2].Value));
    }

    [Fact]
    public void UnrepresentableNumericId_IsRejectedBeforeAnySave()
    {
        var path = Fixture();
        var before = File.ReadAllBytes(path);
        var operation = Op(path, "9007199254740993");
        operation.Overrides["id"] = 9007199254740993L;
        var lines = new List<string>();
        ActivityWriter.Run(new() { Operations = [operation] }, new(), p => p.Save(), lines.Add);
        Assert.Contains(lines, line => line.Contains("[FAIL]"));
        Assert.Equal(before, File.ReadAllBytes(path));
        using var reopened = new ExcelPackage(new FileInfo(path));
        Assert.Equal(5, reopened.Workbook.Worksheets[0].Dimension.End.Row);
        Assert.Equal("seed", Assert.IsType<string>(reopened.Workbook.Worksheets[0].Cells[5, 2].Value));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void UnknownField_FailsWithoutSaving(bool replacement)
    {
        var path = Fixture();
        var before = File.ReadAllBytes(path);
        var operation = Op(path, "new");
        if (replacement)
            operation.StringReplacements.Add(new() { Field = "absent", From = "x", To = "y" });
        else
            operation.Overrides["absent"] = "value";
        var lines = new List<string>();
        ActivityWriter.Run(new() { Operations = [operation] }, new(), p => p.Save(), lines.Add);
        Assert.Contains(lines, line => line.Contains("[FAIL]") && line.Contains("absent"));
        Assert.Equal(before, File.ReadAllBytes(path));
        using var reopened = new ExcelPackage(new FileInfo(path));
        Assert.Equal(5, reopened.Workbook.Worksheets[0].Dimension.End.Row);
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("  ")]
    public void MissingOrBlankNewId_IsRejectedWithoutWriting(string? newId)
    {
        var path = Fixture();
        var before = File.ReadAllBytes(path);
        var operation = Op(path, "actual");
        operation.NewId = newId!;
        operation.Overrides["id"] = newId;
        var result = ActivityWriter.Run(new() { Operations = [operation] }, new(), p => p.Save(), _ => { });
        Assert.False(result.IsSuccess);
        Assert.Equal(1, result.Failed);
        Assert.Equal(before, File.ReadAllBytes(path));
    }

    [Fact]
    public void SuccessFailureSuccess_ContinuesAndReturnsStructuredCounts()
    {
        var path = Fixture();
        var first = Op(path, "A");
        var bad = Op(path, "B");
        bad.RefId = "A";
        bad.Overrides["missing"] = "reject";
        var last = Op(path, "C");
        last.RefId = "A";
        var duplicate = Op(path, "C");
        duplicate.RefId = "no-such-reference";
        byte[]? afterFirst = null;
        var calls = 0;
        var result = ActivityWriter.Run(new() { Operations = [first, bad, last, duplicate] }, new(), p =>
        {
            if (calls++ == 1) Assert.Equal(afterFirst, File.ReadAllBytes(path));
            p.Save();
            if (calls == 1) afterFirst = File.ReadAllBytes(path);
        }, _ => { });
        Assert.False(result.IsSuccess);
        Assert.Equal(3, result.Succeeded);
        Assert.Equal(1, result.Failed);
        Assert.Equal(1, result.Skipped);
        Assert.Equal(2, calls);
        using var disk = new ExcelPackage(new FileInfo(path));
        Assert.Equal(new[] { "seed", "A", "C" }, Enumerable.Range(5, 3).Select(row => Assert.IsType<string>(disk.Workbook.Worksheets[0].Cells[row, 2].Value)));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void DefaultOrExplicitSheet_WritesOnlySelectedSheet(bool explicitSheet)
    {
        var path = Fixture();
        using (var p = new ExcelPackage(new FileInfo(path)))
        {
            var sheet = p.Workbook.Worksheets["other"];
            sheet.Cells[2, 2].Value = "id";
            sheet.Cells[2, 3].Value = "value";
            sheet.Cells[5, 2].Value = "seed";
            sheet.Cells[5, 3].Value = "other-value";
            p.Save();
        }
        var op = Op(path, "101");
        op.Overrides["id"] = explicitSheet ? 101L : "101";
        if (explicitSheet) op.SheetName = "other";
        var result = ActivityWriter.Run(new() { Operations = [op] }, new(), p => p.Save(), _ => { });
        Assert.True(result.IsSuccess);
        using var disk = new ExcelPackage(new FileInfo(path));
        var target = disk.Workbook.Worksheets[explicitSheet ? "other" : "first"];
        var untouched = disk.Workbook.Worksheets[explicitSheet ? "first" : "other"];
        Assert.Equal(6, target.Dimension.End.Row);
        Assert.Equal(5, untouched.Dimension.End.Row);
        if (explicitSheet) Assert.Equal(101d, Assert.IsType<double>(target.Cells[6, 2].Value));
        else Assert.Equal("101", Assert.IsType<string>(target.Cells[6, 2].Value));
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("  ")]
    public void FrozenWriterAcceptedOmittedOrBlankNewId_NewContractRejects(string? newId)
    {
        var oldPath = Fixture();
        var newPath = Path.Combine(_root, "candidate.xlsx");
        File.Copy(oldPath, newPath);
        var old = Op(oldPath, "new");
        old.NewId = newId!;
        var candidate = Op(newPath, "new");
        candidate.NewId = newId!;
        var bytes = File.ReadAllBytes(newPath);
        ActivityWriterPerformanceOracle.Run(new() { Operations = [old] });
        using (var disk = new ExcelPackage(new FileInfo(oldPath)))
            Assert.Equal("new", Assert.IsType<string>(disk.Workbook.Worksheets[0].Cells[6, 2].Value));
        var result = ActivityWriter.Run(new() { Operations = [candidate] }, new(), p => p.Save(), _ => { });
        Assert.Equal(1, result.Failed);
        Assert.Equal(bytes, File.ReadAllBytes(newPath));
    }

    [Fact]
    public void OmittedNewId_DeserializesToEmptyAndIsRejected()
    {
        var path = Fixture();
        var json = Newtonsoft.Json.JsonConvert.SerializeObject(new { excel_file = path, ref_id = "seed", overrides = new { id = "new" } });
        var operation = Newtonsoft.Json.JsonConvert.DeserializeObject<WriteOperation>(json)!;
        Assert.Equal("", operation.NewId);
        var before = File.ReadAllBytes(path);
        var result = ActivityWriter.Run(new() { Operations = [operation] }, new(), p => p.Save(), _ => { });
        Assert.False(result.IsSuccess);
        Assert.Equal(before, File.ReadAllBytes(path));
    }

    [Fact]
    public void WhitespaceSheet_IsExplicitAndCannotFallback()
    {
        var path = Fixture();
        var before = File.ReadAllBytes(path);
        var op = Op(path, "new");
        op.SheetName = " ";
        var result = ActivityWriter.Run(new() { Operations = [op] }, new(), p => p.Save(), _ => { });
        Assert.False(result.IsSuccess);
        Assert.Equal(before, File.ReadAllBytes(path));
    }

    public void Dispose() => Directory.Delete(_root, true);
}
