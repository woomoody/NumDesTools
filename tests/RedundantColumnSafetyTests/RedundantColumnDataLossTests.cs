using NumDesTools;
using OfficeOpenXml;
using Xunit;

public class RedundantColumnDataLossTests
{
    private static string TestDir()
    {
        var dir = Path.Combine(Environment.GetEnvironmentVariable("TMPDIR")!, "redundant-data-" + Guid.NewGuid().ToString("N"), "Excels");
        Directory.CreateDirectory(dir);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        return dir;
    }

    [Theory]
    [InlineData("value", " ")]
    [InlineData("formula", " ")]
    [InlineData("style", " ")]
    [InlineData("comment", " ")]
    [InlineData("hyperlink", " ")]
    [InlineData("conditional-style", " ")]
    [InlineData("merged", " ")]
    [InlineData("threaded", " ")]
    [InlineData("column-style", " ")]
    [InlineData("value", null)]
    [InlineData("formula", null)]
    [InlineData("style", null)]
    public void AmbiguousColumnRejectsEntireFileIncludingEarlierChanges(string kind, string? header)
    {
        var dir = TestDir();
        var path = Path.Combine(dir, "unsafe.xlsx");
        using (var package = new ExcelPackage())
        {
            package.Workbook.Worksheets.Add("Chart1");
            var first = package.Workbook.Worksheets.Add("First");
            first.Cells[2, 1].Value = "#";
            first.Cells[2, 2].Value = "id";
            first.Column(2).Hidden = true;
            var sheet = package.Workbook.Worksheets.Add("Later");
            sheet.Cells[2, 1].Value = "#";
            sheet.Cells[2, 2].Value = "id";
            sheet.Cells[2, 3].Value = header;
            sheet.Cells[2, 4].Value = "other";
            if (kind == "value") sheet.Cells[5, 3].Value = "payload";
            if (kind == "formula") sheet.Cells[5, 3].Formula = "1+1";
            if (kind == "style") sheet.Cells[5, 3].Style.Numberformat.Format = "0.0000";
            if (kind == "comment") sheet.Cells[5, 3].AddComment("keep note", "tester");
            if (kind == "hyperlink") sheet.Cells[5, 3].Hyperlink = new Uri("https://example.invalid/");
            if (kind == "conditional-style") sheet.ConditionalFormatting.AddExpression(sheet.Cells[3, 3, 5, 3]).Formula = "TRUE";
            if (kind == "merged") sheet.Cells[3, 3, 5, 3].Merge = true;
            if (kind == "threaded")
            {
                var person = sheet.ThreadedComments.Persons.Add("tester");
                sheet.ThreadedComments.Add("C5").AddComment(person.Id, "keep thread");
            }
            if (kind == "column-style") sheet.Column(3).Style.Numberformat.Format = "0.0000";
            package.Workbook.View.ActiveTab = 1;
            package.SaveAs(new FileInfo(path));
        }
        var original = File.ReadAllBytes(path);
        var result = PubMetToExcelFunc.CheckColFromExcelMulti(path, false);
        Assert.Empty(result.Changes);
        var failure = Assert.Single(result.Failures);
        Assert.Equal(path, failure.File);
        Assert.Contains("Later", failure.Reason);
        Assert.Contains("C", failure.Reason);
        Assert.Contains(kind.Contains("style") ? "样式" : kind == "formula" ? "公式" : kind == "comment" || kind == "threaded" ? "批注" : kind == "hyperlink" ? "链接" : kind == "merged" ? "合并" : "内容", failure.Reason);
        Assert.Equal(0, result.UnchangedFiles);
        Assert.Equal(original, File.ReadAllBytes(path));
    }

    [Fact]
    public void MixedFilesRejectUnsafeAndDeleteEmptyColumnsInDescendingOrder()
    {
        var dir = TestDir();
        var good = Path.Combine(dir, "good.xlsx");
        var unsafeFile = Path.Combine(dir, "unsafe.xlsx");
        var clean = Path.Combine(dir, "clean.xlsx");
        using (var package = new ExcelPackage())
        {
            var ws = package.Workbook.Worksheets.Add("Data");
            ws.Cells[2, 1].Value = "#";
            ws.Cells[2, 2].Value = "id";
            ws.Cells[2, 3].Value = " ";
            ws.Cells[2, 4].Value = "middle";
            ws.Cells[3, 4].Value = "keep-middle";
            ws.Cells[2, 5].Value = " ";
            ws.Cells[2, 6].Value = "last";
            ws.Cells[3, 6].Value = "keep-last";
            package.SaveAs(new FileInfo(good));
        }
        using (var package = new ExcelPackage())
        {
            var ws = package.Workbook.Worksheets.Add("Data");
            ws.Cells[2, 1].Value = "#";
            ws.Cells[2, 2].Value = "id";
            ws.Cells[2, 3].Value = " ";
            ws.Cells[8, 3].Value = "do not delete";
            package.SaveAs(new FileInfo(unsafeFile));
        }
        using (var package = new ExcelPackage())
        {
            var ws = package.Workbook.Worksheets.Add("Data");
            ws.Cells[2, 1].Value = "#";
            ws.Cells[2, 2].Value = "id";
            package.SaveAs(new FileInfo(clean));
        }
        var unsafeBytes = File.ReadAllBytes(unsafeFile);
        var cleanBytes = File.ReadAllBytes(clean);
        var result = PubMetToExcelFunc.CheckColFromExcelMulti(good, false);
        Assert.Single(result.Failures);
        Assert.Equal(unsafeFile, result.Failures[0].File);
        Assert.Equal(1, result.UnchangedFiles);
        Assert.DoesNotContain(result.Changes, c => c.Item1 == unsafeFile);
        Assert.Equal(new[] {3, 5}, result.Changes.Where(c => c.Item1 == good && c.Item2.Contains("冗余列")).Select(c => c.Item4).OrderBy(c => c).ToArray());
        Assert.Equal(unsafeBytes, File.ReadAllBytes(unsafeFile));
        Assert.Equal(cleanBytes, File.ReadAllBytes(clean));
        using var saved = new ExcelPackage(new FileInfo(good));
        Assert.Equal("middle", saved.Workbook.Worksheets["Data"].Cells[2, 3].Value);
        Assert.Equal("keep-middle", saved.Workbook.Worksheets["Data"].Cells[3, 3].Value);
        Assert.Equal("last", saved.Workbook.Worksheets["Data"].Cells[2, 4].Value);
        Assert.Equal("keep-last", saved.Workbook.Worksheets["Data"].Cells[3, 4].Value);
    }
}
