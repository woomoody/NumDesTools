using NumDesTools;
using OfficeOpenXml;
using OfficeOpenXml.Drawing.Chart;
using Xunit;
using Xunit.Abstractions;

public class RedundantColumnSparseReviewTests
{
    private readonly ITestOutputHelper output;
    public RedundantColumnSparseReviewTests(ITestOutputHelper output) => this.output = output;

    private static string DirectoryForTest()
    {
        var dir = Path.Combine(Environment.GetEnvironmentVariable("TMPDIR")!, "redundant-sparse-" + Guid.NewGuid().ToString("N"), "Excels");
        Directory.CreateDirectory(dir);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        return dir;
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SparseAndStyledEnumerationIsBoundedByStoredCells(bool styleBlock)
    {
        var path = Path.Combine(DirectoryForTest(), "probe.xlsx");
        using (var p = new ExcelPackage())
        {
            var s = p.Workbook.Worksheets.Add("Data");
            s.Cells[2, 1].Value = "#";
            s.Cells[2, 2].Value = "id";
            s.Cells[2, 20].Value = "far";
            s.Cells[200, 20].Value = "far value";
            if (styleBlock)
            {
                for (var c = 3; c <= 7; c++) s.Cells[2, c].Value = "field" + c;
                s.Cells[20, 3, 29, 7].Style.Numberformat.Format = "0.0000";
            }
            p.SaveAs(new FileInfo(path));
        }
        var original = File.ReadAllBytes(path);
        using (var p = new ExcelPackage(new FileInfo(path)))
        {
            var s = p.Workbook.Worksheets["Data"];
            var dimension = s.Dimension;
            int count = 0;
            foreach (var cell in s.Cells[dimension.Address]) count++;
            var expected = styleBlock ? 59 : 4;
            output.WriteLine($"styleBlock={styleBlock} dimension={dimension.Address} rectangle={dimension.Rows * dimension.Columns} sparse-visits={count}");
            Assert.Equal(expected, count);
        }
        var result = PubMetToExcelFunc.CheckColFromExcelMulti(path, false);
        Assert.Empty(result.Failures);
        Assert.Empty(result.Changes);
        Assert.Equal(1, result.UnchangedFiles);
        Assert.Equal(original, File.ReadAllBytes(path));
    }

    [Theory]
    [InlineData(20)]
    [InlineData(40)]
    public void ActualBatchDoesNotRecalculateDimensionForEveryColumn(int columns)
    {
        var path = Path.Combine(DirectoryForTest(), "dimensions.xlsx");
        using (var p = new ExcelPackage())
        {
            var sheet = p.Workbook.Worksheets.Add("Data");
            sheet.Cells[2, 1].Value = "#";
            for (var col = 2; col <= columns; col++) sheet.Cells[2, col].Value = "field" + col;
            sheet.Cells[200, columns].Style.Numberformat.Format = "0.0000";
            p.SaveAs(new FileInfo(path));
        }
        var original = File.ReadAllBytes(path);
        var field = typeof(PubMetToExcelFunc).Assembly.GetType("NumDesTools.RedundantColumnCleanup")!
            .GetField("PreflightDimensionReadForTest", System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Static)!;
        int reads = 0;
        field.SetValue(null, (Action)(() => reads++));
        try
        {
            var result = PubMetToExcelFunc.CheckColFromExcelMulti(path, false);
            Assert.Empty(result.Failures);
            Assert.Empty(result.Changes);
            Assert.Equal(original, File.ReadAllBytes(path));
            output.WriteLine($"columns={columns} preflight-loop-dimension-reads={reads}");
            Assert.InRange(reads, 1, 1);
        }
        finally { field.SetValue(null, null); }
    }

    [Theory]
    [InlineData("formula")]
    [InlineData("comment")]
    [InlineData("hyperlink")]
    [InlineData("column")]
    [InlineData("conditional")]
    [InlineData("merge")]
    public void UnsafeSparseColumnRejectsWholeFileEvenWithHiddenAndChartChanges(string kind)
    {
        var path = Path.Combine(DirectoryForTest(), "unsafe.xlsx");
        using (var p = new ExcelPackage())
        {
            p.Workbook.Worksheets.AddChart("Chart1", eChartType.ColumnClustered);
            var s = p.Workbook.Worksheets.Add("Data");
            s.Cells[2, 1].Value = "#";
            s.Cells[2, 2].Value = "id";
            s.Cells[2, 3].Value = " ";
            s.Cells[2, 4].Value = "other";
            s.Column(2).Hidden = true;
            if (kind == "formula") s.Cells[200, 3].Formula = "B3+B199";
            if (kind == "comment") s.Cells[200, 3].AddComment("note", "test");
            if (kind == "hyperlink") s.Cells[200, 3].Hyperlink = new Uri("https://example.invalid/");
            if (kind == "column") s.Column(3).Style.Numberformat.Format = "0.0000";
            if (kind == "conditional") s.ConditionalFormatting.AddExpression(s.Cells[1, 3, 1048576, 3]).Formula = "TRUE";
            if (kind == "merge") s.Cells[198, 3, 200, 3].Merge = true;
            p.Workbook.View.ActiveTab = 1;
            p.SaveAs(new FileInfo(path));
        }
        var before = File.ReadAllBytes(path);
        var result = PubMetToExcelFunc.CheckColFromExcelMulti(path, false);
        Assert.Empty(result.Changes);
        var failure = Assert.Single(result.Failures);
        Assert.Equal(path, failure.File);
        Assert.Contains("Data", failure.Reason);
        Assert.Contains("C2", failure.Reason);
        Assert.Equal(before, File.ReadAllBytes(path));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void FormulaElsewhereReferencingBlankCandidateMustNotBeSilentlyBroken(bool otherSheet)
    {
        var path = Path.Combine(DirectoryForTest(), "reference.xlsx");
        using (var p = new ExcelPackage())
        {
            var s = p.Workbook.Worksheets.Add("Data");
            s.Cells[2, 1].Value = "#";
            s.Cells[2, 2].Value = "id";
            s.Cells[2, 3].Value = " ";
            s.Cells[2, 4].Value = "amount";
            s.Cells[5, 4].Value = 123;
            if (otherSheet)
                p.Workbook.Worksheets.Add("Other").Cells[8, 2].Formula = "Data!C7+1";
            else
                s.Cells[8, 4].Formula = "C7+1";
            p.SaveAs(new FileInfo(path));
        }
        var before = File.ReadAllBytes(path);
        var result = PubMetToExcelFunc.CheckColFromExcelMulti(path, false);
        Assert.Empty(result.Changes);
        var failure = Assert.Single(result.Failures);
        Assert.Equal(path, failure.File);
        Assert.Equal(before, File.ReadAllBytes(path));
    }

    [Fact]
    public void EmbeddedChartReferencingBlankCandidateMustNotBeSilentlyBroken()
    {
        var path = Path.Combine(DirectoryForTest(), "chart-reference.xlsx");
        using (var p = new ExcelPackage())
        {
            var s = p.Workbook.Worksheets.Add("Data");
            s.Cells[2, 1].Value = "#";
            s.Cells[2, 2].Value = "id";
            s.Cells[2, 3].Value = " ";
            s.Cells[2, 4].Value = "amount";
            s.Cells[5, 2].Value = 1;
            s.Cells[6, 2].Value = 2;
            var chart = s.Drawings.AddChart("visual", eChartType.ColumnClustered);
            chart.Series.Add(s.Cells[5, 3, 6, 3], s.Cells[5, 2, 6, 2]);
            p.SaveAs(new FileInfo(path));
        }
        var before = File.ReadAllBytes(path);
        var result = PubMetToExcelFunc.CheckColFromExcelMulti(path, false);
        Assert.Empty(result.Changes);
        Assert.Single(result.Failures);
        Assert.Equal(before, File.ReadAllBytes(path));
    }

    [Fact]
    public void ChartPresentWithoutColumnDeletionStillAllowsUnhide()
    {
        var path = Path.Combine(DirectoryForTest(), "chart-unhide.xlsx");
        using (var p = new ExcelPackage())
        {
            var s = p.Workbook.Worksheets.Add("Data");
            s.Cells[2, 1].Value = "#";
            s.Cells[2, 2].Value = "id";
            s.Column(2).Hidden = true;
            s.Drawings.AddChart("visual", eChartType.ColumnClustered);
            p.SaveAs(new FileInfo(path));
        }
        var result = PubMetToExcelFunc.CheckColFromExcelMulti(path, false);
        Assert.Empty(result.Failures);
        Assert.Contains(result.Changes, c => c.Item2.Contains("隐藏列"));
        using var saved = new ExcelPackage(new FileInfo(path));
        Assert.False(saved.Workbook.Worksheets["Data"].Column(2).Hidden);
        Assert.Single(saved.Workbook.Worksheets["Data"].Drawings);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ExistingReferenceErrorIsComparedAtOriginalColumnAfterMultipleDeletions(bool addsReferenceError)
    {
        var path = Path.Combine(DirectoryForTest(), "existing-ref.xlsx");
        using (var p = new ExcelPackage())
        {
            var sheet = p.Workbook.Worksheets.Add("Data");
            sheet.Cells[2, 1].Value = "#";
            sheet.Cells[2, 2].Value = "id";
            sheet.Cells[2, 3].Value = " ";
            sheet.Cells[2, 4].Value = "middle";
            sheet.Cells[2, 5].Value = " ";
            sheet.Cells[2, 6].Value = "amount";
            sheet.Cells[8, 6].Formula = addsReferenceError ? "#REF!+C7" : "#REF!+B7";
            p.SaveAs(new FileInfo(path));
        }
        var before = File.ReadAllBytes(path);
        var result = PubMetToExcelFunc.CheckColFromExcelMulti(path, false);
        if (addsReferenceError)
        {
            Assert.Empty(result.Changes);
            Assert.Contains("#REF!", Assert.Single(result.Failures).Reason);
            Assert.Equal(before, File.ReadAllBytes(path));
        }
        else
        {
            Assert.Empty(result.Failures);
            Assert.Equal(2, result.Changes.Count);
            using var saved = new ExcelPackage(new FileInfo(path));
            Assert.Equal("#REF!+B7", saved.Workbook.Worksheets["Data"].Cells[8, 4].Formula);
        }
    }

    [Fact]
    public void NonemptyStyledHeaderAndFormulaRemainOnSuccessfulOtherColumnCleanup()
    {
        var path = Path.Combine(DirectoryForTest(), "valid.xlsx");
        using (var p = new ExcelPackage())
        {
            var s = p.Workbook.Worksheets.Add("Data");
            s.Cells[2, 1].Value = "#";
            s.Cells[2, 2].Value = "id";
            s.Cells[2, 3].Value = " ";
            s.Cells[2, 4].Value = "amount";
            s.Cells[2, 4].Style.Font.Bold = true;
            s.Cells[5, 4].Formula = "B3+B4";
            p.SaveAs(new FileInfo(path));
        }
        var result = PubMetToExcelFunc.CheckColFromExcelMulti(path, false);
        Assert.Empty(result.Failures);
        Assert.Contains(result.Changes, c => c.Item4 == 3 && c.Item2.Contains("冗余列"));
        using var saved = new ExcelPackage(new FileInfo(path));
        var sheet = saved.Workbook.Worksheets["Data"];
        Assert.Equal("amount", sheet.Cells[2, 3].Value);
        Assert.True(sheet.Cells[2, 3].Style.Font.Bold);
        Assert.Equal("B3+B4", sheet.Cells[5, 3].Formula);
    }
}
