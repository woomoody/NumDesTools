using NumDesTools;
using OfficeOpenXml;
using Xunit;

public class RedundantColumnBatchTests
{
    static string Workbook(string dir, string name, bool hidden)
    {
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        var path = Path.Combine(dir, name);
        using var package = new ExcelPackage();
        var sheet = package.Workbook.Worksheets.Add("Data");
        sheet.Cells[2, 1].Value = "#";
        sheet.Cells[2, 2].Value = "id";
        sheet.Column(2).Hidden = hidden;
        package.Workbook.Worksheets.Add("Other");
        package.SaveAs(new FileInfo(path));
        return path;
    }
    static string DirectoryForTest()
    {
        var dir = Path.Combine(Environment.GetEnvironmentVariable("TMPDIR")!, "redundant-" + Guid.NewGuid().ToString("N"), "Excels");
        Directory.CreateDirectory(dir);
        return dir;
    }
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void MixedBatchAndRepeatOnlyReportCommittedChanges(bool parallel)
    {
        var dir = DirectoryForTest();
        var good = Workbook(dir, "good.xlsx", true);
        var locked = Workbook(dir, "locked.xlsx", true);
        var clean = Workbook(dir, "clean.xlsx", false);
        var beforeLocked = File.ReadAllBytes(locked);
        var beforeClean = File.ReadAllBytes(clean);
        using var fileLock = new FileStream(locked, FileMode.Open, FileAccess.Read, FileShare.Read);
        var result = PubMetToExcelFunc.CheckColFromExcelMulti(good, parallel);
        Assert.Contains(result.Changes, c => c.Item1 == good && c.Item2.Contains("隐藏列"));
        Assert.DoesNotContain(result.Changes, c => c.Item1 == locked);
        Assert.Single(result.Failures);
        Assert.Equal(1, result.UnchangedFiles);
        Assert.Equal(locked, result.Failures[0].File);
        Assert.Equal(beforeLocked, File.ReadAllBytes(locked));
        Assert.Equal(beforeClean, File.ReadAllBytes(clean));
        using (var saved = new ExcelPackage(new FileInfo(good)))
            Assert.False(saved.Workbook.Worksheets["Data"].Column(2).Hidden);
        var repeat = PubMetToExcelFunc.CheckColFromExcelMulti(good, parallel);
        Assert.Empty(repeat.Changes);
        Assert.Single(repeat.Failures);
    }
    [Fact]
    public void DeletingChart1DoesNotSkipFollowingSheet()
    {
        var dir = DirectoryForTest();
        var path = Path.Combine(dir, "charts.xlsx");
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        using (var package = new ExcelPackage())
        {
            package.Workbook.Worksheets.Add("Chart1");
            var data = package.Workbook.Worksheets.Add("Data");
            data.Cells[2, 1].Value = "#";
            data.Cells[2, 2].Value = "id";
            data.Column(2).Hidden = true;
            package.Workbook.View.ActiveTab = 1;
            package.SaveAs(new FileInfo(path));
        }
        var result = PubMetToExcelFunc.CheckColFromExcelMulti(path, false);
        Assert.Empty(result.Failures);
        Assert.Contains(result.Changes, c => c.Item2.Contains("非法表"));
        Assert.Contains(result.Changes, c => c.Item2.Contains("隐藏列"));
        using var saved = new ExcelPackage(new FileInfo(path));
        Assert.Null(saved.Workbook.Worksheets["Chart1"]);
        Assert.False(saved.Workbook.Worksheets["Data"].Column(2).Hidden);
    }

    [Fact]
    public void DeletingActiveChartSelectsRemainingSheet()
    {
        var dir = DirectoryForTest();
        var path = Path.Combine(dir, "active-chart.xlsx");
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        using (var package = new ExcelPackage())
        {
            package.Workbook.Worksheets.Add("Chart1");
            var data = package.Workbook.Worksheets.Add("Data");
            data.Cells[2, 1].Value = "#";
            data.Cells[2, 2].Value = "id";
            package.Workbook.View.ActiveTab = 0;
            package.SaveAs(new FileInfo(path));
        }
        var result = PubMetToExcelFunc.CheckColFromExcelMulti(path, false);
        Assert.Empty(result.Failures);
        Assert.Single(result.Changes);
        using var saved = new ExcelPackage(new FileInfo(path));
        Assert.Null(saved.Workbook.Worksheets["Chart1"]);
        Assert.NotNull(saved.Workbook.Worksheets["Data"]);
        Assert.Equal(0, saved.Workbook.View.ActiveTab);
        Assert.True(saved.Workbook.Worksheets["Data"].View.TabSelected);
    }

    [Fact]
    public void FailureDeletingOnlyWorksheetDoesNotReportAnyChanges()
    {
        var dir = DirectoryForTest();
        var path = Path.Combine(dir, "only.xlsx");
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        using (var package = new ExcelPackage())
        {
            package.Workbook.Worksheets.Add("Chart1");
            package.SaveAs(new FileInfo(path));
        }
        var original = File.ReadAllBytes(path);
        var result = PubMetToExcelFunc.CheckColFromExcelMulti(path, false);
        Assert.Empty(result.Changes);
        Assert.Single(result.Failures);
        Assert.Contains("处理失败", result.Failures[0].Reason);
        Assert.Contains("唯一的工作表", result.Failures[0].Reason);
        Assert.Equal(original, File.ReadAllBytes(path));
    }

    [Fact]
    public void SpaceHeaderColumnIsRemovedAndFollowingDataPreserved()
    {
        var dir = DirectoryForTest();
        var path = Path.Combine(dir, "space.xlsx");
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        using (var package = new ExcelPackage())
        {
            var sheet = package.Workbook.Worksheets.Add("Data");
            sheet.Cells[2, 1].Value = "#";
            sheet.Cells[2, 2].Value = "id";
            sheet.Cells[2, 3].Value = " ";
            sheet.Cells[2, 4].Value = "value";
            sheet.Cells[3, 4].Value = "preserved";
            package.SaveAs(new FileInfo(path));
        }
        var result = PubMetToExcelFunc.CheckColFromExcelMulti(path, false);
        Assert.Empty(result.Failures);
        Assert.Contains(result.Changes, c => c.Item2.Contains("冗余列") && c.Item4 == 3);
        using var saved = new ExcelPackage(new FileInfo(path));
        Assert.Equal("value", saved.Workbook.Worksheets["Data"].Cells[2, 3].Value);
        Assert.Equal("preserved", saved.Workbook.Worksheets["Data"].Cells[3, 3].Value);
    }

    [Fact]
    public void AllFailedFilesProduceOnlyFailures()
    {
        var dir = DirectoryForTest();
        var one = Path.Combine(dir, "one.xlsx");
        var two = Path.Combine(dir, "two.xlsx");
        File.WriteAllText(one, "broken one");
        File.WriteAllText(two, "broken two");
        var beforeOne = File.ReadAllBytes(one);
        var beforeTwo = File.ReadAllBytes(two);
        var result = PubMetToExcelFunc.CheckColFromExcelMulti(one, true);
        Assert.Empty(result.Changes);
        Assert.Equal(2, result.Failures.Count);
        Assert.Contains(result.Failures, f => f.File == one && f.Reason.Contains("读取失败"));
        Assert.Contains(result.Failures, f => f.File == two && f.Reason.Contains("读取失败"));
        Assert.Equal(beforeOne, File.ReadAllBytes(one));
        Assert.Equal(beforeTwo, File.ReadAllBytes(two));
    }

    [Fact]
    public void NoChangesDoesNotWriteWorkbook()
    {
        var dir = DirectoryForTest();
        var path = Workbook(dir, "clean.xlsx", false);
        var original = File.ReadAllBytes(path);
        var result = PubMetToExcelFunc.CheckColFromExcelMulti(path, false);
        Assert.Empty(result.Changes);
        Assert.Empty(result.Failures);
        Assert.Equal(1, result.UnchangedFiles);
        Assert.Equal(original, File.ReadAllBytes(path));
    }

    [Fact]
    public void BadFileReadDoesNotMasqueradeAsAValidNoChange()
    {
        var dir = DirectoryForTest();
        var good = Workbook(dir, "good.xlsx", false);
        var broken = Path.Combine(dir, "broken.xlsx");
        File.WriteAllText(broken, "not a workbook");
        var bytes = File.ReadAllBytes(broken);
        var result = PubMetToExcelFunc.CheckColFromExcelMulti(good, false);
        Assert.Empty(result.Changes);
        Assert.Contains(result.Failures, f => f.File == broken && !string.IsNullOrWhiteSpace(f.Reason));
        Assert.Equal(bytes, File.ReadAllBytes(broken));
    }
}
