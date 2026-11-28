using NumDesTools;
using OfficeOpenXml;
using Xunit;

public class RedundantColumnSafetyTests
{
    [Fact]
    public void FailedSaveMustNotReportChangesAsSuccessful()
    {
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        var dir = Path.Combine(Environment.GetEnvironmentVariable("TMPDIR")!, "redundant-" + Guid.NewGuid().ToString("N"), "Excels");
        Directory.CreateDirectory(dir);
        var path = Path.Combine(dir, "locked.xlsx");
        using (var package = new ExcelPackage())
        {
            var sheet = package.Workbook.Worksheets.Add("Data");
            sheet.Cells[2, 1].Value = "#";
            sheet.Cells[2, 2].Value = "id";
            sheet.Column(2).Hidden = true;
            package.Workbook.Worksheets.Add("Other");
            package.SaveAs(new FileInfo(path));
        }
        var original = File.ReadAllBytes(path);
        using var fileLock = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read);
        var results = PubMetToExcelFunc.CheckColFromExcelMulti(path, false);
        Assert.Equal(original, File.ReadAllBytes(path));
        Assert.Empty(results.Changes);
        Assert.Contains(results.Failures, failure => failure.File == path && failure.Reason.Contains("保存失败"));
    }
}
