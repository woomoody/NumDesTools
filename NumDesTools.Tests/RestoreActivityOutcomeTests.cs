using NumDesTools.Activity;
using OfficeOpenXml;

namespace NumDesTools.Tests;

public class RestoreActivityOutcomeTests
{
    private static string MakeWorkbook(string name, params (string Id, string Value)[] rows)
    {
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools.Tests");
        var path = TestEnvironment.UniquePath(name);
        using var package = new ExcelPackage();
        var sheet = package.Workbook.Worksheets.Add("Sheet1");
        sheet.Cells[2, 1].Value = "#";
        sheet.Cells[2, 2].Value = "id";
        sheet.Cells[2, 3].Value = "name";
        for (var i = 0; i < rows.Length; i++)
        {
            sheet.Cells[5 + i, 2].Value = rows[i].Id;
            sheet.Cells[5 + i, 3].Value = rows[i].Value;
        }
        package.SaveAs(new FileInfo(path));
        return path;
    }

    [Fact]
    public void CompletedRangeIsRecordedButMissingRangeIsNot()
    {
        var live = MakeWorkbook("Icon.xlsx", ("11010001", "live"));
        var backup = MakeWorkbook("backup.xlsx", ("11010001", "restored"));
        var found = new ActivityDataBackupTool.Activity(5, "found", "found", new());
        var missing = new ActivityDataBackupTool.Activity(6, "missing", "missing", new());
        var ranges = new List<(ActivityDataBackupTool.Activity Activity, string Start, string End)>
        { (found, "11010001", "11010001"), (missing, "99999999", "99999999") };
        var completed = new HashSet<ActivityDataBackupTool.Activity>();
        var summary = ActivityDataBackupTool.ApplyRestore("Icon.xlsx", live, [backup], ranges, restoredActivities: completed);
        Assert.Equal(new[] { found }, completed);
        Assert.Contains("missing", summary);
        using var reopened = new ExcelPackage(new FileInfo(live));
        Assert.Equal("restored", reopened.Workbook.Worksheets["Sheet1"].Cells[5, 3].Text);
    }

    [Fact]
    public void PartialIdSetSavesAvailableRowsButDoesNotMarkActivityComplete()
    {
        var live = MakeWorkbook("Icon.xlsx", ("11010001", "live-1"), ("11010002", "live-2"));
        var backup = MakeWorkbook("backup.xlsx", ("11010001", "restored-1"));
        var activity = new ActivityDataBackupTool.Activity(5, "partial", "partial", new());
        var ranges = new List<(ActivityDataBackupTool.Activity Activity, string Start, string End)>
        { (activity, "11010001", "11010002") };
        var ids = new Dictionary<ActivityDataBackupTool.Activity, HashSet<string>>
        { [activity] = new() { "11010001", "11010002" } };
        var completed = new HashSet<ActivityDataBackupTool.Activity>();
        var summary = ActivityDataBackupTool.ApplyRestore("Icon.xlsx", live, [backup], ranges, ids, completed);
        Assert.Empty(completed);
        Assert.Contains("11010002", summary);
        using var reopened = new ExcelPackage(new FileInfo(live));
        var sheet = reopened.Workbook.Worksheets["Sheet1"];
        Assert.Equal("restored-1", sheet.Cells[5, 3].Text);
        Assert.Equal("live-2", sheet.Cells[6, 3].Text);
    }
}
