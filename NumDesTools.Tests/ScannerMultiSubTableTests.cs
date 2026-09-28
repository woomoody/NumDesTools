using Newtonsoft.Json;
using NumDesTools.Scanner;
using OfficeOpenXml;

namespace NumDesTools.Tests;

public class ScannerMultiSubTableTests
{
    private const string MainFile = "ActivityClientData.xlsx";

    [Fact]
    public void Validate_ObjectRules_ChecksEveryTableAndKeepsSingleTableCheck()
    {
        var dir = NewTablesDir();
        WriteTable(dir, MainFile, ["activityID", "type"], ["10601", "106"]);
        WriteTable(dir, "IslandDecorationData.xlsx", ["activityID"], ["999"]);
        WriteTable(dir, "IslandDecorationView.xlsx", ["id"], ["10601"]);
        WriteTable(dir, "IslandDecorationRedPoint.xlsx", ["id"], ["999"]);
        var rules = JsonConvert.DeserializeObject<ActivityTableRules>("""
            {
              "typeSubTableRules": {"106": {"table": "Tables.IslandDecorationData", "lookupField": "activityID"}},
              "typeMultiSubTableRules": {"106": [
                {"table": "Tables.IslandDecorationView", "lookupField": "activityID", "desc": "视图"},
                {"table": "Tables.IslandDecorationRedPoint", "lookupField": "activityID", "desc": "红点"}
              ]}
            }
            """)!;

        var issues = L2_RefValidator.Validate(dir, MainDef(), rules).Issues;

        Assert.Equal(2, issues.Count);
        Assert.All(issues, issue => Assert.Equal(Severity.Error, issue.Level));
        Assert.Contains(issues, issue => issue.Message.Contains("IslandDecorationData.xlsx"));
        Assert.Contains(issues, issue => issue.Message.Contains("IslandDecorationRedPoint.xlsx"));
        Assert.DoesNotContain(issues, issue => issue.Message.Contains("IslandDecorationView.xlsx"));
    }

    [Fact]
    public void Validate_MultiRules_UsesConfiguredLookupField()
    {
        var dir = NewTablesDir();
        WriteTable(dir, MainFile, ["id", "activityID", "type", "linkedID"], ["80001", "10601", "106", "22001"]);
        WriteTable(dir, "Custom.xlsx", ["id", "activityID"], ["10601", "22001"]);
        var rules = JsonConvert.DeserializeObject<ActivityTableRules>("""
            {"typeMultiSubTableRules":{"106":[{"table":"Tables.Custom","lookupField":"linkedID"}]}}
            """)!;

        var issue = Assert.Single(L2_RefValidator.Validate(dir, MainDef(), rules).Issues);
        Assert.Contains("id=22001", issue.Message);
    }

    [Fact]
    public void Validate_MultiRules_MissingSourceFieldFallsBackToMainId()
    {
        var dir = NewTablesDir();
        WriteTable(dir, MainFile, ["id", "activityID", "type"], ["80001", "10601", "106"]);
        WriteTable(dir, "Fallback.xlsx", ["id"], ["10601"]);
        var rules = JsonConvert.DeserializeObject<ActivityTableRules>("""
            {"typeMultiSubTableRules":{"106":[{"table":"Tables.Fallback","lookupField":"linkedID"}]}}
            """)!;

        var issue = Assert.Single(L2_RefValidator.Validate(dir, MainDef(), rules).Issues);
        Assert.Contains("id=80001", issue.Message);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Validate_MultiRules_WithoutActivityIdStillChecksSourceOrMainId(bool hasCustomSource)
    {
        var dir = NewTablesDir();
        if (hasCustomSource)
            WriteTable(dir, MainFile, ["id", "type", "linkedID"], ["80001", "106", "22001"]);
        else
            WriteTable(dir, MainFile, ["id", "type"], ["80001", "106"]);
        WriteTable(dir, "Required.xlsx", ["id"], ["999"]);
        var rules = JsonConvert.DeserializeObject<ActivityTableRules>("""
            {"typeMultiSubTableRules":{"106":[{"table":"Tables.Required","lookupField":"linkedID"}]}}
            """)!;

        var issue = Assert.Single(L2_RefValidator.Validate(dir, MainDef(), rules).Issues);
        Assert.Contains(hasCustomSource ? "id=22001" : "id=80001", issue.Message);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Validate_RequiredMultiTableMissingOrEmpty_ReportsError(bool createEmptyTable)
    {
        var dir = NewTablesDir();
        WriteTable(dir, MainFile, ["activityID", "type"], ["10601", "106"]);
        if (createEmptyTable)
            WriteTable(dir, "Required.xlsx", ["activityID"]);
        var rules = JsonConvert.DeserializeObject<ActivityTableRules>("""
            {"typeMultiSubTableRules":{"106":[{"table":"Tables.Required","lookupField":"activityID"}]}}
            """)!;

        var issue = Assert.Single(L2_RefValidator.Validate(dir, MainDef(), rules).Issues);
        Assert.Equal(Severity.Error, issue.Level);
        Assert.Contains("Required.xlsx", issue.Message);
    }

    [Fact]
    public void Validate_MultiRules_UsesTargetTableConfiguredKeyField()
    {
        var dir = NewTablesDir();
        WriteTable(dir, MainFile, ["id", "activityID", "type"], ["80001", "10601", "106"]);
        WriteTable(dir, "Custom.xlsx", ["customId", "id"], ["10601", "999"]);
        var rules = JsonConvert.DeserializeObject<ActivityTableRules>("""
            {"tables":[{"name":"Custom","luaKey":"Tables.Custom","excelFile":"Custom.xlsx","keyField":"customId"}],
             "typeMultiSubTableRules":{"106":[{"table":"Tables.Custom","lookupField":"activityID"}]}}
            """)!;

        Assert.Empty(L2_RefValidator.Validate(dir, MainDef(), rules).Issues);
    }

    [Fact]
    public void Validate_SingleTableMissingWithoutMultiRule_KeepsExistingSkipBehavior()
    {
        var dir = NewTablesDir();
        WriteTable(dir, MainFile, ["activityID", "type"], ["10601", "106"]);
        var rules = JsonConvert.DeserializeObject<ActivityTableRules>("""
            {"typeSubTableRules":{"106":{"table":"Tables.Missing","lookupField":"activityID"}}}
            """)!;

        Assert.Empty(L2_RefValidator.Validate(dir, MainDef(), rules).Issues);
    }

    [Fact]
    public void Validate_LegacyStringRule_ResolvesXlsxFileName()
    {
        var dir = NewTablesDir();
        WriteTable(dir, MainFile, ["id", "activityID", "type"], ["80001", "10601", "106"]);
        WriteTable(dir, "Legacy.xlsx", ["id"], ["999"]);
        var rules = JsonConvert.DeserializeObject<ActivityTableRules>("""
            {"typeMultiSubTableRules":{"106":["Legacy.xlsx"]}}
            """)!;

        var issue = Assert.Single(L2_RefValidator.Validate(dir, MainDef(), rules).Issues);
        Assert.Contains("Legacy.xlsx", issue.Message);
    }

    private static TableDef MainDef() => new() { Name = "ActivityClientData", ExcelFile = MainFile };

    private static string NewTablesDir()
    {
        var dir = Path.Combine(Path.GetTempPath(), "ScannerMultiSubTableTests", Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(dir);
        return dir;
    }

    private static void WriteTable(string dir, string file, string[] fields, params string[][] rows)
    {
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools.Tests");
        using var package = new ExcelPackage();
        var sheet = package.Workbook.Worksheets.Add("Data");
        sheet.Cells[1, 1].Value = "#fixture";
        for (var c = 0; c < fields.Length; c++)
            sheet.Cells[2, c + 2].Value = fields[c];
        for (var r = 0; r < rows.Length; r++)
            for (var c = 0; c < rows[r].Length; c++)
                sheet.Cells[r + 5, c + 2].Value = rows[r][c];
        package.SaveAs(new FileInfo(Path.Combine(dir, file)));
        if (rows.Length > 0)
            Assert.NotEmpty(ExcelReader.Read(Path.Combine(dir, file)).Rows);
    }
}
