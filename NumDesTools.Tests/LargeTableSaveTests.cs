using NumDesTools.Xlsx;
using OfficeOpenXml;

namespace NumDesTools.Tests;

public sealed class LargeTableSaveTests : IDisposable
{
    private readonly string _dir = Path.Combine(
        Path.GetTempPath(),
        "NumDesTools.Tests",
        nameof(LargeTableSaveTests),
        Guid.NewGuid().ToString("N")
    );

    public LargeTableSaveTests()
    {
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools.Tests");
        Directory.CreateDirectory(_dir);
    }

    public void Dispose()
    {
        try
        {
            Directory.Delete(_dir, true);
        }
        catch (IOException) { }
    }

    // 体积够大才算大表；用随机不可压缩内容把文件撑过门槛
    private string MakeTable(string name, bool large)
    {
        var path = Path.Combine(_dir, name);
        using var p = new ExcelPackage();
        var ws = p.Workbook.Worksheets.Add("Sheet1");
        ws.Cells[2, 2].Value = "id";
        var rows = large ? 60_000 : 20;
        var rnd = new Random(1);
        for (var r = 5; r < 5 + rows; r++)
        {
            ws.Cells[r, 2].Value = r;
            ws.Cells[r, 3].Value = Convert.ToBase64String(BitConverter.GetBytes(rnd.NextDouble()));
        }
        ws.Cells["B5:B1048576"].ConditionalFormatting.AddDuplicateValues();
        ws.Cells["C5:C100"].ConditionalFormatting.AddDuplicateValues();
        p.Workbook.Worksheets.Add("#备注")
            .Cells["A1:A5"]
            .ConditionalFormatting.AddDuplicateValues();
        p.SaveAs(new FileInfo(path));
        return path;
    }

    private static int CfCount(string path, string sheet)
    {
        using var p = new ExcelPackage(new FileInfo(path));
        return p.Workbook.Worksheets[sheet].ConditionalFormatting.Count;
    }

    [Fact]
    public void LargeTable_SaveAndNotify_StripsDataSheetsOnly()
    {
        var path = MakeTable("big.xlsx", large: true);
        Assert.True(LargeTableSave.IsLarge(path));

        using (var p = new ExcelPackage(new FileInfo(path)))
        {
            p.Workbook.Worksheets["Sheet1"].Cells[5, 4].Value = "x";
            Assert.Equal(2, LargeTableSave.StripConditionalFormats(p, onlySheets: null));
            p.Save();
        }
        Assert.Equal(0, CfCount(path, "Sheet1"));
        Assert.Equal(1, CfCount(path, "#备注"));
    }

    [Fact]
    public void SmallTable_KeepsConditionalFormats()
    {
        var path = MakeTable("small.xlsx", large: false);
        Assert.False(LargeTableSave.IsLarge(path));
        using (var p = new ExcelPackage(new FileInfo(path)))
        {
            Assert.Equal(0, LargeTableSave.StripConditionalFormats(p, onlySheets: null));
            Assert.Equal(0, LargeTableSave.Save(p, writes: null));
        }
        Assert.Equal(2, CfCount(path, "Sheet1"));
    }

    [Fact]
    public void LargeTable_SurgicalPath_StripsWrittenSheet()
    {
        var path = MakeTable("big2.xlsx", large: true);
        int removed;
        using (var p = new ExcelPackage(new FileInfo(path)))
            removed = LargeTableSave.Save(
                p,
                new Dictionary<string, IReadOnlyList<CellWrite>>
                {
                    ["Sheet1"] = [new CellWrite(5, 4, "改"), new CellWrite(70_000, 2, "70000")],
                }
            );
        Assert.Equal(2, removed);
        Assert.Equal(0, CfCount(path, "Sheet1"));
        Assert.Equal(1, CfCount(path, "#备注"));
        using var check = new ExcelPackage(new FileInfo(path));
        var ws = check.Workbook.Worksheets["Sheet1"];
        Assert.Equal("改", ws.Cells[5, 4].Text);
        Assert.Equal("70000", ws.Cells[70_000, 2].Text);
    }

    [Fact]
    public void Notice_ListsOnlyFilesWithRemovals()
    {
        Assert.Null(LargeTableSave.Notice(new Dictionary<string, int> { ["a.xlsx"] = 0 }));
        var text = LargeTableSave.Notice(
            new Dictionary<string, int> { ["Drop.xlsx"] = 14, ["Item.xlsx"] = 0 }
        );
        Assert.NotNull(text);
        Assert.Contains("Drop.xlsx：14 处", text);
        Assert.DoesNotContain("Item.xlsx", text);
    }
}
