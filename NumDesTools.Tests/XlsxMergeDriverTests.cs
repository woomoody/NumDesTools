using OfficeOpenXml;
using NumDesTools.Scanner;
using Xunit;

namespace NumDesTools.Tests;

/// <summary>
/// xlsx 三方合并驱动测试：构造真实 xlsx 三方（ancestor/ours/theirs）临时文件，
/// 验证按 key 行对齐 + 单元格级三方合并语义。
/// </summary>
public sealed class XlsxMergeDriverTests : IDisposable
{
    private readonly string _dir;

    public XlsxMergeDriverTests()
    {
        _dir = Path.Combine(Path.GetTempPath(), "xlsx-md-test-" + Guid.NewGuid().ToString("N")[..8]);
        Directory.CreateDirectory(_dir);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
    }

    public void Dispose()
    {
        try { Directory.Delete(_dir, recursive: true); } catch { }
    }

    /// <summary>构造标准 M1Work 风格测试表：row2 表头（id, name, hp），row5 起数据。</summary>
    private static string MakeXlsx(
        string path,
        (string Id, string? Name, string? Hp)[] rows,
        params string[] extraHeaderCols)
    {
        using var pkg = new ExcelPackage();
        var ws = pkg.Workbook.Worksheets.Add("Sheet1");
        // row1 大标题（M1Work 约定：有标题 → Dimension 从 A1 起，rowCount=End.Row 才正确）
        ws.Cells[1, 1].Value = "测试表标题";
        // row2 表头、row3-4 备注/类型行
        ws.Cells[2, 1].Value = "id";
        ws.Cells[2, 2].Value = "name";
        ws.Cells[2, 3].Value = "hp";
        for (int i = 0; i < extraHeaderCols.Length; i++)
            ws.Cells[2, 4 + i].Value = extraHeaderCols[i];
        ws.Cells[3, 1].Value = "#备注行";
        ws.Cells[4, 1].Value = "#类型行";

        for (int r = 0; r < rows.Length; r++)
        {
            var row = rows[r];
            ws.Cells[5 + r, 1].Value = row.Id;
            if (row.Name != null) ws.Cells[5 + r, 2].Value = row.Name;
            if (row.Hp != null) ws.Cells[5 + r, 3].Value = row.Hp;
        }
        pkg.SaveAs(new FileInfo(path));
        return path;
    }

    private static string P(string f) => Path.Combine(Path.GetTempPath(), f);

    [Fact]
    public void BothSidesEditDifferentCells_AutoMerges()
    {
        var anc = MakeXlsx(P("a1.xlsx"), [("1001", "史莱姆", "100"), ("1002", "哥布林", "80")]);
        var ours = MakeXlsx(P("o1.xlsx"), [("1001", "史莱姆王", "100"), ("1002", "哥布林", "80")]);
        var theirs = MakeXlsx(P("t1.xlsx"), [("1001", "史莱姆", "150"), ("1002", "哥布林", "80")]);

        var result = XlsxMergeDriver.Merge(anc, ours, theirs, union: false);

        Assert.True(result.Success);
        // 读回 ours 验证两个改动都在
        var merged = ExcelReader.Read(ours);
        var row1001 = merged.Rows.First(r => r.Data["id"] == "1001").Data;
        Assert.Equal("史莱姆王", row1001["name"]);
        Assert.Equal("150", row1001["hp"]);
    }

    [Fact]
    public void BothSidesEditSameCellDifferently_FailsFast()
    {
        var anc = MakeXlsx(P("a2.xlsx"), [("1001", "史莱姆", "100")]);
        var ours = MakeXlsx(P("o2.xlsx"), [("1001", "史莱姆A", "100")]);
        var theirs = MakeXlsx(P("t2.xlsx"), [("1001", "史莱姆B", "100")]);

        var result = XlsxMergeDriver.Merge(anc, ours, theirs, union: false);

        Assert.False(result.Success);
        Assert.Contains(result.Conflicts, c => c.Contains("name"));
        // ours 文件未被改动（fail-fast）
        var untouched = ExcelReader.Read(ours);
        Assert.Equal("史莱姆A", untouched.Rows[0].Data["name"]);
    }

    [Fact]
    public void BothSidesEditSameCellIdentically_Succeeds()
    {
        var anc = MakeXlsx(P("a3.xlsx"), [("1001", "史莱姆", "100")]);
        var ours = MakeXlsx(P("o3.xlsx"), [("1001", "史莱姆X", "100")]);
        var theirs = MakeXlsx(P("t3.xlsx"), [("1001", "史莱姆X", "100")]);

        var result = XlsxMergeDriver.Merge(anc, ours, theirs, union: false);

        Assert.True(result.Success);
    }

    [Fact]
    public void TheirsAddsNewRow_AutoAdopted()
    {
        var anc = MakeXlsx(P("a4.xlsx"), [("1001", "史莱姆", "100")]);
        var ours = MakeXlsx(P("o4.xlsx"), [("1001", "史莱姆", "100")]);
        var theirs = MakeXlsx(P("t4.xlsx"), [("1001", "史莱姆", "100"), ("1003", "新怪", "50")]);

        var result = XlsxMergeDriver.Merge(anc, ours, theirs, union: false);

        Assert.True(result.Success, "conflicts: " + string.Join(" | ", result.Conflicts));
        var merged = ExcelReader.Read(ours);
        Assert.Contains(merged.Rows, r => r.Data.TryGetValue("id", out var v) && v == "1003");
    }

    [Fact]
    public void OursDeletesTheirsModifies_Conflict()
    {
        var anc = MakeXlsx(P("a5.xlsx"), [("1001", "史莱姆", "100"), ("1002", "哥布林", "80")]);
        var ours = MakeXlsx(P("o5.xlsx"), [("1001", "史莱姆", "100")]); // 删 1002
        var theirs = MakeXlsx(P("t5.xlsx"), [("1001", "史莱姆", "100"), ("1002", "哥布林王", "80")]); // 改 1002

        var result = XlsxMergeDriver.Merge(anc, ours, theirs, union: false);

        Assert.False(result.Success);
        Assert.Contains(result.Conflicts, c => c.Contains("1002") && c.Contains("删除"));
    }

    [Fact]
    public void OursDeletesTheirsUntouched_DeleteWins()
    {
        var anc = MakeXlsx(P("a6.xlsx"), [("1001", "史莱姆", "100"), ("1002", "哥布林", "80")]);
        var ours = MakeXlsx(P("o6.xlsx"), [("1001", "史莱姆", "100")]);
        var theirs = MakeXlsx(P("t6.xlsx"), [("1001", "史莱姆", "100"), ("1002", "哥布林", "80")]);

        var result = XlsxMergeDriver.Merge(anc, ours, theirs, union: false);

        Assert.True(result.Success);
        var merged = ExcelReader.Read(ours);
        Assert.DoesNotContain(merged.Rows, r => r.Data.TryGetValue("id", out var v) && v == "1002");
    }

    [Fact]
    public void KeyColumnMissing_FailsCleanly()
    {
        // 三方表头完全不同且无 id 列 → key 列不一致放弃
        var ancPath = Path.Combine(_dir, "a7.xlsx");
        var oursPath = Path.Combine(_dir, "o7.xlsx");
        var theirsPath = Path.Combine(_dir, "t7.xlsx");
        MakeXlsx(ancPath, [("1", null, null)], "x");
        // ours 表头第一个非#列改名 → key 不一致
        using (var pkg = new ExcelPackage(new FileInfo(ancPath)))
        {
            var ws = pkg.Workbook.Worksheets[0];
            ws.Cells[2, 1].Value = "编号";
            pkg.SaveAs(new FileInfo(oursPath));
            ws.Cells[2, 1].Value = "key";
            pkg.SaveAs(new FileInfo(theirsPath));
        }

        var result = XlsxMergeDriver.Merge(ancPath, oursPath, theirsPath, union: false);

        Assert.False(result.Success);
    }

    [Fact]
    public void TheirsAddsNewColumn_FailsCleanly()
    {
        var anc = MakeXlsx(P("a8.xlsx"), [("1001", "史莱姆", "100")]);
        var ours = MakeXlsx(P("o8.xlsx"), [("1001", "史莱姆", "100")]);
        var theirs = P("t8.xlsx");
        // theirs 多一列 new_col（第4列表头 + 数据值）
        using (var pkg = new ExcelPackage(new FileInfo(anc)))
        {
            var ws = pkg.Workbook.Worksheets[0];
            ws.Cells[2, 4].Value = "new_col";
            ws.Cells[5, 4].Value = "新列值";
            pkg.SaveAs(new FileInfo(theirs));
        }

        var result = XlsxMergeDriver.Merge(anc, ours, theirs, union: false);

        Assert.False(result.Success);
        Assert.Contains(result.Conflicts, c => c.Contains("新增列"));
    }
}
