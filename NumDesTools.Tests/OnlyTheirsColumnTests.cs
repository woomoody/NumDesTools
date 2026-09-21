using OfficeOpenXml;
using NumDesTools.ConflictResolver;
using Xunit;

namespace NumDesTools.Tests;

/// <summary>
/// 复现 bug：OnlyTheirs 新增行经 ConflictApplier.Apply 写回后 name 列丢失。
/// </summary>
public sealed class OnlyTheirsColumnTests : IDisposable
{
    private readonly string _dir;

    public OnlyTheirsColumnTests()
    {
        _dir = Path.Combine(Path.GetTempPath(), "ot-col-" + Guid.NewGuid().ToString("N")[..8]);
        Directory.CreateDirectory(_dir);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
    }

    public void Dispose()
    {
        try { Directory.Delete(_dir, recursive: true); } catch { }
    }

    /// <summary>M1Work 风格表：A=#备注，B=id，C=name，D=hp（数据第5行起）。</summary>
    private static void MakeXlsx(string path, (string Id, string Name, string Hp)[] rows)
    {
        using var pkg = new ExcelPackage();
        var ws = pkg.Workbook.Worksheets.Add("Sheet1");
        ws.Cells[1, 1].Value = "怪物表";
        ws.Cells[2, 1].Value = "#备注";
        ws.Cells[2, 2].Value = "id";
        ws.Cells[2, 3].Value = "name";
        ws.Cells[2, 4].Value = "hp";
        for (int r = 0; r < rows.Length; r++)
        {
            ws.Cells[5 + r, 2].Value = rows[r].Id;
            ws.Cells[5 + r, 3].Value = rows[r].Name;
            ws.Cells[5 + r, 4].Value = rows[r].Hp;
        }
        pkg.SaveAs(new FileInfo(path));
    }

    [Fact]
    public void TheirsNewRow_KeepsAllColumns_AfterApply()
    {
        var baseP = Path.Combine(_dir, "base.xlsx");
        var ours = Path.Combine(_dir, "ours.xlsx");
        var theirs = Path.Combine(_dir, "theirs.xlsx");

        // base/ours: 1001；theirs: 1001 + 新增行 1002（所有列都有值）
        MakeXlsx(baseP, [("1001", "史莱姆", "100")]);
        MakeXlsx(ours, [("1001", "史莱姆", "100")]);
        MakeXlsx(theirs, [("1001", "史莱姆", "100"), ("1002", "哥布林王", "80")]);

        var diff = ExcelConflictDiffer.Diff(ours, theirs, baseP);

        // theirs 新增行 1002 应为 OnlyTheirs 且预选 Theirs
        var row1002 = diff.Sheets
            .SelectMany(s => s.Rows)
            .First(r => r.RowKey == "1002");
        Assert.Equal(NumDesTools.ConflictResolver.RowDiffType.OnlyTheirs, row1002.DiffType);

        // TheirsFullRow 里 name 列必须有值
        Assert.True(row1002.TheirsFullRow!.ContainsKey("name"));
        Assert.Equal("哥布林王", row1002.TheirsFullRow["name"]?.ToString());

        ConflictApplier.Apply(diff, ours);

        // 写回后用 EPPlus 读回,验证 name/hp 都在
        using var pkg = new ExcelPackage(new FileInfo(ours));
        var ws = pkg.Workbook.Worksheets[0];
        string? id = null, name = null, hp = null;
        for (int r = 5; r <= ws.Dimension.End.Row; r++)
        {
            if (ws.Cells[r, 2].Text == "1002")
            {
                id = ws.Cells[r, 2].Text;
                name = ws.Cells[r, 3].Text;
                hp = ws.Cells[r, 4].Text;
            }
        }
        Assert.Equal("1002", id);
        Assert.Equal("哥布林王", name);
        Assert.Equal("80", hp);
    }

    [Fact]
    public void TheirsNewRow_RowHasEmptyMiddleColumn_PreservesOtherColumns()
    {
        // 边界: 新增行的 name 为空串(中间列空),id/hp 仍应写入
        var baseP = Path.Combine(_dir, "b2.xlsx");
        var ours = Path.Combine(_dir, "o2.xlsx");
        var theirs = Path.Combine(_dir, "t2.xlsx");

        MakeXlsx(baseP, [("1001", "史莱姆", "100")]);
        MakeXlsx(ours, [("1001", "史莱姆", "100")]);
        MakeXlsx(theirs, [("1001", "史莱姆", "100"), ("1003", "", "55")]);

        var diff = ExcelConflictDiffer.Diff(ours, theirs, baseP);
        ConflictApplier.Apply(diff, ours);

        using var pkg = new ExcelPackage(new FileInfo(ours));
        var ws = pkg.Workbook.Worksheets[0];
        for (int r = 5; r <= ws.Dimension.End.Row; r++)
        {
            if (ws.Cells[r, 2].Text == "1003")
            {
                Assert.Equal("", ws.Cells[r, 3].Text);
                Assert.Equal("55", ws.Cells[r, 4].Text);
                return;
            }
        }
        Assert.Fail("1003 行未写回");
    }
}
