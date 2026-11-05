using NumDesTools.ConflictResolver;
using OfficeOpenXml;

namespace NumDesTools.Tests.ConflictResolver;

/// <summary>大表比对提速后的口径守护：sheet 名单与 EPPlus 一致、TUI DTO 只丢 Same 行、xlsm 纳入比对。</summary>
public class ConflictPerfAndXlsmTests : IDisposable
{
    static ConflictPerfAndXlsmTests() =>
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools.Tests");

    private readonly List<string> _tmp = [];

    public void Dispose()
    {
        foreach (var f in _tmp.Where(File.Exists))
            File.Delete(f);
    }

    private string MakeBook(string ext, params string[] sheets)
    {
        var path = Path.Combine(Path.GetTempPath(), Path.GetRandomFileName() + ext);
        _tmp.Add(path);
        using var pkg = new ExcelPackage();
        foreach (var s in sheets)
            pkg.Workbook.Worksheets.Add(s).Cells[1, 1].Value = s;
        pkg.SaveAs(new FileInfo(path));
        return path;
    }

    [Fact]
    public void ReadSheetNames_MatchesEpplusOrderAndEscaping()
    {
        // 含 XML 需转义的字符、中文、$ 前缀，顺序故意非字母序
        var path = MakeBook(".xlsx", "Sheet1", "备注&说明", "$$活动<触发>", "#隐藏", "Z最后");
        using var pkg = new ExcelPackage(new FileInfo(path));
        var expected = pkg.Workbook.Worksheets.Select(w => w.Name).ToList();

        Assert.Equal(expected, ExcelConflictDiffer.ReadSheetNames(path));
    }

    [NumDesTools.Core.Tests.LocalDataTheory]
    [Trait("Category", "LocalData")]
    [InlineData(@"C:\M1Work\Public\Excels\Tables\Item.xlsx")]
    [InlineData(@"C:\M1Work\Public\Excels\Tables\ActivityDrainageData.xlsm")]
    public void ReadSheetNames_MatchesEpplusOnRealTables(string path)
    {
        Assert.True(File.Exists(path), $"Required local workbook is missing: {path}");
        using var pkg = new ExcelPackage(new FileInfo(path));
        Assert.Equal(
            pkg.Workbook.Worksheets.Select(w => w.Name).ToList(),
            ExcelConflictDiffer.ReadSheetNames(path)
        );
    }

    [Theory]
    [InlineData("a/b/Item.xlsx", true)]
    [InlineData("a/b/Drain.XLSM", true)]
    [InlineData("a/b/old.xls", false)]
    [InlineData("a/b/bin.xlsb", false)]
    [InlineData("a/b/x.xll", false)]
    public void IsDiffableTable(string path, bool expected) =>
        Assert.Equal(expected, ConflictFileTypes.IsDiffableTable(path));

    [Fact]
    public void ToDto_ChangedRowsOnly_DropsSameRowsButKeepsTheRest()
    {
        RowConflict Row(string key, RowDiffType type)
        {
            var r = new RowConflict
            {
                SheetName = "Sheet1",
                RowKey = key,
                DiffType = type,
                AllColumns = ["id"],
            };
            if (type == RowDiffType.Modified)
                r.Cells.Add(
                    new CellConflict
                    {
                        ColName = "id",
                        OursValue = "1",
                        TheirsValue = "2",
                    }
                );
            return r;
        }
        var sheet = new SheetDiff(
            "Sheet1",
            [
                Row("1", RowDiffType.Same),
                Row("2", RowDiffType.Modified),
                Row("3", RowDiffType.OnlyOurs),
                Row("4", RowDiffType.OnlyTheirs),
                Row("5", RowDiffType.Same),
            ]
        );
        var diff = new FileDiff("o.xlsx", "t.xlsx", [sheet]);

        var full = diff.ToDto();
        var tui = diff.ToDto(changedRowsOnly: true);

        Assert.Equal(5, full.Sheets[0].Rows.Count);
        Assert.Equal(["2", "3", "4"], tui.Sheets[0].Rows.Select(r => r.RowKey).ToList());
    }

    [Fact]
    public void Diff_WorksOnXlsm()
    {
        var ours = MakeBook(".xlsm", "Sheet1");
        var theirs = MakeBook(".xlsm", "Sheet1");
        var result = ExcelConflictDiffer.Diff(ours, theirs);
        Assert.Single(result.Sheets);
    }
}
