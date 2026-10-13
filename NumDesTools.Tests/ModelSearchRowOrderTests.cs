using NumDesTools;
using Xunit;

namespace NumDesTools.Tests;

/// <summary>
/// 测试 SearchModelKeyMiniExcelMulti 的"每张表取最小行和最大行"语义：
/// 首尾必须按<b>表内行序</b>（首个/末个匹配行），而非匹配值的 Ordinal 排序。
/// 回归背景：Icon.xlsx 把入口/帮助图标（8 位 id）追加在表尾，
/// Ordinal 排序会把表中间的 9 位 id 误判为"最大行"。
/// </summary>
public class ModelSearchRowOrderTests : IDisposable
{
    private readonly string _dir;

    public ModelSearchRowOrderTests()
    {
        OfficeOpenXml.ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        _dir = Path.Combine(Path.GetTempPath(), "ModelSearchRowOrder_" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(_dir);
    }

    public void Dispose()
    {
        try { Directory.Delete(_dir, true); } catch { }
    }

    private string CreateSheet(string fileName, (int row, string id)[] rows)
    {
        var path = Path.Combine(_dir, fileName);
        using var pkg = new OfficeOpenXml.ExcelPackage(new FileInfo(path));
        var ws = pkg.Workbook.Worksheets.Add("Sheet1");
        ws.Cells[2, 1].Value = "#";
        ws.Cells[2, 2].Value = "id";
        foreach (var (row, id) in rows)
            ws.Cells[row, 2].Value = id;
        pkg.Save();
        return path;
    }

    [Fact]
    public void PrefixSearch_FirstLast_FollowSheetRowOrder()
    {
        // 模拟 Icon.xlsx：组图标(7位)在中间，入口/帮助图标(8位)追加在表尾
        var p1 = CreateSheet("Icon.xlsx", new[]
        {
            (3, "5601501"),
            (4, "560150101"),
            (5, "560150102"),
            (6, "56015002"),   // 表尾追加，行序最后但 Ordinal 不是最大
        });

        var result = PubMetToExcelFunc.SearchModelKeyMiniExcelMulti(
            new[] { "*56015" }, new[] { p1 }, false);

        var list = result["Icon.xlsx"];
        Assert.Equal(2, list.Count);                 // 每张表只输出首尾两行
        Assert.Equal("5601501", list[0]);            // 首个匹配行
        Assert.Equal("56015002", list[1]);           // 末个匹配行（表尾），而非 Ordinal 最大的 560150102
    }

    [Fact]
    public void ExactSearch_SingleMatch_ReturnsSameValueTwice()
    {
        var p1 = CreateSheet("Normal.xlsx", new[]
        {
            (3, "763601"),
            (4, "763602"),
        });

        var result = PubMetToExcelFunc.SearchModelKeyMiniExcelMulti(
            new[] { "763601" }, new[] { p1 }, false);

        var list = result["Normal.xlsx"];
        Assert.Equal(2, list.Count);
        Assert.Equal("763601", list[0]);
        Assert.Equal("763601", list[1]);
    }

    [Fact]
    public void MultiPrefix_FirstLast_SpanSheetRowOrderAcrossPrefixes()
    {
        // 多前缀交错出现：首/尾 = 表内行序下"匹配任意前缀"的首/尾行，跨前缀取全跨度
        var p1 = CreateSheet("Mixed.xlsx", new[]
        {
            (3, "763601"),     // 前缀 76360
            (4, "5601501"),    // 前缀 56015
            (5, "763602"),     // 前缀 76360
            (6, "5601502"),    // 前缀 56015（表尾）
        });

        var result = PubMetToExcelFunc.SearchModelKeyMiniExcelMulti(
            new[] { "*56015", "*76360" }, new[] { p1 }, false);

        var list = result["Mixed.xlsx"];
        Assert.Equal(2, list.Count);
        Assert.Equal("763601", list[0]);   // 表内首个匹配行
        Assert.Equal("5601502", list[1]);  // 表内末个匹配行
    }
}
