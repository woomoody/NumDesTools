using System.Drawing;
using NumDesTools.XlsxEditor;
using OfficeOpenXml;
using OfficeOpenXml.Drawing.Chart;
using OfficeOpenXml.Style;
using Xunit.Abstractions;

namespace NumDesTools.Tests;

/// <summary>
/// P4 WF2 写回优化测试：
/// ① 合成文件含 chart + 公式：回退写入必须拒绝，保持原始字节与工作簿内容。
/// ② 增量 vs 全量写：Full=false 只写 DirtyCells，Full=true 整表重写（结构变更 fallback）。
/// 纯 IO，不依赖 WPF。所有文件写在临时目录，测试后清理。
/// </summary>
public sealed class ExcelWriteBackTests : IDisposable
{
    private readonly string _dir;
    private readonly ITestOutputHelper _output;

    static ExcelWriteBackTests() => ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");

    public ExcelWriteBackTests(ITestOutputHelper output)
    {
        _output = output;
        _dir = Path.Combine(
            Path.GetTempPath(),
            "xlsx-writeback-tests",
            Guid.NewGuid().ToString("N")
        );
        Directory.CreateDirectory(_dir);
    }

    public void Dispose()
    {
        try
        {
            Directory.Delete(_dir, recursive: true);
        }
        catch
        {
            // 清理失败不致命
        }
    }

    /// <summary>
    /// 造合成模板：Sheet1 有值、一个公式格(C1=A1+... 取和)、自定义列宽、粗体+背景色样式、一个折线图。
    /// 返回文件路径。
    /// </summary>
    private string MakeSyntheticTemplate()
    {
        var path = Path.Combine(_dir, "synthetic.xlsx");
        using var pkg = new ExcelPackage();
        var ws = pkg.Workbook.Worksheets.Add("Sheet1");

        // 值
        ws.Cells[1, 1].Value = "10"; // A1
        ws.Cells[1, 2].Value = "20"; // B1
        ws.Cells[2, 1].Value = "hdr";
        ws.Cells[2, 2].Value = "data";

        // 公式格 C1 = A1 + B1（数值），EPPlus Calculate 生成缓存值 30
        ws.Cells[1, 3].Formula = "A1+B1";
        ws.Cells[1, 3].Calculate();

        // 自定义列宽（A 列 42，B 列 18）
        ws.Column(1).Width = 42;
        ws.Column(2).Width = 18;

        // 样式：A1 粗体 + 黄色填充
        ws.Cells[1, 1].Style.Font.Bold = true;
        ws.Cells[1, 1].Style.Fill.PatternType = ExcelFillStyle.Solid;
        ws.Cells[1, 1].Style.Fill.BackgroundColor.SetColor(Color.Yellow);

        // 折线图
        var chart = ws.Drawings.AddChart("chart1", eChartType.Line);
        chart.Series.Add(ws.Cells[1, 1, 1, 2], ws.Cells[2, 1, 2, 2]);

        pkg.SaveAs(new FileInfo(path));
        return path;
    }

    private static void AssertRefused(string template, SheetWritePlan plan)
    {
        var before = File.ReadAllBytes(template);
        var stamp = File.GetLastWriteTimeUtc(template);
        var result = AtomicFileWriter.Write(template, temp => ExcelWriteBack.Write(template, temp, [plan]));
        Assert.False(result.Succeeded);
        Assert.NotNull(result.Error);
        Assert.True(result.Error.Message.Contains("公式") || result.Error.Message.Contains("图"));
        Assert.Equal(before, File.ReadAllBytes(template));
        Assert.Equal(stamp, File.GetLastWriteTimeUtc(template));
        using var reopened = new ExcelPackage(new FileInfo(template));
        var ws = reopened.Workbook.Worksheets["Sheet1"];
        Assert.Equal("10", ws.Cells[1, 1].Value?.ToString());
        Assert.Equal("20", ws.Cells[1, 2].Value?.ToString());
        Assert.Equal("A1+B1", ws.Cells[1, 3].Formula);
        Assert.Single(ws.Drawings);
        Assert.True(ws.Cells[1, 1].Style.Font.Bold);
        Assert.True(Math.Abs(ws.Column(1).Width - 42) < 0.5);
    }

    [Fact]
    public void Write_FormulaAndChart_RefusesAndPreservesOriginalBytes() =>
        AssertRefused(MakeSyntheticTemplate(), new SheetWritePlan("Sheet1", false, 2, 3, null, [(0, 0, "99")]));

    [Fact]
    public void Write_DirtyOnlyWithFormulaAndChart_RefusesAndPreservesOriginalBytes() =>
        AssertRefused(MakeSyntheticTemplate(), new SheetWritePlan("Sheet1", false, 2, 3, null, [(0, 1, "changed")]));

    [Fact]
    public void Write_FullWithFormulaAndChart_RefusesAndPreservesOriginalBytes() =>
        AssertRefused(MakeSyntheticTemplate(), new SheetWritePlan("Sheet1", true, 2, 2, new string[,] { { "n00", "n01" }, { "n10", "n11" } }, []));
}
