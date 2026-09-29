using System.Diagnostics;
using System.Globalization;
using NumDesTools.Xlsx;
using OfficeOpenXml;
using Xunit.Abstractions;

namespace NumDesTools.Tests;

/// 手术式写回的准入门槛：同一组改动（覆盖已有格 + 表尾追加行），EPPlus 写出的文件与手术式写出的文件
/// 用 EPPlus 读回后逐格的 值 / 显示文本 必须一致，且不影响原本就存在的数据。
public sealed class SurgicalXlsxWriterParityTests : IDisposable
{
    private readonly ITestOutputHelper _output;
    private readonly string _dir = Path.Combine(
        Path.GetTempPath(),
        "NumDesTools.Tests",
        nameof(SurgicalXlsxWriterParityTests),
        Guid.NewGuid().ToString("N")
    );

    public SurgicalXlsxWriterParityTests(ITestOutputHelper output)
    {
        _output = output;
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

    [Fact]
    public void Synthetic_UpdatesAndAppends_MatchEpplus()
    {
        var src = Path.Combine(_dir, "src.xlsx");
        using (var p = new ExcelPackage())
        {
            var ws = p.Workbook.Worksheets.Add("Sheet1");
            ws.Cells[1, 2].Value = "表头";
            ws.Cells[2, 2].Value = "id";
            ws.Cells[2, 3].Value = "name";
            ws.Cells[2, 4].Value = "v";
            for (var r = 5; r <= 20; r++)
            {
                ws.Cells[r, 2].Value = 1000 + r;
                ws.Cells[r, 3].Value = "名字" + r;
                ws.Cells[r, 4].Value = r * 0.5;
                ws.Cells[r, 2, r, 4].Style.Font.Bold = r % 2 == 0;
            }
            ws.Cells["B5:B20"].ConditionalFormatting.AddDuplicateValues();
            p.Workbook.Worksheets.Add("#备注").Cells[1, 1].Value = "x";
            p.SaveAs(new FileInfo(src));
        }

        AssertParity(src, "Sheet1", MakeEdits(firstDataRow: 5, lastRow: 20));
    }

    [Fact]
    public void RowsOnlyInOriginalGaps_AndRepeatedWrites_MatchEpplus()
    {
        var src = Path.Combine(_dir, "gaps.xlsx");
        using (var p = new ExcelPackage())
        {
            var ws = p.Workbook.Worksheets.Add("Sheet1");
            ws.Cells[2, 2].Value = "id";
            ws.Cells[5, 2].Value = 1;
            ws.Cells[9, 2].Value = 2; // 第 6~8 行物理上不存在
            ws.Column(3).Style.Font.Italic = true;
            p.SaveAs(new FileInfo(src));
        }
        AssertParity(
            src,
            "Sheet1",
            [
                new CellWrite(7, 2, "77"),
                new CellWrite(7, 3, "列样式继承"),
                new CellWrite(5, 4, "行内新增列"),
                new CellWrite(5, 4, "同格再写一次"),
                new CellWrite(12, 2, "12"),
            ]
        );
    }

    [Trait("Category", "LocalData")]
    [Theory]
    [InlineData("Type")]
    [InlineData("Item")]
    [InlineData("Drop")]
    public void RealTable_UpdatesAndAppends_MatchEpplus(string table)
    {
        var real = $@"C:\M1Work\Public\Excels\Tables\{table}.xlsx";
        if (!File.Exists(real))
            return;
        var src = Path.Combine(_dir, $"{table}.xlsx");
        File.Copy(real, src);
        int lastRow;
        using (var p = new ExcelPackage(new FileInfo(src)))
            lastRow = p.Workbook.Worksheets["Sheet1"].Dimension.End.Row;

        AssertParity(src, "Sheet1", MakeEdits(firstDataRow: 5, lastRow));
    }

    private static List<CellWrite> MakeEdits(int firstDataRow, int lastRow)
    {
        // 覆盖：头、中、尾各几行的若干列，值覆盖 整数/小数/字符串/含 XML 特殊字符/清空
        var updates = new List<CellWrite>();
        string?[] samples = ["123", "0.25", "[[1,2],[3]]", "a<b & \"c\"", "", "007", "1E+5"];
        int[] rows = [firstDataRow, firstDataRow + 1, (firstDataRow + lastRow) / 2, lastRow];
        var k = 0;
        foreach (var r in rows)
        foreach (var c in new[] { 3, 4, 6 })
            updates.Add(new CellWrite(r, c, samples[k++ % samples.Length]));

        for (var i = 0; i < 50; i++)
        {
            var r = lastRow + 1 + i;
            updates.Add(
                new CellWrite(r, 2, (9_000_000_000 + i).ToString(CultureInfo.InvariantCulture))
            );
            updates.Add(new CellWrite(r, 3, "新增" + i));
            if (i % 3 != 0)
                updates.Add(new CellWrite(r, 4, (i * 1.5).ToString(CultureInfo.InvariantCulture)));
            if (i % 5 == 0)
                updates.Add(new CellWrite(r, 5, "{1,2}"));
        }
        return updates;
    }

    private void AssertParity(string src, string sheet, List<CellWrite> writes)
    {
        var viaEpplus = Path.Combine(_dir, "epplus_" + Path.GetFileName(src));
        var viaSurgical = Path.Combine(_dir, "surgical_" + Path.GetFileName(src));
        File.Copy(src, viaEpplus);
        File.Copy(src, viaSurgical);

        var sw = Stopwatch.StartNew();
        using (var p = new ExcelPackage(new FileInfo(viaEpplus)))
        {
            var ws = p.Workbook.Worksheets[sheet];
            foreach (var w in writes)
                CellValueNormalizer.ApplyTo(ws.Cells[w.Row, w.Col], w.Value);
            p.Save();
        }
        var epplusMs = sw.ElapsedMilliseconds;

        sw.Restart();
        SurgicalXlsxWriter.Write(
            viaSurgical,
            new Dictionary<string, IReadOnlyList<CellWrite>> { [sheet] = writes }
        );
        var surgicalMs = sw.ElapsedMilliseconds;
        _output.WriteLine($"{Path.GetFileName(src)}: epplus={epplusMs}ms surgical={surgicalMs}ms");

        using var a = new ExcelPackage(new FileInfo(viaEpplus));
        using var b = new ExcelPackage(new FileInfo(viaSurgical));
        Assert.Equal(a.Workbook.Worksheets.Count, b.Workbook.Worksheets.Count);
        var wa = a.Workbook.Worksheets[sheet];
        var wb = b.Workbook.Worksheets[sheet];
        Assert.Equal(wa.Dimension.End.Row, wb.Dimension.End.Row);
        var cols = Math.Max(wa.Dimension.End.Column, wb.Dimension.End.Column);
        var diffs = new List<string>();
        for (var r = 1; r <= wa.Dimension.End.Row && diffs.Count < 20; r++)
        for (var c = 1; c <= cols; c++)
        {
            var va = wa.Cells[r, c].Value;
            var vb = wb.Cells[r, c].Value;
            var ta = wa.Cells[r, c].Text;
            var tb = wb.Cells[r, c].Text;
            var sa = StyleKey(wa.Cells[r, c]);
            var sb = StyleKey(wb.Cells[r, c]);
            if (!Equals(Norm(va), Norm(vb)) || ta != tb || sa != sb)
                diffs.Add($"R{r}C{c}: epplus=[{va}]({ta}){{{sa}}} surgical=[{vb}]({tb}){{{sb}}}");
        }
        foreach (var d in diffs)
            _output.WriteLine(d);
        Assert.Empty(diffs);
    }

    private static string StyleKey(ExcelRange cell) =>
        $"{cell.Style.Numberformat.Format}|b={cell.Style.Font.Bold}|fill={cell.Style.Fill.PatternType}:{cell.Style.Fill.BackgroundColor.Rgb}|font={cell.Style.Font.Name}";

    // EPPlus 读回数字统一是 double；空串和 null 视为同一个空格
    private static object? Norm(object? v) =>
        v switch
        {
            null => null,
            string { Length: 0 } => null,
            IConvertible n and not string => Convert.ToDouble(n, CultureInfo.InvariantCulture),
            _ => v,
        };
}
