using NumDesTools.Xlsx;
using OfficeOpenXml;
using Xunit.Abstractions;

namespace NumDesTools.Tests;

/// 流式快路径端到端：同一批"追加到表尾"的写入，
/// A = EPPlus 打开 → 按 Dimension.End.Row+1 追加 → LargeTableSave（原路径），
/// B = SheetProbe 取 EndRow → 同样的写入 → SurgicalXlsxWriter（快路径），
/// 两份结果用 EPPlus 读回逐格一致（值/文本/数字格式），条件格式都被清掉。
[Trait("Category", "LocalData")]
public sealed class ProbeAppendEndToEndTests(ITestOutputHelper output) : IDisposable
{
    private readonly string _dir = Path.Combine(
        Path.GetTempPath(),
        "NumDesTools.Tests",
        nameof(ProbeAppendEndToEndTests),
        Guid.NewGuid().ToString("N")
    );

    public void Dispose()
    {
        try
        {
            Directory.Delete(_dir, true);
        }
        catch (IOException) { }
    }

    [Theory]
    [InlineData("Item")]
    [InlineData("Drop")]
    [InlineData("Type")]
    public void AppendViaProbe_MatchesEpplusPath(string table)
    {
        var real = $@"C:\M1Work\Public\Excels\Tables\{table}.xlsx";
        if (!File.Exists(real))
            return;
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools.Tests");
        Directory.CreateDirectory(_dir);
        var a = Path.Combine(_dir, "a.xlsx");
        var b = Path.Combine(_dir, "b.xlsx");
        File.Copy(real, a);
        File.Copy(real, b);

        // 两批（模拟两个模版条目写同一 sheet），每批 30 行，按表头取几列写
        string[] values = ["123", "0.5", "[[1,2]]", "文本", "", "{a=1}"];
        List<(int Col, string Value)> RowValues(int i, int writeCol) =>
            Enumerable
                .Range(2, Math.Min(8, writeCol - 1))
                .Select(c =>
                    (c, c == 2 ? (8_000_000_000L + i).ToString() : values[(i + c) % values.Length])
                )
                .ToList();

        // A：EPPlus 路径
        using (var p = new ExcelPackage(new FileInfo(a)))
        {
            var ws = p.Workbook.Worksheets["Sheet1"];
            var writeCol = ws.Dimension.End.Column;
            for (var i = 0; i < 60; i++)
            {
                var row = ws.Dimension.End.Row + 1;
                foreach (var (c, v) in RowValues(i, writeCol))
                    CellValueNormalizer.ApplyTo(ws.Cells[row, c], v);
            }
            LargeTableSave.Save(p, writes: null);
        }

        // B：流式路径
        var probe = SheetProbe.Read(b, "Sheet1", [2, 3], keyCol: 2, keyFromRow: 2);
        var writes = new List<CellWrite>();
        var next = probe.EndRow + 1;
        for (var i = 0; i < 60; i++)
        {
            foreach (var (c, v) in RowValues(i, probe.EndCol))
                writes.Add(new CellWrite(next, c, v));
            next++;
        }
        SurgicalXlsxWriter.Write(
            b,
            new Dictionary<string, IReadOnlyList<CellWrite>> { ["Sheet1"] = writes },
            removeConditionalFormats: true
        );

        using var pa = new ExcelPackage(new FileInfo(a));
        using var pb = new ExcelPackage(new FileInfo(b));
        var wa = pa.Workbook.Worksheets["Sheet1"];
        var wb = pb.Workbook.Worksheets["Sheet1"];
        Assert.Equal(wa.Dimension.End.Row, wb.Dimension.End.Row);
        Assert.Equal(0, wb.ConditionalFormatting.Count);
        Assert.Equal(wa.ConditionalFormatting.Count, wb.ConditionalFormatting.Count);
        var diffs = new List<string>();
        var from = probe.EndRow - 2;
        for (var r = from; r <= wa.Dimension.End.Row; r++)
        for (var c = 1; c <= wa.Dimension.End.Column; c++)
        {
            var x = wa.Cells[r, c];
            var y = wb.Cells[r, c];
            if (x.Text != y.Text || x.Style.Numberformat.Format != y.Style.Numberformat.Format)
                diffs.Add(
                    $"R{r}C{c} epplus=[{x.Text}|{x.Style.Numberformat.Format}] probe=[{y.Text}|{y.Style.Numberformat.Format}]"
                );
        }
        foreach (var d in diffs.Take(20))
            output.WriteLine(d);
        Assert.Empty(diffs);
    }
}
