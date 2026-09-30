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

    // 更新模式：随机挑已有行改几列（部分改成与原值相同，必须跳过不写）+ 表尾新增，
    // A=EPPlus 比对旧值后写，B=probe(extraRows) 比对旧值后手术式写，读回逐格一致
    [Theory]
    [InlineData("Item")]
    [InlineData("Type")]
    public void UpdateViaProbe_MatchesEpplusPath(string table)
    {
        var real = $@"C:\M1Work\Public\Excels\Tables\{table}.xlsx";
        if (!File.Exists(real))
            return;
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools.Tests");
        Directory.CreateDirectory(_dir);
        var a = Path.Combine(_dir, "ua.xlsx");
        var b = Path.Combine(_dir, "ub.xlsx");
        File.Copy(real, a, true);
        File.Copy(real, b, true);

        var rnd = new Random(3);
        List<(int Row, int Col, string Value)> edits;
        int endRow;
        using (var p = new ExcelPackage(new FileInfo(real)))
        {
            var ws = p.Workbook.Worksheets["Sheet1"];
            endRow = ws.Dimension.End.Row;
            var endCol = Math.Min(ws.Dimension.End.Column, 10);
            edits = Enumerable
                .Range(0, 40)
                .Select(i =>
                {
                    var r = rnd.Next(5, endRow + 1);
                    var c = rnd.Next(3, endCol + 1);
                    var old = ws.Cells[r, c].Value?.ToString() ?? "";
                    return (r, c, i % 3 == 0 ? old : "新值" + i);
                })
                .ToList();
        }
        var appends = Enumerable.Range(0, 10).Select(i => (9_100_000_000L + i).ToString()).ToList();

        int changedA = 0;
        using (var p = new ExcelPackage(new FileInfo(a)))
        {
            var ws = p.Workbook.Worksheets["Sheet1"];
            foreach (var (r, c, v) in edits)
                if ((ws.Cells[r, c].Value?.ToString() ?? "") != v)
                {
                    CellValueNormalizer.ApplyTo(ws.Cells[r, c], v);
                    changedA++;
                }
            foreach (var id in appends)
                CellValueNormalizer.ApplyTo(ws.Cells[ws.Dimension.End.Row + 1, 2], id);
            LargeTableSave.Save(p, writes: null);
        }

        var probe = SheetProbe.Read(
            b,
            "Sheet1",
            [2, 3],
            2,
            2,
            extraRows: edits.Select(e => e.Row).ToList()
        );
        var writes = new List<CellWrite>();
        var current = new Dictionary<(int, int), string>();
        string Cur(int r, int c) =>
            current.TryGetValue((r, c), out var v) ? v : probe.HeaderValue(r, c);
        foreach (var (r, c, v) in edits)
            if (Cur(r, c) != v)
            {
                writes.Add(new CellWrite(r, c, v));
                current[(r, c)] = v;
            }
        var next = probe.EndRow + 1;
        foreach (var id in appends)
            writes.Add(new CellWrite(next++, 2, id));
        Assert.Equal(changedA, writes.Count - appends.Count);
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
        var cells = edits
            .Select(e => (e.Row, e.Col))
            .Concat(Enumerable.Range(endRow - 1, 14).Select(r => (r, 2)))
            .Distinct();
        var diffs = cells
            .Where(rc =>
                wa.Cells[rc.Item1, rc.Item2].Text != wb.Cells[rc.Item1, rc.Item2].Text
                || wa.Cells[rc.Item1, rc.Item2].Style.Numberformat.Format
                    != wb.Cells[rc.Item1, rc.Item2].Style.Numberformat.Format
            )
            .Select(rc =>
                $"R{rc.Item1}C{rc.Item2} epplus=[{wa.Cells[rc.Item1, rc.Item2].Text}] probe=[{wb.Cells[rc.Item1, rc.Item2].Text}]"
            )
            .ToList();
        foreach (var d in diffs.Take(20))
            output.WriteLine(d);
        output.WriteLine(
            $"{table}: edits={edits.Count} changed={changedA} appends={appends.Count}"
        );
        Assert.Empty(diffs);
    }
}
