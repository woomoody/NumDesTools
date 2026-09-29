using System.Diagnostics;
using NumDesTools.Xlsx;
using OfficeOpenXml;
using Xunit.Abstractions;

namespace NumDesTools.Tests;

/// SheetProbe 替代 EPPlus 打开的前提：对 LTE 导出会写的表，Dimension.End、第 2/3 行表头、
/// 第 2 列 id→行号 这三样必须与 EPPlus 读出的完全一致。
public sealed class SheetProbeParityTests(ITestOutputHelper output)
{
    private static readonly int[] HeaderRows = [2, 3];

    [Trait("Category", "LocalData")]
    [Fact]
    public void AllLargeTables_MatchEpplus()
    {
        var root = @"C:\M1Work\Public\Excels\Tables";
        if (!Directory.Exists(root))
            return;
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools.Tests");

        var files = Directory
            .GetFiles(root, "*.xlsx")
            .Where(f =>
                Path.GetFileName(f) is var n
                && !n.StartsWith('~')
                && !n.Contains('#')
                && new FileInfo(f).Length >= 300_000
            )
            .ToList();
        var diffs = new List<string>();
        var unsupported = new List<string>();
        long epMs = 0,
            probeMs = 0;
        var sw = new Stopwatch();

        foreach (var f in files)
        {
            // 先用 EPPlus 取期望值再释放，probe 读文件时不与 EPPlus 同时持有句柄
            sw.Restart();
            var expected = ReadWithEpplus(f);
            epMs += sw.ElapsedMilliseconds;

            foreach (var (sheet, exp) in expected)
            {
                var tag = $"{Path.GetFileName(f)}[{sheet}]";
                sw.Restart();
                SheetProbe probe;
                try
                {
                    probe = SheetProbe.Read(f, sheet, HeaderRows, keyCol: 2, keyFromRow: 2);
                }
                catch (SurgicalWriteUnsupportedException e)
                {
                    unsupported.Add($"{tag}: {e.Message}");
                    continue;
                }
                probeMs += sw.ElapsedMilliseconds;

                if (probe.EndRow != exp.EndRow || probe.EndCol != exp.EndCol)
                    diffs.Add(
                        $"{tag} Dimension epplus=({exp.EndRow},{exp.EndCol}) probe=({probe.EndRow},{probe.EndCol})"
                    );
                foreach (var ((r, c), e) in exp.Header)
                    if (probe.HeaderValue(r, c) is var a && a != e)
                        diffs.Add($"{tag} R{r}C{c} epplus=[{e}] probe=[{a}]");
                if (!exp.Keys.SequenceEqual(probe.Keys))
                {
                    var first = exp.Keys.Zip(probe.Keys).FirstOrDefault(z => z.First != z.Second);
                    diffs.Add(
                        $"{tag} keys epplus={exp.Keys.Count} probe={probe.Keys.Count} first={first.First}/{first.Second}"
                    );
                }
            }
            if (diffs.Count > 40)
                break;
        }

        output.WriteLine(
            $"files={files.Count} epplus={epMs}ms probe={probeMs}ms unsupported={unsupported.Count}"
        );
        foreach (var u in unsupported.Take(15))
            output.WriteLine("unsupported " + u);
        foreach (var d in diffs.Take(40))
            output.WriteLine(d);
        Assert.Empty(diffs);
    }

    // 更新模式要按行比对旧值：抽样任意行的全部列，probe(extraRows) 与 EPPlus Value?.ToString() 一致
    [Trait("Category", "LocalData")]
    [Theory]
    [InlineData("Item")]
    [InlineData("Type")]
    [InlineData("Icon")]
    [InlineData("Drop")]
    [InlineData("FindTargetTemplateData")]
    public void ArbitraryRows_MatchEpplus(string table)
    {
        var path = $@"C:\M1Work\Public\Excels\Tables\{table}.xlsx";
        if (!File.Exists(path))
            return;
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools.Tests");
        Dictionary<(int, int), string> expected = [];
        int endRow,
            endCol;
        List<int> rows;
        using (var p = new ExcelPackage(new FileInfo(path)))
        {
            var ws = p.Workbook.Worksheets["Sheet1"];
            endRow = ws.Dimension.End.Row;
            endCol = ws.Dimension.End.Column;
            var rnd = new Random(7);
            rows = Enumerable
                .Range(0, 400)
                .Select(_ => rnd.Next(4, endRow + 1))
                .Distinct()
                .ToList();
            rows.Add(endRow);
            foreach (var r in rows)
                for (var c = 1; c <= endCol; c++)
                    expected[(r, c)] = ws.Cells[r, c].Value?.ToString() ?? "";
        }

        var probe = SheetProbe.Read(path, "Sheet1", [2, 3], 2, 2, extraRows: rows);
        var diffs = expected
            .Where(kv => probe.HeaderValue(kv.Key.Item1, kv.Key.Item2) != kv.Value)
            .Select(kv =>
                $"R{kv.Key.Item1}C{kv.Key.Item2} epplus=[{kv.Value}] probe=[{probe.HeaderValue(kv.Key.Item1, kv.Key.Item2)}]"
            )
            .Take(20)
            .ToList();
        foreach (var d in diffs)
            output.WriteLine(d);
        output.WriteLine($"{table}: rows={rows.Count} cells={expected.Count}");
        Assert.Empty(diffs);
    }

    [Trait("Category", "LocalData")]
    [Fact]
    public void ProbeCost_Item()
    {
        var path = @"C:\M1Work\Public\Excels\Tables\Item.xlsx";
        if (!File.Exists(path))
            return;
        var sw = Stopwatch.StartNew();
        SheetProbe.Read(path, "Sheet1", [2, 3], 2, 2);
        var a = sw.ElapsedMilliseconds;
        sw.Restart();
        SheetProbe.Read(
            path,
            "Sheet1",
            [2, 3],
            2,
            2,
            extraRows: Enumerable.Range(5, 3000).ToList()
        );
        var b = sw.ElapsedMilliseconds;
        GC.Collect();
        var before = GC.GetTotalMemory(true);
        sw.Restart();
        var all = SheetProbe.Read(path, "Sheet1", [2, 3], 2, 2, allRows: true);
        var c = sw.ElapsedMilliseconds;
        var mem = (GC.GetTotalMemory(false) - before) / 1024 / 1024;
        output.WriteLine(
            $"probe={a}ms probe+3000rows={b}ms allRows={c}ms mem~{mem}MB rows={all.Header.Count}"
        );
        GC.KeepAlive(all);
    }

    private sealed record Expected(
        int EndRow,
        int EndCol,
        Dictionary<(int, int), string> Header,
        List<(int, string)> Keys
    );

    private static Dictionary<string, Expected> ReadWithEpplus(string path)
    {
        var result = new Dictionary<string, Expected>();
        using var p = new ExcelPackage(new FileInfo(path));
        foreach (var ws in p.Workbook.Worksheets)
        {
            if (ws.Dimension is null)
                continue;
            var endRow = ws.Dimension.End.Row;
            var endCol = ws.Dimension.End.Column;
            var header = new Dictionary<(int, int), string>();
            foreach (var r in HeaderRows)
                for (var c = 2; c <= endCol; c++)
                    header[(r, c)] = ws.Cells[r, c].Value?.ToString() ?? "";
            var keys = new List<(int, string)>();
            for (var r = 2; r <= endRow; r++)
                if (ws.Cells[r, 2].Value?.ToString() is { Length: > 0 } v)
                    keys.Add((r, v));
            result[ws.Name] = new Expected(endRow, endCol, header, keys);
        }
        return result;
    }
}
