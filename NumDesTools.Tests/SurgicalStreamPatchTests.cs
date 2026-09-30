using System.Diagnostics;
using System.IO.Compression;
using System.Text;
using NumDesTools.Xlsx;
using Xunit.Abstractions;

namespace NumDesTools.Tests;

/// 流式 StreamPatchSheet 必须与整串 PatchSheet 逐字节一致（后者已由 SurgicalXlsxWriterParityTests 对 EPPlus 验证过）。
public sealed class SurgicalStreamPatchTests(ITestOutputHelper output)
{
    private static string Stream(string xml, List<CellWrite> writes, bool cf, out int removed)
    {
        using var input = new MemoryStream(new UTF8Encoding(false).GetBytes(xml));
        using var outMs = new MemoryStream();
        removed = SurgicalXlsxWriter.StreamPatchSheet(input, outMs, writes, EmptyStyles(), cf);
        return new UTF8Encoding(false).GetString(outMs.ToArray());
    }

    private static string Whole(string xml, List<CellWrite> writes, bool cf, out int removed) =>
        SurgicalXlsxWriter.PatchSheet(xml, writes, EmptyStyles(), cf, out removed);

    // 一个最小 styles.xml：足够让 WithFormat 新建 xf
    private static SurgicalXlsxWriter.StylesPatch EmptyStyles()
    {
        using var ms = new MemoryStream();
        using (var z = new ZipArchive(ms, ZipArchiveMode.Create, true))
        using (var w = new StreamWriter(z.CreateEntry("xl/styles.xml").Open()))
            w.Write(
                "<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><cellXfs count=\"2\"><xf numFmtId=\"0\"/><xf numFmtId=\"0\" fontId=\"1\"/></cellXfs></styleSheet>"
            );
        ms.Position = 0;
        using var zr = new ZipArchive(ms, ZipArchiveMode.Read);
        return SurgicalXlsxWriter.StylesPatch.Load(zr);
    }

    private const string Head =
        "<?xml version=\"1.0\"?><worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><dimension ref=\"A1:C5\"/><cols><col min=\"2\" max=\"3\" style=\"1\"/></cols><sheetData>";
    private const string Tail =
        "</sheetData><conditionalFormatting sqref=\"B1:B9\"><cfRule type=\"duplicateValues\" dxfId=\"0\" priority=\"1\"/></conditionalFormatting><pageMargins left=\"0.7\"/></worksheet>";

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void Synthetic_StreamEqualsWhole(bool cf)
    {
        var rows = new StringBuilder();
        for (var r = 1; r <= 5; r++)
            rows.Append(
                $"<row r=\"{r}\" spans=\"1:3\"><c r=\"B{r}\" s=\"1\"><v>{r}</v></c><c r=\"C{r}\" t=\"inlineStr\"><is><t>x{r}</t></is></c></row>"
            );
        rows.Append("<row r=\"8\"/>");
        var xml = Head + rows + Tail;
        List<CellWrite> writes =
        [
            new(2, 3, "改<&>"),
            new(3, 2, "123"),
            new(4, 4, "新列"),
            new(6, 2, "6"),
            new(7, 3, "0.5"),
            new(8, 2, "8"),
            new(12, 2, "12"),
        ];
        var a = Whole(xml, writes, cf, out var ra);
        var b = Stream(xml, writes, cf, out var rb);
        Assert.Equal(a, b);
        Assert.Equal(ra, rb);
    }

    // 大表用 feature/MarchHare 上的 Item（22MB，sheet 解压 245MB）：整串版本在测试进程里也会 OOM，
    // 所以这里只跑流式版，并把结果重新读出来核对新增/修改的格子
    [Trait("Category", "LocalData")]
    [Theory]
    [InlineData("Type")]
    [InlineData("Drop")]
    [InlineData("Icon")]
    public void RealSheet_StreamEqualsWhole(string table)
    {
        var path = $@"C:\M1Work\Public\Excels\Tables\{table}.xlsx";
        if (!File.Exists(path))
            return;
        string xml;
        SurgicalXlsxWriter.StylesPatch StylesOf()
        {
            using var z = ZipFile.OpenRead(path);
            return SurgicalXlsxWriter.StylesPatch.Load(z);
        }
        using (var z = ZipFile.OpenRead(path))
            xml = SurgicalXlsxWriter.ReadEntry(z, "xl/worksheets/sheet1.xml");
        var endRow = int.Parse(
            System
                .Text.RegularExpressions.Regex.Match(
                    xml,
                    @"<dimension ref=""[A-Z]+\d+:[A-Z]+(\d+)"""
                )
                .Groups[1]
                .Value
        );
        var rnd = new Random(5);
        var writes = Enumerable
            .Range(0, 60)
            .Select(i => new CellWrite(
                rnd.Next(5, endRow),
                rnd.Next(2, 8),
                i % 2 == 0 ? $"v{i}" : $"{i}"
            ))
            .Concat(
                Enumerable
                    .Range(1, 30)
                    .Select(i => new CellWrite(endRow + i, 2, $"{9_000_000_000L + i}"))
            )
            .ToList();

        var sw = Stopwatch.StartNew();
        var a = SurgicalXlsxWriter.PatchSheet(xml, writes, StylesOf(), true, out var ra);
        var tWhole = sw.ElapsedMilliseconds;
        xml = null!;
        GC.Collect();
        string b;
        int rb;
        using (var z = ZipFile.OpenRead(path))
        using (var i = z.GetEntry("xl/worksheets/sheet1.xml")!.Open())
        using (var o = new MemoryStream())
        {
            sw.Restart();
            rb = SurgicalXlsxWriter.StreamPatchSheet(i, o, writes, StylesOf(), true);
            output.WriteLine(
                $"{table}: whole={tWhole}ms stream={sw.ElapsedMilliseconds}ms out={o.Length / 1024 / 1024}MB cf={ra}"
            );
            b = new UTF8Encoding(false).GetString(o.ToArray());
        }
        Assert.Equal(ra, rb);
        Assert.True(a == b, $"首个差异位置 {a.Zip(b).TakeWhile(p => p.First == p.Second).Count()}");
    }
}
