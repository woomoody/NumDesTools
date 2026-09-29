using System.Reflection;
using NumDesTools.ExcelToLua;
using OfficeOpenXml;

namespace NumDesTools.Tests;

/// 合成各种真实表里少见的单元格形态，逐格比对流式读取与 NPOI 的结果。
[Collection(nameof(ExcelReaderGlobalState))]
public sealed class FastXlsxReaderEdgeCaseTests : IDisposable
{
    private static readonly MethodInfo ReadFast = typeof(ExcelReader).GetMethod(
        "ReadFast",
        BindingFlags.NonPublic | BindingFlags.Static
    )!;

    private readonly string _dir = Path.Combine(
        Path.GetTempPath(),
        "NumDesTools.Tests",
        nameof(FastXlsxReaderEdgeCaseTests),
        Guid.NewGuid().ToString("N")
    );

    public FastXlsxReaderEdgeCaseTests()
    {
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools.Tests");
        Directory.CreateDirectory(_dir);
    }

    public void Dispose()
    {
        ExcelReader.UseFastReader = true;
        try
        {
            Directory.Delete(_dir, true);
        }
        catch (IOException) { }
    }

    [Fact]
    public void MixedCellKinds_MatchNpoi()
    {
        var path = Path.Combine(_dir, "Edge.xlsx");
        using (var pkg = new ExcelPackage())
        {
            var ws = pkg.Workbook.Worksheets.Add("Edge");
            ws.Cells[1, 2].Value = "边界用例";
            string[] names =
            [
                "id",
                "b",
                "d",
                "pct",
                "f",
                "fs",
                "txt",
                "big",
                "neg",
                "sci",
                "empty",
            ];
            string[] types =
            [
                "int",
                "bool",
                "string",
                "number",
                "number",
                "string",
                "string",
                "number",
                "number",
                "number",
                "string",
            ];
            for (var c = 0; c < names.Length; c++)
            {
                ws.Cells[2, c + 2].Value = names[c];
                ws.Cells[3, c + 2].Value = types[c];
                ws.Cells[4, c + 2].Value = "说明" + c;
            }

            for (var r = 5; r <= 12; r++)
            {
                var i = r - 4;
                ws.Cells[r, 2].Value = i;
                ws.Cells[r, 3].Value = i % 2 == 0;
                ws.Cells[r, 4].Value = new DateTime(2024, 1, i, 13, 5, 0);
                ws.Cells[r, 4].Style.Numberformat.Format =
                    i % 2 == 0 ? "yyyy-mm-dd" : "m/d/yy h:mm";
                ws.Cells[r, 5].Value = 0.125 * i;
                ws.Cells[r, 5].Style.Numberformat.Format = "0.00%";
                ws.Cells[r, 6].Formula = $"B{r}*1.5";
                ws.Cells[r, 7].Formula = $"\"x\"&B{r}";
                ws.Cells[r, 8].Value = i switch
                {
                    1 => "含_x0041_转义",
                    2 => "  前后空格  ",
                    3 => "多\n行",
                    4 => "",
                    _ => "中文" + i,
                };
                ws.Cells[r, 9].Value = 1234567890123.0 + i;
                ws.Cells[r, 10].Value = -0.1 * i;
                ws.Cells[r, 11].Value = 1.5e-7 * i;
                // 第 12 列故意留空，第 9 行整行只有 id
                if (r == 9)
                    for (var c = 3; c <= 11; c++)
                        ws.Cells[r, c].Value = null;
            }

            ws.Cells[8, 8].RichText.Add("富");
            ws.Cells[8, 8].RichText.Add("文本").Bold = true;

            pkg.Workbook.Worksheets.Add("中文sheet被跳过").Cells[1, 1].Value = "x";
            pkg.Workbook.Worksheets.Add("#hidden").Cells[1, 1].Value = "x";
            pkg.Workbook.Worksheets.Add("s_server").Cells[1, 1].Value = "x";
            var second = pkg.Workbook.Worksheets.Add("Second");
            second.Cells[1, 2].Value = "desc";
            second.Cells[2, 2].Value = "id";
            second.Cells[3, 2].Value = "int=0";
            second.Cells[4, 2].Value = "d";
            second.Cells[5, 2].Value = 7;
            pkg.Workbook.Worksheets.Add("EmptySheet");

            pkg.Workbook.Calculate();
            pkg.SaveAs(new FileInfo(path));
        }

        foreach (var single in new[] { false, true })
            Assert.Equal(DumpNpoi(path, single), DumpFast(path, single));
    }

    [Fact]
    public void BlankIdRow_BothReadersThrowSameMessage()
    {
        var path = Path.Combine(_dir, "BlankId.xlsx");
        using (var pkg = new ExcelPackage())
        {
            var ws = pkg.Workbook.Worksheets.Add("T");
            ws.Cells[1, 2].Value = "desc";
            ws.Cells[2, 2].Value = "id";
            ws.Cells[3, 2].Value = "int";
            ws.Cells[5, 2].Value = 1;
            ws.Cells[6, 3].Value = "只有第二列";
            pkg.SaveAs(new FileInfo(path));
        }

        ExcelReader.UseFastReader = false;
        var npoi = Assert.ThrowsAny<Exception>(() => ExcelReader.Read(path, 1, 1, isLog: false));
        var fast = Assert.Throws<TargetInvocationException>(() =>
            ReadFast.Invoke(null, [path, 1, 1, false, false, false])
        );
        Assert.Equal(npoi.Message, fast.InnerException!.Message);
    }

    private static string DumpNpoi(string path, bool single)
    {
        ExcelReader.UseFastReader = false;
        return Dump(ExcelReader.Read(path, 1, 1, single, isLog: false));
    }

    private static string DumpFast(string path, bool single) =>
        Dump((List<SheetData>)ReadFast.Invoke(null, [path, 1, 1, single, false, false])!);

    private static string Dump(List<SheetData> sheets) =>
        string.Join(
            "\n",
            sheets.Select(s =>
                $"{s.name}|{s.desc}|{s.hadDefaultValue}\n"
                + string.Join(
                    "\n",
                    s.fields.Select(f => $"F {f.col}|{f.type}|{f.name}|{f.desc}|{f.defaultValue}")
                )
                + "\n"
                + string.Join(
                    "\n",
                    s.rows.Select(r =>
                        string.Join("\u0001", r.cells.Select(c => $"{c.row},{c.col}={c.value}"))
                    )
                )
            )
        );
}
