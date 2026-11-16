using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using NumDesTools.Xlsx;
using OfficeOpenXml;

namespace NumDesTools.Tests;

public sealed class SurgicalFallbackNamespaceTests : IDisposable
{
    private readonly string _dir = Path.Combine(Path.GetTempPath(), "fallback-ns-" + Guid.NewGuid().ToString("N"));

    [Fact]
    public void LargeTable_PrefixedRows_FallsBackAndReportsConditionalFormatRemoval()
    {
        Directory.CreateDirectory(_dir);
        var path = Path.Combine(_dir, "fixture.xlsx");
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools.Tests");
        using (var package = new ExcelPackage())
        {
            var sheet = package.Workbook.Worksheets.Add("Sheet1");
            sheet.Cells[2, 2].Value = "id";
            sheet.Cells[2, 3].Value = "name";
            sheet.Cells[5, 2].Value = "1001";
            sheet.Cells[5, 3].Value = "旧值";
            sheet.Cells[5, 3].Style.Font.Bold = true;
            sheet.Cells[5, 4].Formula = "1+2";
            sheet.Cells["B5:B8"].ConditionalFormatting.AddDuplicateValues();
            var other = package.Workbook.Worksheets.Add("#备注");
            other.Cells[1, 1].Value = "保留";
            other.Cells["A1:A5"].ConditionalFormatting.AddDuplicateValues();
            package.SaveAs(new FileInfo(path));
        }
        using (var zip = ZipFile.Open(path, ZipArchiveMode.Update))
        {
            var entry = zip.GetEntry("xl/worksheets/sheet1.xml")!;
            string xml;
            using (var input = new StreamReader(entry.Open(), Encoding.UTF8)) xml = input.ReadToEnd();
            var mixed = Regex.Replace(xml, @"<(\/?)(row)(?=[\s/>])", "<$1x:$2");
            Assert.NotEqual(xml, mixed);
            mixed = mixed.Replace("<worksheet", "<worksheet xmlns:x=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"", StringComparison.Ordinal);
            entry.Delete();
            using (var output = new StreamWriter(zip.CreateEntry("xl/worksheets/sheet1.xml").Open(), new UTF8Encoding(false))) output.Write(mixed);
            using var padding = zip.CreateEntry("scratch-padding.bin", System.IO.Compression.CompressionLevel.NoCompression).Open();
            padding.Write(new byte[1_210_000]);
        }
        Assert.True(LargeTableSave.IsLarge(path));
        int removed;
        using (var package = new ExcelPackage(new FileInfo(path)))
        {
            Assert.Equal("旧值", package.Workbook.Worksheets["Sheet1"].Cells[5, 3].Value);
            package.Workbook.Worksheets["Sheet1"].Cells[5, 3].Value = "更新";
            removed = LargeTableSave.Save(package, new Dictionary<string, IReadOnlyList<CellWrite>>
            {
                ["Sheet1"] = [new CellWrite(5, 3, "更新")],
            });
        }
        Assert.Equal(1, removed);
        using var check = new ExcelPackage(new FileInfo(path));
        var saved = check.Workbook.Worksheets["Sheet1"];
        Assert.Equal("1001", saved.Cells[5, 2].Value);
        Assert.Equal("更新", saved.Cells[5, 3].Value);
        Assert.True(saved.Cells[5, 3].Style.Font.Bold);
        Assert.Equal("1+2", saved.Cells[5, 4].Formula);
        Assert.Equal(0, saved.ConditionalFormatting.Count);
        Assert.Equal("保留", check.Workbook.Worksheets["#备注"].Cells[1, 1].Value);
        Assert.Equal(1, check.Workbook.Worksheets["#备注"].ConditionalFormatting.Count);
    }

    public void Dispose()
    {
        if (Directory.Exists(_dir)) Directory.Delete(_dir, recursive: true);
    }
}
