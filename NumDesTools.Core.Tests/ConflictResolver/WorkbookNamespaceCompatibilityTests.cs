using System.IO.Compression;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using NumDesTools.ConflictResolver;
using NumDesTools.Xlsx;
using OfficeOpenXml;
using Xunit.Abstractions;

namespace NumDesTools.Tests;

public sealed class WorkbookNamespaceCompatibilityTests : IDisposable
{
    private readonly ITestOutputHelper _output;
    private readonly string _directory = Path.Combine(Path.GetTempPath(), "xlsx-ns-" + Guid.NewGuid().ToString("N"));

    public WorkbookNamespaceCompatibilityTests(ITestOutputHelper output) => _output = output;

    [Theory]
    [InlineData("x")]
    [InlineData("spreadsheet")]
    public void Diff_RecognizesWorkbookSheetNamespacePrefix(string prefix)
    {
        var ours = CreateWorkbook("旧值");
        var theirs = CreateWorkbook("新值");
        PrefixWorkbookElements(ours, prefix);
        PrefixWorkbookElements(theirs, prefix);

        var diff = ExcelConflictDiffer.Diff(ours, theirs);

        var row = Assert.Single(diff.Sheets.Single().Rows, r => r.RowKey == "1001");
        var cell = Assert.Single(row.Cells);
        Assert.Equal("name", cell.ColName);
        Assert.Equal("旧值", cell.OursValue);
        Assert.Equal("新值", cell.TheirsValue);
    }

    [Fact]
    public void Diff_RecognizesRelationshipPrefixesAndEscapedSheetName()
    {
        var ours = CreateWorkbook("旧值", "A & B");
        var theirs = CreateWorkbook("新值", "A & B");
        foreach (var path in new[] { ours, theirs })
        {
            PrefixWorkbookElements(path, "w");
            RewriteEntry(path, "xl/workbook.xml", xml => xml.Replace("xmlns:r=", "xmlns:link=").Replace("r:id=", "link:id="));
            RewriteEntry(path, "xl/_rels/workbook.xml.rels", xml =>
            {
                xml = Regex.Replace(xml, @"<(\/?)(Relationships|Relationship)(?=[\s/>])", "<$1p:$2");
                return xml.Replace("<p:Relationships", "<p:Relationships xmlns:p=\"http://schemas.openxmlformats.org/package/2006/relationships\"");
            });
        }

        var diff = ExcelConflictDiffer.Diff(ours, theirs);
        var row = Assert.Single(diff.Sheets.Single().Rows, r => r.RowKey == "1001");
        Assert.Equal("新值", Assert.Single(row.Cells).TheirsValue);
    }

    [Fact]
    public void SurgicalWrite_WithPrefixedWorkbookRefusesWithoutChangingOriginalBytes()
    {
        var path = CreateWorkbook("旧值");
        PrefixWorkbookElements(path, "x");
        var before = SHA256.HashData(File.ReadAllBytes(path));
        Assert.Throws<SurgicalWriteUnsupportedException>(() => SurgicalXlsxWriter.Write(path,
            new Dictionary<string, IReadOnlyList<CellWrite>> { ["Sheet1"] = [new CellWrite(5, 3, "更新")] }));
        Assert.Equal(before, SHA256.HashData(File.ReadAllBytes(path)));
    }

    [Fact]
    public void SurgicalWrite_PrefixedWorksheetFailsWithoutChangingOriginalBytes()
    {
        var path = CreateWorkbook("旧值");
        RewriteEntry(path, "xl/worksheets/sheet1.xml", xml =>
        {
            xml = Regex.Replace(xml, @"<(\/?)([A-Za-z][\w.-]*)(?=[\s/>])", "<$1x:$2");
            return xml.Replace("<x:worksheet", "<x:worksheet xmlns:x=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"");
        });
        var before = SHA256.HashData(File.ReadAllBytes(path));

        Assert.Throws<SurgicalWriteUnsupportedException>(() => SurgicalXlsxWriter.Write(path,
            new Dictionary<string, IReadOnlyList<CellWrite>> { ["Sheet1"] = [new CellWrite(5, 3, "更新")] }));

        Assert.Equal(before, SHA256.HashData(File.ReadAllBytes(path)));
        Assert.False(File.Exists(path + ".surgical.tmp"));
    }

    [Theory]
    [InlineData("External")]
    [InlineData("WrongType")]
    [InlineData("MissingPart")]
    public void SurgicalWrite_RejectsUnsafeRelationshipWithoutChangingOriginalBytes(string variant)
    {
        var path = CreateWorkbook("旧值");
        RewriteEntry(path, "xl/_rels/workbook.xml.rels", xml =>
        {
            var document = System.Xml.Linq.XDocument.Parse(xml);
            var relationship = document.Root!.Elements().Single(e =>
                ((string?)e.Attribute("Type"))?.EndsWith("/worksheet", StringComparison.Ordinal) == true);
            if (variant == "External") relationship.SetAttributeValue("TargetMode", "External");
            if (variant == "WrongType") relationship.SetAttributeValue("Type", "http://invalid/worksheet");
            if (variant == "MissingPart") relationship.SetAttributeValue("Target", "/xl/worksheets/missing.xml");
            return document.ToString();
        });
        var before = SHA256.HashData(File.ReadAllBytes(path));
        Assert.Throws<SurgicalWriteUnsupportedException>(() => SurgicalXlsxWriter.Write(path,
            new Dictionary<string, IReadOnlyList<CellWrite>> { ["Sheet1"] = [new CellWrite(5, 3, "更新")] }));
        Assert.Equal(before, SHA256.HashData(File.ReadAllBytes(path)));
    }

    [Theory]
    [InlineData("row")]
    [InlineData("c")]
    public void SurgicalWrite_MixedNamespacePrefixesMustNotSilentlyDamageData(string element)
    {
        var path = CreateWorkbook("旧值");
        RewriteEntry(path, "xl/worksheets/sheet1.xml", xml =>
        {
            var pattern = $@"<(\/?){element}(?=[\s/>])";
            Assert.Matches(pattern, xml);
            xml = Regex.Replace(xml, pattern, $"<$1x:{element}");
            return xml.Replace("<worksheet", "<worksheet xmlns:x=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"", StringComparison.Ordinal);
        });
        using (var beforePackage = new ExcelPackage(new FileInfo(path)))
            Assert.Equal("旧值", beforePackage.Workbook.Worksheets["Sheet1"].Cells[5, 3].Value);
        var before = SHA256.HashData(File.ReadAllBytes(path));

        var error = Record.Exception(() => SurgicalXlsxWriter.Write(path,
            new Dictionary<string, IReadOnlyList<CellWrite>> { ["Sheet1"] = [new CellWrite(5, 3, "更新")] }));
        if (error != null)
        {
            _output.WriteLine($"{element}: rejected with {error.GetType().Name}: {error.Message}");
            Assert.IsType<SurgicalWriteUnsupportedException>(error);
            Assert.Equal(before, SHA256.HashData(File.ReadAllBytes(path)));
            return;
        }

        _output.WriteLine($"{element}: writer returned success, checking worksheet contents");
        using (var zip = ZipFile.OpenRead(path))
        using (var stream = zip.GetEntry("xl/worksheets/sheet1.xml")!.Open())
        {
            var document = System.Xml.Linq.XDocument.Load(stream);
            System.Xml.Linq.XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            var rows = document.Descendants(ns + "row").Where(row => (string?)row.Attribute("r") == "5").ToList();
            Assert.True(rows.Count == 1, $"{element}: write succeeded but row 5 occurs {rows.Count} times");
            var cells = rows[0].Elements(ns + "c").Where(cell => (string?)cell.Attribute("r") == "C5").ToList();
            Assert.True(cells.Count == 1, $"{element}: write succeeded but C5 occurs {cells.Count} times");
        }
        using var afterPackage = new ExcelPackage(new FileInfo(path));
        Assert.Equal("1001", afterPackage.Workbook.Worksheets["Sheet1"].Cells[5, 2].Value);
        Assert.Equal("更新", afterPackage.Workbook.Worksheets["Sheet1"].Cells[5, 3].Value);
    }

    [Theory]
    [InlineData("row-entity")]
    [InlineData("cell-entity")]
    [InlineData("row-single-quote")]
    public void SurgicalWrite_UnusualAddressSpellingMustPreserveOriginal(string variant)
    {
        var path = CreateWorkbook("旧值");
        RewriteEntry(path, "xl/worksheets/sheet1.xml", xml =>
        {
            var pattern = variant == "cell-entity" ? @"(<c\b[^>]*\br=)""C5""" : @"(<row\b[^>]*\br=)""5""";
            var replacement = variant switch
            {
                "cell-entity" => "$1\"&#67;5\"",
                "row-entity" => "$1\"&#53;\"",
                _ => "$1'5'",
            };
            var modified = Regex.Replace(xml, pattern, replacement);
            Assert.NotEqual(xml, modified);
            return modified;
        });
        using (var package = new ExcelPackage(new FileInfo(path)))
            Assert.Equal("旧值", package.Workbook.Worksheets["Sheet1"].Cells[5, 3].Value);
        var before = SHA256.HashData(File.ReadAllBytes(path));
        Assert.Throws<SurgicalWriteUnsupportedException>(() => SurgicalXlsxWriter.Write(path,
            new Dictionary<string, IReadOnlyList<CellWrite>> { ["Sheet1"] = [new CellWrite(5, 3, "更新")] }));
        Assert.Equal(before, SHA256.HashData(File.ReadAllBytes(path)));
    }

    [Fact]
    public void SurgicalWrite_PrefixedStyleEntriesMustNotWrite()
    {
        var path = CreateWorkbook("旧值");
        using (var package = new ExcelPackage(new FileInfo(path)))
        {
            package.Workbook.Worksheets["Sheet1"].Cells[5, 3].Style.Font.Bold = true;
            package.Workbook.Worksheets["Sheet1"].Cells[5, 4].Style.Font.Italic = true;
            package.Save();
        }
        RewriteEntry(path, "xl/styles.xml", xml =>
        {
            var cellXfs = Regex.Match(xml, @"<cellXfs\b[^>]*>.*?</cellXfs>", RegexOptions.Singleline);
            Assert.True(cellXfs.Success);
            var entries = Regex.Matches(cellXfs.Value, @"<xf\b[^>]*/>");
            Assert.True(entries.Count >= 3);
            var last = entries[^1];
            var position = cellXfs.Index + last.Index;
            var result = xml.Insert(position + 1, "x:");
            return result.Replace("<styleSheet", "<styleSheet xmlns:x=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"", StringComparison.Ordinal);
        });
        var before = SHA256.HashData(File.ReadAllBytes(path));
        Assert.Throws<SurgicalWriteUnsupportedException>(() => SurgicalXlsxWriter.Write(path,
            new Dictionary<string, IReadOnlyList<CellWrite>> { ["Sheet1"] = [new CellWrite(5, 2, "123")] }));
        Assert.Equal(before, SHA256.HashData(File.ReadAllBytes(path)));
    }

    [Fact]
    public void SurgicalWrite_SecondSheetUnsupported_DoesNotPublishFirstSheet()
    {
        var path = CreateWorkbook("旧值");
        using (var package = new ExcelPackage(new FileInfo(path)))
        {
            var second = package.Workbook.Worksheets.Add("Second");
            second.Cells[5, 2].Value = "2002";
            second.Cells[5, 3].Value = "原值";
            package.Save();
        }
        RewriteEntry(path, "xl/worksheets/sheet2.xml", xml =>
        {
            var result = Regex.Replace(xml, @"<(\/?)(row)(?=[\s/>])", "<$1x:$2");
            Assert.NotEqual(xml, result);
            return result.Replace("<worksheet", "<worksheet xmlns:x=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"", StringComparison.Ordinal);
        });
        var before = SHA256.HashData(File.ReadAllBytes(path));
        Assert.Throws<SurgicalWriteUnsupportedException>(() => SurgicalXlsxWriter.Write(path,
            new Dictionary<string, IReadOnlyList<CellWrite>>
            {
                ["Sheet1"] = [new CellWrite(5, 3, "更新一")],
                ["Second"] = [new CellWrite(5, 3, "更新二")],
            }));
        Assert.Equal(before, SHA256.HashData(File.ReadAllBytes(path)));
        Assert.False(File.Exists(path + ".surgical.tmp"));
    }

    private string CreateWorkbook(string value, string sheetName = "Sheet1")
    {
        Directory.CreateDirectory(_directory);
        var path = Path.Combine(_directory, Guid.NewGuid().ToString("N") + ".xlsx");
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools.Tests");
        using var package = new ExcelPackage();
        var sheet = package.Workbook.Worksheets.Add(sheetName);
        sheet.Cells[2, 1].Value = "#注";
        sheet.Cells[2, 2].Value = "id";
        sheet.Cells[2, 3].Value = "name";
        sheet.Cells[3, 2].Value = "int";
        sheet.Cells[3, 3].Value = "string";
        sheet.Cells[4, 2].Value = "编号";
        sheet.Cells[4, 3].Value = "名称";
        sheet.Cells[5, 2].Value = "1001";
        sheet.Cells[5, 3].Value = value;
        package.SaveAs(new FileInfo(path));
        return path;
    }

    private static void PrefixWorkbookElements(string path, string prefix)
    {
        RewriteEntry(path, "xl/workbook.xml", xml =>
        {
            xml = Regex.Replace(xml, @"<(\/?)(workbook|sheets|sheet)(?=[\s/>])", $"<$1{prefix}:$2");
            return xml.Replace($"<{prefix}:workbook", $"<{prefix}:workbook xmlns:{prefix}=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"", StringComparison.Ordinal);
        });
    }

    private static void RewriteEntry(string path, string entryPath, Func<string, string> transform)
    {
        using var zip = ZipFile.Open(path, ZipArchiveMode.Update);
        var entry = zip.GetEntry(entryPath)!;
        string xml;
        using (var reader = new StreamReader(entry.Open(), Encoding.UTF8))
            xml = reader.ReadToEnd();
        entry.Delete();
        using var writer = new StreamWriter(zip.CreateEntry(entryPath).Open(), new UTF8Encoding(false));
        writer.Write(transform(xml));
    }

    public void Dispose()
    {
        if (Directory.Exists(_directory)) Directory.Delete(_directory, recursive: true);
    }
}
