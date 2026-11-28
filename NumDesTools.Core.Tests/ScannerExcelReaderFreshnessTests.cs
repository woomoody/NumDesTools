using System.Globalization;
using System.IO.Compression;
using System.Text;
using NumDesTools.Scanner;
using OfficeOpenXml;

namespace NumDesTools.Core.Tests;

public sealed class ScannerExcelReaderFreshnessTests : IDisposable
{
    private readonly string _directory = Path.Combine(Path.GetTempPath(), "scanner-reader-" + Guid.NewGuid().ToString("N"));
    private readonly string _path;

    public ScannerExcelReaderFreshnessTests()
    {
        Directory.CreateDirectory(_directory);
        _path = Path.Combine(_directory, "fixture.xlsx");
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        using var package = new ExcelPackage();
        var sheet = package.Workbook.Worksheets.Add("first");
        sheet.Cells[1, 1].Value = "#";
        sheet.Cells[2, 2].Value = "id";
        sheet.Cells[5, 2].Value = "old-value";
        sheet.Cells[2, 3].Value = "amount";
        sheet.Cells[5, 3].Value = 1234.5;
        sheet.Cells[5, 3].Style.Numberformat.Format = "0.00";
        var second = package.Workbook.Worksheets.Add("second");
        second.Cells[1, 1].Value = "#";
        second.Cells[2, 2].Value = "id";
        second.Cells[5, 2].Value = "other";
        package.SaveAs(new FileInfo(_path));
        // Repack the shared string entry without compression so a same-length edit is a valid ZIP.
        ReplaceSharedString("old-value", "old-value");
    }

    [Fact]
    public void WarmRead_SeesEqualLengthReplacementWithRestoredTimestamp()
    {
        Assert.Equal("old-value", ReadId());
        var timestamp = File.GetLastWriteTimeUtc(_path);
        var length = new FileInfo(_path).Length;
        ReplaceSharedString("old-value", "new-value");
        File.SetLastWriteTimeUtc(_path, timestamp);
        Assert.Equal(length, new FileInfo(_path).Length);
        Assert.Equal(timestamp, File.GetLastWriteTimeUtc(_path));
        using (var oracle = new ExcelPackage(new FileInfo(_path)))
            Assert.Equal("new-value", oracle.Workbook.Worksheets[0].Cells[5, 2].Text);
        Assert.Equal("new-value", ReadId());
        Assert.Contains("new-value", ExcelReader.ReadKeySet(_path, "id"));
    }

    [Fact]
    public void TableValidator_ObservesChangedIdAfterWarmRead()
    {
        var definition = new TableDef { ExcelFile = "fixture.xlsx" };
        Assert.Empty(L1_TableValidator.Validate(_path, definition).Issues);
        var timestamp = File.GetLastWriteTimeUtc(_path);
        var length = new FileInfo(_path).Length;
        ReplaceSharedString("old-value", "000000000");
        File.SetLastWriteTimeUtc(_path, timestamp);
        Assert.Equal(length, new FileInfo(_path).Length);
        Assert.Contains(L1_TableValidator.Validate(_path, definition).Issues,
            issue => issue.Field == "id" && issue.Level == Severity.Error);
    }

    [ScannerWindowsFact]
    public void RefValidator_ObservesChangedTargetAndReportsLockedTarget()
    {
        var source = Path.Combine(_directory, "source.xlsx");
        File.Copy(_path, source);
        var definition = new TableDef
        {
            ExcelFile = "source.xlsx",
            Fields = [new FieldDef { Name = "id", RefTable = "Tables.Target" }],
        };
        var rules = new ActivityTableRules
        {
            Tables = [new TableDef { LuaKey = "Tables.Target", ExcelFile = "fixture.xlsx", KeyField = "id" }],
        };
        Assert.Empty(L2_RefValidator.Validate(_directory, definition, rules).Issues);
        var timestamp = File.GetLastWriteTimeUtc(_path);
        var length = new FileInfo(_path).Length;
        ReplaceSharedString("old-value", "new-value");
        File.SetLastWriteTimeUtc(_path, timestamp);
        Assert.Equal(length, new FileInfo(_path).Length);
        var report = L2_RefValidator.Validate(_directory, definition, rules);
        Assert.Contains(report.Issues, issue => issue.Message.Contains("old-value"));
        using (new FileStream(_path, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
            Assert.NotNull(Record.Exception(() => L2_RefValidator.Validate(_directory, definition, rules)));
        Assert.Contains(L2_RefValidator.Validate(_directory, definition, rules).Issues,
            issue => issue.Message.Contains("old-value"));
    }

    [Fact]
    public void UnchangedWarmRead_ReusesDetachedRows()
    {
        var original = CultureInfo.CurrentCulture;
        try
        {
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo("en-US");
            var first = ExcelReader.Read(_path);
            var second = ExcelReader.Read(_path);
            Assert.Same(first.Fields, second.Fields);
            Assert.Same(first.Rows, second.Rows);
        }
        finally { CultureInfo.CurrentCulture = original; }
    }

    [Fact]
    public void CorruptReplacement_ThrowsAndOriginalBytesRecover()
    {
        Assert.Equal("old-value", ReadId());
        var original = File.ReadAllBytes(_path);
        var timestamp = File.GetLastWriteTimeUtc(_path);
        File.WriteAllBytes(_path, new byte[original.Length]);
        File.SetLastWriteTimeUtc(_path, timestamp);
        Assert.NotNull(Record.Exception(() => ReadId()));
        File.WriteAllBytes(_path, original);
        File.SetLastWriteTimeUtc(_path, timestamp);
        Assert.Equal("old-value", ReadId());
    }

    [Fact]
    public void MutableCultureChanges_AreReadLikeReopening()
    {
        var original = CultureInfo.CurrentCulture;
        try
        {
            var culture = (CultureInfo)CultureInfo.GetCultureInfo("en-US").Clone();
            CultureInfo.CurrentCulture = culture;
            var first = ExcelReader.Read(_path).Rows[0].Data["amount"];
            culture.NumberFormat.NumberDecimalSeparator = ",";
            using var oracle = new ExcelPackage(new FileInfo(_path));
            var expected = oracle.Workbook.Worksheets[0].Cells[5, 3].Text.Trim();
            Assert.NotEqual(first, expected);
            Assert.Equal(expected, ExcelReader.Read(_path).Rows[0].Data["amount"]);
        }
        finally { CultureInfo.CurrentCulture = original; }
    }

    [ScannerWindowsFact]
    public void WarmRead_ThrowsUnderExclusiveLock_ThenRecoversAndFailsAfterDeletion()
    {
        Assert.Equal("old-value", ReadId());
        using (new FileStream(_path, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
            Assert.NotNull(Record.Exception(() => ReadId()));
        Assert.Equal("old-value", ReadId());
        File.Delete(_path);
        Assert.NotNull(Record.Exception(() => ReadId()));
    }

    [ScannerWindowsFact]
    public void WarmRead_PreservesEpplusSharingForExcelLikeOpenFile()
    {
        Assert.Equal("old-value", ReadId());
        using var held = new FileStream(_path, FileMode.Open, FileAccess.ReadWrite, FileShare.Read);
        using (var oracle = new ExcelPackage(new FileInfo(_path)))
            Assert.Equal("old-value", oracle.Workbook.Worksheets[0].Cells[5, 2].Text);
        Assert.Equal("old-value", ReadId());
        ExcelReader.ClearCache();
        Assert.Equal("old-value", ReadId());
    }

    [Fact]
    public void WarmRead_UsesCurrentCultureAndSheetLikeReopening()
    {
        var original = CultureInfo.CurrentCulture;
        try
        {
            var a = (CultureInfo)CultureInfo.GetCultureInfo("en-US").Clone();
            var b = (CultureInfo)CultureInfo.GetCultureInfo("en-US").Clone();
            b.NumberFormat.NumberDecimalSeparator = ",";
            a = CultureInfo.ReadOnly(a);
            b = CultureInfo.ReadOnly(b);
            CultureInfo.CurrentCulture = a;
            var first = ExcelReader.Read(_path).Rows[0].Data["amount"];
            CultureInfo.CurrentCulture = b;
            using var oracle = new ExcelPackage(new FileInfo(_path));
            var expected = oracle.Workbook.Worksheets[0].Cells[5, 3].Text.Trim();
            Assert.NotEqual(first, expected);
            Assert.Equal(expected, ExcelReader.Read(_path).Rows[0].Data["amount"]);
            Assert.Equal("other", ExcelReader.Read(_path, "second").Rows[0].Data["id"]);
            Assert.Contains("other", ExcelReader.ReadKeySet(_path, "id", "second"));
            Assert.Contains(expected, ExcelReader.ReadKeySet(_path, "amount"));
            Assert.DoesNotContain("old-value", ExcelReader.ReadKeySet(_path, "amount"));
        }
        finally { CultureInfo.CurrentCulture = original; }
    }

    private string ReadId() => ExcelReader.Read(_path).Rows[0].Data["id"];

    private void ReplaceSharedString(string before, string after)
    {
        using var zip = ZipFile.Open(_path, ZipArchiveMode.Update);
        var entry = zip.GetEntry("xl/sharedStrings.xml")!;
        string xml;
        using (var reader = new StreamReader(entry.Open(), Encoding.UTF8)) xml = reader.ReadToEnd();
        Assert.Contains(before, xml);
        xml = xml.Replace(before, after, StringComparison.Ordinal);
        entry.Delete();
        var replacement = zip.CreateEntry("xl/sharedStrings.xml", System.IO.Compression.CompressionLevel.NoCompression);
        using var writer = new StreamWriter(replacement.Open(), new UTF8Encoding(false));
        writer.Write(xml);
    }

    public void Dispose()
    {
        ExcelReader.ClearCache();
        Directory.Delete(_directory, true);
    }
}
