using System.Diagnostics;
using NPOI.XSSF.UserModel;
using OfficeOpenXml;
using Xunit.Abstractions;

namespace NumDesTools.Tests;

public class LookupPerformanceTests
{
    private readonly ITestOutputHelper _output;

    public LookupPerformanceTests(ITestOutputHelper output) => _output = output;

    internal static string Fixture(int rows = 32, string name = "Fixture.xlsx")
    {
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        var path = TestEnvironment.UniquePath(name);
        using var package = new ExcelPackage();
        var sheet = package.Workbook.Worksheets.Add("First");
        sheet.Cells[1, 1].Value = "id";
        sheet.Cells[1, 2].Value = "name";
        for (var row = 2; row <= rows + 1; row++)
        {
            sheet.Cells[row, 1].Value = $"key-{row - 2}";
            sheet.Cells[row, 2].Value = $"value-{row - 2}";
        }
        sheet.Cells[rows + 2, 1].Value = "key-0";
        sheet.Cells[rows + 2, 2].Value = "duplicate-must-not-win";
        var other = package.Workbook.Worksheets.Add("Other");
        other.Cells[2, 1].Value = "key-0";
        other.Cells[2, 2].Value = "other-sheet";
        package.SaveAs(new FileInfo(path));
        return path;
    }

    internal static string Lookup(
        string path,
        string key,
        string sheet = "First",
        int col = 0,
        int outputCol = 1
    ) =>
        FormalTableLookupFallback.FindKeyRowToCol(
            Path.GetDirectoryName(path)!,
            Path.GetFileName(path),
            col,
            outputCol,
            key,
            sheet
        );

    [Fact]
    public void Characterization_FirstDuplicateFallbackSheetAxesAndMissingValues()
    {
        var path = Fixture();
        var root = Path.GetDirectoryName(path)!;
        var name = Path.GetFileName(path);
        Assert.Equal("value-0", Lookup(path, "key-0"));
        Assert.Equal("value-0", Lookup(path, "key-0", "Absent"));
        Assert.Equal("other-sheet", Lookup(path, "key-0", "Other"));
        Assert.Equal("Error未找到", Lookup(path, "not-present"));
        Assert.Equal("", Lookup(path, "key-0", outputCol: 5));
        Assert.Equal(1, FormalTableLookupFallback.FindKeyRow(root, name, 0, "key-0", "First"));
        Assert.Equal(-1, FormalTableLookupFallback.FindKeyRow(root, name, 1, "key-0", "First"));
        Assert.Equal(1, FormalTableLookupFallback.FindKeyCol(root, name, 0, "name", "First"));
        Assert.Equal(
            "value-0",
            FormalTableLookupFallback.FindKeyColToRow(root, name, 0, 1, "name", "First")
        );
        Assert.Equal(-1, FormalTableLookupFallback.FindKeyCol(root, name, 500, "name", "First"));
        Assert.Equal(
            "Error未找到",
            FormalTableLookupFallback.FindKeyColToRow(root, name, 500, 1, "name", "First")
        );
    }

    [Fact]
    public void Characterization_LiveThenNearbyThenBackupsAndEmptyOutputIsAHit()
    {
        var live = Fixture(name: "Icon.xlsx");
        var near = Fixture(name: "Icon.xlsx");
        var backup = Fixture(name: "old.xlsx");
        var backupCalls = 0;
        string Query(string key, int outputCol = 1) =>
            FormalTableLookupFallback.FindKeyRowToCol(
                Path.GetDirectoryName(near)!,
                "Icon.xlsx",
                0,
                outputCol,
                key,
                "First",
                () => (Path.GetDirectoryName(backup)!, Path.GetDirectoryName(live)!),
                (_, _) => live,
                (_, _) =>
                {
                    backupCalls++;
                    return new[] { backup };
                }
            );
        Assert.Equal("value-0", Query("key-0"));
        Assert.Equal("", Query("key-0", 4));
        Assert.Equal(0, backupCalls);
        Assert.Equal("Error未找到", Query("not-present"));
        Assert.Equal(1, backupCalls);
    }

    [Fact]
    public void Characterization_NpoiFormulaBooleanNumericAndBlankText()
    {
        var path = Fixture();
        using (var package = new ExcelPackage(new FileInfo(path)))
        {
            var sheet = package.Workbook.Worksheets["First"];
            sheet.Cells[2, 2].Formula = "1+2";
            sheet.Cells[3, 2].Value = true;
            sheet.Cells[4, 2].Value = 123.5;
            sheet.Cells[5, 2].Value = "";
            package.Save();
        }
        using var stream = File.OpenRead(path);
        using var workbook = new XSSFWorkbook(stream);
        for (var row = 1; row <= 4; row++)
            Assert.Equal(
                workbook.GetSheet("First").GetRow(row).GetCell(1)?.ToString() ?? "",
                Lookup(path, $"key-{row - 1}")
            );
    }

    [Fact]
    public void DistinctQueriesOnOneNarrowShapeStayBelowWarmAllocationBudget()
    {
        var path = Fixture(512);
        Assert.Equal("value-0", Lookup(path, "key-0"));
        var before = GC.GetAllocatedBytesForCurrentThread();
        var watch = Stopwatch.StartNew();
        for (var i = 1; i <= 8; i++)
            Assert.Equal($"value-{i}", Lookup(path, $"key-{i}"));
        watch.Stop();
        var allocated = GC.GetAllocatedBytesForCurrentThread() - before;
        _output.WriteLine(
            $"WARM fixture=512 rows, distinct queries=8, elapsed_ms={watch.Elapsed.TotalMilliseconds:F3}, allocated_bytes={allocated}"
        );
        Assert.True(
            allocated < 256 * 1024,
            $"Warm narrow lookups allocated {allocated:N0} bytes; budget is 256 KiB (not a peak-memory assertion)."
        );
    }
}
