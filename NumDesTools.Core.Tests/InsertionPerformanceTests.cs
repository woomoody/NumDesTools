using NumDesTools.Editing;
using OfficeOpenXml;
using OfficeOpenXml.Style;
using Xunit.Abstractions;

namespace NumDesTools.Core.Tests;

public sealed class InsertionPerformanceTests(ITestOutputHelper output)
{
    [Fact]
    public void ConsecutiveRun_OnePhysicalInsert_PreservesSequentialStylesAndReferences()
    {
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        using var expected = Fixture();
        using var actual = Fixture();
        var oldSheet = expected.Workbook.Worksheets[0];
        var sheet = actual.Workbook.Worksheets[0];
        for (var i = 0; i < 4; i++)
        {
            oldSheet.InsertRow(6 + i, 1);
            for (var c = 1; c <= oldSheet.Dimension.End.Column; c++)
                oldSheet.Cells[6 + i, c].StyleID = oldSheet.Cells[5 + i, c].StyleID;
            oldSheet.Cells[6 + i, 2].Value = 100 + i;
        }
        var calls = new List<(int Row, int Count)>();
        var map = new PhysicalRowMap(sheet.Dimension.End.Row);
        var at = WorksheetRowBatches.InsertAfter(
            sheet,
            map,
            5,
            4,
            true,
            (row, count) =>
            {
                calls.Add((row, count));
                sheet.InsertRow(row, count);
            }
        );
        for (var i = 0; i < 4; i++)
            sheet.Cells[at + i, 2].Value = 100 + i;
        Assert.Equal(new[] { (6, 4) }, calls);
        Assert.Equal(10, map.Current(6));
        AssertSheets(oldSheet, sheet);
    }

    [Fact]
    public void SmallInsertionBenchmark_SequentialAndBatch_DoSameWork()
    {
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        var oldTimes = new List<double>();
        var newTimes = new List<double>();
        var oldBytes = new List<long>();
        var newBytes = new List<long>();
        for (var run = 0; run < 6; run++)
        {
            using var oldPkg = Fixture(200);
            using var newPkg = Fixture(200);
            var oldSheet = oldPkg.Workbook.Worksheets[0];
            var newSheet = newPkg.Workbook.Worksheets[0];
            var oldCalls = 0;
            var newCalls = 0;
            var before = GC.GetAllocatedBytesForCurrentThread();
            var sw = System.Diagnostics.Stopwatch.StartNew();
            for (var i = 0; i < 24; i++)
            {
                oldSheet.InsertRow(6 + i, 1);
                oldCalls++;
                oldSheet.Cells[6 + i, 2].Value = 1000 + i;
            }
            sw.Stop();
            var oldAllocated = GC.GetAllocatedBytesForCurrentThread() - before;
            var oldElapsed = sw.Elapsed.TotalMilliseconds;
            before = GC.GetAllocatedBytesForCurrentThread();
            sw.Restart();
            var at = WorksheetRowBatches.InsertAfter(
                newSheet,
                new PhysicalRowMap(200),
                5,
                24,
                false,
                (row, count) =>
                {
                    newCalls++;
                    newSheet.InsertRow(row, count);
                }
            );
            for (var i = 0; i < 24; i++)
                newSheet.Cells[at + i, 2].Value = 1000 + i;
            sw.Stop();
            var newAllocated = GC.GetAllocatedBytesForCurrentThread() - before;
            AssertSheets(oldSheet, newSheet);
            Assert.Equal(24, oldCalls);
            Assert.Equal(1, newCalls);
            if (run == 0)
                continue; // JIT/package warm-up excluded
            oldTimes.Add(oldElapsed);
            newTimes.Add(sw.Elapsed.TotalMilliseconds);
            oldBytes.Add(oldAllocated);
            newBytes.Add(newAllocated);
        }
        output.WriteLine(
            System.Text.Json.JsonSerializer.Serialize(
                new
                {
                    Scope = "EPPlus insertion only; 200 rows, 24 contiguous additions; no diff/save/Git/Excel",
                    OldInsertCalls = 24,
                    NewInsertCalls = 1,
                    OldMilliseconds = oldTimes,
                    NewMilliseconds = newTimes,
                    OldAllocatedBytes = oldBytes,
                    NewAllocatedBytes = newBytes,
                }
            )
        );
    }

    internal static ExcelPackage Fixture(int rows = 12)
    {
        var pkg = new ExcelPackage();
        var sheet = pkg.Workbook.Worksheets.Add("data");
        var refs = pkg.Workbook.Worksheets.Add("refs");
        sheet.Cells[2, 1].Value = "#note";
        sheet.Cells[2, 2].Value = "id";
        sheet.Cells[2, 3].Value = "value";
        for (var row = 4; row <= rows; row++)
        {
            sheet.Cells[row, 2].Value = row;
            sheet.Cells[row, 3].Formula = $"B{row}+$B$6+SUM(B5:B8)";
            sheet.Cells[row, 1, row, 3].Style.Fill.PatternType = ExcelFillStyle.Solid;
            sheet
                .Cells[row, 1, row, 3]
                .Style.Fill.BackgroundColor.SetColor(
                    row % 2 == 0 ? System.Drawing.Color.Coral : System.Drawing.Color.Blue
                );
            sheet.Cells[row, 2].Style.Numberformat.Format = "0.00";
        }
        refs.Cells[1, 1].Formula = "data!B6+SUM(data!B5:B8)";
        return pkg;
    }

    internal static void AssertSheets(ExcelWorksheet expected, ExcelWorksheet actual)
    {
        Assert.Equal(expected.Dimension.Address, actual.Dimension.Address);
        for (var r = 1; r <= expected.Dimension.End.Row; r++)
        for (var c = 1; c <= expected.Dimension.End.Column; c++)
        {
            Assert.Equal(expected.Cells[r, c].Value, actual.Cells[r, c].Value);
            Assert.Equal(expected.Cells[r, c].Formula, actual.Cells[r, c].Formula);
            Assert.Equal(expected.Cells[r, c].StyleID, actual.Cells[r, c].StyleID);
        }
        Assert.Equal(
            expected.Workbook.Worksheets[1].Cells[1, 1].Formula,
            actual.Workbook.Worksheets[1].Cells[1, 1].Formula
        );
    }
}
