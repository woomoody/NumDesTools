using System.Diagnostics;
using NumDesTools.Scanner;
using OfficeOpenXml;
using Xunit.Abstractions;

namespace NumDesTools.Core.Tests;

public sealed class ActivityWriterPerformanceTests : IDisposable
{
    private readonly string _root = Path.Combine(
        Path.GetTempPath(),
        nameof(ActivityWriterPerformanceTests),
        Guid.NewGuid().ToString("N")
    );
    private readonly ITestOutputHelper _output;

    public ActivityWriterPerformanceTests(ITestOutputHelper output)
    {
        _output = output;
        Directory.CreateDirectory(_root);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
    }

    private string Fixture(string name = "table.xlsx", int rows = 3_000)
    {
        var path = Path.Combine(_root, name);
        using var package = new ExcelPackage();
        var sheet = package.Workbook.Worksheets.Add("Sheet1");
        sheet.Cells[1, 1].Value = "#活动";
        sheet.Cells[2, 1].Value = "#note";
        sheet.Cells[2, 2].Value = "id";
        sheet.Cells[2, 3].Value = "amount";
        sheet.Cells[2, 4].Value = "rewards";
        sheet.Cells[2, 5].Value = "amount"; // first field wins
        for (int row = 5; row < rows + 5; row++)
        {
            sheet.Cells[row, 1].Value = "说明";
            sheet.Cells[row, 2].Value = row - 4;
            sheet.Cells[row, 3].Value = 1.5;
            sheet.Cells[row, 4].Value = "[1,2]";
            sheet.Cells[row, 5].Value = 99;
        }
        sheet.Cells[5, 3].Style.Numberformat.Format = "0.00";
        package.SaveAs(new FileInfo(path));
        return path;
    }

    private static WriteOperation Op(string path, string from, string to) =>
        new()
        {
            ExcelFile = path,
            RefId = from,
            NewId = to,
            Overrides = new()
            {
                ["id"] = long.Parse(to),
                ["amount"] = 2.75,
            },
            StringReplacements =
            [
                new()
                {
                    Field = "rewards",
                    From = "1",
                    To = to,
                },
            ],
        };

    [Fact]
    public void RepeatedOperations_ReuseOneOpenAndScan_KeepEverySuccessfulSave()
    {
        var path = Fixture();
        var plan = new WritePlan();
        for (int i = 0; i < 6; i++)
            plan.Operations.Add(
                Op(path, i == 0 ? "1" : (10_000 + i - 1).ToString(), (10_000 + i).ToString())
            );
        plan.Operations.Add(Op(path, "missing", "10005")); // duplicate skip remains a success
        var metrics = new ActivityWriterPerformanceMetrics();
        var lines = new List<string>();
        int saved = 0;
        var allocated = GC.GetTotalAllocatedBytes(true);
        var timer = Stopwatch.StartNew();
        ActivityWriter.Run(
            plan,
            metrics,
            p =>
            {
                p.Save();
                saved++;
                using var disk = new ExcelPackage(new FileInfo(path));
                Assert.Equal(3_004 + saved, disk.Workbook.Worksheets[0].Dimension.End.Row);
                Assert.Equal(
                    (9_999 + saved).ToString(),
                    disk.Workbook.Worksheets[0].Cells[3_004 + saved, 2].Value.ToString()
                );
            },
            lines.Add
        );
        timer.Stop();
        _output.WriteLine(
            $"A6 elapsed_seconds={timer.Elapsed.TotalSeconds:F6} allocated_bytes={GC.GetTotalAllocatedBytes(true) - allocated} opens={metrics.PackageOpens} fields={metrics.FieldScans} id_scans={metrics.IdScans} id_cells={metrics.IdCellsVisited} saves={metrics.Saves}"
        );
        foreach (var line in lines)
            _output.WriteLine(line);
        Assert.Equal(6, saved);
        Assert.Equal(6, metrics.Saves);
        Assert.Contains("成功 7，失败 0", lines[^1]);
        Assert.Single(lines, x => x.Contains("[SKIP]"));
        using var check = new ExcelPackage(new FileInfo(path));
        var ws = check.Workbook.Worksheets[0];
        Assert.Equal(10005d, Assert.IsType<double>(ws.Cells[3_010, 2].Value));
        Assert.Equal(2.75, Assert.IsType<double>(ws.Cells[3_010, 3].Value));
        Assert.Equal(99d, ws.Cells[3_010, 5].Value);
        Assert.Equal("0.00", ws.Cells[3_010, 3].Style.Numberformat.Format);
        Assert.IsType<string>(ws.Cells[3_010, 4].Value);
        Assert.Equal(1, metrics.PackageOpens);
        Assert.Equal(1, metrics.FieldScans);
        Assert.Equal(1, metrics.IdScans);
        Assert.Equal(3_000, metrics.IdCellsVisited);
    }

    [Fact]
    public void FailureAfterMutation_ReloadsDisk_AndKeepsPreviousSuccessDurable()
    {
        var path = Fixture(rows: 2);
        var operations = new WritePlan
        {
            Operations =
            [
                Op(path, "1", "100"),
                Op(path, "100", "101"),
                Op(path, "101", "102"),
                Op(path, "100", "103"),
            ],
        };
        byte[]? lastSaved = null;
        int attempts = 0;
        var metrics = new ActivityWriterPerformanceMetrics();
        var lines = new List<string>();
        ActivityWriter.Run(
            operations,
            metrics,
            p =>
            {
                if (++attempts == 2)
                {
                    using var locked = new FileStream(
                        path,
                        FileMode.Open,
                        FileAccess.Read,
                        FileShare.Read
                    );
                    Assert.ThrowsAny<Exception>(() => p.Save());
                    Assert.Equal(lastSaved, File.ReadAllBytes(path));
                    throw new IOException("fixture save denied");
                }
                p.Save();
                lastSaved = File.ReadAllBytes(path);
            },
            lines.Add
        );
        foreach (var line in lines)
            _output.WriteLine(line);
        Assert.Equal(3, attempts);
        Assert.Equal(2, metrics.Saves);
        Assert.Contains("成功 2，失败 2", lines[^1]);
        using var disk = new ExcelPackage(new FileInfo(path));
        Assert.Equal(
            new[] { "1", "2", "100", "103" },
            Enumerable
                .Range(5, 4)
                .Select(r => disk.Workbook.Worksheets[0].Cells[r, 2].Value.ToString())
        );
        Assert.Equal(8, disk.Workbook.Worksheets[0].Dimension.End.Row);
    }

    [Fact]
    public void ExternalEditBetweenOperations_IsReloadedBeforeNextCopy()
    {
        var path = Fixture(rows: 2);
        var first = Op(path, "1", "100");
        var second = Op(path, "1", "101");
        second.Overrides.Remove("amount");
        var edited = false;
        ActivityWriter.Run(
            new() { Operations = [first, second] },
            new(),
            p => p.Save(),
            line =>
            {
                if (!edited && line.Contains("[OK]"))
                {
                    edited = true;
                    using var external = new ExcelPackage(new FileInfo(path));
                    external.Workbook.Worksheets[0].Cells[5, 3].Value = 99d;
                    external.Save();
                }
            }
        );
        using var disk = new ExcelPackage(new FileInfo(path));
        Assert.Equal(99d, disk.Workbook.Worksheets[0].Cells[8, 3].Value);
    }

    [Fact]
    public void PersistedNumericIdRounding_OldOracleRoundsButWriterNowRejectsBeforeSaving()
    {
        var oldPath = Fixture("round-old.xlsx", 2);
        var newPath = Path.Combine(_root, "round-new.xlsx");
        File.Copy(oldPath, newPath);
        WritePlan Plan(string path) =>
            new()
            {
                Operations =
                [
                    Op(path, "1", "9007199254740993"),
                    Op(path, "9007199254740992", "100"),
                ],
            };
        var before = File.ReadAllBytes(newPath);
        // The frozen implementation demonstrably rounds the first persisted numeric ID;
        // the safety contract intentionally rejects it instead of preserving this defect.
        ActivityWriterPerformanceOracle.Run(Plan(oldPath));
        var lines = new List<string>();
        ActivityWriter.Run(Plan(newPath), new(), p => p.Save(), lines.Add);
        using var oldDisk = new ExcelPackage(new FileInfo(oldPath));
        Assert.Equal(9007199254740992d, Assert.IsType<double>(oldDisk.Workbook.Worksheets[0].Cells[7, 2].Value));
        Assert.Equal(100d, Assert.IsType<double>(oldDisk.Workbook.Worksheets[0].Cells[8, 2].Value));
        Assert.Equal(before, File.ReadAllBytes(newPath));
        Assert.Equal(2, lines.Count(line => line.Contains("[FAIL]")));
        using var newDisk = new ExcelPackage(new FileInfo(newPath));
        Assert.Equal(6, newDisk.Workbook.Worksheets[0].Dimension.End.Row);
    }

    [Fact]
    public void OldNewBenchmark_PreservesAllCellsAndRequiredSaves()
    {
        var source = Fixture("source.xlsx");
        for (int sample = 0; sample < 3; sample++)
        {
            string oldPath = Path.Combine(_root, $"old-{sample}.xlsx");
            string newPath = Path.Combine(_root, $"new-{sample}.xlsx");
            File.Copy(source, oldPath);
            File.Copy(source, newPath);
            WritePlan Plan(string path)
            {
                var plan = new WritePlan();
                for (int i = 0; i < 6; i++)
                    plan.Operations.Add(
                        Op(
                            path,
                            i == 0 ? "1" : (10_000 + i - 1).ToString(),
                            (10_000 + i).ToString()
                        )
                    );
                return plan;
            }
            var oldAllocated = GC.GetTotalAllocatedBytes(true);
            var timer = Stopwatch.StartNew();
            ActivityWriterPerformanceOracle.Run(Plan(oldPath));
            timer.Stop();
            _output.WriteLine(
                $"A6_BENCH sample={sample} mode=old elapsed_seconds={timer.Elapsed.TotalSeconds:F6} allocated_bytes={GC.GetTotalAllocatedBytes(true) - oldAllocated} saves=6"
            );
            var metrics = new ActivityWriterPerformanceMetrics();
            var newAllocated = GC.GetTotalAllocatedBytes(true);
            timer.Restart();
            ActivityWriter.Run(Plan(newPath), metrics, p => p.Save(), Console.WriteLine);
            timer.Stop();
            _output.WriteLine(
                $"A6_BENCH sample={sample} mode=new elapsed_seconds={timer.Elapsed.TotalSeconds:F6} allocated_bytes={GC.GetTotalAllocatedBytes(true) - newAllocated} saves={metrics.Saves} opens={metrics.PackageOpens} scans={metrics.IdScans}"
            );
            Assert.Equal(6, metrics.Saves);
            using var oldDisk = new ExcelPackage(new FileInfo(oldPath));
            using var newDisk = new ExcelPackage(new FileInfo(newPath));
            var oldSheet = oldDisk.Workbook.Worksheets[0];
            var newSheet = newDisk.Workbook.Worksheets[0];
            Assert.Equal(oldSheet.Dimension.Address, newSheet.Dimension.Address);
            for (int row = 1; row <= oldSheet.Dimension.End.Row; row++)
            for (int col = 1; col <= oldSheet.Dimension.End.Column; col++)
            {
                Assert.Equal(oldSheet.Cells[row, col].Value, newSheet.Cells[row, col].Value);
                Assert.Equal(
                    oldSheet.Cells[row, col].Value?.GetType(),
                    newSheet.Cells[row, col].Value?.GetType()
                );
                Assert.Equal(
                    oldSheet.Cells[row, col].Style.Numberformat.Format,
                    newSheet.Cells[row, col].Style.Numberformat.Format
                );
            }
        }
    }

    public void Dispose() => Directory.Delete(_root, true);
}
