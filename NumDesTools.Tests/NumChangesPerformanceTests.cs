using System.Diagnostics;
using NumDesTools.AutoInsert;
using OfficeOpenXml;
using Xunit.Abstractions;

namespace NumDesTools.Tests;

public sealed class NumChangesPerformanceTests : IDisposable
{
    private readonly string _root = Path.Combine(
        Path.GetTempPath(),
        nameof(NumChangesPerformanceTests),
        Guid.NewGuid().ToString("N")
    );
    private readonly ITestOutputHelper _output;

    public NumChangesPerformanceTests(ITestOutputHelper output)
    {
        _output = output;
        Directory.CreateDirectory(_root);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
    }

    private string Fixture(string name = "rewards.xlsx", int rows = 3_000)
    {
        var path = Path.Combine(_root, name);
        using var package = new ExcelPackage();
        var ws = package.Workbook.Worksheets.Add("Sheet1");
        ws.Cells[1, 1].Value = "#奖励";
        ws.Cells[2, 2].Value = "id";
        ws.Cells[2, 3].Value = "amount";
        ws.Cells[2, 4].Value = "description";
        ws.Cells[2, 5].Value = "ratio";
        for (int r = 5; r < rows + 5; r++)
        {
            ws.Cells[r, 2].Value = (r - 4).ToString();
            ws.Cells[r, 3].Value = 1d;
            ws.Cells[r, 4].Value = "old";
            ws.Cells[r, 5].Value = 2d;
        }
        package.SaveAs(new FileInfo(path));
        return path;
    }

    private ExcelDataAutoInsertNumChanges Writer(
        NumChangesPerformanceMetrics metrics,
        List<string> errors,
        List<string>? logs = null
    ) => new(_root, text => logs?.Add(text), errors.Add, metrics);

    private static Dictionary<string, (List<object>, List<List<object>>)> Data(
        string name,
        List<object> headers,
        params List<object>[] rows
    ) => new() { [name] = (headers, rows.ToList()) };

    [Fact]
    public void ManyFieldsAndKeys_ScanKeyColumnOnce_ThroughProductionEntry()
    {
        var path = Fixture();
        var changes = Enumerable
            .Range(0, 80)
            .Select(i => new List<object> { (3_000 - i).ToString(), "3.5", "new", "nofix" })
            .ToArray();
        var errors = new List<string>();
        var metrics = new NumChangesPerformanceMetrics();
        var allocated = GC.GetTotalAllocatedBytes(true);
        var timer = Stopwatch.StartNew();
        Writer(metrics, errors)
            .SetNumChangesData(
                Data("rewards.xlsx", ["id", "amount", "description", "ratio"], changes)
            );
        timer.Stop();
        _output.WriteLine(
            $"B1 elapsed_seconds={timer.Elapsed.TotalSeconds:F6} allocated_bytes={GC.GetTotalAllocatedBytes(true) - allocated} opens={metrics.PackageOpens} scans={metrics.RowScans} key_cells={metrics.KeyCellsVisited} saves={metrics.Saves}"
        );
        Assert.Empty(errors);
        Assert.Equal(1, metrics.Saves);
        using var disk = new ExcelPackage(new FileInfo(path));
        Assert.Equal(3.5, Assert.IsType<double>(disk.Workbook.Worksheets[0].Cells[3_004, 3].Value));
        Assert.Equal(
            "new",
            Assert.IsType<string>(disk.Workbook.Worksheets[0].Cells[3_004, 4].Value)
        );
        Assert.Equal(2d, disk.Workbook.Worksheets[0].Cells[3_004, 5].Value);
        Assert.Equal(1, metrics.RowScans);
        Assert.Equal(3_003, metrics.KeyCellsVisited);
    }

    [Fact]
    public void KeyMutation_UsesCurrentFirstMatch_AndPeriodsRemainSequential()
    {
        var path = Fixture(rows: 2);
        using (var p = new ExcelPackage(new FileInfo(path)))
        {
            p.Workbook.Worksheets[0].Cells[5, 2].Value = "a";
            p.Workbook.Worksheets[0].Cells[6, 2].Value = "b";
            p.Save();
        }
        var errors = new List<string>();
        var metrics = new NumChangesPerformanceMetrics();
        var writer = Writer(metrics, errors);
        writer.SetNumChangesData(Data("rewards.xlsx", ["id", "id"], ["a", "b"], ["b", "c"]));
        writer.SetNumChangesData(Data("rewards.xlsx", ["id", "amount"], ["c", "8.5"]));
        Assert.Empty(errors);
        Assert.Equal(2, metrics.Saves);
        using var disk = new ExcelPackage(new FileInfo(path));
        Assert.Equal("c", disk.Workbook.Worksheets[0].Cells[5, 2].Value);
        Assert.Equal("b", disk.Workbook.Worksheets[0].Cells[6, 2].Value);
        Assert.Equal(8.5, disk.Workbook.Worksheets[0].Cells[5, 3].Value);
        Assert.Equal(1d, disk.Workbook.Worksheets[0].Cells[6, 3].Value);
    }

    [Fact]
    public void LookupIncludesRowTwo_AndDuplicateKeysChooseFirst()
    {
        var path = Fixture(rows: 2);
        using (var p = new ExcelPackage(new FileInfo(path)))
        {
            p.Workbook.Worksheets[0].Cells[6, 2].Value = "1";
            p.Save();
        }
        var errors = new List<string>();
        Writer(new(), errors)
            .SetNumChangesData(
                Data("rewards.xlsx", ["id", "amount"], ["id", "header"], ["1", "7"])
            );
        Assert.Empty(errors);
        using var disk = new ExcelPackage(new FileInfo(path));
        Assert.Equal("header", disk.Workbook.Worksheets[0].Cells[2, 3].Value);
        Assert.Equal(7d, disk.Workbook.Worksheets[0].Cells[5, 3].Value);
        Assert.Equal(1d, disk.Workbook.Worksheets[0].Cells[6, 3].Value);
    }

    [Fact]
    public void MissingKey_ThrowsAfterPartialSuccess_LeavesFailedAndLaterBytesUnchanged()
    {
        var first = Fixture("first.xlsx", 2);
        var failed = Fixture("failed.xlsx", 2);
        var later = Fixture("later.xlsx", 2);
        var failedBytes = File.ReadAllBytes(failed);
        var laterBytes = File.ReadAllBytes(later);
        var data = Data("first.xlsx", ["id", "amount"], ["1", "3"]);
        data.Add(
            "failed.xlsx",
            (
                ["id", "amount"],
                [
                    ["1", "4"],
                    ["missing", "5"],
                ]
            )
        );
        data.Add(
            "later.xlsx",
            (
                ["id", "amount"],
                [
                    ["1", "6"],
                ]
            )
        );
        var errors = new List<string>();
        var metrics = new NumChangesPerformanceMetrics();
        var error = Assert.ThrowsAny<Exception>(() => Writer(metrics, errors).SetNumChangesData(data));
        Assert.Contains("first.xlsx", error.Message);
        Assert.Contains("failed.xlsx", error.Message);
        Assert.Contains("不会自动回滚", error.Message);
        Assert.Single(errors);
        Assert.Contains("找不到Id：missing", errors[0]);
        Assert.Equal(failedBytes, File.ReadAllBytes(failed));
        Assert.Equal(laterBytes, File.ReadAllBytes(later));
        Assert.Equal(1, metrics.Saves);
        using var disk = new ExcelPackage(new FileInfo(first));
        Assert.Equal(3d, disk.Workbook.Worksheets[0].Cells[5, 3].Value);
    }

    [Fact]
    public void MissingTargetFile_RemainsSkipped_AndNextTargetIsSaved()
    {
        var path = Fixture(rows: 2);
        var data = Data("absent.xlsx", ["id", "amount"], ["1", "3"]);
        data.Add("rewards.xlsx", (["id", "amount"], [["1", "6"]]));
        var errors = new List<string>();
        var logs = new List<string>();
        var metrics = new NumChangesPerformanceMetrics();
        Writer(metrics, errors, logs).SetNumChangesData(data);
        Assert.Empty(errors);
        Assert.Contains(logs, line => line.Contains("absent.xlsx") && line.Contains("跳过"));
        Assert.Equal(1, metrics.Saves);
        using var disk = new ExcelPackage(new FileInfo(path));
        Assert.Equal(6d, disk.Workbook.Worksheets[0].Cells[5, 3].Value);
    }

    [Fact]
    public void NofixAndSkippedFields_DoNotSave_OrChangeDiskBytes()
    {
        var path = Fixture(rows: 2);
        var before = File.ReadAllBytes(path);
        var errors = new List<string>();
        var metrics = new NumChangesPerformanceMetrics();
        Writer(metrics, errors)
            .SetNumChangesData(
                Data("rewards.xlsx", ["id", "amount", "$ignored", ""], ["1", "nofix", "x", "x"])
            );
        Assert.Empty(errors);
        Assert.Equal(0, metrics.Saves);
        Assert.Equal(before, File.ReadAllBytes(path));
    }

    [Fact]
    public void OldNewLookupBenchmark_IncludesIndexConstruction_AndMatchesLegacyRows()
    {
        var path = Fixture(rows: 3_000);
        using var p = new ExcelPackage(new FileInfo(path));
        var ws = p.Workbook.Worksheets[0];
        var keys = Enumerable
            .Range(0, 80)
            .Select(i => (3_000 - i).ToString())
            .Append("id")
            .Append("missing")
            .ToArray();
        var legacy = new ExcelDataByEpplus();
        for (int sample = 0; sample < 3; sample++)
        {
            var allocated = GC.GetTotalAllocatedBytes(true);
            var timer = Stopwatch.StartNew();
            var oldRows = keys.Select(key => legacy.FindFromRow(ws, 2, key)).ToArray();
            timer.Stop();
            _output.WriteLine(
                $"B1_LOOKUP sample={sample} mode=old elapsed_seconds={timer.Elapsed.TotalSeconds:F6} allocated_bytes={GC.GetTotalAllocatedBytes(true) - allocated} scans={keys.Length}"
            );
            var metrics = new NumChangesPerformanceMetrics();
            allocated = GC.GetTotalAllocatedBytes(true);
            timer.Restart();
            var index = new NumChangesPerformanceRowIndex(ws, 2, metrics);
            var newRows = keys.Select(index.Find).ToArray();
            timer.Stop();
            _output.WriteLine(
                $"B1_LOOKUP sample={sample} mode=new elapsed_seconds={timer.Elapsed.TotalSeconds:F6} allocated_bytes={GC.GetTotalAllocatedBytes(true) - allocated} scans={metrics.RowScans} cells={metrics.KeyCellsVisited}"
            );
            Assert.Equal(oldRows, newRows);
            Assert.Equal(1, metrics.RowScans);
        }
    }

    public void Dispose() => Directory.Delete(_root, true);
}
