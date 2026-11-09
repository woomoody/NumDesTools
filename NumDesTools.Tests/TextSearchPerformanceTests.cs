using MiniExcelLibs;
using OfficeOpenXml;
using Xunit.Abstractions;

namespace NumDesTools.Tests;

public sealed class TextSearchPerformanceTests
{
    private readonly ITestOutputHelper _output;

    public TextSearchPerformanceTests(ITestOutputHelper output) => _output = output;

    [Fact]
    public void Icon_RealWorkbook_PreservesFirstRowLastSheetAndRequestOrder()
    {
        string path = CreateIconFixture();
        var ids = new List<string> { "300", "100", "missing", "200", "100" };
        var actual = PubMetToExcelFunc.SearchKeysFrom1ExcelMulti(
            path,
            ids,
            false,
            new() { "C", "F", "G" }
        );
        var expected = LegacyIcon(path, ids);
        Assert.Equal(new[] { "300", "100", "200" }, actual.Keys);
        Assert.Equal(expected.Keys, actual.Keys);
        foreach (var id in expected.Keys)
            Assert.Equal(expected[id], actual[id]);
        Assert.Equal("last-first", actual["100"][0]);
    }

    [Fact]
    public void Icon_RealWorkbook_QueriesEachEligibleSheetOnce()
    {
        string path = CreateIconFixture();
        var ids = new List<string> { "300", "100", "missing", "200", "100" };
        int reads = 0,
            rows = 0;
        IEnumerable<IDictionary<string, object>> Read(string sheet)
        {
            reads++;
            foreach (
                var row in MiniExcel
                    .Query(path, sheetName: sheet)
                    .Cast<IDictionary<string, object>>()
            )
            {
                rows++;
                yield return row;
            }
        }
        var actual = MultiIdSheetSearch.Search(
            MiniExcel.GetSheetNames(path),
            ids,
            new[] { "C", "F", "G" },
            "B",
            Read
        );
        var expected = LegacyIcon(path, ids);
        Assert.Equal(expected.Keys, actual.Keys);
        foreach (string id in expected.Keys)
            Assert.Equal(expected[id], actual[id]);
        _output.WriteLine(
            $"Icon真实fixture：读取sheet={reads}，枚举行={rows}，输出={actual.Count}"
        );
        Assert.Equal(2, reads);
        Assert.InRange(rows, 1, 7);
    }

    [Fact]
    public void Icon_SmallCpuProbe_RecordsSameWorkOutputsAndManagedAllocation()
    {
        string path = CreateIconFixture();
        var ids = Enumerable.Range(100, 64).Select(i => i.ToString()).ToList();
        ids[10] = "200";
        ids[20] = "300";
        _ = LegacyIcon(path, ids);
        _ = PubMetToExcelFunc.SearchKeysFrom1ExcelMulti(path, ids, false, new() { "C", "F", "G" });
        long startAllocation = GC.GetAllocatedBytesForCurrentThread();
        var watch = System.Diagnostics.Stopwatch.StartNew();
        var expected = LegacyIcon(path, ids);
        double oldMs = watch.Elapsed.TotalMilliseconds;
        long oldBytes = GC.GetAllocatedBytesForCurrentThread() - startAllocation;
        startAllocation = GC.GetAllocatedBytesForCurrentThread();
        watch.Restart();
        var actual = PubMetToExcelFunc.SearchKeysFrom1ExcelMulti(
            path,
            ids,
            false,
            new() { "C", "F", "G" }
        );
        double nextMs = watch.Elapsed.TotalMilliseconds;
        long nextBytes = GC.GetAllocatedBytesForCurrentThread() - startAllocation;
        Assert.Equal(expected.Keys, actual.Keys);
        foreach (string id in expected.Keys)
            Assert.Equal(expected[id], actual[id]);
        _output.WriteLine(
            $"Icon小型CPU探针（64请求、相同真实fixture、完整结果）：旧={oldMs:F3}ms/{oldBytes}B，新={nextMs:F3}ms/{nextBytes}B；B为当前线程累计分配，不是Excel峰值内存/端到端速度。"
        );
    }

    [Fact]
    public void Icon_EmptyRequestsNeverOpenSheetReader_AndMissingColumnsStillFail()
    {
        int reads = 0;
        IEnumerable<IDictionary<string, object>> Read(string _)
        {
            reads++;
            yield return new Dictionary<string, object> { ["B"] = "100" };
        }
        Assert.Empty(
            MultiIdSheetSearch.Search(
                new[] { "Sheet1" },
                Array.Empty<string>(),
                new[] { "C" },
                "B",
                Read
            )
        );
        Assert.Equal(0, reads);
        Assert.Throws<KeyNotFoundException>(() =>
            MultiIdSheetSearch.Search(new[] { "Sheet1" }, new[] { "100" }, new[] { "C" }, "B", Read)
        );
    }

    private static string CreateIconFixture()
    {
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        string path = TestEnvironment.UniquePath("icon.xlsx");
        using var package = new ExcelPackage();
        foreach (string name in new[] { "Sheet1", "#hidden", "OtherSheet", "icons" })
        {
            var sheet = package.Workbook.Worksheets.Add(name);
            var rows =
                name == "icons"
                    ? new[]
                    {
                        ("100", "last-first"),
                        ("100", "last-duplicate"),
                        ("300", "last-300"),
                    }
                    : new[]
                    {
                        ("100", "first"),
                        ("100", "duplicate"),
                        ("200", "first-200"),
                        ("300", "first-300"),
                    };
            for (int i = 0; i < rows.Length; i++)
            {
                sheet.Cells[i + 1, 2].Value = rows[i].Item1;
                sheet.Cells[i + 1, 3].Value = rows[i].Item2;
                sheet.Cells[i + 1, 6].Value = "f";
                sheet.Cells[i + 1, 7].Value = "g";
            }
        }
        package.SaveAs(path);
        return path;
    }

    private static Dictionary<string, List<string>> LegacyIcon(string path, List<string> ids)
    {
        var result = new Dictionary<string, List<string>>();
        foreach (string id in ids)
        foreach (string sheet in MiniExcel.GetSheetNames(path))
        {
            if (sheet.Contains('#') || sheet.Contains("Sheet") && sheet != "Sheet1")
                continue;
            var row = MiniExcel
                .Query(path, sheetName: sheet)
                .Cast<IDictionary<string, object>>()
                .FirstOrDefault(r => r.ContainsKey("B") && r["B"]?.ToString() == id);
            if (row != null)
                result[id] = new[] { "C", "F", "G" }.Select(c => row[c].ToString()!).ToList();
        }
        return result;
    }
}
