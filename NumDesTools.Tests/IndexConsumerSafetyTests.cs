using NumDesTools.ExcelIndex;

namespace NumDesTools.Tests;

[CollectionDefinition("Index consumer singleton", DisableParallelization = true)]
public sealed class IndexConsumerSingletonCollection { }

[Collection("Index consumer singleton")]
public sealed class IndexConsumerSafetyTests : IDisposable
{
    private readonly string _root = Path.Combine(
        Path.GetTempPath(),
        "ndt-index-consumer-" + Guid.NewGuid().ToString("N"),
        "Excels"
    );

    public IndexConsumerSafetyTests()
    {
        Directory.CreateDirectory(Path.Combine(_root, "Tables"));
        ExcelIndexManager.Instance.Stop();
    }

    [Theory]
    [InlineData("1001", false)]
    [InlineData("1001*", false)]
    [InlineData("*1001*", false)]
    [InlineData("1001", true)]
    public void CellSearch_PreservesMatchesAndReportsIncompleteWithoutFullScan(
        string query,
        bool empty
    )
    {
        InstallIndex(empty);

        var error = Assert.Throws<IncompleteIndexException>(() =>
            PubMetToExcelFunc.SearchKeyFromExcel(Path.Combine(_root, "Tables"), query)
        );

        Assert.Contains("broken.xlsx", error.Message);
        Assert.Equal(empty ? 0 : 1, error.Matches.Count);
        if (!empty)
            Assert.Equal(5, error.Matches[0].row);
    }

    [Fact]
    public void SheetSearch_ReportsIncompleteInsteadOfAuthoritativeEmpty()
    {
        InstallIndex(true);
        var error = Assert.Throws<IncompleteIndexException>(() =>
            PubMetToExcelFunc.SearchSheetNameFromExcel(Path.Combine(_root, "Tables"), "absent")
        );
        Assert.Empty(error.Matches);
        Assert.Contains("broken.xlsx", error.Message);
    }

    private void InstallIndex(bool empty)
    {
        var index = new ExcelSearchIndex { ExcelsRoot = _root };
        index.Files.Add("Tables/broken.xlsx");
        index.Sheets.Add("Data");
        index.AllSheets.Add((0, 0));
        if (!empty)
            index.Exact["1001"] = [new CellHit(0, 0, 5, 2)];
        index.FailedFiles["Tables/broken.xlsx"] = new IndexFileFailure(
            true,
            "IOException",
            "Synthetic unreadable workbook",
            DateTime.UnixEpoch
        );
        index.BuildSortedKeys();
        foreach (
            var (name, value) in new (string, object)[]
            {
                ("_excelsRoot", _root),
                ("_index", index),
            }
        )
        {
            typeof(ExcelIndexManager)
                .GetField(
                    name,
                    System.Reflection.BindingFlags.Instance
                        | System.Reflection.BindingFlags.NonPublic
                )!
                .SetValue(ExcelIndexManager.Instance, value);
        }
    }

    public void Dispose()
    {
        ExcelIndexManager.Instance.Stop();
        Directory.Delete(Path.GetDirectoryName(_root)!, recursive: true);
    }

    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    public void Display_ReportsIncompleteAndNeverCallsEmptyPartialResultNoMatch(int count)
    {
        var matches = new List<(string, string, int, int)>();
        if (count > 0)
            matches.Add(("broken.xlsx", "Data", 5, 2));
        var failures = new Dictionary<string, IndexFileFailure>
        {
            ["broken.xlsx"] = new(true, "IOException", "synthetic", DateTime.UnixEpoch),
        };
        var warnings = new List<string>();
        var display = NumDesAddIn.TrySearchForDisplay(
            () => throw new IncompleteIndexException(failures, matches),
            out var retained,
            warnings.Add
        );

        Assert.Equal(count > 0, display);
        Assert.Same(matches, retained);
        Assert.Single(warnings);
        Assert.Contains("索引不完整", warnings[0]);
    }

    [Theory]
    [InlineData("1001")]
    [InlineData("1001*")]
    public void ModelGeneration_StopsOnIncompleteIndexInsteadOfSlowScan(string id)
    {
        InstallIndex(false);
        Assert.Throws<IncompleteIndexException>(() =>
            PubMetToExcelFunc.SearchModelKeyMiniExcelMulti(
                [id],
                [Path.Combine(_root, "Tables", "broken.xlsx")],
                false
            )
        );
    }

    [Fact]
    public void ModelSearch_RejectsIncompleteIndexBeforeProducingTemplateData()
    {
        var index = new ExcelSearchIndex();
        index.FailedFiles["broken.xlsx"] = new IndexFileFailure(
            true,
            "IOException",
            "Synthetic unreadable workbook",
            DateTime.UnixEpoch
        );

        var error = Assert.Throws<IncompleteIndexException>(() =>
            PubMetToExcelFunc.BuildModelResultFromIndex(["1001"], index, Path.GetTempPath())
        );

        Assert.Contains("索引不完整", error.Message);
        Assert.Contains("broken.xlsx", error.Message);
    }
}
