using System.Text.Json;
using NumDesTools.ExcelIndex;
using OfficeOpenXml;
using Xunit.Abstractions;

namespace NumDesTools.Core.Tests;

/// <summary>Owned workbooks only; each update consumes the last published snapshot.</summary>
public sealed class IndexSnapshotReuseTests : IDisposable
{
    private readonly ITestOutputHelper _output;
    private readonly string _root = Path.Combine(
        Path.GetTempPath(),
        "ndt-index-pool-" + Guid.NewGuid().ToString("N")
    );

    public IndexSnapshotReuseTests(ITestOutputHelper output)
    {
        _output = output;
        Directory.CreateDirectory(_root);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
    }

    [Fact]
    public void SameIndexRenameRemoveAddCycles_ReclaimOnlyNamesAbsentFromRetainedMetadataAndHits()
    {
        var anchor = Workbook("anchor.xlsx", ("c_anchor", "value-anchor"), ("c_empty", null));
        var changing = Workbook("changing.xlsx", ("c_rename_0", "value-rename"), ("c_remove_0", "value-extra"));
        var transient = Workbook("transient-0.xlsx", ("c_transient_0", "value-transient"));
        string[] files = [anchor, changing, transient];
        var builder = new ExcelIndexBuilder(_root) { FileListOverride = () => files };
        var current = builder.Build();
        // The scanner currently emits only hit-bearing sheets. Seed valid existing no-hit
        // metadata from the real workbook: compaction must not narrow the AllSheets contract.
        AddEmptySheetMetadata(current, anchor, "c_empty");
        var observations = new List<object>();
        var excessNames = new List<string>();
        var original = current;
        var originalJson = JsonSerializer.Serialize(original);
        var originalSheetPairs = SheetPairs(original);
        var sharingChecks = 0;
        var fileRemapChecks = 0;

        for (var cycle = 1; cycle <= 8; cycle++)
        {
            var previous = current;
            var before = JsonSerializer.Serialize(previous);
            var beforeSheetPairs = SheetPairs(previous);
            Workbook("changing.xlsx", ($"c_rename_{cycle}", "value-rename"), ($"c_add_{cycle}", "value-extra"), ($"c_blank_{cycle}", null));
            if (cycle % 2 == 1)
            {
                File.Delete(transient);
                files = [anchor, changing];
            }
            else
            {
                transient = Workbook($"transient-{cycle}.xlsx", ($"c_transient_{cycle}", "value-transient"));
                files = [anchor, changing, transient];
            }

            current = builder.Build(previous);
            var oracle = new ExcelIndexBuilder(_root) { FileListOverride = () => files }.Build();
            AddEmptySheetMetadata(oracle, anchor, "c_empty");
            Assert.True(current.IsComplete);
            Assert.Equal(3, current.FormatVersion);
            Assert.Equal(Resolve(oracle), Resolve(current));
            Assert.Equal(SheetPairs(oracle), SheetPairs(current));
            Assert.Equal(before, JsonSerializer.Serialize(previous));
            Assert.Equal(originalJson, JsonSerializer.Serialize(original));
            Assert.Equal(beforeSheetPairs, SheetPairs(previous));
            Assert.Equal(originalSheetPairs, SheetPairs(original));
            AssertQueries(oracle, current);

            var oldHit = Assert.Single(previous.Exact["value-anchor"]);
            var newHit = Assert.Single(current.Exact["value-anchor"]);
            if (oldHit == newHit)
                Assert.Same(previous.Exact["value-anchor"], current.Exact["value-anchor"]);
            else
                Assert.NotSame(previous.Exact["value-anchor"], current.Exact["value-anchor"]);
            sharingChecks++;
            if (oldHit.FileId != newHit.FileId)
                fileRemapChecks++;

            var expectedNames = oracle.Sheets.Order(StringComparer.Ordinal).ToArray();
            var unused = current.Sheets.Except(expectedNames, StringComparer.Ordinal).ToArray();
            excessNames.AddRange(unused.Select(name => $"cycle={cycle}:{name}"));
            observations.Add(new { cycle, poolCount = current.Sheets.Count, liveNameCount = expectedNames.Length, unusedNames = unused });
        }

        var cache = Path.Combine(_root, "format-2.json.gz");
        current.SaveToDisk(cache);
        var loaded = Assert.IsType<ExcelSearchIndex>(ExcelSearchIndex.LoadFromDisk(cache));
        Assert.Equal(3, loaded.FormatVersion);
        Assert.Equal(Resolve(current), Resolve(loaded));
        Assert.Equal(current.Sheets, loaded.Sheets);
        Assert.Equal(current.AllSheets, loaded.AllSheets);
        Assert.Equal(SheetPairs(current), SheetPairs(loaded));
        Assert.Equal(8, sharingChecks);
        _output.WriteLine("SAME_INDEX_POOL_CYCLES " + JsonSerializer.Serialize(observations));
        _output.WriteLine($"Sharing checks: {sharingChecks}; observed file-ID remaps: {fileRemapChecks}");
        Assert.True(excessNames.Count == 0, "Unused previous sheet names accumulated: " + string.Join(", ", excessNames));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void MissingOrInvalidMetadata_PreservesHitSheetsAndValidNoHitSheets(bool invalidMetadata)
    {
        var previous = new ExcelSearchIndex
        {
            Files = ["removed.xlsx", "kept.xlsx", "empty.xlsx"],
            Sheets = ["dead", "c_kept", "c_empty"],
            Exact = new(StringComparer.Ordinal) { ["value-kept"] = [new CellHit(1, 1, 4, 2)] },
            AllSheets = [(2, 2)],
            FileMd5 = new() { ["kept.xlsx"] = "kept-version", ["empty.xlsx"] = "empty-version" },
        };
        if (invalidMetadata)
            previous.AllSheets.AddRange([(-1, 0), (99, 1), (1, -1), (1, 99)]);
        previous.RebuildLookups();
        var before = JsonSerializer.Serialize(previous);
        var target = new ExcelSearchIndex();
        var files = new HashSet<string>(["kept.xlsx", "empty.xlsx"], StringComparer.OrdinalIgnoreCase);

        IndexSnapshotReuse.CopyUnchanged(previous, target, files, files, CancellationToken.None);

        Assert.Equal(new[] { "kept.xlsx", "empty.xlsx" }, target.Files);
        Assert.Equal(new[] { "c_empty", "c_kept" }, target.Sheets.Order(StringComparer.Ordinal));
        Assert.Equal(Resolve(previous), Resolve(target));
        Assert.Equal(new[] { "empty.xlsx|c_empty", "kept.xlsx|c_kept" }, SheetPairs(target));
        Assert.NotSame(previous.Exact["value-kept"], target.Exact["value-kept"]);
        Assert.Equal(0, Assert.Single(target.Exact["value-kept"]).FileId);
        Assert.Equal(before, JsonSerializer.Serialize(previous));
        Assert.Equal(previous.FileMd5, target.FileMd5);
    }

    [Fact]
    public void RemovingUnusedTailNames_KeepsIdentityMappedHitListsShared()
    {
        var previous = new ExcelSearchIndex
        {
            Files = ["kept.xlsx"],
            Sheets = ["c_kept", "c_empty", "dead-tail"],
            Exact = new(StringComparer.Ordinal) { ["value-kept"] = [new CellHit(0, 0, 4, 2)] },
            AllSheets = [(0, 0), (0, 1)],
        };
        previous.RebuildLookups();
        var before = JsonSerializer.Serialize(previous);
        var target = new ExcelSearchIndex();
        var files = new HashSet<string>(["kept.xlsx"], StringComparer.OrdinalIgnoreCase);

        IndexSnapshotReuse.CopyUnchanged(previous, target, files, files, CancellationToken.None);

        Assert.Equal(new[] { "c_kept", "c_empty" }, target.Sheets);
        Assert.Same(previous.Exact["value-kept"], target.Exact["value-kept"]);
        Assert.Equal(SheetPairs(previous), SheetPairs(target));
        Assert.Equal(before, JsonSerializer.Serialize(previous));
    }

    [Fact]
    public void FailedRenamedFile_KeepsStaleNamesUntilSuccessfulRetryAndCancellationPreservesSnapshot()
    {
        var anchor = Workbook("anchor.xlsx", ("c_anchor", "value-anchor"), ("c_empty", null));
        var changing = Workbook("changing.xlsx", ("c_old", "value-old"));
        var builder = new ExcelIndexBuilder(_root) { FileListOverride = () => [anchor, changing] };
        var previous = builder.Build();
        AddEmptySheetMetadata(previous, anchor, "c_empty");
        var before = JsonSerializer.Serialize(previous);
        Workbook("changing.xlsx", ("c_new", "value-new"));
        ExcelSearchIndex failed;
        using (var locked = new FileStream(changing, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
            failed = builder.Build(previous);

        Assert.False(failed.IsComplete);
        Assert.True(failed.FailedFiles["changing.xlsx"].HasPreviousVersion);
        Assert.Equal(Resolve(previous), Resolve(failed));
        Assert.Equal(SheetPairs(previous), SheetPairs(failed));
        using var cancelled = new CancellationTokenSource();
        cancelled.Cancel();
        Assert.ThrowsAny<OperationCanceledException>(() => builder.Build(failed, ct: cancelled.Token));
        Assert.Equal(before, JsonSerializer.Serialize(previous));

        var recovered = builder.RetryFailedFiles(failed);
        Assert.True(recovered.IsComplete);
        Assert.DoesNotContain("c_old", recovered.Sheets);
        Assert.Contains("c_new", recovered.Sheets);
        Assert.Contains("anchor.xlsx|c_empty", SheetPairs(recovered));
        Assert.DoesNotContain("value-old", recovered.Exact.Keys);
        Assert.Contains("value-new", recovered.Exact.Keys);
        Assert.Equal(before, JsonSerializer.Serialize(previous));
    }

    private void AddEmptySheetMetadata(ExcelSearchIndex index, string path, string sheetName)
    {
        using var workbook = new ExcelPackage(new FileInfo(path));
        Assert.Null(workbook.Workbook.Worksheets[sheetName].Dimension);
        var fileId = index.FileIds[Path.GetFileName(path)];
        if (!index.SheetIds.TryGetValue(sheetName, out var sheetId))
        {
            sheetId = index.Sheets.Count;
            index.Sheets.Add(sheetName);
            index.SheetIds[sheetName] = sheetId;
        }
        if (!index.AllSheets.Contains((fileId, sheetId)))
            index.AllSheets.Add((fileId, sheetId));
    }

    private string Workbook(string name, params (string Sheet, string? Value)[] sheets)
    {
        var path = Path.Combine(_root, name);
        using var package = new ExcelPackage();
        foreach (var (nameOfSheet, value) in sheets)
        {
            var sheet = package.Workbook.Worksheets.Add(nameOfSheet);
            if (value != null)
                sheet.Cells[4, 2].Value = value;
        }
        package.SaveAs(new FileInfo(path));
        return path;
    }

    private static void AssertQueries(ExcelSearchIndex oracle, ExcelSearchIndex actual)
    {
        oracle.BuildSortedKeys();
        actual.BuildSortedKeys();
        Assert.Equal(oracle.SortedKeys, actual.SortedKeys);
        foreach (var key in oracle.Exact.Keys)
            Assert.Equal(ResolveHits(oracle, oracle.Exact[key]), ResolveHits(actual, actual.Exact[key]));
        Assert.Equal(ResolveHits(oracle, oracle.SearchByPrefix("value-")), ResolveHits(actual, actual.SearchByPrefix("value-")));
        Assert.Equal(
            ResolveHits(oracle, oracle.SearchByContains("VALUE-", StringComparison.OrdinalIgnoreCase, int.MaxValue, 2)),
            ResolveHits(actual, actual.SearchByContains("VALUE-", StringComparison.OrdinalIgnoreCase, int.MaxValue, 2))
        );
        Assert.Empty(actual.SearchByPrefix("missing"));
        Assert.Empty(actual.SearchByContains("missing", StringComparison.Ordinal, int.MaxValue));
    }

    private static string[] Resolve(ExcelSearchIndex index) => index.Exact
        .SelectMany(pair => ResolveHits(index, pair.Value).Select(hit => pair.Key + "|" + hit))
        .Order(StringComparer.Ordinal).ToArray();

    private static string[] ResolveHits(ExcelSearchIndex index, IEnumerable<CellHit> hits) => hits
        .Select(hit => $"{index.Files[hit.FileId]}|{index.Sheets[hit.SheetId]}|{hit.Row}|{hit.Col}")
        .Order(StringComparer.Ordinal).ToArray();

    private static string[] SheetPairs(ExcelSearchIndex index) => index.AllSheets
        .Select(pair => $"{index.Files[pair.FileId]}|{index.Sheets[pair.SheetId]}")
        .Order(StringComparer.Ordinal).ToArray();

    public void Dispose() => Directory.Delete(_root, recursive: true);
}
