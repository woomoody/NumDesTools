using System.IO.Compression;
using System.Text.Json;
using NumDesTools.ExcelIndex;
using OfficeOpenXml;
using Xunit.Abstractions;

namespace NumDesTools.Core.Tests;

/// <summary>Persistence tests use the actual gzip serializer and sheet-name search consumer.</summary>
public sealed class IndexSheetPersistenceTests : IDisposable
{
    private readonly string _root = Path.Combine(
        Path.GetTempPath(),
        nameof(IndexSheetPersistenceTests),
        Guid.NewGuid().ToString("N")
    );
    private readonly ITestOutputHelper _output;

    public IndexSheetPersistenceTests(ITestOutputHelper output)
    {
        _output = output;
        Directory.CreateDirectory(_root);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
    }

    [Fact]
    public void SaveLoad_PreservesEveryFileSheetPairAndSheetNameQuery()
    {
        var files = new[] { Workbook("a.xlsx"), Workbook("b.xlsx") };
        var index = new ExcelIndexBuilder(_root) { FileListOverride = () => files }.Build();
        var cache = Path.Combine(_root, "index.gz");
        var expectedPairs = index.AllSheets.ToArray();
        var expectedSearch = ExcelIndexManager
            .SearchSheetNameFromIndex("c_second", false, index, _root)
            .OrderBy(hit => hit.file, StringComparer.Ordinal)
            .ToArray();
        Assert.Equal(4, expectedPairs.Length);
        Assert.Equal(2, expectedSearch.Length);

        index.SaveToDisk(cache);
        var loaded = Assert.IsType<ExcelSearchIndex>(ExcelSearchIndex.LoadFromDisk(cache));
        using (var raw = new GZipStream(File.OpenRead(cache), CompressionMode.Decompress))
        using (var json = JsonDocument.Parse(raw))
            _output.WriteLine(
                "persisted_AllSheets=" + json.RootElement.GetProperty("AllSheets").GetRawText()
            );
        _output.WriteLine("before=" + string.Join(",", expectedPairs));
        _output.WriteLine("after=" + string.Join(",", loaded.AllSheets));
        Assert.Equal(expectedPairs, loaded.AllSheets);
        Assert.Equal(
            expectedSearch,
            ExcelIndexManager
                .SearchSheetNameFromIndex("c_second", false, loaded, _root)
                .OrderBy(hit => hit.file, StringComparer.Ordinal)
                .ToArray()
        );
        Assert.Equal(index.Files, loaded.Files);
        Assert.Equal(index.Sheets, loaded.Sheets);
    }

    [Fact]
    public void CacheWithoutSheetMetadata_IsRejectedRatherThanPublishedAsEmpty()
    {
        var file = Workbook("a.xlsx");
        var index = new ExcelIndexBuilder(_root) { FileListOverride = () => [file] }.Build();
        var cache = Path.Combine(_root, "missing-metadata.gz");
        index.SaveToDisk(cache);
        System.Text.Json.Nodes.JsonObject persisted;
        using (var stream = new GZipStream(File.OpenRead(cache), CompressionMode.Decompress))
            persisted = System.Text.Json.Nodes.JsonNode.Parse(stream)!.AsObject();
        Assert.True(persisted.Remove("AllSheets"));
        using (var stream = new GZipStream(File.Create(cache), CompressionMode.Compress))
            JsonSerializer.Serialize(stream, persisted);

        Assert.Null(ExcelSearchIndex.LoadFromDisk(cache));
    }

    [Fact]
    public void Format2Cache_IsRejectedBecauseSheetInventoryMayBeIncomplete()
    {
        var index = new ExcelIndexBuilder(_root) { FileListOverride = () => [Workbook("old.xlsx", true)] }.Build();
        var persisted = JsonSerializer.SerializeToNode(index)!.AsObject();
        persisted["FormatVersion"] = 2;
        var cache = Path.Combine(_root, "old-format.gz");
        using (var stream = new GZipStream(File.Create(cache), CompressionMode.Compress))
            JsonSerializer.Serialize(stream, persisted);
        Assert.Null(ExcelSearchIndex.LoadFromDisk(cache));
    }

    [Theory]
    [InlineData("null")]
    [InlineData("[{\"FileId\":-1,\"SheetId\":0}]")]
    [InlineData("[{\"FileId\":1,\"SheetId\":0}]")]
    [InlineData("[{\"FileId\":0,\"SheetId\":-1}]")]
    [InlineData("[{\"FileId\":0,\"SheetId\":2}]")]
    public void CacheWithInvalidSheetMetadata_IsRejectedBeforeQuery(string metadata)
    {
        var file = Workbook("a.xlsx");
        var index = new ExcelIndexBuilder(_root) { FileListOverride = () => [file] }.Build();
        var cache = Path.Combine(_root, "invalid-metadata.gz");
        var persisted = JsonSerializer.SerializeToNode(index)!.AsObject();
        persisted["AllSheets"] = System.Text.Json.Nodes.JsonNode.Parse(metadata);
        using (var stream = new GZipStream(File.Create(cache), CompressionMode.Compress))
            JsonSerializer.Serialize(stream, persisted);

        Assert.Null(ExcelSearchIndex.LoadFromDisk(cache));
    }

    [Theory]
    [InlineData("{}")]
    [InlineData("{\"FileId\":0}")]
    [InlineData("{\"SheetId\":0}")]
    [InlineData("{\"Item1\":0,\"Item2\":0}")]
    public void CurrentCacheWithMissingTupleFields_IsRebuiltNotDefaultedToZero(string pair)
    {
        var file = Workbook("legacy.xlsx");
        var builder = new ExcelIndexBuilder(_root) { FileListOverride = () => [file] };
        var index = builder.Build();
        Assert.Equal(3, index.FormatVersion);
        // Default System.Text.Json is the old writer: tuples became [{}, {}].
        var persisted = JsonSerializer.SerializeToNode(index)!.AsObject();
        persisted["AllSheets"] = System.Text.Json.Nodes.JsonNode.Parse("[" + pair + "]");
        var cache = Path.Combine(_root, "legacy-format2.gz");
        using (var stream = new GZipStream(File.Create(cache), CompressionMode.Compress))
            JsonSerializer.Serialize(stream, persisted);
        Assert.Null(ExcelSearchIndex.LoadFromDisk(cache));

        // No migration can recover no-hit sheet identity from lost tuple fields.
        // A null load feeds the existing full rebuild path, which writes usable metadata.
        var rebuilt = builder.Build();
        rebuilt.SaveToDisk(cache);
        var loaded = Assert.IsType<ExcelSearchIndex>(ExcelSearchIndex.LoadFromDisk(cache));
        Assert.Equal(rebuilt.AllSheets, loaded.AllSheets);
        Assert.Single(ExcelIndexManager.SearchSheetNameFromIndex("c_second", false, loaded, _root));
    }

    [Fact]
    public void NoHitSheetsAndFailureMetadata_RoundTripWithoutRenumberingPools()
    {
        var files = new[] { Workbook("a.xlsx", true), Workbook("b.xlsx", true) };
        var builder = new ExcelIndexBuilder(_root) { FileListOverride = () => files };
        var previous = builder.Build();
        ExcelSearchIndex index;
        using (
            var locked = new FileStream(
                files[1],
                FileMode.Open,
                FileAccess.ReadWrite,
                FileShare.None
            )
        )
            index = builder.Build(previous);
        Assert.False(index.IsComplete);
        Assert.True(index.FailedFiles["b.xlsx"].HasPreviousVersion);
        // The builder now discovers real no-hit worksheets without synthetic metadata.
        foreach (var path in files)
        {
            using var package = new ExcelPackage(new FileInfo(path));
            Assert.Null(package.Workbook.Worksheets["c_empty"].Dimension);
            Assert.Equal("A1", package.Workbook.Worksheets["c_nohits"].Dimension.Address);
            foreach (var sheetName in new[] { "c_empty", "c_nohits" })
            {
                if (!index.SheetIds.TryGetValue(sheetName, out var sheetId))
                {
                    sheetId = index.Sheets.Count;
                    index.Sheets.Add(sheetName);
                    index.SheetIds.Add(sheetName, sheetId);
                }
                var pair = (index.FileIds[Path.GetFileName(path)], sheetId);
                Assert.Contains(pair, index.AllSheets);
                Assert.DoesNotContain(
                    index.Exact.Values.SelectMany(hits => hits),
                    hit => hit.FileId == pair.Item1 && hit.SheetId == pair.Item2
                );
            }
        }
        index.Sheets.Add("unused-pool-tail");
        index.RebuildLookups();
        var pairs = index.AllSheets.ToArray();
        var filePool = index.Files.ToArray();
        var sheetPool = index.Sheets.ToArray();
        var cache = Path.Combine(_root, "incomplete-with-nohits.gz");
        index.SaveToDisk(cache);
        var loaded = Assert.IsType<ExcelSearchIndex>(ExcelSearchIndex.LoadFromDisk(cache));
        Assert.Equal(3, loaded.FormatVersion);
        Assert.False(loaded.IsComplete);
        Assert.Equal(pairs, loaded.AllSheets);
        Assert.Equal(filePool, loaded.Files);
        Assert.Equal(sheetPool, loaded.Sheets);
        Assert.Equal(index.FileIds.OrderBy(p => p.Key), loaded.FileIds.OrderBy(p => p.Key));
        Assert.Equal(index.SheetIds.OrderBy(p => p.Key), loaded.SheetIds.OrderBy(p => p.Key));
        Assert.Equal(index.FileMd5.OrderBy(p => p.Key), loaded.FileMd5.OrderBy(p => p.Key));
        Assert.Equal(index.FailedFiles.OrderBy(p => p.Key), loaded.FailedFiles.OrderBy(p => p.Key));
        foreach (var (key, hits) in index.Exact)
            Assert.Equal(hits, loaded.Exact[key]);
        foreach (var name in new[] { "c_first", "c_second", "c_empty", "c_nohits" })
            Assert.Equal(
                2,
                ExcelIndexManager.SearchSheetNameFromIndex(name, false, loaded, _root).Count
            );
        Assert.Equal(
            8,
            ExcelIndexManager.SearchSheetNameFromIndex("c_", true, loaded, _root).Count
        );
        Assert.Single(ExcelIndexManager.SearchSheetNameFromIndex("a", false, loaded, _root));
        Assert.Empty(ExcelIndexManager.SearchSheetNameFromIndex("missing", false, loaded, _root));
        Assert.Equal(pairs, index.AllSheets);
        Assert.Equal(filePool, index.Files);
        Assert.Equal(sheetPool, index.Sheets);
    }

    [Fact]
    public void EmptyIndex_RoundTripsAnExplicitEmptySheetCollection()
    {
        // A queryable index must carry its project identity even when it has no sheets.
        var index = new ExcelSearchIndex { ExcelsRoot = _root };
        var cache = Path.Combine(_root, "empty.gz");
        index.SaveToDisk(cache);
        var loaded = Assert.IsType<ExcelSearchIndex>(ExcelSearchIndex.LoadFromDisk(cache));
        Assert.Empty(loaded.AllSheets);
        Assert.True(loaded.IsComplete);
        Assert.Empty(ExcelIndexManager.SearchSheetNameFromIndex("", true, loaded, _root));
    }

    private string Workbook(string name, bool metadataSheets = false)
    {
        var path = Path.Combine(_root, name);
        using var package = new ExcelPackage();
        foreach (var sheetName in new[] { "c_first", "c_second" })
            package.Workbook.Worksheets.Add(sheetName).Cells[4, 2].Value = name + sheetName;
        if (metadataSheets)
        {
            package.Workbook.Worksheets.Add("c_empty");
            package.Workbook.Worksheets.Add("c_nohits").Cells[1, 1].Value = "not-indexed";
        }
        package.SaveAs(new FileInfo(path));
        return path;
    }

    public void Dispose() => Directory.Delete(_root, true);
}
