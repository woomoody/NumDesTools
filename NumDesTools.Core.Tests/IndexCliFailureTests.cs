using NumDesTools.ExcelIndex;
using NumDesTools.Scanner;
using OfficeOpenXml;
using Spectre.Console;

namespace NumDesTools.Core.Tests;

[CollectionDefinition("Index CLI console", DisableParallelization = true)]
public sealed class IndexCliConsoleCollection { }

[Collection("Index CLI console")]
public sealed class IndexCliFailureTests : IDisposable
{
    private readonly string _cache = TestEnvironment.UniquePath("index.json");
    private readonly string _root;

    public IndexCliFailureTests()
    {
        _root = Path.Combine(Path.GetDirectoryName(_cache)!, "Excels");
        Directory.CreateDirectory(_root);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void BuildIndex_Run_PersistsFailureAndReturnsNonzero_ThenRecovers(
        bool hasPreviousVersion
    )
    {
        Workbook("healthy.xlsx", "healthy-value");
        var file = Workbook("bad[locked].xlsx", "retained-value");
        if (hasPreviousVersion)
            Assert.Equal(0, Capture(() => IndexBuilder.Run(["--build-index", _root], _cache)).Code);

        using (
            var handle = new FileStream(file, FileMode.Open, FileAccess.ReadWrite, FileShare.None)
        )
        {
            var result = Capture(() => IndexBuilder.Run(["--build-index", _root], _cache));
            var saved = Assert.IsType<ExcelSearchIndex>(ExcelSearchIndex.LoadFromDisk(_cache));
            Assert.False(saved.IsComplete);
            Assert.Equal(
                hasPreviousVersion,
                saved.FailedFiles["bad[locked].xlsx"].HasPreviousVersion
            );
            Assert.Contains("healthy-value", saved.Exact.Keys);
            Assert.Equal(hasPreviousVersion, saved.Exact.ContainsKey("retained-value"));
            Assert.NotEqual(0, result.Code);
            Assert.Contains("索引不完整", result.Output);
            Assert.Contains("bad[locked].xlsx", result.Output);
            Assert.DoesNotContain("✓ 索引已保存", result.Output);
        }

        var recovered = Capture(() => IndexBuilder.Run(["--build-index", _root], _cache));
        Assert.Equal(0, recovered.Code);
        Assert.Contains("✓ 索引已保存", recovered.Output);
        var complete = Assert.IsType<ExcelSearchIndex>(ExcelSearchIndex.LoadFromDisk(_cache));
        Assert.True(complete.IsComplete);
        Assert.Contains("retained-value", complete.Exact.Keys);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Impact_Run_IncompleteIndex_RefusesBothMissingAndStaleMatches(
        bool hasPreviousVersion
    )
    {
        SaveIncompleteIndex(hasPreviousVersion);
        var bytes = File.ReadAllBytes(_cache);

        var result = Capture(() =>
            ImpactAnalyzer.Run(["--impact", "retained-value", "--root", _root], _cache)
        );

        Assert.NotEqual(0, result.Code);
        Assert.Contains("索引不完整", result.Output);
        Assert.Contains("bad[locked].xlsx", result.Output);
        Assert.DoesNotContain("无精确命中", result.Output);
        Assert.DoesNotContain("汇总", result.Output);
        Assert.Equal(bytes, File.ReadAllBytes(_cache));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Search_LoadAndRun_RejectAnyIncompleteIndexBeforeInteraction(bool incompleteFirst)
    {
        SaveIncompleteIndex(hasPreviousVersion: true);
        var partialPath = Path.Combine(Path.GetDirectoryName(_cache)!, "excel_index_partial.json");
        File.Move(_cache, partialPath);
        var completePath = Path.Combine(
            Path.GetDirectoryName(_cache)!,
            "excel_index_complete.json"
        );
        new ExcelIndexBuilder(_root).Build().SaveToDisk(completePath);
        string[] paths = incompleteFirst
            ? [partialPath, completePath]
            : [completePath, partialPath];
        var bytes = paths.Select(File.ReadAllBytes).ToArray();

        // Safety gate: RED stops here, never in the old Run's Console.ReadKey loop.
        var loaded = SearchTui.MergeIndexes(
            paths.Select(p => (p, ExcelSearchIndex.LoadFromDisk(p))).ToArray()
        );
        Assert.Null(loaded.Index);
        Assert.Contains("索引不完整", loaded.Error);
        Assert.Contains(Markup.Escape("bad[locked].xlsx"), loaded.Error);
        Assert.Contains(Markup.Escape(partialPath), loaded.Error);

        var explicitResult = Capture(() => SearchTui.Run(["--search", "--index", partialPath]));
        AssertSearchRefused(explicitResult);

        var start = Path.GetDirectoryName(TestEnvironment.UniquePath("cwd"))!;
        try
        {
            var discovered = Capture(() =>
                SearchTui.Run(["--search"], start, Path.GetDirectoryName(_cache)!)
            );
            AssertSearchRefused(discovered);
        }
        finally
        {
            Directory.Delete(start, recursive: true);
        }
        for (int i = 0; i < paths.Length; i++)
            Assert.Equal(bytes[i], File.ReadAllBytes(paths[i]));
    }

    [Fact]
    public void Search_Run_FailedInitialBuild_PersistsFailureWithoutSuccessOrAutomaticRetry()
    {
        var file = Workbook("bad[locked].xlsx", "retained-value");
        using var handle = new FileStream(
            file,
            FileMode.Open,
            FileAccess.ReadWrite,
            FileShare.None
        );
        // Prove the rejection gate before exercising the actual non-interactive Run path.
        var failed = new ExcelIndexBuilder(_root).Build();
        Assert.Null(SearchTui.MergeIndexes([(_cache, failed)]).Index);
        var cacheDirectory = Path.GetDirectoryName(_cache)!;
        var autoPath = Path.Combine(
            cacheDirectory,
            Path.GetFileName(ExcelSearchIndex.GetIndexPath(_root))
        );

        var first = Capture(() => SearchTui.Run(["--search"], cacheDirectory, cacheDirectory));

        var saved = Assert.IsType<ExcelSearchIndex>(ExcelSearchIndex.LoadFromDisk(autoPath));
        Assert.False(saved.IsComplete);
        Assert.Contains("bad[locked].xlsx", saved.FailedFiles.Keys);
        AssertSearchRefused(first);
        Assert.DoesNotContain("✓ 索引构建完成", first.Output);

        var bytes = File.ReadAllBytes(autoPath);
        var second = Capture(() => SearchTui.Run(["--search"], cacheDirectory, cacheDirectory));
        AssertSearchRefused(second);
        Assert.DoesNotContain("正在构建索引", second.Output);
        Assert.Equal(bytes, File.ReadAllBytes(autoPath));
    }

    [Theory]
    [InlineData("missing", false)]
    [InlineData("retained-value", true)]
    public void Impact_Run_CompleteIndex_KeepsExistingMatchAndMissBehavior(
        string query,
        bool hasMatch
    )
    {
        Workbook("healthy.xlsx", "retained-value");
        new ExcelIndexBuilder(_root).Build().SaveToDisk(_cache);

        var result = Capture(() =>
            ImpactAnalyzer.Run(["--impact", query, "--root", _root], _cache)
        );

        Assert.Equal(0, result.Code);
        Assert.DoesNotContain("索引不完整", result.Output);
        Assert.Contains(hasMatch ? "汇总" : "索引中无精确命中，也无同前缀值。", result.Output);
    }

    [Theory]
    [InlineData("")]
    [InlineData("retained-value")]
    public void Search_Load_CompleteIndex_StillAcceptsEmptyOrMatchingResults(string value)
    {
        Workbook("healthy.xlsx", value);
        new ExcelIndexBuilder(_root).Build().SaveToDisk(_cache);
        var index = Assert.IsType<ExcelSearchIndex>(ExcelSearchIndex.LoadFromDisk(_cache));

        var loaded = SearchTui.MergeIndexes([(_cache, index)]);

        Assert.Same(index, loaded.Index);
        Assert.Null(loaded.Error);
        Assert.True(index.IsComplete);
        var hits = SearchTui.DoSearch(index, "retained-value", usePrefix: false);
        if (value.Length == 0)
            Assert.Empty(hits);
        else
            Assert.Single(hits);
    }

    private static void AssertSearchRefused((int Code, string Output) result)
    {
        Assert.NotEqual(0, result.Code);
        Assert.Contains("索引不完整", result.Output);
        Assert.Contains("bad[locked].xlsx", result.Output);
        Assert.DoesNotContain("索引就绪", result.Output);
        Assert.DoesNotContain("无结果", result.Output);
        Assert.DoesNotContain("按 Enter 搜索", result.Output);
    }

    private void SaveIncompleteIndex(bool hasPreviousVersion)
    {
        var file = Workbook("bad[locked].xlsx", "retained-value");
        var builder = new ExcelIndexBuilder(_root);
        var previous = hasPreviousVersion ? builder.Build() : null;
        using var handle = new FileStream(
            file,
            FileMode.Open,
            FileAccess.ReadWrite,
            FileShare.None
        );
        var incomplete = builder.Build(previous);
        Assert.False(incomplete.IsComplete);
        incomplete.SaveToDisk(_cache);
    }

    private string Workbook(string name, string value)
    {
        var file = Path.Combine(_root, name);
        using var package = new ExcelPackage();
        var sheet = package.Workbook.Worksheets.Add("c_data");
        sheet.Cells[1, 1].Value = "header";
        sheet.Cells[4, 2].Value = value;
        package.SaveAs(new FileInfo(file));
        return file;
    }

    private static (int Code, string Output) Capture(Func<int> action)
    {
        var original = AnsiConsole.Console;
        using var output = new StringWriter();
        try
        {
            AnsiConsole.Console = AnsiConsole.Create(
                new AnsiConsoleSettings
                {
                    Ansi = AnsiSupport.No,
                    ColorSystem = ColorSystemSupport.NoColors,
                    Interactive = InteractionSupport.No,
                    Out = new AnsiConsoleOutput(output),
                }
            );
            return (action(), output.ToString());
        }
        finally
        {
            AnsiConsole.Console = original;
        }
    }

    public void Dispose() => Directory.Delete(Path.GetDirectoryName(_cache)!, recursive: true);
}
