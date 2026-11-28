using System.Reflection;
using NumDesTools.ExcelIndex;
using OfficeOpenXml;

namespace NumDesTools.Tests;

[Collection("Index consumer singleton")]
public sealed class IndexSheetSearchParityTests : IDisposable
{
    private readonly string _root = Path.Combine(Path.GetTempPath(), "sheet-parity-" + Guid.NewGuid().ToString("N"), "Excels");

    public IndexSheetSearchParityTests()
    {
        Directory.CreateDirectory(Path.Combine(_root, "Tables"));
        ExcelIndexManager.Instance.Stop();
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        Make("alpha.xlsx", ("#first", 0), ("Empty", 0), ("HeaderOnly", 1), ("Sheet2", 4), ("Normal", 4));
        Make("beta.xlsx", ("Normal", 4), ("AnotherSheet", 4), ("#hidden", 4));
    }

    [Theory]
    [InlineData("Empty")]
    [InlineData("HeaderOnly")]
    [InlineData("Sheet2")]
    [InlineData("AnotherSheet")]
    [InlineData("Normal")]
    [InlineData("alpha")]
    [InlineData("*alpha*")]
    [InlineData("*Sheet*")]
    [InlineData("#hidden")]
    [InlineData("*#*")]
    public void UserEntry_FastAndPersistedResultsMatchActualSlowEntry(string query)
    {
        var path = Path.Combine(_root, "Tables");
        var slow = Canonical(PubMetToExcelFunc.SearchSheetNameFromExcel(path, query));
        var expected = query switch
        {
            "Empty" => new[] { "alpha.xlsx|Empty|1|1" },
            "HeaderOnly" => new[] { "alpha.xlsx|HeaderOnly|1|1" },
            "Sheet2" => new[] { "alpha.xlsx|Sheet2|1|1" },
            "AnotherSheet" => new[] { "beta.xlsx|AnotherSheet|1|1" },
            "Normal" => new[] { "alpha.xlsx|Normal|1|1", "beta.xlsx|Normal|1|1" },
            "alpha" or "*alpha*" => new[] { "alpha.xlsx|#first|1|1" },
            "*Sheet*" => new[] { "alpha.xlsx|Sheet2|1|1", "beta.xlsx|AnotherSheet|1|1" },
            _ => Array.Empty<string>(),
        };
        Assert.Equal(expected, slow);
        var index = new ExcelIndexBuilder(_root).Build();
        Assert.True(index.IsComplete);
        var cache = Path.Combine(Path.GetDirectoryName(_root)!, "index.gz");
        index.SaveToDisk(cache);
        var persisted = Assert.IsType<ExcelSearchIndex>(ExcelSearchIndex.LoadFromDisk(cache));
        foreach (var candidate in new[] { index, persisted })
        {
            Set("_excelsRoot", _root);
            Set("_index", candidate);
            var fast = Canonical(PubMetToExcelFunc.SearchSheetNameFromExcel(path, query));
            Assert.Equal(slow, fast);
        }
    }

    [Fact]
    public void UserEntries_ReportManagerFailureAndPreservePartialResults()
    {
        var index = new ExcelIndexBuilder(_root).Build();
        index.BuildSortedKeys();
        Set("_excelsRoot", _root);
        Set("_index", index);
        var failures = (Dictionary<string, IndexFileFailure>)typeof(ExcelIndexManager)
            .GetField("_incrementalFailures", BindingFlags.Instance | BindingFlags.NonPublic)!
            .GetValue(ExcelIndexManager.Instance)!;
        failures["Tables/alpha.xlsx"] = new(true, "IOException", "controlled", DateTime.UtcNow);
        var path = Path.Combine(_root, "Tables");
        var sheet = Assert.Throws<IncompleteIndexException>(() =>
            PubMetToExcelFunc.SearchSheetNameFromExcel(path, "Normal"));
        Assert.Equal(2, sheet.Matches.Count);
        var cell = Assert.Throws<IncompleteIndexException>(() =>
            PubMetToExcelFunc.SearchKeyFromExcel(path, "value-Normal"));
        Assert.Equal(2, cell.Matches.Count);
        Assert.Throws<IncompleteIndexException>(() =>
            PubMetToExcelFunc.SearchModelKeyMiniExcelMulti(["value-Normal"],
                [Path.Combine(path, "alpha.xlsx")], false));
    }

    [Theory]
    [InlineData(false, "Normal", 1)]
    [InlineData(true, "Normal", 1)]
    [InlineData(false, "not-present", 0)]
    [InlineData(true, "not-present", 0)]
    [InlineData(false, "alpha", 0)]
    [InlineData(true, "alpha", 0)]
    public void SlowSheetSearch_LockedWorkbookReportsPartialAndRecovers(bool parallel, string query, int expected)
    {
        var path = Path.Combine(_root, "Tables");
        var locked = Path.Combine(path, "alpha.xlsx");
        using (var hold = new FileStream(locked, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
        {
            var warnings = new List<string>();
            var display = NumDesAddIn.TrySearchForDisplay(
                () => PubMetToExcelFunc.SearchSheetNameFromExcel(path, query, parallel),
                out var matches, warnings.Add);
            Assert.Single(warnings);
            Assert.Contains("搜索未完成", warnings[0]);
            Assert.Contains("alpha.xlsx", warnings[0]);
            Assert.Contains("重新搜索", warnings[0]);
            Assert.Equal(expected > 0, display);
            Assert.Equal(expected, matches.Count);
            if (expected > 0) Assert.Equal("beta.xlsx", Path.GetFileName(matches[0].Item1));
        }
        var recovered = PubMetToExcelFunc.SearchSheetNameFromExcel(path, query, parallel);
        Assert.Equal(query == "Normal" ? 2 : query == "alpha" ? 1 : 0, recovered.Count);
        if (query == "alpha") Assert.Equal("#first", recovered[0].Item2);
    }

    [Theory]
    [InlineData(false, "value-Normal", 1)]
    [InlineData(true, "value-Normal", 1)]
    [InlineData(false, "missing", 0)]
    [InlineData(true, "missing", 0)]
    public void SlowCellSearch_LockedWorkbookReportsPartialAndRecovers(bool parallel, string query, int expected)
    {
        var path = Path.Combine(_root, "Tables");
        var prompts = 0;
        IndexSearchPrompt.OverrideForTest = _ => { prompts++; return true; };
        try
        {
            using (var held = new FileStream(Path.Combine(path, "alpha.xlsx"), FileMode.Open, FileAccess.ReadWrite, FileShare.None))
            {
                var warnings = new List<string>();
                var display = NumDesAddIn.TrySearchForDisplay(
                    () => PubMetToExcelFunc.SearchKeyFromExcelForDisplay(path, query, parallel),
                    out var matches, warnings.Add);
                Assert.Single(warnings);
                Assert.Contains("alpha.xlsx", warnings[0]);
                Assert.Equal(expected > 0, display);
                Assert.Equal(expected, matches.Count);
                if (expected > 0) Assert.Equal("beta.xlsx", Path.GetFileName(matches[0].Item1));
            }
            Assert.Equal(query == "value-Normal" ? 2 : 0,
                PubMetToExcelFunc.SearchKeyFromExcel(path, query, parallel).Count);
            Assert.Equal(2, prompts);
        }
        finally { IndexSearchPrompt.OverrideForTest = null; }
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public void RibbonSearch_DeclinedSlowPromptMustNotShowNoMatches(bool parallel, bool idOnly)
    {
        var path = Path.Combine(_root, "Tables");
        IndexSearchPrompt.OverrideForTest = _ => false;
        try
        {
            var warnings = new List<string>();
            var display = NumDesAddIn.TrySearchForDisplay(
                () => PubMetToExcelFunc.SearchKeyFromExcelForDisplay(path, "value-Normal", parallel, idOnly),
                out var matches, warnings.Add);
            Assert.False(display); // Ribbon returns before the normal empty-result message.
            Assert.Empty(matches);
            Assert.Empty(warnings);
        }
        finally { IndexSearchPrompt.OverrideForTest = null; }
    }

    [Theory]
    [InlineData("value-Normal", 2)]
    [InlineData("missing", 0)]
    public void RibbonSearch_SlowSearchCompleteHitAndEmptyRemainDistinctFromCancel(string query, int count)
    {
        var path = Path.Combine(_root, "Tables");
        IndexSearchPrompt.OverrideForTest = _ => true;
        try
        {
            var warnings = new List<string>();
            var display = NumDesAddIn.TrySearchForDisplay(
                () => PubMetToExcelFunc.SearchKeyFromExcelForDisplay(path, query, true),
                out var matches, warnings.Add);
            Assert.True(display);
            Assert.Equal(count, matches.Count);
            Assert.Empty(warnings);
        }
        finally { IndexSearchPrompt.OverrideForTest = null; }
    }

    [Theory]
    [InlineData("ExcelSearchAll_Click")]
    [InlineData("ExcelSearchAllMultiThread_Click")]
    [InlineData("ExcelSearchID_Click")]
    public void RibbonSearch_CompiledHandlerUsesCancellationAwareDisplayEntry(string handlerName)
    {
        const BindingFlags flags = BindingFlags.Instance | BindingFlags.Static | BindingFlags.Public | BindingFlags.NonPublic;
        var handler = typeof(NumDesAddIn).GetMethod(handlerName, flags)!;
        Assert.Contains(CalledMethods(handler), method => method.Name == "TrySearchForDisplay");
        var closures = typeof(NumDesAddIn).GetNestedTypes(flags)
            .SelectMany(type => type.GetMethods(flags))
            .Where(method => method.Name.Contains("<" + handlerName + ">", StringComparison.Ordinal));
        Assert.Contains(closures, method => CalledMethods(method).Any(called =>
            called.DeclaringType == typeof(PubMetToExcelFunc) && called.Name == "SearchKeyFromExcelForDisplay"));
    }

    private static List<MethodBase> CalledMethods(MethodBase method)
    {
        var codes = typeof(System.Reflection.Emit.OpCodes).GetFields(BindingFlags.Public | BindingFlags.Static)
            .Where(field => field.FieldType == typeof(System.Reflection.Emit.OpCode))
            .Select(field => (System.Reflection.Emit.OpCode)field.GetValue(null)!)
            .ToDictionary(code => unchecked((ushort)code.Value));
        var bytes = method.GetMethodBody()?.GetILAsByteArray() ?? [];
        var calls = new List<MethodBase>();
        for (var index = 0; index < bytes.Length;)
        {
            var first = bytes[index++];
            var code = codes[first == 0xfe ? (ushort)(0xfe00 | bytes[index++]) : first];
            if (code.OperandType == System.Reflection.Emit.OperandType.InlineMethod)
                calls.Add(method.Module.ResolveMethod(BitConverter.ToInt32(bytes, index))!);
            index += code.OperandType switch
            {
                System.Reflection.Emit.OperandType.InlineNone => 0,
                System.Reflection.Emit.OperandType.ShortInlineBrTarget or System.Reflection.Emit.OperandType.ShortInlineI or System.Reflection.Emit.OperandType.ShortInlineVar => 1,
                System.Reflection.Emit.OperandType.InlineVar => 2,
                System.Reflection.Emit.OperandType.InlineI8 or System.Reflection.Emit.OperandType.InlineR => 8,
                System.Reflection.Emit.OperandType.InlineSwitch => 4 + BitConverter.ToInt32(bytes, index) * 4,
                _ => 4,
            };
        }
        return calls;
    }

    [Fact]
    public void SlowCellSearch_DeclinedPromptPreservesExistingCancellation()
    {
        var path = Path.Combine(_root, "Tables");
        IndexSearchPrompt.OverrideForTest = _ => false;
        try { Assert.Empty(PubMetToExcelFunc.SearchKeyFromExcel(path, "value-Normal")); }
        finally { IndexSearchPrompt.OverrideForTest = null; }
    }

    [Fact]
    public void SlowSheetSearch_MultipleFailuresAreReportedTogether()
    {
        var path = Path.Combine(_root, "Tables");
        using var first = new FileStream(Path.Combine(path, "alpha.xlsx"), FileMode.Open, FileAccess.ReadWrite, FileShare.None);
        using var second = new FileStream(Path.Combine(path, "beta.xlsx"), FileMode.Open, FileAccess.ReadWrite, FileShare.None);
        var error = Assert.Throws<IncompleteIndexException>(() =>
            PubMetToExcelFunc.SearchSheetNameFromExcel(path, "Normal", true));
        Assert.Empty(error.Matches);
        Assert.Contains("2 个文件读取失败", error.Message);
        Assert.Contains("alpha.xlsx", error.Message);
        Assert.Contains("beta.xlsx", error.Message);
    }

    private static string[] Canonical(List<(string file, string sheet, int row, int col)> hits) =>
        hits.Select(x => $"{Path.GetFileName(x.file)}|{x.sheet}|{x.row}|{x.col}").OrderBy(x => x, StringComparer.Ordinal).ToArray();

    private void Make(string name, params (string name, int row)[] sheets)
    {
        using var book = new ExcelPackage();
        foreach (var (sheetName, row) in sheets)
        {
            var sheet = book.Workbook.Worksheets.Add(sheetName);
            if (row != 0) sheet.Cells[row, 2].Value = "value-" + sheetName;
        }
        book.SaveAs(new FileInfo(Path.Combine(_root, "Tables", name)));
    }

    private static void Set(string name, object value) => typeof(ExcelIndexManager)
        .GetField(name, BindingFlags.Instance | BindingFlags.NonPublic)!.SetValue(ExcelIndexManager.Instance, value);

    public void Dispose()
    {
        ExcelIndexManager.Instance.Stop();
        Directory.Delete(Path.GetDirectoryName(_root)!, true);
    }
}
