using System.Globalization;
using System.Reflection;
using System.Collections;
using Excel = Microsoft.Office.Interop.Excel;
using NumDesTools.AutoInsert;
using OfficeOpenXml;

namespace NumDesTools.Tests;

/// <summary>Scratch EPPlus targets; period orchestration and the shared writer are production code.</summary>
[CollectionDefinition("NumChanges type safety", DisableParallelization = true)]
public sealed class NumChangesTypeSafetyCollection { }

[Collection("NumChanges type safety")]
public sealed class NumChangesTypeSafetyTests : IDisposable
{
    private readonly string _root = Path.Combine(TestEnvironment.Root, nameof(NumChangesTypeSafetyTests), Guid.NewGuid().ToString("N"));
    private readonly CultureInfo _original = CultureInfo.CurrentCulture;

    public NumChangesTypeSafetyTests()
    {
        Directory.CreateDirectory(_root);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        CultureInfo.CurrentCulture = CultureInfo.InvariantCulture;
    }

    private string Fixture(params (string Field, string? Type, object Value)[] fields)
    {
        var path = Path.Combine(_root, "target.xlsx");
        using var p = new ExcelPackage();
        var s = p.Workbook.Worksheets.Add("Sheet1");
        s.Cells[1, 1].Value = "#";
        s.Cells[2, 2].Value = "id";
        s.Cells[3, 2].Value = "int";
        s.Cells[5, 2].Value = "1";
        for (var i = 0; i < fields.Length; i++)
        {
            s.Cells[2, i + 3].Value = fields[i].Field;
            s.Cells[3, i + 3].Value = fields[i].Type;
            s.Cells[5, i + 3].Value = fields[i].Value;
        }
        p.SaveAs(new FileInfo(path));
        return path;
    }

    private void Write(bool periods, List<object> fields, List<object> values)
    {
        var writer = new ExcelDataAutoInsertNumChanges(_root, _ => { }, _ => { }, new());
        Dictionary<string, (List<object>, List<List<object>>)> Data() => new() { ["target.xlsx"] = (fields, [values]) };
        if (periods)
            writer.ExportPeriods(true, 1, 1, _ => { }, () => { }, Data);
        else
            writer.SetNumChangesData(Data()); // same production writer called by 特殊写入
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void DeclaredString_DefaultAndEqualDisplay_PreserveTextAfterReopen(bool periods)
    {
        var path = Fixture(("text", "string", "old"), ("defaultText", " STRING = x ", "old"), ("equal", "string", 123d), ("array", "string[]", "old"));
        Write(periods, ["id", "text", "defaultText", "equal", "array"], ["1", "00123", "00123", "123", "00123"]);
        using var disk = new ExcelPackage(new FileInfo(path));
        var s = disk.Workbook.Worksheets[0];
        Assert.Equal("00123", Assert.IsType<string>(s.Cells[5, 3].Value));
        Assert.Equal("00123", Assert.IsType<string>(s.Cells[5, 4].Value));
        Assert.Equal("123", Assert.IsType<string>(s.Cells[5, 5].Value));
        Assert.Equal("00123", Assert.IsType<string>(s.Cells[5, 6].Value));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void DeclaredNumber_UnsafePrecision_RejectsBeforeFileSave(bool periods)
    {
        var path = Fixture(("first", "string", "old"), ("number", "long=0", 1d));
        var before = File.ReadAllBytes(path);
        var ex = Assert.ThrowsAny<Exception>(() => Write(periods, ["id", "first", "number"], ["1", "new", "9007199254740993"]));
        Assert.Contains("精度", ex.Message);
        Assert.Contains("number", ex.Message);
        Assert.Equal(before, File.ReadAllBytes(path));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void TurkishCulture_PeriodWriter_UsesDeclaredTypeDespiteUppercaseI(bool unsafeNumber)
    {
        CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo("tr-TR");
        var path = Fixture(("value", unsafeNumber ? " INT = 0 " : " STRING = default ", "old"));
        var before = File.ReadAllBytes(path);
        if (unsafeNumber)
        {
            var error = Record.Exception(() => Write(true, ["id", "value"], ["1", "9007199254740993"]));
            Assert.True(before.AsSpan().SequenceEqual(File.ReadAllBytes(path)), "Unsafe INT was written to the target file.");
            Assert.NotNull(error);
            Assert.Contains("精度", error.Message);
        }
        else
        {
            Write(true, ["id", "value"], ["1", "00123"]);
            using var disk = new ExcelPackage(new FileInfo(path));
            Assert.Equal("00123", Assert.IsType<string>(disk.Workbook.Worksheets[0].Cells[5, 3].Value));
        }
    }

    [Theory]
    [InlineData("tr-TR", "sTrInG=default")]
    [InlineData("tr-TR", "STRING[] = default")]
    [InlineData("de-DE", "STRING=default")]
    [InlineData("", "sTrInG=default")]
    public void DeclaredText_CaseAndDefaultsAreCultureIndependent(string culture, string declaration)
    {
        CultureInfo.CurrentCulture = culture.Length == 0 ? CultureInfo.InvariantCulture : CultureInfo.GetCultureInfo(culture);
        var path = Fixture(("value", declaration, "old"));
        Write(true, ["id", "value"], ["1", "00123"]);
        using var disk = new ExcelPackage(new FileInfo(path));
        Assert.Equal("00123", Assert.IsType<string>(disk.Workbook.Worksheets[0].Cells[5, 3].Value));
    }

    [Theory]
    [InlineData("tr-TR", "1,25")]
    [InlineData("de-DE", "1,25")]
    [InlineData("", "1.25")]
    public void DeclaredNumber_StillParsesValuesInCurrentCulture(string culture, string input)
    {
        CultureInfo.CurrentCulture = culture.Length == 0 ? CultureInfo.InvariantCulture : CultureInfo.GetCultureInfo(culture);
        var path = Fixture(("value", " INT = 0 ", 0d));
        // Do not add int integrality/range validation without a business contract.
        Write(true, ["id", "value"], ["1", input]);
        using var disk = new ExcelPackage(new FileInfo(path));
        Assert.Equal(1.25d, Assert.IsType<double>(disk.Workbook.Worksheets[0].Cells[5, 3].Value));
    }

    [Theory]
    [InlineData("tr-TR", "CUSTOM")]
    [InlineData("de-DE", "CUSTOM")]
    [InlineData("", "CUSTOM")]
    [InlineData("tr-TR", "strıng")]
    public void UnknownType_StillUsesLegacyConversionAcrossCultures(string culture, string declaration)
    {
        CultureInfo.CurrentCulture = culture.Length == 0 ? CultureInfo.InvariantCulture : CultureInfo.GetCultureInfo(culture);
        var path = Fixture(("value", declaration, "old"));
        Write(true, ["id", "value"], ["1", "00123"]);
        using var disk = new ExcelPackage(new FileInfo(path));
        Assert.Equal(123d, Assert.IsType<double>(disk.Workbook.Worksheets[0].Cells[5, 3].Value));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ExistingExcelDouble_ComputedFraction_SavesWithoutPrecisionError(bool periods)
    {
        var path = Fixture(("amount", "double", 0d));
        var computed = 0.1d + 0.2d;
        Write(periods, ["id", "amount"], ["1", computed]);
        using var disk = new ExcelPackage(new FileInfo(path));
        Assert.Equal(computed, Assert.IsType<double>(disk.Workbook.Worksheets[0].Cells[5, 3].Value));
    }

    [Theory]
    [InlineData("", "double")]
    [InlineData("de-DE", "float")]
    [InlineData("tr-TR", "number")]
    public void Value2Read_ComputedDouble_RetainsBinaryValueThroughWriter(string culture, string declaration)
    {
        CultureInfo.CurrentCulture = culture.Length == 0 ? CultureInfo.InvariantCulture : CultureInfo.GetCultureInfo(culture);
        var computed = 0.1d + 0.2d;
        var path = Fixture(("amount", declaration, 0d));
        var body = (object[,])Array.CreateInstance(typeof(object), [1, 2], [1, 1]);
        var headers = (object[,])Array.CreateInstance(typeof(object), [1, 2], [1, 1]);
        body[1, 1] = "1";
        body[1, 2] = computed;
        headers[1, 1] = "id";
        headers[1, 2] = "amount";
        var bodyRange = Proxy<Excel.Range>((m, _) => m.Name == "get_Value2" ? body : null);
        var headerRange = Proxy<Excel.Range>((m, _) => m.Name == "get_Value2" ? headers : null);
        var data = new ExcelDataByVsto().Read(bodyRange, headerRange, 1);
        new ExcelDataAutoInsertNumChanges(_root, _ => { }, _ => { }, new())
            .SetNumChangesData(new() { ["target.xlsx"] = data });
        using var disk = new ExcelPackage(new FileInfo(path));
        Assert.Equal(computed, Assert.IsType<double>(disk.Workbook.Worksheets[0].Cells[5, 3].Value));
    }

    [Theory]
    [InlineData(double.NaN)]
    [InlineData(double.PositiveInfinity)]
    [InlineData(double.NegativeInfinity)]
    [InlineData(1e308)]
    [InlineData(1e-309)]
    public void ExistingDouble_NonFiniteOrOutOfRange_StillRefused(double input)
    {
        var path = Fixture(("amount", "double", 0d));
        var before = File.ReadAllBytes(path);
        var error = Assert.ThrowsAny<Exception>(() => Write(false, ["id", "amount"], ["1", input]));
        Assert.Contains("精度", error.Message);
        Assert.Equal(before, File.ReadAllBytes(path));
    }

    [Theory]
    [InlineData("0.30000000000000004")]
    [InlineData("9007199254740993")]
    public void DecimalText_StillRefusesPrecisionLoss(string input)
    {
        var path = Fixture(("amount", "double", 0d));
        var before = File.ReadAllBytes(path);
        var error = Assert.ThrowsAny<Exception>(() => Write(false, ["id", "amount"], ["1", input]));
        Assert.Contains("精度", error.Message);
        Assert.Equal(before, File.ReadAllBytes(path));
    }

    [Fact]
    public void NonDoubleNumericObject_DoesNotBypassLiteralPrecisionCheck()
    {
        var path = Fixture(("amount", "long", 0d));
        var before = File.ReadAllBytes(path);
        var error = Assert.ThrowsAny<Exception>(() => Write(false, ["id", "amount"], ["1", 9007199254740993L]));
        Assert.Contains("精度", error.Message);
        Assert.Equal(before, File.ReadAllBytes(path));
    }

    [Theory]
    [InlineData("0.1", 0.1)]
    [InlineData("123.45", 123.45)]
    [InlineData("1.25e3", 1250.0)]
    [InlineData("1.23456789012345", 1.23456789012345)]
    [InlineData("1e-307", 1e-307)]
    [InlineData("9e307", 9e307)]
    [InlineData("1000000000000000", 1000000000000000.0)]
    public void SupportedNumericValues_SaveAndReopenAsNumbers(string input, double expected)
    {
        var path = Fixture(("amount", "NuMbEr=0", 0d));
        Write(true, ["id", "amount"], ["1", input]);
        using var disk = new ExcelPackage(new FileInfo(path));
        Assert.Equal(expected, Assert.IsType<double>(disk.Workbook.Worksheets[0].Cells[5, 3].Value));
    }

    [Theory]
    [InlineData("1.234567890123456")]
    [InlineData("9.007199254740993e15")]
    [InlineData("1e309")]
    [InlineData("1e308")]
    [InlineData("1e-309")]
    [InlineData("1e-400")]
    public void DeclaredNumericPrecisionOrRangeLoss_RefusesAndKeepsExactBytes(string input)
    {
        var path = Fixture(("number", "double", 0d));
        var before = File.ReadAllBytes(path);
        var error = Assert.ThrowsAny<Exception>(() => Write(false, ["id", "number"], ["1", input]));
        Assert.Contains("精度", error.Message);
        Assert.Equal(before, File.ReadAllBytes(path));
    }

    [Fact]
    public void UnknownAndNumericArrayTypes_RetainLegacyNumericConversion()
    {
        var path = Fixture(("unknown", "something", "old"), ("blank", null, "old"), ("array", "int[]", "old"), ("float", null, "old"), ("sci", null, "old"), ("large", null, "old"));
        Write(false, ["id", "unknown", "blank", "array", "float", "sci", "large"], ["1", "00123", "00123", "00123", "1.25", "1e3", "9007199254740993"]);
        using var disk = new ExcelPackage(new FileInfo(path));
        var s = disk.Workbook.Worksheets[0];
        Assert.Equal(123d, Assert.IsType<double>(s.Cells[5, 3].Value));
        Assert.Equal(123d, Assert.IsType<double>(s.Cells[5, 4].Value));
        Assert.Equal(123d, Assert.IsType<double>(s.Cells[5, 5].Value));
        Assert.Equal(1.25d, Assert.IsType<double>(s.Cells[5, 6].Value));
        Assert.Equal(1000d, Assert.IsType<double>(s.Cells[5, 7].Value));
        Assert.Equal(9007199254740992d, Assert.IsType<double>(s.Cells[5, 8].Value));
    }

    [Fact]
    public void DeclaredText_NofixAndSkippedFields_LeaveDiskBytesUntouched()
    {
        var path = Fixture(("text", "string", 123d), ("equal", "string", "123"));
        var before = File.ReadAllBytes(path);
        Write(true, ["id", "text", "equal", "", "$ignored"], ["1", "nofix", "123", "4", "5"]);
        Assert.Equal(before, File.ReadAllBytes(path));
    }

    [Fact]
    public void UnsafeSecondPeriod_StopsThird_RestoresPeriod_AndKeepsFirstSave()
    {
        var first = Fixture(("number", "long", 0d));
        var second = Path.Combine(_root, "second.xlsx");
        var third = Path.Combine(_root, "third.xlsx");
        File.Copy(first, second);
        File.Copy(first, third);
        var secondBytes = File.ReadAllBytes(second);
        var thirdBytes = File.ReadAllBytes(third);
        var writer = new ExcelDataAutoInsertNumChanges(_root, _ => { }, _ => { }, new());
        var period = 2;
        var trace = new List<string>();
        var error = Assert.ThrowsAny<Exception>(() => writer.ExportPeriods(true, 2, 4,
            p => { period = p; trace.Add($"set:{p}"); },
            () => trace.Add($"calculate:{period}"),
            () => new()
            {
                [period == 2 ? "target.xlsx" : period == 3 ? "second.xlsx" : "third.xlsx"] =
                    (["id", "number"], [["1", period == 2 ? "7" : "9007199254740993"]]),
            }));
        Assert.Contains("第 3 期失败", error.Message);
        Assert.Contains("target.xlsx", error.Message);
        Assert.DoesNotContain("set:4", trace);
        Assert.Equal(new[] { "set:2", "calculate:2" }, trace.TakeLast(2));
        Assert.Equal(secondBytes, File.ReadAllBytes(second));
        Assert.Equal(thirdBytes, File.ReadAllBytes(third));
        using var disk = new ExcelPackage(new FileInfo(first));
        Assert.Equal(7d, Assert.IsType<double>(disk.Workbook.Worksheets[0].Cells[5, 3].Value));
    }

    [Theory]
    [InlineData(false, "", "string=default")]
    [InlineData(true, "", "long")]
    [InlineData(false, "tr-TR", " STRING = default ")]
    [InlineData(true, "tr-TR", " INT = 0 ")]
    public void SharedSpecialWrite_RealEntryWithControlledExcelBoundary_RespectsDeclaredType(bool unsafeNumber, string culture, string declaration)
    {
        CultureInfo.CurrentCulture = culture.Length == 0 ? CultureInfo.InvariantCulture : CultureInfo.GetCultureInfo(culture);
        var path = Fixture(("text", declaration, "old"));
        var before = File.ReadAllBytes(path);
        var usedValues = (object[,])Array.CreateInstance(typeof(object), [1, 1], [1, 1]);
        usedValues[1, 1] = "header";
        var usedRange = Proxy<Excel.Range>((m, _) => m.Name == "get_Value" ? usedValues : null);
        Excel.Range Cell(object value) => Proxy<Excel.Range>((m, _) => m.Name == "get_Value" ? value : null);
        Excel.Range Collection(params Excel.Range[] ranges) => Proxy<Excel.Range>((m, _) => m.Name switch
        {
            "GetEnumerator" => ((IEnumerable)ranges).GetEnumerator(),
            "get_Cells" => Collection(ranges),
            "get_Rows" => Collection(ranges),
            _ => throw new InvalidOperationException("Unexpected range operation " + m.Name),
        });
        var header = Collection(Cell("id"), Cell("text"));
        var body = Collection(Collection(Cell("1"), Cell(unsafeNumber ? "9007199254740993" : "00123")));
        var list = Proxy<Excel.ListObject>((m, _) => m.Name switch
        {
            "get_Name" => "target.xlsx",
            "get_HeaderRowRange" => header,
            "get_DataBodyRange" => body,
            _ => throw new InvalidOperationException("Unexpected list operation " + m.Name),
        });
        var sheet = new ControlledSheet { UsedRange = usedRange, ListObjects = new[] { list } };
        var workbook = new ControlledWorkbook { ActiveSheet = sheet };
        var active = Proxy<Excel.Workbook>((m, _) => m.Name == "get_Path" ? _root : null);
        var app = Proxy<Excel.Application>((m, _) => m.Name == "get_ActiveWorkbook" ? active : null);
        var appField = typeof(AppServices).GetField("<App>k__BackingField", BindingFlags.Static | BindingFlags.NonPublic)!;
        var old = appField.GetValue(null);
        Exception? error = null;
        try
        {
            appField.SetValue(null, app);
            error = Record.Exception(() => AutoInsertExcelDataModelCreat.InsertModelData(workbook));
        }
        finally { appField.SetValue(null, old); }
        if (unsafeNumber)
        {
            Assert.True(before.AsSpan().SequenceEqual(File.ReadAllBytes(path)), "Unsafe INT was written to the target file.");
            Assert.NotNull(error);
            Assert.Contains("精度", error.Message);
        }
        else
        {
            Assert.Null(error);
            using var disk = new ExcelPackage(new FileInfo(path));
            Assert.Equal("00123", Assert.IsType<string>(disk.Workbook.Worksheets[0].Cells[5, 3].Value));
        }
    }

    [Theory]
    [InlineData("")]
    [InlineData("de-DE")]
    [InlineData("tr-TR")]
    public void SpecialEntry_ExistingComputedDouble_SavesAsSameNumber(string culture)
    {
        CultureInfo.CurrentCulture = culture.Length == 0 ? CultureInfo.InvariantCulture : CultureInfo.GetCultureInfo(culture);
        var path = Fixture(("amount", "double", 0d));
        var computed = 0.1d + 0.2d;
        SpecialWrite(["id", "amount"], ["1", computed], [("unused", "replacement")]);
        using var disk = new ExcelPackage(new FileInfo(path));
        Assert.Equal(computed, Assert.IsType<double>(disk.Workbook.Worksheets[0].Cells[5, 3].Value));
    }

    [Theory]
    [InlineData("0.30000000000000004", false)]
    [InlineData("9007199254740993", false)]
    [InlineData("1e308", false)]
    [InlineData("1e-309", false)]
    [InlineData("#unsafe#", true)]
    public void SpecialEntry_UnsafeLiteralOrSubstitution_RefusesWithoutSaving(string input, bool substitute)
    {
        var path = Fixture(("amount", "double", 0d));
        var before = File.ReadAllBytes(path);
        var wildcards = substitute ? new[] { ("unsafe", "9007199254740993") } : Array.Empty<(string, string)>();
        var error = Assert.ThrowsAny<Exception>(() => SpecialWrite(["id", "amount"], ["1", input], wildcards));
        Assert.Contains("精度", error.Message);
        Assert.Equal(before, File.ReadAllBytes(path));
    }

    [Fact]
    public void SpecialEntry_NullNofixTextAndWildcard_RetainExistingSemantics()
    {
        var path = Fixture(("nullValue", "string", "keep-null"), ("nofixValue", "string", "keep-nofix"),
            ("text", "string", "old"), ("number", "double", 0d), ("doubleAsText", "string", "old"));
        var computed = 0.1d + 0.2d;
        SpecialWrite(["id", "nullValue", "nofixValue", "text", "number", "doubleAsText"],
            ["1", null, "nofix", "#label#", "1.25", computed], [("label", "00123")]);
        using var disk = new ExcelPackage(new FileInfo(path));
        var sheet = disk.Workbook.Worksheets[0];
        Assert.Equal("keep-null", Assert.IsType<string>(sheet.Cells[5, 3].Value));
        Assert.Equal("keep-nofix", Assert.IsType<string>(sheet.Cells[5, 4].Value));
        Assert.Equal("00123", Assert.IsType<string>(sheet.Cells[5, 5].Value));
        Assert.Equal(1.25d, Assert.IsType<double>(sheet.Cells[5, 6].Value));
        Assert.Equal(computed.ToString(CultureInfo.CurrentCulture), Assert.IsType<string>(sheet.Cells[5, 7].Value));
    }

    [Theory]
    [InlineData(double.NaN)]
    [InlineData(double.PositiveInfinity)]
    [InlineData(1e308)]
    [InlineData(1e-309)]
    public void SpecialEntry_NonFiniteOrOutOfRangeDouble_RefusesWithoutSaving(double input)
    {
        var path = Fixture(("amount", "double", 0d));
        var before = File.ReadAllBytes(path);
        var error = Assert.ThrowsAny<Exception>(() => SpecialWrite(["id", "amount"], ["1", input]));
        Assert.Contains("精度", error.Message);
        Assert.Equal(before, File.ReadAllBytes(path));
    }

    [Fact]
    public void SpecialEntry_EmptyTextAndCellNumberFormat_ArePreserved()
    {
        var path = Fixture(("text", "string", "old"), ("number", "double", 0d));
        using (var p = new ExcelPackage(new FileInfo(path)))
        {
            p.Workbook.Worksheets[0].Cells[5, 3].Style.Numberformat.Format = "@";
            p.Workbook.Worksheets[0].Cells[5, 4].Style.Numberformat.Format = "0.0000";
            p.Save();
        }
        var computed = 0.1d + 0.2d;
        SpecialWrite(["id", "text", "number"], ["1", "", computed]);
        using var disk = new ExcelPackage(new FileInfo(path));
        var sheet = disk.Workbook.Worksheets[0];
        Assert.Equal("", Assert.IsType<string>(sheet.Cells[5, 3].Value));
        Assert.Equal(computed, Assert.IsType<double>(sheet.Cells[5, 4].Value));
        Assert.Equal("@", sheet.Cells[5, 3].Style.Numberformat.Format);
        Assert.Equal("0.0000", sheet.Cells[5, 4].Style.Numberformat.Format);
    }

    [Fact]
    public void SpecialEntry_TransformedDouble_IsValidatedAsText()
    {
        var culture = (CultureInfo)CultureInfo.InvariantCulture.Clone();
        culture.NumberFormat.NegativeSign = "#neg#";
        CultureInfo.CurrentCulture = culture;
        var path = Fixture(("amount", "double", 0d));
        var before = File.ReadAllBytes(path);
        var computed = -(0.1d + 0.2d);
        var error = Assert.ThrowsAny<Exception>(() => SpecialWrite(["id", "amount"], ["1", computed], [("neg", "+")]));
        Assert.Contains("精度", error.Message);
        Assert.Equal(before, File.ReadAllBytes(path));
    }

    private void SpecialWrite(string[] fields, object?[] values, (string Key, string Value)[]? wildcards = null)
    {
        wildcards ??= [];
        var usedValues = (object[,])Array.CreateInstance(typeof(object), [wildcards.Length + 1, 2], [1, 1]);
        usedValues[1, 1] = "header";
        for (var i = 0; i < wildcards.Length; i++)
        {
            usedValues[i + 2, 1] = wildcards[i].Key;
            usedValues[i + 2, 2] = wildcards[i].Value;
        }
        var usedRange = Proxy<Excel.Range>((m, _) => m.Name == "get_Value" ? usedValues : null);
        Excel.Range Cell(object? value) => Proxy<Excel.Range>((m, _) => m.Name == "get_Value" ? value : null);
        Excel.Range Collection(params Excel.Range[] ranges) => Proxy<Excel.Range>((m, _) => m.Name switch
        {
            "GetEnumerator" => ((IEnumerable)ranges).GetEnumerator(),
            "get_Cells" => Collection(ranges),
            "get_Rows" => Collection(ranges),
            _ => throw new InvalidOperationException("Unexpected range operation " + m.Name),
        });
        var header = Collection(fields.Select(Cell).ToArray());
        var body = Collection(Collection(values.Select(Cell).ToArray()));
        var list = Proxy<Excel.ListObject>((m, _) => m.Name switch
        {
            "get_Name" => "target.xlsx",
            "get_HeaderRowRange" => header,
            "get_DataBodyRange" => body,
            _ => throw new InvalidOperationException("Unexpected list operation " + m.Name),
        });
        var sheet = new ControlledSheet { UsedRange = usedRange, ListObjects = new[] { list } };
        var workbook = new ControlledWorkbook { ActiveSheet = sheet };
        var active = Proxy<Excel.Workbook>((m, _) => m.Name == "get_Path" ? _root : null);
        var app = Proxy<Excel.Application>((m, _) => m.Name == "get_ActiveWorkbook" ? active : null);
        var appField = typeof(AppServices).GetField("<App>k__BackingField", BindingFlags.Static | BindingFlags.NonPublic)!;
        var old = appField.GetValue(null);
        try { appField.SetValue(null, app); AutoInsertExcelDataModelCreat.InsertModelData(workbook); }
        finally { appField.SetValue(null, old); }
    }

    public sealed class ControlledWorkbook { public object ActiveSheet { get; init; } = null!; }
    public sealed class ControlledSheet
    {
        public Excel.Range UsedRange { get; init; } = null!;
        public string Name => "LTE皮肤【模板】";
        public object ListObjects { get; init; } = null!;
    }
    private static T Proxy<T>(Func<MethodInfo, object?[]?, object?> call) where T : class
    {
        var proxy = DispatchProxy.Create<T, ExcelBoundaryProxy>();
        ((ExcelBoundaryProxy)(object)proxy).Call = call;
        return proxy;
    }
    public class ExcelBoundaryProxy : DispatchProxy
    {
        internal Func<MethodInfo, object?[]?, object?> Call = null!;
        protected override object? Invoke(MethodInfo? method, object?[]? args) => Call(method!, args);
    }

    [Theory]
    [InlineData("int")]
    [InlineData("int64")]
    [InlineData("long")]
    [InlineData("float")]
    [InlineData("double")]
    [InlineData("number")]
    [InlineData("luanumber")]
    public void DeclaredNumericAliases_KeepSafeNumbersNumeric(string type)
    {
        var path = Fixture(("amount", "  " + type.ToUpperInvariant() + " = 0  ", 0d));
        Write(false, ["id", "amount"], ["1", "42"]);
        using var disk = new ExcelPackage(new FileInfo(path));
        Assert.Equal(42d, Assert.IsType<double>(disk.Workbook.Worksheets[0].Cells[5, 3].Value));
    }

    [Fact]
    public void NumericConversion_UsesCurrentCultureAsBefore()
    {
        CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo("de-DE");
        var path = Fixture(("number", "float", 0d));
        Write(false, ["id", "number"], ["1", "1,25"]);
        using var disk = new ExcelPackage(new FileInfo(path));
        Assert.Equal(1.25d, Assert.IsType<double>(disk.Workbook.Worksheets[0].Cells[5, 3].Value));
    }

    public void Dispose()
    {
        CultureInfo.CurrentCulture = _original;
        Directory.Delete(_root, true);
    }
}
