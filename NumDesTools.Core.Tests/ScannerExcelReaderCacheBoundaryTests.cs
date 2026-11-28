using System.Diagnostics;
using System.Globalization;
using System.Reflection;
using System.Text.Json;
using NumDesTools.Scanner;
using OfficeOpenXml;

namespace NumDesTools.Core.Tests;

// These are characterization tests, not a promise that callers may mutate shared
// results or that ClearCache cancels work already in progress.
[Collection(ScannerExcelReaderConcurrencyCollection.Name)]
public sealed class ScannerExcelReaderCacheBoundaryTests : IDisposable
{
    private readonly string _directory = Path.Combine(
        Path.GetTempPath(),
        "scanner-cache-boundary-" + Guid.NewGuid().ToString("N")
    );
    private readonly string _path;
    private readonly string _other;
    private readonly CultureInfo _originalCulture = CultureInfo.CurrentCulture;
    private readonly CultureInfo _culture = CultureInfo.GetCultureInfo("en-US");

    public ScannerExcelReaderCacheBoundaryTests()
    {
        Directory.CreateDirectory(_directory);
        _path = Path.Combine(_directory, "ActivityClientData.xlsx");
        _other = Path.Combine(_directory, "target.xlsx");
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        using (var p = new ExcelPackage())
        {
            var ws = p.Workbook.Worksheets.Add("first");
            ws.Cells[1, 1].Value = "#";
            ws.Cells[2, 2].Value = "id";
            ws.Cells[2, 3].Value = "ref";
            ws.Cells[2, 4].Value = "activityID";
            ws.Cells[2, 5].Value = "type";
            ws.Cells[2, 6].Value = "amount";
            ws.Cells[5, 2].Value = "0";
            ws.Cells[5, 3].Value = "missing";
            ws.Cells[5, 4].Value = "123";
            ws.Cells[5, 5].Value = "2";
            ws.Cells[5, 6].Value = 1234.5;
            ws.Cells[5, 6].Style.Numberformat.Format = "0.00";
            p.SaveAs(new FileInfo(_path));
        }
        File.Copy(_path, _other);
        ExcelReader.ClearCache();
        CultureInfo.CurrentCulture = _culture;
    }

    private static string Snapshot(
        (List<string> Fields, List<(int Row, Dictionary<string, string> Data)> Rows) value
    ) =>
        JsonSerializer.Serialize(
            new { value.Fields, Rows = value.Rows.Select(r => new { r.Row, r.Data }).ToArray() }
        );

    [Fact]
    public void ExistingHeadlessConsumers_LeaveReturnedFieldsRowsAndValuesUnchanged()
    {
        var before = ExcelReader.Read(_path);
        string expected = Snapshot(before);
        var main = new TableDef
        {
            Name = "ActivityClientData",
            ExcelFile = Path.GetFileName(_path),
            Fields = [new FieldDef { Name = "ref", RefTable = "Tables.Target" }],
        };
        var target = new TableDef
        {
            ExcelFile = Path.GetFileName(_other),
            LuaKey = "Tables.Target",
            KeyField = "id",
        };
        var rules = new ActivityTableRules { Tables = [target] };
        Assert.Contains(
            L1_TableValidator.Validate(_path, main).Issues,
            i => i.Field == "id" && i.Level == Severity.Error
        );
        Assert.Contains(
            L2_RefValidator.Validate(_directory, main, rules).Issues,
            i => i.Field == "ref" && i.Level == Severity.Error
        );
        var keys = ExcelReader.ReadKeySet(_path, "id");
        Assert.Contains("0", keys);
        keys.Clear(); // ReadKeySet returns a new set, not the cached rows.
        Assert.Contains("0", ExcelReader.ReadKeySet(_path, "id"));
        var filter = typeof(ConfigValidator).GetMethod(
            "FilterByActivity",
            BindingFlags.NonPublic | BindingFlags.Static
        )!;
        var selected =
            (List<TableDef>)
                filter.Invoke(
                    null,
                    ["123", new List<TableDef> { main, target }, rules, _directory]
                )!;
        Assert.Contains(main, selected);
        var after = ExcelReader.Read(_path);
        Assert.Same(before.Fields, after.Fields);
        Assert.Same(before.Rows, after.Rows);
        Assert.Equal(expected, Snapshot(after));
    }

    [Fact]
    public async Task SyntheticCallerMutation_CanContaminateLaterReadAndValidator_Characterization()
    {
        var first = ExcelReader.Read(_path);
        var definition = new TableDef
        {
            ExcelFile = Path.GetFileName(_path),
            Fields = [new FieldDef { Name = "ref", RefTable = "Tables.Target" }],
        };
        var rules = new ActivityTableRules
        {
            Tables =
            [
                new TableDef { ExcelFile = Path.GetFileName(_other), LuaKey = "Tables.Target" },
            ],
        };
        Assert.Contains(
            L1_TableValidator.Validate(_path, definition).Issues,
            i => i.Field == "id" && i.Level == Severity.Error
        );
        Assert.Contains(
            L2_RefValidator.Validate(_directory, definition, rules).Issues,
            i => i.Field == "ref" && i.Level == Severity.Error
        );
        using var start = new ManualResetEventSlim();
        var mutator = Task.Factory.StartNew(
            () =>
            {
                if (!start.Wait(TimeSpan.FromSeconds(10)))
                    throw new TimeoutException();
                first.Fields.Add("synthetic-field");
                first.Rows[0].Data["id"] = "1";
            },
            CancellationToken.None,
            TaskCreationOptions.LongRunning,
            TaskScheduler.Default
        );
        start.Set();
        await mutator.WaitAsync(TimeSpan.FromSeconds(10));
        var next = ExcelReader.Read(_path);
        Assert.Same(first.Fields, next.Fields);
        Assert.Same(first.Rows, next.Rows);
        Assert.Contains("synthetic-field", next.Fields);
        Assert.Equal("1", next.Rows[0].Data["id"]);
        Assert.DoesNotContain(
            L1_TableValidator.Validate(_path, definition).Issues,
            i => i.Field == "id" && i.Level == Severity.Error
        );
        var listMutator = Task.Factory.StartNew(
            () => first.Rows.Clear(),
            CancellationToken.None,
            TaskCreationOptions.LongRunning,
            TaskScheduler.Default
        );
        await listMutator.WaitAsync(TimeSpan.FromSeconds(10));
        Assert.Empty(ExcelReader.Read(_path).Rows);
        Assert.Empty(L2_RefValidator.Validate(_directory, definition, rules).Issues);
        // This documents a hypothetical external writer, not an identified production caller.
    }

    private sealed class FormatGate : IDisposable
    {
        public readonly ManualResetEventSlim Entered = new(false);
        public readonly ManualResetEventSlim Release = new(false);

        public void Dispose()
        {
            Entered.Dispose();
            Release.Dispose();
        }
    }

    private sealed class GateCulture(FormatGate gate) : CultureInfo("en-US")
    {
        [ThreadStatic]
        public static bool Armed;
        public override NumberFormatInfo NumberFormat
        {
            get
            {
                var value = base.NumberFormat;
                if (
                    Armed
                    && new StackTrace()
                        .GetFrames()
                        .Any(f => f.GetMethod()?.DeclaringType?.Assembly.GetName().Name == "EPPlus")
                )
                {
                    Armed = false;
                    gate.Entered.Set();
                    if (!gate.Release.Wait(TimeSpan.FromSeconds(15)))
                        throw new TimeoutException("EPPlus formatting gate");
                }
                return value;
            }
            set => base.NumberFormat = value;
        }
    }

    [Fact]
    public async Task ClearCache_DuringColdEpplusFormatting_ClearsExistingEntriesButInflightReadCanRepopulate_Characterization()
    {
        using var gate = new FormatGate();
        var readOnlyCulture = CultureInfo.ReadOnly(new GateCulture(gate));
        Assert.True(readOnlyCulture.IsReadOnly);
        Assert.IsType<GateCulture>(readOnlyCulture);
        CultureInfo.CurrentCulture = readOnlyCulture;
        var previouslyCachedOther = ExcelReader.Read(_other);
        var worker = Task.Factory.StartNew(
            () =>
            {
                CultureInfo.CurrentCulture = readOnlyCulture;
                GateCulture.Armed = true;
                return ExcelReader.Read(_path);
            },
            CancellationToken.None,
            TaskCreationOptions.LongRunning,
            TaskScheduler.Default
        );
        try
        {
            Assert.True(
                gate.Entered.Wait(TimeSpan.FromSeconds(10)),
                "cold reader did not enter EPPlus formatting"
            );
            ExcelReader.ClearCache();
        }
        finally
        {
            gate.Release.Set();
            await worker.WaitAsync(TimeSpan.FromSeconds(15));
        }
        var inflight = await worker.WaitAsync(TimeSpan.FromSeconds(15));
        CultureInfo.CurrentCulture = readOnlyCulture;
        var after = ExcelReader.Read(_path);
        Assert.Equal("0", after.Rows[0].Data["id"]);
        Assert.Same(inflight.Rows, after.Rows);
        var otherAfter = ExcelReader.Read(_other);
        Assert.NotSame(previouslyCachedOther.Rows, otherAfter.Rows);
        Assert.Equal(Snapshot(previouslyCachedOther), Snapshot(otherAfter));
    }

    public void Dispose()
    {
        ExcelReader.ClearCache();
        CultureInfo.CurrentCulture = _originalCulture;
        Directory.Delete(_directory, true);
    }
}
