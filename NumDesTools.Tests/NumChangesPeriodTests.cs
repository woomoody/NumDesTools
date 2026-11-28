using System.Reflection;
using System.Reflection.Emit;
using NumDesTools.AutoInsert;
using OfficeOpenXml;

namespace NumDesTools.Tests;

/// <summary>
/// Exercises the production period orchestrator and real EPPlus writer without Excel/COM.
/// Manual calculation keeps both the dependent-sheet cache and export cache unchanged until
/// the supplied application calculation runs. The IL guard binds this seam to the Ribbon path.
/// </summary>
public sealed class NumChangesPeriodTests : IDisposable
{
    private readonly string _root = Path.Combine(
        TestEnvironment.Root,
        nameof(NumChangesPeriodTests),
        Guid.NewGuid().ToString("N")
    );

    public NumChangesPeriodTests()
    {
        Directory.CreateDirectory(_root);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
    }

    [Theory]
    [InlineData(2, 3)]
    [InlineData(4, 6)]
    public void AllPeriods_ManualFormulaCaches_AreRecalculatedBeforeEachRead(int first, int last)
    {
        var path = Fixture(first, last);
        var source = new ManualPeriodSource(first);
        var errors = new List<string>();
        var metrics = new NumChangesPerformanceMetrics();

        Writer(metrics, errors)
            .ExportPeriods(true, first, last, source.SetPeriod, source.Calculate, source.Read);

        Assert.Empty(errors);
        using var disk = new ExcelPackage(new FileInfo(path));
        var sheet = disk.Workbook.Worksheets[0];
        for (var period = first; period <= last; period++)
        {
            var row = TargetRow(period, first);
            Assert.Equal(period * 10 + 0.5, sheet.Cells[row, 3].Value);
            Assert.Equal($"period-{period}", sheet.Cells[row, 4].Value);
            Assert.Equal(period / 10d, sheet.Cells[row, 5].Value);
        }
        // Each completed period still has its own necessary save; no coalescing.
        Assert.Equal(last - first + 1, metrics.Saves);
        Assert.Equal(Enumerable.Range(first, last - first + 1), source.ReadPeriods);
    }

    [Theory]
    [InlineData("set")]
    [InlineData("calculate")]
    [InlineData("read")]
    [InlineData("write")]
    public void AllPeriods_Failure_RestoresOriginalInputAndCache_AndPropagatesBusinessError(
        string stage
    )
    {
        var path = Fixture(2, 4);
        var source = new ManualPeriodSource(2);
        var expected = new InvalidOperationException($"business failure in {stage}");
        var errors = new List<string>();
        var metrics = new NumChangesPerformanceMetrics();
        var writer = new ExcelDataAutoInsertNumChanges(
            _root,
            _ =>
            {
                if (stage == "write" && source.Period == 3)
                    throw expected;
            },
            errors.Add,
            metrics
        );

        var actual = Assert.Throws<InvalidOperationException>(() =>
            writer.ExportPeriods(
                true,
                2,
                4,
                period =>
                {
                    source.SetPeriod(period);
                    if (stage == "set" && period == 3)
                        throw expected;
                },
                () =>
                {
                    if (stage == "calculate" && source.Period == 3)
                        throw expected;
                    source.Calculate();
                },
                () =>
                {
                    if (stage == "read" && source.Period == 3)
                        throw expected;
                    return source.Read();
                }
            )
        );

        Assert.Same(expected, actual);
        Assert.Equal(2, source.Period);
        Assert.Equal(2, source.CachedPeriod);
        Assert.Equal(new[] { "set:2", "calculate:2" }, source.Trace.TakeLast(2));
        Assert.DoesNotContain("set:4", source.Trace);
        Assert.Empty(errors);
        Assert.Equal(1, metrics.Saves);
        using var disk = new ExcelPackage(new FileInfo(path));
        Assert.Equal(20.5, disk.Workbook.Worksheets[0].Cells[5, 3].Value);
        Assert.Equal(1d, disk.Workbook.Worksheets[0].Cells[7, 3].Value);
        Assert.Equal(1d, disk.Workbook.Worksheets[0].Cells[9, 3].Value);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void MissingFieldOrId_StopsLaterPeriods_PreservesSavedAndUnexecutedFiles(bool missingField)
    {
        var first = Fixture(2, 4);
        var failed = Path.Combine(_root, "failed.xlsx");
        var later = Path.Combine(_root, "later.xlsx");
        File.Copy(first, failed);
        File.Copy(first, later);
        var failedBytes = File.ReadAllBytes(failed);
        var laterBytes = File.ReadAllBytes(later);
        var source = new ManualPeriodSource(2);
        var errors = new List<string>();
        var logs = new List<string>();
        var metrics = new NumChangesPerformanceMetrics();
        var writer = new ExcelDataAutoInsertNumChanges(_root, logs.Add, errors.Add, metrics);

        var ex = Assert.ThrowsAny<Exception>(() => writer.ExportPeriods(
            true, 2, 4, source.SetPeriod, source.Calculate, () =>
            {
                var data = source.Read();
                var entry = data["period-target.xlsx"];
                if (source.Period == 3)
                {
                    // The failing workbook has already been changed in memory; it must not be saved.
                    if (missingField) entry.Item1[2] = "missing-field";
                    else entry.Item2.Add(["missing-id", "99", "bad", "8"]);
                }
                return new() { [source.Period == 2 ? "period-target.xlsx" : source.Period == 3 ? "failed.xlsx" : "later.xlsx"] = entry };
            }));

        Assert.Contains("失败", ex.Message);
        Assert.Contains("2", ex.Message); // completed period is explicitly disclosed
        Assert.Contains("3", ex.Message); // failing period is explicitly disclosed
        Assert.Contains("failed.xlsx", ex.Message);
        Assert.Contains("period-target.xlsx", ex.Message);
        Assert.Equal(new[] { 2, 3 }, source.ReadPeriods);
        Assert.Equal(2, source.Period);
        Assert.Equal(2, source.CachedPeriod);
        Assert.Equal(new[] { "set:2", "calculate:2" }, source.Trace.TakeLast(2));
        Assert.Equal(1, metrics.Saves);
        Assert.Equal(failedBytes, File.ReadAllBytes(failed));
        Assert.Equal(laterBytes, File.ReadAllBytes(later));
        using var disk = new ExcelPackage(new FileInfo(first));
        Assert.Equal(20.5, disk.Workbook.Worksheets[0].Cells[5, 3].Value);
    }

    [Fact]
    public void AllPeriods_Success_RestoresOriginalInputAndFormulaCache()
    {
        Fixture(2, 3);
        var source = new ManualPeriodSource(2);
        Writer(new(), [])
            .ExportPeriods(true, 2, 3, source.SetPeriod, source.Calculate, source.Read);

        Assert.Equal(2, source.Period);
        Assert.Equal(2, source.CachedPeriod);
        Assert.Equal(
            new[]
            {
                "set:2",
                "calculate:2",
                "read:2",
                "set:3",
                "calculate:3",
                "read:3",
                "set:2",
                "calculate:2",
            },
            source.Trace
        );
    }

    [Theory]
    [InlineData("set")]
    [InlineData("calculate")]
    public void BusinessAndRestorationFailures_AreBothReported(string restoreStage)
    {
        Fixture(2, 3);
        var source = new ManualPeriodSource(2);
        var business = new InvalidOperationException("business read failed");
        var restoration = new InvalidOperationException($"restore {restoreStage} failed");
        var businessFailed = false;
        var restoreAttempts = 0;
        var metrics = new NumChangesPerformanceMetrics();
        var errors = new List<string>();

        var actual = Assert.Throws<AggregateException>(() =>
            Writer(metrics, errors)
                .ExportPeriods(
                    true,
                    2,
                    3,
                    period =>
                    {
                        source.SetPeriod(period);
                        if (businessFailed)
                        {
                            restoreAttempts++;
                            if (restoreStage == "set")
                                throw restoration;
                        }
                    },
                    () =>
                    {
                        if (businessFailed && restoreStage == "calculate")
                            throw restoration;
                        source.Calculate();
                    },
                    () =>
                    {
                        var data = source.Read();
                        if (source.Period == 3)
                        {
                            businessFailed = true;
                            throw business;
                        }
                        return data;
                    }
                )
        );

        Assert.Collection(
            actual.InnerExceptions,
            error => Assert.Same(business, error),
            error => Assert.Same(restoration, error)
        );
        Assert.Contains(business.Message, actual.Message);
        Assert.Contains(restoration.Message, actual.Message);
        Assert.Equal(1, restoreAttempts);
        Assert.Equal(1, metrics.Saves);
        Assert.Empty(errors);
    }

    [Fact]
    public void CurrentOnly_ReadsOnce_WithoutChangingPeriodOrRecalculating()
    {
        var path = Fixture(2, 3);
        var source = new ManualPeriodSource(2);
        var errors = new List<string>();
        var metrics = new NumChangesPerformanceMetrics();

        Writer(metrics, errors)
            .ExportPeriods(false, 2, 3, source.SetPeriod, source.Calculate, source.Read);

        Assert.Equal(new[] { "read:2" }, source.Trace);
        Assert.Equal(2, source.Period);
        Assert.Empty(errors);
        Assert.Equal(1, metrics.Saves);
        using var disk = new ExcelPackage(new FileInfo(path));
        Assert.Equal(20.5, disk.Workbook.Worksheets[0].Cells[5, 3].Value);
        Assert.Equal(1d, disk.Workbook.Worksheets[0].Cells[7, 3].Value);
    }

    [Fact]
    public void SinglePeriod_RecalculatesEvenIfInputAlreadyEqualsRequestedPeriod()
    {
        var path = Fixture(7, 7);
        var source = new ManualPeriodSource(6);
        source.SetPeriod(7); // Input is 7 but Manual mode still exposes the period-6 cache.

        Writer(new(), [])
            .ExportPeriods(true, 7, 7, source.SetPeriod, source.Calculate, source.Read);

        Assert.Equal(new[] { 7 }, source.ReadPeriods);
        Assert.Equal(7, source.CachedPeriod);
        using var disk = new ExcelPackage(new FileInfo(path));
        Assert.Equal(70.5, disk.Workbook.Worksheets[0].Cells[5, 3].Value);
    }

    [Fact]
    public void AllPeriods_NofixAndSkippedFields_PreserveExactDiskBytesAndDoNotSave()
    {
        var path = Fixture(2, 3);
        var before = File.ReadAllBytes(path);
        var source = new ManualPeriodSource(2);
        var errors = new List<string>();
        var metrics = new NumChangesPerformanceMetrics();

        Writer(metrics, errors)
            .ExportPeriods(
                true,
                2,
                3,
                source.SetPeriod,
                source.Calculate,
                () =>
                {
                    var data = source.Read();
                    var (headers, rows) = data["period-target.xlsx"];
                    rows[0][1] = "nofix";
                    headers[2] = "$ignored";
                    headers[3] = "";
                    return data;
                }
            );

        Assert.Empty(errors);
        Assert.Equal(0, metrics.Saves);
        Assert.Equal(before, File.ReadAllBytes(path));
        Assert.Equal(new[] { 2, 3 }, source.ReadPeriods);
        Assert.Equal(2, source.Period);
        Assert.Equal(2, source.CachedPeriod);
    }

    [Theory]
    [InlineData("set")]
    [InlineData("calculate")]
    public void RestorationFailureWithoutBusinessFailure_IsPropagated(string restoreStage)
    {
        Fixture(2, 3);
        var source = new ManualPeriodSource(2);
        var expected = new InvalidOperationException($"restore {restoreStage} failed");
        var restoring = false;
        var metrics = new NumChangesPerformanceMetrics();

        var actual = Assert.Throws<InvalidOperationException>(() =>
            Writer(metrics, [])
                .ExportPeriods(
                    true,
                    2,
                    3,
                    period =>
                    {
                        restoring = period == 2 && source.Period == 3;
                        source.SetPeriod(period);
                        if (restoring && restoreStage == "set")
                            throw expected;
                    },
                    () =>
                    {
                        if (restoring && restoreStage == "calculate")
                            throw expected;
                        source.Calculate();
                    },
                    source.Read
                )
        );

        Assert.Same(expected, actual);
        Assert.Equal(2, metrics.Saves);
    }

    [Fact]
    public void RibbonEntry_IsWiredToTheTestedOrchestratorAndApplicationWideCalculation()
    {
        var type = typeof(ExcelDataAutoInsertNumChanges);
        var entry = type.GetMethod(nameof(ExcelDataAutoInsertNumChanges.OutDataIsAll))!;
        var reachable = ReachableProductionMethods(entry);
        Assert.Single(
            CalledMembers(entry),
            member => member.DeclaringType == type && member.Name == "ExportPeriods"
        );
        // The existing reader invocation is dynamically bound because its sheet/start
        // arguments are dynamic. Verify the compiled binder target, not just source text.
        Assert.Contains(
            reachable,
            method =>
            {
                var names = new List<string>();
                var calls = CalledMembers(method, names);
                return names.Contains("GetNumChangesData")
                    && calls.Any(member =>
                        member.Name == "InvokeMember"
                        && member.DeclaringType?.FullName == "Microsoft.CSharp.RuntimeBinder.Binder"
                    );
            }
        );
        Assert.Contains(reachable, method => method.Name == "CalculatePeriodDependencies");
        var calculation = reachable.Single(method => method.Name == "CalculatePeriodDependencies");
        var members = CalledMembers(calculation);
        Assert.Contains(
            members,
            member =>
                member.Name == "get_ActiveWorkbook"
                && member.DeclaringType == typeof(ExcelDataByVsto)
        );
        Assert.Contains(
            members,
            member =>
                member.Name == "get_Application"
                && member.DeclaringType?.FullName == "Microsoft.Office.Interop.Excel._Workbook"
        );
        Assert.Contains(
            members,
            member =>
                member.Name == "Calculate"
                && member.DeclaringType?.FullName == "Microsoft.Office.Interop.Excel._Application"
        );
        Assert.DoesNotContain(
            members,
            member =>
                member.Name == "Calculate"
                && member.DeclaringType?.FullName?.Contains("Worksheet") == true
        );
        Assert.Contains(
            CalledMembers(
                type.GetMethod("ExportPeriods", BindingFlags.Instance | BindingFlags.NonPublic)!
            ),
            member =>
                member.DeclaringType == type
                && member.Name == nameof(ExcelDataAutoInsertNumChanges.SetNumChangesData)
        );
    }

    private ExcelDataAutoInsertNumChanges Writer(
        NumChangesPerformanceMetrics metrics,
        List<string> errors
    ) => new(_root, _ => { }, errors.Add, metrics);

    private static int TargetRow(int period, int first) => 5 + (period - first) * 2;

    private string Fixture(int first, int last)
    {
        var path = Path.Combine(_root, "period-target.xlsx");
        using var package = new ExcelPackage();
        var sheet = package.Workbook.Worksheets.Add("Sheet1");
        sheet.Cells[2, 2].Value = "id";
        sheet.Cells[2, 3].Value = "amount";
        sheet.Cells[2, 4].Value = "description";
        sheet.Cells[2, 5].Value = "ratio";
        for (var period = first; period <= last; period++)
        {
            var row = TargetRow(period, first);
            sheet.Cells[row, 2].Value = 1000 + period;
            sheet.Cells[row, 3].Value = 1d;
            sheet.Cells[row, 4].Value = "seed";
            sheet.Cells[row, 5].Value = 9d;
        }
        package.SaveAs(new FileInfo(path));
        return path;
    }

    private sealed class ManualPeriodSource
    {
        private int _dependentSheetCache;
        private int _exportCache;

        public ManualPeriodSource(int period)
        {
            Period = _dependentSheetCache = _exportCache = period;
        }

        public int Period { get; private set; }
        public int CachedPeriod => _exportCache;
        public List<int> ReadPeriods { get; } = [];
        public List<string> Trace { get; } = [];

        public void SetPeriod(int period)
        {
            Period = period;
            Trace.Add($"set:{period}");
            // This is Manual mode: writing the input does not change cached Value2.
        }

        public void Calculate()
        {
            Trace.Add($"calculate:{Period}");
            // Application.Calculate resolves the dependency chain across sheets.
            _dependentSheetCache = Period;
            _exportCache = _dependentSheetCache;
        }

        public Dictionary<string, (List<object>, List<List<object>>)> Read()
        {
            Trace.Add($"read:{Period}");
            ReadPeriods.Add(_exportCache);
            return new()
            {
                ["period-target.xlsx"] = (
                    ["id", "amount", "description", "ratio"],
                    [
                        [
                            1000 + _exportCache,
                            _exportCache * 10 + 0.5,
                            $"period-{_exportCache}",
                            _exportCache / 10d,
                        ],
                    ]
                ),
            };
        }
    }

    private static HashSet<MethodBase> ReachableProductionMethods(MethodBase entry)
    {
        var found = new HashSet<MethodBase>();
        var pending = new Stack<MethodBase>();
        pending.Push(entry);
        while (pending.TryPop(out var method))
        {
            if (!found.Add(method))
                continue;
            foreach (var target in CalledMembers(method).OfType<MethodBase>())
            {
                var owner = target.DeclaringType;
                if (
                    owner == typeof(ExcelDataAutoInsertNumChanges)
                    || owner?.DeclaringType == typeof(ExcelDataAutoInsertNumChanges)
                )
                    pending.Push(target);
            }
        }
        return found;
    }

    private static IReadOnlyList<MemberInfo> CalledMembers(
        MethodBase method,
        List<string>? names = null
    )
    {
        var codes = typeof(OpCodes)
            .GetFields(BindingFlags.Public | BindingFlags.Static)
            .Where(field => field.FieldType == typeof(OpCode))
            .Select(field => (OpCode)field.GetValue(null)!)
            .ToDictionary(code => unchecked((ushort)code.Value));
        var bytes = method.GetMethodBody()!.GetILAsByteArray()!;
        var result = new List<MemberInfo>();
        for (var i = 0; i < bytes.Length; )
        {
            var first = bytes[i++];
            var value = first == 0xfe ? (ushort)(0xfe00 | bytes[i++]) : first;
            var code = codes[value];
            if (code.OperandType == OperandType.InlineMethod)
            {
                var target = method.Module.ResolveMethod(BitConverter.ToInt32(bytes, i));
                if (target != null)
                    result.Add(target);
            }
            else if (code.OperandType == OperandType.InlineString)
            {
                names?.Add(method.Module.ResolveString(BitConverter.ToInt32(bytes, i)));
            }
            i += code.OperandType switch
            {
                OperandType.InlineNone => 0,
                OperandType.ShortInlineBrTarget
                or OperandType.ShortInlineI
                or OperandType.ShortInlineVar => 1,
                OperandType.InlineVar => 2,
                OperandType.InlineI8 or OperandType.InlineR => 8,
                OperandType.InlineSwitch => 4 + BitConverter.ToInt32(bytes, i) * 4,
                _ => 4,
            };
        }
        return result;
    }

    public void Dispose() => Directory.Delete(_root, recursive: true);
}
