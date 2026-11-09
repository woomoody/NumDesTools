using Xunit.Abstractions;

namespace NumDesTools.Tests;

public sealed class TextSearchPerformanceFormulaTests
{
    private readonly ITestOutputHelper _output;

    public TextSearchPerformanceFormulaTests(ITestOutputHelper output) => _output = output;

    private const string Old = @"C:\old\[book.xlsx]";
    private const string Next = @"C:\new\[book.xlsx]";

    private static ExternalFormulaRules Rules() =>
        new(new[] { Old }, new[] { Next }, new[] { @"C:\new\book.xlsx" });

    [Fact]
    public void Formula_LegacyReplacementAndChartContract_SkipsExternalDataSheet()
    {
        var sheet = new FormulaSheet("Sheet1", 8, 8);
        sheet.Data[0, 0] = "='" + Old + "Sheet1'!A1";
        sheet.Data[1, 0] = @"='C:\old\book.xlsx'!A1";
        sheet.Data[2, 0] = "=1+2";
        sheet.Series.Add(new FormulaSeries { Formula = "=SERIES('" + Old + "Sheet1'!A1,1,2,3)" });
        var skipped = new FormulaSheet("【外源数据】raw", 8, 8);
        skipped.Data[0, 0] = sheet.Data[0, 0];
        skipped.Series.Add(new FormulaSeries { Formula = "=" + Old });
        ExternalFormulaRepair.Execute(new[] { sheet, skipped }, Rules());
        Assert.Equal("='" + Next + "Sheet1'!A1", sheet.Data[0, 0]);
        Assert.Equal(@"='C:\new\book.xlsx'!A1", sheet.Data[1, 0]);
        Assert.Equal("=1+2", sheet.Data[2, 0]);
        Assert.Contains(Next, sheet.Series[0].Formula);
        Assert.Contains(Old, (string)skipped.Data[0, 0]);
        Assert.Contains(Old, skipped.Series[0].Formula);
        Assert.Equal(0, skipped.Reads);
    }

    [Fact]
    public void Formula_ReadsOnlyFormulaAreasInBoundedBlocks_WritesChangedSegments()
    {
        var sheet = new FormulaSheet("Sheet1", 2000, 20);
        for (int c = 0; c < 12; c++)
            sheet.Data[9, c] = "='" + Old + "Sheet1'!A1";
        sheet.Data[9, 12] = "=1";
        sheet.Areas.Add(new ExcelEditBlock(10, 1, 1, 13));
        ExternalFormulaRepair.Execute(new[] { sheet }, Rules());
        _output.WriteLine($"公式：读取={sheet.Reads}，写段={sheet.Writes}，最大块={sheet.MaxRead}");
        Assert.InRange(sheet.Reads, 1, 2);
        Assert.Equal(1, sheet.Writes);
        Assert.InRange(sheet.MaxRead, 1, RibbonTextEdit.BlockCells);
        Assert.Equal("=1", sheet.Data[9, 12]);
    }

    [Fact]
    public void Formula_NoLinksDoesNotEnumerateFiles()
    {
        int enumerations = 0;
        var prepared = ExternalFormulaRepair.Prepare(
            () => Array.Empty<string>(),
            () =>
            {
                enumerations++;
                return Array.Empty<string>();
            }
        );
        Assert.Empty(prepared.Broken);
        Assert.Equal(0, enumerations);
    }

    [Fact]
    public void Formula_InvalidRulesRejectedBeforeReadingOrMutatingSheets()
    {
        var sheet = new FormulaSheet("Sheet1", 8, 8);
        sheet.Data[0, 0] = "=" + Old;
        var invalid = new ExternalFormulaRules(
            new[] { Old },
            new[] { Next },
            Array.Empty<string>()
        );
        Assert.Throws<ArgumentException>(() =>
            ExternalFormulaRepair.Execute(new[] { sheet }, invalid)
        );
        Assert.Equal(0, sheet.Reads);
        Assert.Equal(0, sheet.Writes);
    }

    [Fact]
    public void Formula_UnsafeArrayOrSpillUsesConservativeCellFallback()
    {
        var sheet = new FormulaSheet("Sheet1", 1, 3) { BatchSafe = false };
        sheet.Data[0, 0] = "=" + Old;
        sheet.Data[0, 1] = "=" + Old;
        sheet.Data[0, 2] = "=unchanged";
        ExternalFormulaRepair.Execute(new[] { sheet }, Rules());
        Assert.Equal(2, sheet.Fallbacks);
        Assert.Equal("=unchanged", sheet.Data[0, 2]);
    }

    [Fact]
    public void Formula_LegacyArrayFallbackMayRepairWholeOriginalArrayOnce()
    {
        var sheet = new FormulaSheet("Sheet1", 2, 2)
        {
            BatchSafe = false,
            ArrayGroup = new ExcelEditBlock(1, 1, 2, 2),
        };
        for (int r = 0; r < 2; r++)
        for (int c = 0; c < 2; c++)
            sheet.Data[r, c] = "=" + Old;
        ExternalFormulaRepair.Execute(new[] { sheet }, Rules());
        for (int r = 0; r < 2; r++)
        for (int c = 0; c < 2; c++)
            Assert.Equal("=" + Next, sheet.Data[r, c]);
        Assert.Equal(1, sheet.Writes);
    }

    [Fact]
    public void Formula_StateRestoresUsersManualDisabledSettingsAfterFailure()
    {
        var state = new GlobalState
        {
            Calculation = -4135,
            ScreenUpdating = false,
            EnableEvents = false,
        };
        Assert.Throws<InvalidOperationException>(
            (Action)(
                () =>
                {
                    using var scope = new ExcelEditStateScope(state, _output.WriteLine);
                    throw new InvalidOperationException("注入写回失败");
                }
            )
        );
        Assert.Equal(-4135, state.Calculation);
        Assert.False(state.ScreenUpdating);
        Assert.False(state.EnableEvents);
    }

    [Fact]
    public void Formula_BlockPartitionCoversWideAndTallAreasWithinCellBudget()
    {
        var area = new ExcelEditBlock(7, 4, 17, 2000);
        var blocks = ExternalFormulaRepair.Blocks(area).ToArray();
        Assert.All(blocks, b => Assert.InRange(b.Count, 1, RibbonTextEdit.BlockCells));
        Assert.Equal(area.Count, blocks.Sum(b => b.Count));
        Assert.Equal(area.Row, blocks.Min(b => b.Row));
        Assert.Equal(area.Column + area.Columns - 1, blocks.Max(b => b.Column + b.Columns - 1));
    }

    [Fact]
    public void Formula_ChangedSnapshotOrInvalidTargetNeverOverwritesNewerFormula()
    {
        var sheet = new FormulaSheet("Sheet1", 1, 1);
        sheet.Data[0, 0] = "=" + Old;
        sheet.BeforeRead = _ =>
        {
            if (sheet.Reads == 2)
                sheet.Data[0, 0] = "=user_edit";
        };
        Assert.Throws<InvalidOperationException>(() =>
            ExternalFormulaRepair.Execute(new[] { sheet }, Rules())
        );
        Assert.Equal("=user_edit", sheet.Data[0, 0]);
        Assert.Equal(0, sheet.Writes);
        sheet.IsCurrent = false;
        Assert.Throws<InvalidOperationException>(() =>
            ExternalFormulaRepair.Execute(new[] { sheet }, Rules())
        );
        Assert.Equal(0, sheet.Writes);
    }

    [Fact]
    public void Formula_StateRestorationFailureStillAttemptsOtherOriginalProperties()
    {
        var state = new GlobalState
        {
            Calculation = -4105,
            ScreenUpdating = true,
            EnableEvents = true,
        };
        var logs = new List<string>();
        var scope = new ExcelEditStateScope(state, logs.Add);
        Assert.False(state.EnableEvents);
        state.ThrowOnAutomatic = true;
        scope.Dispose();
        scope.Dispose();
        Assert.True(state.ScreenUpdating);
        Assert.True(state.EnableEvents);
        Assert.Single(logs);
        Assert.Contains("Calculation", logs[0]);
    }

    [Fact]
    public void Formula_StateSetupFailureRestoresAlreadyModifiedProperties()
    {
        var state = new GlobalState
        {
            Calculation = -4105,
            ScreenUpdating = true,
            EnableEvents = true,
            ThrowOnManual = true,
        };
        Assert.Throws<InvalidOperationException>(() =>
            new ExcelEditStateScope(state, _output.WriteLine)
        );
        Assert.True(state.ScreenUpdating);
        Assert.True(state.EnableEvents);
        Assert.Equal(-4105, state.Calculation);
    }

    internal sealed class GlobalState : IExcelEditGlobalState
    {
        private int _calculation;
        internal bool ThrowOnAutomatic,
            ThrowOnManual;
        public int Calculation
        {
            get => _calculation;
            set
            {
                if (ThrowOnAutomatic && value == -4105 || ThrowOnManual && value == -4135)
                    throw new InvalidOperationException("注入状态设置失败");
                _calculation = value;
            }
        }
        public bool ScreenUpdating { get; set; }
        public bool EnableEvents { get; set; }
    }

    internal sealed class FormulaSeries : IFormulaEditSeries
    {
        public string Formula { get; set; } = "";
    }

    internal sealed class FormulaSheet : IFormulaEditSheet
    {
        public string Name { get; }
        public bool IsCurrent { get; set; } = true;
        public ExcelEditBlock UsedBounds => new(1, 1, Data.GetLength(0), Data.GetLength(1));
        internal object[,] Data;
        internal List<FormulaSeries> Series = new();
        internal int Reads,
            Writes,
            Fallbacks,
            MaxRead;
        internal Action<ExcelEditBlock>? BeforeRead;
        internal bool BatchSafe = true;
        internal ExcelEditBlock? ArrayGroup;
        internal List<ExcelEditBlock> Areas = new();

        internal FormulaSheet(string name, int rows, int cols)
        {
            Name = name;
            Data = new object[rows, cols];
        }

        public IEnumerable<ExcelEditBlock> FormulaAreas() =>
            Areas.Count > 0 ? Areas : new[] { UsedBounds }.ToList();

        public object[,] ReadFormulas(ExcelEditBlock block)
        {
            Reads++;
            MaxRead = Math.Max(MaxRead, block.Count);
            BeforeRead?.Invoke(block);
            return TextSearchPerformanceEditTests.MemoryGrid.Copy(Data, block);
        }

        public bool CanBatchFormula(ExcelEditBlock block) => BatchSafe;

        public void WriteFormulas(ExcelEditBlock block, object[,] values)
        {
            Writes++;
            for (int r = 0; r < block.Rows; r++)
            for (int c = 0; c < block.Columns; c++)
                Data[block.Row + r - 1, block.Column + c - 1] = values[r, c];
        }

        public void WriteFormulaCell(
            ExcelEditBlock cell,
            string original,
            string replacement,
            ExternalFormulaRules rules
        )
        {
            Fallbacks++;
            if (Equals(Data[cell.Row - 1, cell.Column - 1], replacement))
                return;
            if (ArrayGroup is { } array)
            {
                var values = new object[array.Rows, array.Columns];
                for (int r = 0; r < array.Rows; r++)
                for (int c = 0; c < array.Columns; c++)
                    values[r, c] = replacement;
                WriteFormulas(array, values);
            }
            else
                WriteFormulas(
                    cell,
                    new object[,]
                    {
                        { replacement },
                    }
                );
        }

        public IEnumerable<IFormulaEditSeries> ChartSeries() => Series;
    }
}
