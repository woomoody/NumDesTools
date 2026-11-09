using Xunit.Abstractions;

namespace NumDesTools.Tests;

public sealed class TextSearchPerformanceEditTests
{
    private readonly ITestOutputHelper _output;

    public TextSearchPerformanceEditTests(ITestOutputHelper output) => _output = output;

    [Fact]
    public void Ribbon_LegacyScopeColumnOrderAndSequentialUnescapedRules()
    {
        var grid = new MemoryGrid(10, 10);
        grid.Values[0, 0] = "x\nx";
        grid.Values[3, 6] = "above\nx";
        grid.Values[4, 5] = "left\nx";
        grid.Values[4, 6] = "a\nb\t";
        grid.Values[5, 6] = "unchanged";
        grid.Formulas[5, 6] = "=A1";
        grid.Values[4, 7] = "h\n";
        var hits = RibbonTextEdit.Execute(grid, 10, 10, @"\n#\t", true);
        Assert.Equal(new[] { ("a\nb\t", 5, 7), ("h\n", 5, 8) }, hits);
        Assert.Equal("ab", grid.Values[4, 6]);
        Assert.Equal("h", grid.Values[4, 7]);
        Assert.Equal("=A1", grid.Formulas[5, 6]);
        Assert.Equal("above\nx", grid.Values[3, 6]);
        Assert.Equal("left\nx", grid.Values[4, 5]);
    }

    [Fact]
    public void Ribbon_BoundedReadsAndContiguousWrites_DoNotRewriteUnchangedFormula()
    {
        var grid = new MemoryGrid(2052, 8);
        for (int row = 4; row < 1004; row++)
            grid.Values[row, 6] = "x\ny";
        grid.Values[1500, 6] = "keep";
        grid.Formulas[1500, 6] = "=A1";
        var hits = RibbonTextEdit.Execute(grid, 2052, 8, @"\n", true);
        Assert.Equal(1000, hits.Count);
        Assert.Equal("=A1", grid.Formulas[1500, 6]);
        _output.WriteLine(
            $"Ribbon：Value读取={grid.ValueReads}，Formula读取={grid.FormulaReads}，写段={grid.Writes}，最大块={grid.MaxReadCells}"
        );
        Assert.InRange(grid.ValueReads, 1, 8);
        Assert.Equal(1, grid.Writes);
        Assert.InRange(grid.MaxReadCells, 1, RibbonTextEdit.BlockCells);
    }

    [Fact]
    public void Ribbon_RejectsStaleTargetBeforeAnyWrite()
    {
        var grid = new MemoryGrid(8, 8) { Current = false };
        grid.Values[4, 6] = "x\n";
        Assert.Throws<InvalidOperationException>(() =>
            RibbonTextEdit.Execute(grid, 8, 8, @"\n", true)
        );
        Assert.Equal(0, grid.Writes);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Ribbon_ChangedValueOrFormulaSnapshotRefusesOverwrite(bool changeFormula)
    {
        var grid = new MemoryGrid(8, 8);
        grid.Values[4, 6] = "x\n";
        grid.Formulas[4, 6] = "=A1";
        grid.BeforeRead = _ =>
        {
            if (grid.ValueReads != 2)
                return;
            if (changeFormula)
                grid.Formulas[4, 6] = "=user_edit";
            else
                grid.Values[4, 6] = "user-edit";
        };
        Assert.Throws<InvalidOperationException>(() =>
            RibbonTextEdit.Execute(grid, 8, 8, @"\n", true)
        );
        Assert.Equal(0, grid.Writes);
        Assert.Equal(changeFormula ? "=user_edit" : "=A1", grid.Formulas[4, 6]);
    }

    [Fact]
    public void Ribbon_SearchDoesNotReadFormulasOrWrite_SequentialRulesRemainUnchanged()
    {
        var grid = new MemoryGrid(5, 8);
        grid.Values[4, 6] = "ab";
        grid.Values[4, 7] = "ab";
        var found = RibbonTextEdit.Execute(grid, 5, 8, "a#ab", false);
        Assert.Equal(new[] { ("ab", 5, 7), ("ab", 5, 8) }, found);
        Assert.Equal(0, grid.FormulaReads);
        Assert.Equal(0, grid.Writes);
        RibbonTextEdit.Execute(grid, 5, 8, "a#ab", true);
        Assert.Equal("b", grid.Values[4, 6]);
    }

    [Fact]
    public void Ribbon_EmptyOrInvalidRulesRetainLegacyStringExceptions()
    {
        var grid = new MemoryGrid(5, 7);
        Assert.Single(RibbonTextEdit.Execute(grid, 5, 7, "", false));
        Assert.Throws<ArgumentException>(() => RibbonTextEdit.Execute(grid, 5, 7, "", true));
        Assert.Throws<System.Text.RegularExpressions.RegexParseException>(() =>
            RibbonTextEdit.Execute(grid, 5, 7, @"\q", false)
        );
        Assert.Equal(0, grid.Writes);
    }

    internal sealed class MemoryGrid : ITextEditGrid
    {
        internal readonly object[,] Values;
        internal readonly object[,] Formulas;
        internal int ValueReads,
            FormulaReads,
            Writes,
            MaxReadCells;
        internal bool Current = true;
        internal Action<ExcelEditBlock>? BeforeRead;
        public bool IsCurrent => Current;

        internal MemoryGrid(int rows, int cols)
        {
            Values = new object[rows, cols];
            Formulas = new object[rows, cols];
        }

        public object[,] ReadValues(ExcelEditBlock block)
        {
            ValueReads++;
            MaxReadCells = Math.Max(MaxReadCells, block.Count);
            BeforeRead?.Invoke(block);
            return Copy(Values, block);
        }

        public object[,] ReadFormulas(ExcelEditBlock block)
        {
            FormulaReads++;
            MaxReadCells = Math.Max(MaxReadCells, block.Count);
            return Copy(Formulas, block);
        }

        public void WriteValues(ExcelEditBlock block, object[,] values)
        {
            Writes++;
            for (int r = 0; r < block.Rows; r++)
            for (int c = 0; c < block.Columns; c++)
            {
                Values[block.Row + r - 1, block.Column + c - 1] = values[r, c];
                Formulas[block.Row + r - 1, block.Column + c - 1] = null!;
            }
        }

        internal static object[,] Copy(object[,] source, ExcelEditBlock block)
        {
            var result = new object[block.Rows, block.Columns];
            for (int r = 0; r < block.Rows; r++)
            for (int c = 0; c < block.Columns; c++)
                result[r, c] = source[block.Row + r - 1, block.Column + c - 1];
            return result;
        }
    }
}
