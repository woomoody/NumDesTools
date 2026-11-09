using System.Text.RegularExpressions;

namespace NumDesTools;

internal readonly record struct ExcelEditBlock(int Row, int Column, int Rows, int Columns)
{
    internal int Count => checked(Rows * Columns);
}

/// <summary>Synchronous, owning-thread I/O only. No live COM objects enter a worker.</summary>
internal interface ITextEditGrid
{
    bool IsCurrent { get; }
    object[,] ReadValues(ExcelEditBlock block);
    object[,] ReadFormulas(ExcelEditBlock block);
    void WriteValues(ExcelEditBlock block, object[,] values);
}

internal static class RibbonTextEdit
{
    internal const int BlockCells = 1024;

    internal static List<(string, int, int)> Execute(
        ITextEditGrid grid,
        int maxRow,
        int maxColumn,
        string pattern,
        bool replace
    )
    {
        string[] parts = pattern.Split('#').Select(Regex.Unescape).ToArray();
        var hits = new List<(string, int, int)>();
        for (int col = 7; col <= maxColumn; col++)
        for (int firstRow = 5; firstRow <= maxRow; firstRow += BlockCells)
        {
            EnsureCurrent(grid);
            var block = new ExcelEditBlock(
                firstRow,
                col,
                Math.Min(BlockCells, maxRow - firstRow + 1),
                1
            );
            object[,] values = grid.ReadValues(block);
            object[,] formulas = replace ? grid.ReadFormulas(block) : null;
            if (
                replace
                && formulas.Cast<object>().Any(IsFormula)
                && values.Cast<object>().Any(value => parts.Any((value?.ToString() ?? "").Contains))
            )
            {
                // Formula blocks retain the legacy per-cell order. Earlier writes may
                // recalculate a later formula, and a whole-array value assignment could
                // succeed where the old partial CSE assignment correctly refused.
                ExecuteFormulaBlockInOrder(grid, block, values, formulas, parts, hits);
                continue;
            }
            var changed = replace ? new string[block.Rows] : null;
            for (int r = 0; r < block.Rows; r++)
            {
                string original = values[r, 0]?.ToString() ?? "";
                if (!parts.Any(original.Contains))
                    continue;
                hits.Add((original, firstRow + r, col));
                if (!replace)
                    continue;
                string value = original;
                foreach (string part in parts)
                    value = value.Replace(part, "");
                if (value != original)
                    changed[r] = value;
            }
            if (!replace)
                continue;
            for (int r = 0; r < block.Rows; r++)
            {
                if (changed[r] == null)
                    continue;
                int start = r;
                while (r + 1 < block.Rows && changed[r + 1] != null)
                    r++;
                var run = new ExcelEditBlock(firstRow + start, col, r - start + 1, 1);
                var next = new object[run.Rows, 1];
                for (int i = 0; i < run.Rows; i++)
                    next[i, 0] = changed[start + i];
                EnsureCurrent(grid);
                object[,] currentValues = grid.ReadValues(run),
                    currentFormulas = grid.ReadFormulas(run);
                for (int i = 0; i < run.Rows; i++)
                    if (
                        !Equals(values[start + i, 0], currentValues[i, 0])
                        || !Equals(formulas[start + i, 0], currentFormulas[i, 0])
                    )
                        throw new InvalidOperationException("目标单元格已变化，取消文本替换。");
                EnsureCurrent(grid);
                grid.WriteValues(run, next);
            }
        }
        return hits;
    }

    private static bool IsFormula(object value) =>
        value is string formula
        && (
            formula.StartsWith("=", StringComparison.Ordinal)
            || formula.StartsWith("{=", StringComparison.Ordinal)
        );

    private static void ExecuteFormulaBlockInOrder(
        ITextEditGrid grid,
        ExcelEditBlock block,
        object[,] values,
        object[,] formulas,
        string[] parts,
        List<(string, int, int)> hits
    )
    {
        var wrote = false;
        for (var row = 0; row < block.Rows; row++)
        {
            EnsureCurrent(grid);
            var cell = new ExcelEditBlock(block.Row + row, block.Column, 1, 1);
            var currentValue = grid.ReadValues(cell)[0, 0];
            var currentFormula = grid.ReadFormulas(cell)[0, 0];
            if (
                !Equals(formulas[row, 0], currentFormula)
                || (!Equals(values[row, 0], currentValue) && (!wrote || !IsFormula(currentFormula)))
            )
                throw new InvalidOperationException("目标单元格已变化，取消文本替换。");
            var original = currentValue?.ToString() ?? "";
            if (!parts.Any(original.Contains))
                continue;
            hits.Add((original, cell.Row, cell.Column));
            var replacement = original;
            foreach (var part in parts)
                replacement = replacement.Replace(part, "");
            EnsureCurrent(grid);
            if (
                !Equals(currentValue, grid.ReadValues(cell)[0, 0])
                || !Equals(currentFormula, grid.ReadFormulas(cell)[0, 0])
            )
                throw new InvalidOperationException("目标单元格已变化，取消文本替换。");
            grid.WriteValues(
                cell,
                new object[,]
                {
                    { replacement },
                }
            );
            wrote = true;
        }
    }

    private static void EnsureCurrent(ITextEditGrid grid)
    {
        if (!grid.IsCurrent)
            throw new InvalidOperationException("原工作簿或工作表已失效，取消文本操作。");
    }
}
