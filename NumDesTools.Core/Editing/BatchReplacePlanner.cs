namespace NumDesTools.Core.Editing;

public readonly record struct BatchReplaceRectangle(int Row, int Column, int Rows, int Columns)
{
    public long CellCount => (long)Rows * Columns;
}

/// <summary>Managed Value2/Formula snapshots; no Range/COM object may enter the planner.</summary>
public sealed record BatchReplaceCellBlock(
    BatchReplaceRectangle Bounds,
    object? Values,
    object? Formulas
)
{
    public static object? Cell(object? data, int row, int column) =>
        data is Array array
            ? array.GetValue(row + array.GetLowerBound(0), column + array.GetLowerBound(1))
            : data;
}

public sealed record BatchReplaceWrite(
    int Row,
    int Column,
    string[] Values,
    object?[] OriginalValues,
    object?[] OriginalFormulas
)
{
    public bool MatchesSnapshot(object? values, object? formulas)
    {
        for (var column = 0; column < Values.Length; column++)
            if (
                !Equals(OriginalValues[column], BatchReplaceCellBlock.Cell(values, 0, column))
                || !Equals(
                    OriginalFormulas[column],
                    BatchReplaceCellBlock.Cell(formulas, 0, column)
                )
            )
                return false;
        return true;
    }

    public object[,] ToValueMatrix()
    {
        var result = new object[1, Values.Length];
        for (var column = 0; column < Values.Length; column++)
            result[0, column] = Values[column];
        return result;
    }
}

public static class BatchReplacePlanner
{
    public static IReadOnlyList<BatchReplaceWrite> Plan(
        BatchReplaceCellBlock block,
        IReadOnlyList<(string From, string To)> rules,
        CancellationToken cancellationToken = default
    )
    {
        cancellationToken.ThrowIfCancellationRequested();
        var activeRules = rules.Where(rule => !string.IsNullOrEmpty(rule.From)).ToArray();
        if (activeRules.Length == 0)
            return [];
        var result = new List<BatchReplaceWrite>();
        for (var row = 0; row < block.Bounds.Rows; row++)
        {
            var values = new List<string>();
            var originals = new List<object?>();
            var formulas = new List<object?>();
            var start = 0;
            for (var column = 0; column < block.Bounds.Columns; column++)
            {
                cancellationToken.ThrowIfCancellationRequested();
                var original = BatchReplaceCellBlock.Cell(block.Values, row, column);
                var text = original?.ToString();
                var replacement = text;
                if (!string.IsNullOrEmpty(text))
                    foreach (var (from, to) in activeRules)
                    {
                        cancellationToken.ThrowIfCancellationRequested();
                        replacement = replacement!.Replace(from, to);
                    }
                if (replacement == text)
                {
                    Flush();
                    continue;
                }
                if (values.Count == 0)
                    start = column;
                values.Add(replacement!);
                originals.Add(original);
                formulas.Add(BatchReplaceCellBlock.Cell(block.Formulas, row, column));
            }
            Flush();

            void Flush()
            {
                if (values.Count == 0)
                    return;
                result.Add(
                    new(
                        block.Bounds.Row + row,
                        block.Bounds.Column + start,
                        values.ToArray(),
                        originals.ToArray(),
                        formulas.ToArray()
                    )
                );
                values.Clear();
                originals.Clear();
                formulas.Clear();
            }
        }
        cancellationToken.ThrowIfCancellationRequested();
        return result;
    }
}
