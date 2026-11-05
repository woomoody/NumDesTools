namespace NumDesTools.Core.Editing;

public static class BatchReplaceScope
{
    public const int MaxCells = 250_000;
    public const int BlockCells = 4096;
    public const int MaxAreas = 256;
    public const int MaxRules = 256;

    public static IReadOnlyList<BatchReplaceRectangle> Create(
        IReadOnlyList<BatchReplaceRectangle> areas,
        BatchReplaceRectangle used,
        int maxCells = MaxCells,
        int blockCells = BlockCells
    )
    {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxCells);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(blockCells);
        if (areas.Count > MaxAreas)
            throw new InvalidOperationException($"最多支持 {MaxAreas} 个选区，请缩小选区。");
        var distinct = new List<BatchReplaceRectangle>();
        long count = 0;
        foreach (var area in areas)
        {
            var intersection = Intersection(area, used);
            if (intersection is not { } clipped)
                continue;
            if (clipped.CellCount > maxCells)
                throw TooLarge(maxCells);
            var remaining = new List<BatchReplaceRectangle> { clipped };
            foreach (var previous in distinct)
                remaining = remaining
                    .SelectMany(rectangle => Subtract(rectangle, previous))
                    .ToList();
            count += remaining.Sum(rectangle => rectangle.CellCount);
            if (count > maxCells)
                throw TooLarge(maxCells);
            distinct.AddRange(remaining);
        }
        var blocks = new List<BatchReplaceRectangle>();
        foreach (var rectangle in distinct)
        {
            var width = Math.Min(rectangle.Columns, blockCells);
            var height = Math.Max(1, blockCells / width);
            for (var row = 0; row < rectangle.Rows; row += height)
            for (var column = 0; column < rectangle.Columns; column += width)
                blocks.Add(
                    new(
                        rectangle.Row + row,
                        rectangle.Column + column,
                        Math.Min(height, rectangle.Rows - row),
                        Math.Min(width, rectangle.Columns - column)
                    )
                );
        }
        return blocks;
    }

    private static InvalidOperationException TooLarge(int maxCells) =>
        new($"选区与 UsedRange 的交集超过 {maxCells:N0} 格（含格式化空格），请缩小选区后重试。");

    private static BatchReplaceRectangle? Intersection(
        BatchReplaceRectangle a,
        BatchReplaceRectangle b
    )
    {
        var row = Math.Max(a.Row, b.Row);
        var column = Math.Max(a.Column, b.Column);
        var endRow = Math.Min(a.Row + a.Rows, b.Row + b.Rows);
        var endColumn = Math.Min(a.Column + a.Columns, b.Column + b.Columns);
        return row < endRow && column < endColumn
            ? new(row, column, endRow - row, endColumn - column)
            : null;
    }

    private static IEnumerable<BatchReplaceRectangle> Subtract(
        BatchReplaceRectangle a,
        BatchReplaceRectangle b
    )
    {
        if (Intersection(a, b) is not { } cut)
        {
            yield return a;
            yield break;
        }
        if (a.Row < cut.Row)
            yield return new(a.Row, a.Column, cut.Row - a.Row, a.Columns);
        if (cut.Row + cut.Rows < a.Row + a.Rows)
            yield return new(
                cut.Row + cut.Rows,
                a.Column,
                a.Row + a.Rows - cut.Row - cut.Rows,
                a.Columns
            );
        if (a.Column < cut.Column)
            yield return new(cut.Row, a.Column, cut.Rows, cut.Column - a.Column);
        if (cut.Column + cut.Columns < a.Column + a.Columns)
            yield return new(
                cut.Row,
                cut.Column + cut.Columns,
                cut.Rows,
                a.Column + a.Columns - cut.Column - cut.Columns
            );
    }
}
