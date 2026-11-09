using NumDesTools;

public sealed class HighlightSpanBatchWriterTests
{
    [Fact]
    public void InvalidatedArea_FallsBackToIndividualRanges_OthersStillRestore()
    {
        var spans = new[]
        {
            new HighlightSpan(1, 1, 1),
            new HighlightSpan(2, 1, 1),
            new HighlightSpan(3, 1, 1),
        };
        var restored = new HashSet<int>();
        HighlightSpanBatchWriter.Write(
            spans,
            new HighlightFill(false, 123),
            span =>
                span.Row == 2
                    ? throw new InvalidOperationException("closed cell")
                    : new[] { span.Row },
            (a, b) => a.Concat(b).ToArray(),
            (range, _) =>
            {
                foreach (var row in range)
                    restored.Add(row);
            }
        );
        Assert.Equal(new[] { 1, 3 }, restored.Order().ToArray());
    }

    [Fact]
    public void SparseRanges_BoundUnionSize_RestoreNoneAndNeverTouchGaps()
    {
        var spans = Enumerable.Range(1, 70).Select(r => new HighlightSpan(r, 2, 3)).ToArray();
        var cells = spans
            .SelectMany(s => new[] { new HighlightCell(s.Row, 2), new HighlightCell(s.Row, 3) })
            .ToHashSet();
        var grid = cells.ToDictionary(c => c, _ => new HighlightFill(false, 456));
        var writes = 0;
        var largestBatch = 0;
        HighlightSpanBatchWriter.Write(
            spans,
            new HighlightFill(true, 0),
            span => new HashSet<HighlightCell> { new(span.Row, 2), new(span.Row, 3) },
            (a, b) => a.Union(b).ToHashSet(),
            (range, color) =>
            {
                writes++;
                largestBatch = Math.Max(largestBatch, range.Count);
                foreach (var cell in range)
                    grid[cell] = color;
            }
        );
        Assert.Equal(3, writes); // 32 + 32 + 6 areas, not 140 cell writes
        Assert.Equal(64, largestBatch);
        Assert.Equal(cells.Count, grid.Count);
        Assert.All(grid.Values, value => Assert.Equal(new HighlightFill(true, 0), value));
    }
}
