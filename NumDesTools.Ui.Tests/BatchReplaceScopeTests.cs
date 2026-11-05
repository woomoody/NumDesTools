using NumDesTools.Core.Editing;

public class BatchReplaceScopeTests
{
    [Fact]
    public void WholeColumns_AndSparseMultiAreas_AreClippedDeduplicatedAndChunked()
    {
        BatchReplaceRectangle[] areas =
        [
            new(1, 2, 1_048_576, 1),
            new(11, 2, 3, 4),
            new(90, 9, 1, 1),
        ];
        var used = new BatchReplaceRectangle(10, 1, 5, 5);
        var blocks = BatchReplaceScope.Create(areas, used, maxCells: 100, blockCells: 4);
        Assert.All(blocks, block => Assert.InRange(block.CellCount, 1, 4));
        var actual = blocks.SelectMany(Cells).ToArray();
        var expected = areas.SelectMany(a => IntersectCells(a, used)).Distinct().Order().ToArray();
        Assert.Equal(expected, actual.Order().ToArray());
        Assert.Equal(actual.Length, actual.Distinct().Count());
    }

    [Fact]
    public void FormattedHugeUsedRange_IsRejectedBeforeAnyRead_AndEmptyIntersectionIsEmpty()
    {
        var full = new BatchReplaceRectangle(1, 1, 1_048_576, 16_384);
        Assert.Throws<InvalidOperationException>(() => BatchReplaceScope.Create([full], full));
        Assert.Empty(BatchReplaceScope.Create([new(80, 1, 3, 1)], new(1, 1, 5, 1)));
    }

    [Fact]
    public void SparseAreaPlans_DoNotTouchGapsOrUnchangedFormulas()
    {
        var used = new BatchReplaceRectangle(1, 1, 5, 8);
        var blocks = BatchReplaceScope.Create([new(2, 2, 1, 2), new(5, 8, 1, 1)], used);
        var runs = blocks
            .SelectMany(b =>
                BatchReplacePlanner.Plan(
                    b.Columns == 2
                        ? new(
                            b,
                            new object[,]
                            {
                                { "a", "keep" },
                            },
                            new object[,]
                            {
                                { "a", "=SAFE()" },
                            }
                        )
                        : new BatchReplaceCellBlock(b, "a", "=CHANGED()"),
                    [("a", "b")]
                )
            )
            .ToArray();
        Assert.Equal(new[] { (2, 2), (5, 8) }, runs.Select(run => (run.Row, run.Column)));
        Assert.All(runs, run => Assert.Single(run.Values));
    }

    private static IEnumerable<(int, int)> IntersectCells(
        BatchReplaceRectangle a,
        BatchReplaceRectangle b
    )
    {
        for (var r = Math.Max(a.Row, b.Row); r < Math.Min(a.Row + a.Rows, b.Row + b.Rows); r++)
        for (
            var c = Math.Max(a.Column, b.Column);
            c < Math.Min(a.Column + a.Columns, b.Column + b.Columns);
            c++
        )
            yield return (r, c);
    }

    private static IEnumerable<(int, int)> Cells(BatchReplaceRectangle a) => IntersectCells(a, a);
}
