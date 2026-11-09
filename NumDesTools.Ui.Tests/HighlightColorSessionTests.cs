using NumDesTools;

public sealed class HighlightColorSessionTests
{
    [Fact]
    public void SameValueRefresh_WithoutSheetChange_RecapturesUserFormattingAndNewMatches()
    {
        var a = new HighlightCell(5, 1);
        var b = new HighlightCell(6, 1);
        var grid = new Dictionary<HighlightCell, HighlightFill>
        {
            [a] = new(true, 0),
            [b] = new(false, 123),
        };
        var reads = 0;
        var session = new HighlightColorSession(
            c =>
            {
                reads++;
                return grid[c];
            },
            (spans, fill) =>
            {
                foreach (var span in spans)
                    for (var col = span.FirstColumn; col <= span.LastColumn; col++)
                        grid[new(span.Row, col)] = fill;
            }
        );
        session.Refresh([a], new(false, 999));
        grid[a] = new(false, 456); // format-only edit; Excel does not raise SheetChange
        session.Refresh([a, b], new(false, 999));
        session.Clear();
        Assert.Equal(new(false, 456), grid[a]);
        Assert.Equal(new(false, 123), grid[b]);
        Assert.True(reads >= 3); // no permanent same-value/viewport shortcut
    }

    [Fact]
    public void AdjacentSameColor_OnePaintAndOneRestore_PreservesOriginalFills()
    {
        var cells = Enumerable.Range(1, 200).Select(c => new HighlightCell(5, c)).ToArray();
        var original = new HighlightFill(false, 123);
        var grid = cells.ToDictionary(c => c, _ => original);
        var writes = new List<(HighlightSpan[] Spans, HighlightFill Fill)>();
        var session = new HighlightColorSession(
            c => grid[c],
            (spans, color) =>
            {
                writes.Add((spans.ToArray(), color));
                foreach (var span in spans)
                    for (var col = span.FirstColumn; col <= span.LastColumn; col++)
                        grid[new(span.Row, col)] = color;
            }
        );
        session.Refresh(cells, new(false, 999));
        Assert.Single(writes);
        Assert.Equal(new HighlightSpan(5, 1, 200), Assert.Single(writes[0].Spans));
        Assert.All(grid.Values, v => Assert.Equal(new(false, 999), v));
        session.Clear();
        Assert.Equal(2, writes.Count);
        Assert.All(grid.Values, v => Assert.Equal(original, v));
        session.Clear();
        Assert.Equal(2, writes.Count);
    }
}
