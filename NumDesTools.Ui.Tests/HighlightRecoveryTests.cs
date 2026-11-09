using NumDesTools;

public sealed class HighlightRecoveryTests
{
    [Fact]
    public void TransientBatchAndFallbackRefusal_RetainsOriginalForLaterClear()
    {
        var cell = new HighlightCell(5, 1);
        var original = new HighlightFill(false, 123);
        var highlight = new HighlightFill(false, 999);
        var current = original;
        var deny = false;
        var session = new HighlightColorSession(
            _ => current,
            (spans, fill) =>
                HighlightSpanBatchWriter.Write(
                    spans,
                    fill,
                    span => new[] { span },
                    (a, b) => a.Concat(b).ToArray(),
                    (_, value) =>
                    {
                        if (deny)
                            throw new InvalidOperationException("temporary formatting refusal");
                        current = value;
                    }
                )
        );

        session.Refresh([cell], highlight);
        deny = true;
        session.Clear();
        Assert.Equal(highlight, current);
        deny = false;
        session.Clear();
        Assert.Equal(original, current);
    }

    [Fact]
    public void TemporaryReadRefusal_PreservesOriginalUntilReadable()
    {
        var cell = new HighlightCell(5, 1);
        var fill = new HighlightFill(true, 0);
        var denyRead = false;
        var session = new HighlightColorSession(
            _ => denyRead ? throw new InvalidOperationException("busy") : fill,
            (_, value) => fill = value
        );
        session.Refresh([cell], new(false, 999));
        denyRead = true;
        session.Clear();
        Assert.True(session.HasPendingRestoration);
        denyRead = false;
        session.Clear();
        Assert.Equal(new HighlightFill(true, 0), fill);
        Assert.False(session.HasPendingRestoration);
    }

    [Fact]
    public void PendingRestore_DoesNotReplaceOriginalOrPaintAnotherViewport()
    {
        var a = new HighlightCell(5, 1);
        var b = new HighlightCell(6, 1);
        var cells = new Dictionary<HighlightCell, HighlightFill>
        {
            [a] = new(false, 123),
            [b] = new(false, 456),
        };
        var deny = false;
        var session = new HighlightColorSession(
            c => cells[c],
            (spans, fill) =>
            {
                if (deny)
                    throw new InvalidOperationException("protected");
                foreach (var span in spans)
                    for (var c = span.FirstColumn; c <= span.LastColumn; c++)
                        cells[new(span.Row, c)] = fill;
            }
        );
        session.Refresh([a], new(false, 999));
        deny = true;
        session.Refresh([b], new(false, 888));
        Assert.Equal(new HighlightFill(false, 456), cells[b]);
        deny = false;
        session.Clear();
        Assert.Equal(new HighlightFill(false, 123), cells[a]);
        Assert.False(session.HasPendingRestoration);
    }

    [Fact]
    public void PartialRestore_LeavesOnlyFailedCellsAndPreservesLaterUserFormatting()
    {
        var a = new HighlightCell(5, 1);
        var b = new HighlightCell(6, 1);
        var original = new HighlightFill(false, 123);
        var cells = new Dictionary<HighlightCell, HighlightFill> { [a] = original, [b] = original };
        var denySecond = false;
        var writes = 0;
        var session = new HighlightColorSession(
            c => cells[c],
            (spans, fill) =>
            {
                writes++;
                foreach (var span in spans)
                {
                    if (denySecond && span.Row == 6)
                        throw new InvalidOperationException("temporary");
                    for (var c = span.FirstColumn; c <= span.LastColumn; c++)
                        cells[new(span.Row, c)] = fill;
                }
            }
        );
        session.Refresh([a, b], new(false, 999));
        denySecond = true;
        session.Clear();
        Assert.Equal(original, cells[a]);
        Assert.True(session.HasPendingRestoration);
        cells[b] = new(false, 456);
        var previousWrites = writes;
        session.Clear();
        Assert.Equal(new HighlightFill(false, 456), cells[b]);
        Assert.Equal(previousWrites, writes);
        Assert.False(session.HasPendingRestoration);
    }

    [Fact]
    public void DestroyedOwnerDiscard_ReleasesSnapshotWithoutFurtherWrites()
    {
        var fill = new HighlightFill(false, 123);
        var writes = 0;
        var session = new HighlightColorSession(
            _ => fill,
            (_, value) =>
            {
                writes++;
                fill = value;
            }
        );
        session.Refresh([new(5, 1)], new(false, 999));
        session.Discard();
        session.Clear();
        Assert.False(session.HasPendingRestoration);
        Assert.Equal(1, writes);
    }
}
