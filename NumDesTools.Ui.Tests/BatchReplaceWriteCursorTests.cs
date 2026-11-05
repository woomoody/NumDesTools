using NumDesTools.Core.Editing;

public class BatchReplaceWriteCursorTests
{
    private static IReadOnlyList<BatchReplaceWrite> Plan() =>
        BatchReplacePlanner.Plan(
            new(
                new(1, 1, 1, 5),
                new object[,]
                {
                    { "a", "gap", "a", "gap", "a" },
                },
                new object[,]
                {
                    { "a", "=SAFE()", "a", "=SAFE()", "a" },
                }
            ),
            [("a", "x")]
        );

    [Fact]
    public void MacroBatchLimit_YieldsWithExactPartialCount()
    {
        var writes = new List<BatchReplaceWrite>();
        // Use non-matching gap so each changed cell is a distinct segment.
        var plan = BatchReplacePlanner.Plan(
            new(
                new(1, 1, 1, 5),
                new object[,]
                {
                    { "a", "keep", "a", "keep", "a" },
                },
                new object[,]
                {
                    { "a", "=SAFE()", "a", "=SAFE()", "a" },
                }
            ),
            [("a", "x")]
        );
        var cursor = new BatchReplaceWriteCursor(plan);
        cursor.Drain(1, () => true, writes.Add);
        Assert.Single(writes);
        Assert.False(cursor.IsComplete);
        Assert.Equal(1, cursor.WrittenCells);
        cursor.Drain(1, () => true, writes.Add);
        cursor.Drain(1, () => true, writes.Add);
        Assert.True(cursor.IsComplete);
        Assert.Equal(3, cursor.WrittenCells);
    }

    [Fact]
    public void CancellationBetweenQueuedMacros_StopsRemainingWrites()
    {
        using var cts = new CancellationTokenSource();
        var cursor = new BatchReplaceWriteCursor(Plan(), cts.Token);
        var writes = 0;
        Action lateMacro = () => cursor.Drain(32, () => true, _ => writes++);
        cts.Cancel();
        Assert.Throws<OperationCanceledException>(lateMacro);
        Assert.Equal(0, writes);
    }

    [Fact]
    public void TargetSwitch_InvalidatesPermanently_EvenWhenSameNamedTargetReturns()
    {
        var originalWorkbook = new object();
        object activeWorkbook = new object();
        var cursor = new BatchReplaceWriteCursor(Plan());
        var writes = 0;
        Action lateMacro = () =>
            cursor.Drain(
                32,
                () => ReferenceEquals(activeWorkbook, originalWorkbook),
                _ => writes++
            );
        Assert.Throws<InvalidOperationException>(lateMacro);
        activeWorkbook = originalWorkbook;
        Assert.Throws<InvalidOperationException>(lateMacro);
        Assert.Equal(0, writes);
    }

    [Fact]
    public void CancellationAfterFirstWrite_PreservesPartialCount_AndStopsSameMacro()
    {
        using var cts = new CancellationTokenSource();
        var plan = BatchReplacePlanner.Plan(
            new(
                new(1, 1, 1, 3),
                new object[,]
                {
                    { "a", "keep", "a" },
                },
                new object[,]
                {
                    { "a", "=SAFE()", "a" },
                }
            ),
            [("a", "x")]
        );
        var cursor = new BatchReplaceWriteCursor(plan, cts.Token);
        var writes = 0;
        Assert.Throws<OperationCanceledException>(() =>
            cursor.Drain(
                32,
                () => true,
                _ =>
                {
                    writes++;
                    cts.Cancel();
                }
            )
        );
        Assert.Equal(1, writes);
        Assert.Equal(1, cursor.WrittenCells);
        Assert.False(cursor.IsComplete);
    }

    [Fact]
    public void ChangedValueOrFormula_InvalidatesSnapshot_EvenWithSameDisplayedValue()
    {
        var run = BatchReplacePlanner
            .Plan(new(new(1, 1, 1, 1), "a", "=ORIGINAL()"), [("a", "b")])
            .Single();
        Assert.True(run.MatchesSnapshot("a", "=ORIGINAL()"));
        Assert.False(run.MatchesSnapshot("a", "=NEW()"));
        Assert.False(run.MatchesSnapshot("changed", "=ORIGINAL()"));
        Assert.Equal("b", run.ToValueMatrix()[0, 0]);
    }
}
