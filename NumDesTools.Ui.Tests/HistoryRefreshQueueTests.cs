using NumDesTools;

public sealed class HistoryRefreshQueueTests
{
    [Fact]
    public void NewSelectionAndClose_InvalidateOldCallbacks_ReleaseQueuedPayload()
    {
        var pending = new Queue<System.Action>();
        var shown = new List<CellHistoryEntry[]>();
        var queue = new HistoryRefreshQueue(
            pending.Enqueue,
            entries => shown.Add(entries.ToArray())
        );
        var old = queue.Begin();
        queue.Publish(old, [CellHistoryRenderingTests.Entry(0)]);
        var next = queue.Begin();
        queue.Publish(next, [CellHistoryRenderingTests.Entry(1)]);
        pending.Dequeue()();
        Assert.Empty(shown);
        Assert.True(queue.IsCurrent(next));
        Assert.False(queue.IsCurrent(old));
        Assert.Single(pending);
        pending.Dequeue()();
        Assert.Equal("message1", Assert.Single(Assert.Single(shown)).Msg);
        queue.Publish(
            next,
            [CellHistoryRenderingTests.Entry(1), CellHistoryRenderingTests.Entry(2)]
        );
        queue.Dispose();
        queue.Dispose();
        pending.Dequeue()();
        queue.Publish(next, [CellHistoryRenderingTests.Entry(3)]);
        Assert.Single(shown);
        Assert.Empty(pending);
        Assert.False(queue.IsCurrent(next));
    }

    [Fact]
    public void Dispose_ReleasesSinkAndEntries_EvenWhileOldMacroIsStillQueued()
    {
        var (pending, weak) = AbandonedAfterDispose();
        for (var i = 0; i < 3; i++)
        {
            GC.Collect();
            GC.WaitForPendingFinalizers();
            GC.Collect();
        }
        Assert.False(weak.IsAlive);
        pending.Dequeue()(); // callback holds queue, not the released owner
    }

    [System.Runtime.CompilerServices.MethodImpl(
        System.Runtime.CompilerServices.MethodImplOptions.NoInlining
    )]
    private static (Queue<System.Action> Pending, WeakReference Owner) AbandonedAfterDispose()
    {
        var pending = new Queue<System.Action>();
        var owner = new RenderOwner();
        var queue = new HistoryRefreshQueue(pending.Enqueue, owner.Show);
        queue.Publish(queue.Begin(), [CellHistoryRenderingTests.Entry(0)]);
        queue.Dispose();
        return (pending, new WeakReference(owner));
    }

    private sealed class RenderOwner
    {
        public void Show(IReadOnlyList<CellHistoryEntry> entries) =>
            throw new InvalidOperationException("disposed sink invoked");
    }

    [Fact]
    public void RepeatedSnapshotWithoutNewEntries_DoesNotQueueAnotherRefresh()
    {
        var pending = new Queue<System.Action>();
        var renders = 0;
        using var queue = new HistoryRefreshQueue(pending.Enqueue, _ => renders++);
        var generation = queue.Begin();
        queue.Publish(generation, [CellHistoryRenderingTests.Entry(0)]);
        pending.Dequeue()();
        queue.Publish(generation, [CellHistoryRenderingTests.Entry(0)]);
        Assert.Empty(pending);
        Assert.Equal(1, renders);
    }

    [Fact]
    public void FailedMacroPost_CanRetrySameSnapshot()
    {
        var pending = new Queue<System.Action>();
        var attempts = 0;
        var renders = 0;
        using var queue = new HistoryRefreshQueue(
            action =>
            {
                if (++attempts == 1)
                    throw new InvalidOperationException("macro queue unavailable");
                pending.Enqueue(action);
            },
            _ => renders++
        );
        var generation = queue.Begin();
        Assert.Throws<InvalidOperationException>(() =>
            queue.Publish(generation, [CellHistoryRenderingTests.Entry(0)])
        );
        queue.Publish(generation, [CellHistoryRenderingTests.Entry(0)]);
        Assert.Single(pending);
        pending.Dequeue()();
        Assert.Equal(1, renders);
    }

    [Fact]
    public void FirstResultPostsImmediately_BurstsMerge_FreezeMutableProducerList()
    {
        var pending = new Queue<System.Action>();
        var shown = new List<CellHistoryEntry[]>();
        using var queue = new HistoryRefreshQueue(
            pending.Enqueue,
            entries => shown.Add(entries.ToArray())
        );
        var generation = queue.Begin();
        var results = new List<CellHistoryEntry> { CellHistoryRenderingTests.Entry(0) };
        queue.Publish(generation, results);
        Assert.Single(pending); // no timer/debounce waiting before first display
        pending.Dequeue()();
        Assert.Single(Assert.Single(shown));
        for (var i = 1; i <= 30; i++)
        {
            results.Add(CellHistoryRenderingTests.Entry(i));
            queue.Publish(generation, results);
        }
        Assert.Single(pending);
        results.Clear(); // a queued callback must not read the producer's mutable list
        pending.Dequeue()();
        Assert.Equal(2, shown.Count);
        Assert.Equal(31, shown[1].Length);
        Assert.Empty(pending);
    }
}
