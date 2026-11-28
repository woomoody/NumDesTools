using System.Collections.Concurrent;
using System.Reflection;
using NumDesTools.ExcelIndex;

namespace NumDesTools.Core.Tests;

public sealed partial class IndexLifecycleTests
{
    [Fact]
    public async Task OldOwnerStartAndStop_CannotAffectReplacementOwner()
    {
        var first = Project("owner-first");
        var second = Project("owner-second");
        var watchers = new List<OwnedWatcher>();
        var manager = Manager(path =>
        {
            var watcher = new OwnedWatcher(path);
            watchers.Add(watcher);
            return watcher;
        });
        try
        {
            var oldTicket = manager.BeginLifetime();
            manager.StartForPathForLifetime(first, oldTicket);
            await Ready(manager);
            var oldWatcher = Assert.Single(watchers);
            var lateEvent = (Delegate)
                typeof(FileSystemWatcher)
                    .GetFields(BindingFlags.Instance | BindingFlags.NonPublic)
                    .Single(field =>
                        typeof(Delegate).IsAssignableFrom(field.FieldType)
                        && field.Name.Contains("Changed", StringComparison.OrdinalIgnoreCase)
                    )
                    .GetValue(oldWatcher)!;
            var currentTicket = manager.BeginLifetime();
            Assert.NotEqual(oldTicket, currentTicket);
            Assert.True(oldWatcher.WasDisposed);
            AssertStopped(manager);
            manager.StartForPathForLifetime(second, currentTicket);
            await Ready(manager);
            var current = watchers.Last();
            manager.StartForPathForLifetime(first, oldTicket);
            manager.StartForPathForLifetime("\u0000", oldTicket);
            manager.StopLifetime(oldTicket);
            lateEvent.DynamicInvoke(
                oldWatcher,
                new FileSystemEventArgs(WatcherChangeTypes.Changed, first, "old.xlsx")
            );
            Assert.Equal(second, manager.ExcelsRoot);
            Assert.Equal(second, manager.Index!.ExcelsRoot);
            Assert.Same(current, Field(manager, "_watcher"));
            Assert.False(current.WasDisposed);
            Assert.True(current.EnableRaisingEvents);
            Assert.Equal(2, watchers.Count);
            Assert.False(manager.IsOutdated);
            Assert.False(manager.IsCurrentProject(first));
            Assert.True(manager.IsCurrentProject(second));
            manager.StopLifetime(currentTicket);
            manager.StopLifetime(currentTicket);
            AssertStopped(manager);
        }
        finally
        {
            await StopAndDrain(manager);
        }
    }

    [Fact]
    public async Task LateFirstWatcherFactory_CannotPublishOrDisposeTheNewOwnerWatcher()
    {
        var first = Project("slow-owner");
        var second = Project("fast-owner");
        using var entered = new ManualResetEventSlim();
        using var release = new ManualResetEventSlim();
        OwnedWatcher? retired = null;
        OwnedWatcher? current = null;
        var manager = Manager(path =>
        {
            if (path != first)
                return current = new OwnedWatcher(path);
            retired = new OwnedWatcher(path);
            entered.Set();
            if (!release.Wait(TimeSpan.FromSeconds(10)))
                throw new TimeoutException("Test did not release the first owner's factory");
            return retired;
        });
        var oldTicket = manager.BeginLifetime();
        var start = Task.Run(() => manager.StartForPathForLifetime(first, oldTicket));
        try
        {
            Assert.True(entered.Wait(TimeSpan.FromSeconds(5)));
            var currentTicket = await Task.Run(manager.BeginLifetime)
                .WaitAsync(TimeSpan.FromSeconds(2));
            manager.StartForPathForLifetime(second, currentTicket);
            await Ready(manager);
            release.Set();
            await start.WaitAsync(TimeSpan.FromSeconds(5));
            manager.StopLifetime(oldTicket);
            Assert.True(retired!.WasDisposed);
            Assert.False(current!.WasDisposed);
            Assert.True(current.EnableRaisingEvents);
            Assert.Same(current, Field(manager, "_watcher"));
            Assert.Equal(second, manager.ExcelsRoot);
            Assert.Equal(second, manager.Index!.ExcelsRoot);
        }
        finally
        {
            release.Set();
            try
            {
                await start.WaitAsync(TimeSpan.FromSeconds(5));
            }
            finally
            {
                await StopAndDrain(manager);
            }
        }
    }

    [Fact]
    public async Task LegacyStopStart_RemainsRestartableAndSameRootStartIsIdempotent()
    {
        var root = Project("legacy-restart");
        var manager = Manager();
        try
        {
            manager.StartForPath(root);
            await Ready(manager);
            var first = Field(manager, "_watcher");
            var generation = Field(manager, "_generation");
            manager.StartForPath(Path.Combine(root, "Tables"));
            Assert.Same(first, Field(manager, "_watcher"));
            Assert.Equal(generation, Field(manager, "_generation"));
            manager.Stop();
            AssertStopped(manager);
            manager.StartForPath(root);
            await Ready(manager);
            Assert.NotSame(first, Field(manager, "_watcher"));
            Assert.Equal(root, manager.ExcelsRoot);
            Assert.True(manager.Index!.IsComplete);
        }
        finally
        {
            await StopAndDrain(manager);
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task SupersededSameGenerationDebounce_CannotConsumeLaterPendingWork(
        bool consumedFirst
    )
    {
        var root = Project("same-generation");
        var scheduled = new List<CapturedDebounce>();
        var manager = Manager(
            scheduleDebounce: (delay, callback) =>
            {
                var timer = new CapturedDebounce(delay, callback);
                scheduled.Add(timer);
                return timer;
            }
        );
        SemaphoreSlim? gate = null;
        var held = false;
        try
        {
            var ticket = manager.BeginLifetime();
            manager.StartForPathForLifetime(root, ticket);
            await Ready(manager);
            gate = (SemaphoreSlim)Field(manager, "_buildGate")!;
            await gate.WaitAsync().WaitAsync(TimeSpan.FromSeconds(5));
            held = true;
            RaiseChanged(manager, root, "old.xlsx");
            var retired = Assert.Single(scheduled);
            if (consumedFirst)
                retired.Callback();
            RaiseChanged(manager, root, "new.xlsx");
            var current = scheduled.Last();
            var pending = (ConcurrentDictionary<string, byte>)Field(manager, "_pendingRebuild")!;
            var expected = pending.Keys.Order().ToArray();
            Assert.NotEmpty(expected);
            retired.Callback();
            Assert.Equal(expected, pending.Keys.Order().ToArray());
            Assert.Same(current, Field(manager, "_debounceTimer"));
            Assert.True(retired.WasDisposed);
            current.Callback();
            Assert.Empty(pending);
        }
        finally
        {
            manager.Stop();
            if (held)
                gate!.Release();
            await StopAndDrain(manager);
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task BuildRetryCallback_RetiredOrAlreadyConsumedCannotRunAgain(bool stopped)
    {
        var root = Project("build-retry");
        var scheduled = new ConcurrentQueue<CapturedDebounce>();
        var reads = 0;
        var manager = Manager(
            indexPath: path =>
                Interlocked.Increment(ref reads) == 1
                    ? throw new OutOfMemoryException(
                        "Controlled retry path; not actual memory pressure"
                    )
                    : Cache(path),
            scheduleFailureRetry: (delay, callback) =>
            {
                var retry = new CapturedDebounce(delay, callback);
                scheduled.Enqueue(retry);
                return retry;
            }
        );
        try
        {
            var ticket = manager.BeginLifetime();
            manager.StartForPathForLifetime(root, ticket);
            for (var i = 0; i < 500 && scheduled.IsEmpty; i++)
                await Task.Delay(10);
            var retry = Assert.Single(scheduled);
            Assert.Equal(TimeSpan.FromMinutes(1), retry.Delay);
            var gate = (SemaphoreSlim)Field(manager, "_buildGate")!;
            await gate.WaitAsync().WaitAsync(TimeSpan.FromSeconds(5));
            gate.Release();
            if (stopped)
                manager.StopLifetime(ticket);
            retry.Callback();
            var readsAfterFirstCallback = Volatile.Read(ref reads);
            retry.Callback();
            Assert.Equal(readsAfterFirstCallback, Volatile.Read(ref reads));
            Assert.True(retry.WasDisposed);
            Assert.Single(scheduled);
            if (stopped)
            {
                Assert.Equal(1, readsAfterFirstCallback);
                AssertStopped(manager);
            }
            else
            {
                Assert.Equal(2, readsAfterFirstCallback);
                Assert.True(manager.Index!.IsComplete);
                Assert.Equal(root, manager.Index.ExcelsRoot);
            }
        }
        finally
        {
            await StopAndDrain(manager);
        }
    }
}
