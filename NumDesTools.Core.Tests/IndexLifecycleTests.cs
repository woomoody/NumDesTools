using System.Collections.Concurrent;
using System.Reflection;
using System.Runtime.CompilerServices;
using NumDesTools.ExcelIndex;

namespace NumDesTools.Core.Tests;

/// <summary>Only owned scratch directories and managed/index APIs; no Excel, COM or user cache.</summary>
public sealed partial class IndexLifecycleTests : IDisposable
{
    private readonly ConcurrentQueue<Task> _workers = new();
    private readonly string _home = Path.Combine(
        Path.GetTempPath(),
        "ndt-index-lifetime-" + Guid.NewGuid().ToString("N")
    );

    [Fact]
    public async Task StartBlockedInWatcherConstruction_StopReturnsAndLateStartCannotPublishWatcher()
    {
        var root = Project("first");
        using var entered = new ManualResetEventSlim();
        using var release = new ManualResetEventSlim();
        OwnedWatcher? candidate = null;
        var manager = Manager(path =>
        {
            entered.Set();
            if (!release.Wait(TimeSpan.FromSeconds(10)))
                throw new TimeoutException("Test did not release the watcher factory");
            return candidate = new OwnedWatcher(path);
        });
        var start = Task.Run(() => manager.StartForPath(root));
        try
        {
            Assert.True(entered.Wait(TimeSpan.FromSeconds(5)), "Start must enter watcher factory");
            await Task.Run(manager.Stop).WaitAsync(TimeSpan.FromSeconds(2));
            release.Set();
            await start.WaitAsync(TimeSpan.FromSeconds(5));
            AssertStopped(manager);
            Assert.NotNull(candidate);
            Assert.True(candidate.WasDisposed);
        }
        finally
        {
            release.Set();
            await start.WaitAsync(TimeSpan.FromSeconds(5));
            await StopAndDrain(manager);
        }
    }

    [Fact]
    public async Task StartRetiredInFactory_DoesNotActivateAWatcherForARemovedDirectory()
    {
        var root = Project("removed-during-start");
        using var entered = new ManualResetEventSlim();
        using var release = new ManualResetEventSlim();
        OwnedWatcher? candidate = null;
        var manager = Manager(path =>
        {
            candidate = new OwnedWatcher(path);
            entered.Set();
            if (!release.Wait(TimeSpan.FromSeconds(10)))
                throw new TimeoutException("Test did not release the watcher candidate");
            return candidate;
        });
        var ticket = manager.BeginLifetime();
        var start = Task.Run(() => manager.StartForPathForLifetime(root, ticket));
        try
        {
            Assert.True(entered.Wait(TimeSpan.FromSeconds(5)));
            await Task.Run(() => manager.StopLifetime(ticket)).WaitAsync(TimeSpan.FromSeconds(2));
            Directory.Delete(root, recursive: true);
            release.Set();
            await start.WaitAsync(TimeSpan.FromSeconds(5));
            AssertStopped(manager);
            Assert.True(candidate!.WasDisposed);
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

    [Theory]
    [InlineData("OnChanged")]
    [InlineData("OnCreated")]
    [InlineData("OnDeleted")]
    [InlineData("OnRenamed")]
    [InlineData("OnError")]
    public async Task RetiredWatcherEvent_AfterStopCannotRecreateDebounceOrPendingWork(
        string eventName
    )
    {
        var root = Project("events");
        var manager = Manager();
        try
        {
            manager.StartForPath(root);
            var watcher = Assert.IsAssignableFrom<FileSystemWatcher>(Field(manager, "_watcher"));
            object args = eventName switch
            {
                "OnRenamed" => new RenamedEventArgs(
                    WatcherChangeTypes.Renamed,
                    root,
                    "new.xlsx",
                    "old.xlsx"
                ),
                "OnError" => new ErrorEventArgs(new InternalBufferOverflowException()),
                _ => new FileSystemEventArgs(WatcherChangeTypes.Changed, root, "changed.xlsx"),
            };
            var callback = (Delegate)
                typeof(FileSystemWatcher)
                    .GetFields(BindingFlags.Instance | BindingFlags.NonPublic)
                    .Single(field =>
                        typeof(Delegate).IsAssignableFrom(field.FieldType)
                        && field.Name.Contains(eventName[2..], StringComparison.OrdinalIgnoreCase)
                    )
                    .GetValue(watcher)!;
            callback.DynamicInvoke(watcher, args);
            Assert.True(manager.IsOutdated, "Active watcher must really be wired");
            manager.Stop();
            callback.DynamicInvoke(watcher, args); // Native dispatch took the delegate before Stop.
            AssertStopped(manager);
        }
        finally
        {
            await StopAndDrain(manager);
        }
    }

    [Fact]
    public async Task QueuedOwnerStart_AfterStopCannotReviveTheProject()
    {
        var root = Project("queued");
        var calls = 0;
        var manager = Manager(path =>
        {
            Interlocked.Increment(ref calls);
            return new OwnedWatcher(path);
        });
        try
        {
            var ticket = manager.BeginLifetime();
            Action queued = () => manager.StartForPathForLifetime(root, ticket);
            manager.StopLifetime(ticket);
            queued();
            AssertStopped(manager);
            Assert.Equal(0, calls);
            // A retired owner must be rejected even before DirectoryInfo validates a path.
            manager.StartForPathForLifetime("\u0000", ticket);
            AssertStopped(manager);
        }
        finally
        {
            await StopAndDrain(manager);
        }
    }

    [Fact]
    public async Task RetiredDebounceCallback_CannotConsumeNewProjectPendingWork()
    {
        var first = Project("timer-first");
        var second = Project("timer-second");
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
            var firstTicket = manager.BeginLifetime();
            manager.StartForPathForLifetime(first, firstTicket);
            await Ready(manager);
            RaiseChanged(manager, first, "old.xlsx");
            var retired = Assert.Single(scheduled);
            manager.StopLifetime(firstTicket);
            Assert.True(retired.WasDisposed);
            var secondTicket = manager.BeginLifetime();
            manager.StartForPathForLifetime(second, secondTicket);
            await Ready(manager);
            gate = (SemaphoreSlim)Field(manager, "_buildGate")!;
            await gate.WaitAsync().WaitAsync(TimeSpan.FromSeconds(5));
            held = true;
            RaiseChanged(manager, second, "new.xlsx");
            var current = scheduled.Last();
            var pending = (ConcurrentDictionary<string, byte>)Field(manager, "_pendingRebuild")!;
            Assert.Equal(new[] { Path.Combine(second, "new.xlsx") }, pending.Keys.ToArray());
            retired.Callback();
            Assert.Equal(new[] { Path.Combine(second, "new.xlsx") }, pending.Keys.ToArray());
            Assert.Same(current, Field(manager, "_debounceTimer"));
            Assert.Equal(2, scheduled.Count);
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
    [InlineData(false, true)]
    [InlineData(true, true)]
    [InlineData(true, false)]
    public async Task RetiredIncrementalWorker_CannotRequeueOrRescheduleANewOwner(
        bool replaceOwner,
        bool failWithOom
    )
    {
        var first = Project("worker-first");
        var second = Project("worker-second");
        using var entered = new ManualResetEventSlim();
        using var release = new ManualResetEventSlim();
        var armed = 0;
        var blocked = 0;
        var scheduled = new ConcurrentQueue<CapturedDebounce>();
        var manager = Manager(
            scheduleDebounce: (delay, callback) =>
            {
                var timer = new CapturedDebounce(delay, callback);
                scheduled.Enqueue(timer);
                return timer;
            },
            indexPath: root =>
            {
                if (
                    root == first
                    && Volatile.Read(ref armed) != 0
                    && Interlocked.CompareExchange(ref blocked, 1, 0) == 0
                )
                {
                    entered.Set();
                    if (!release.Wait(TimeSpan.FromSeconds(10)))
                        throw new TimeoutException("Test did not release the incremental worker");
                    if (failWithOom)
                        throw new OutOfMemoryException(
                            "Controlled worker failure; not real memory pressure"
                        );
                }
                return Cache(root);
            }
        );
        try
        {
            var ticket = manager.BeginLifetime();
            manager.StartForPathForLifetime(first, ticket);
            await Ready(manager);
            await _workers.Last().WaitAsync(TimeSpan.FromSeconds(5));
            Volatile.Write(ref armed, 1);
            RaiseChanged(manager, first, "old.xlsx");
            Assert.Single(scheduled).Callback();
            var oldWorker = _workers.Last();
            Assert.True(
                entered.Wait(TimeSpan.FromSeconds(5)),
                "Actual incremental worker must reach path IO"
            );
            await Task.Run(() => manager.StopLifetime(ticket)).WaitAsync(TimeSpan.FromSeconds(2));
            CapturedDebounce? current = null;
            if (replaceOwner)
            {
                var next = manager.BeginLifetime();
                manager.StartForPathForLifetime(second, next);
                RaiseChanged(manager, second, "new.xlsx");
                current = scheduled.Last();
            }
            var schedulesBeforeRelease = scheduled.Count;
            release.Set();
            await oldWorker.WaitAsync(TimeSpan.FromSeconds(5));
            lock (Field(manager, "_stateLock")!)
            {
                if (replaceOwner)
                {
                    var pending =
                        (ConcurrentDictionary<string, byte>)Field(manager, "_pendingRebuild")!;
                    Assert.Equal(
                        new[] { Path.Combine(second, "new.xlsx") },
                        pending.Keys.ToArray()
                    );
                    Assert.Same(current, Field(manager, "_debounceTimer"));
                    Assert.Equal(TimeSpan.FromSeconds(5), current!.Delay);
                }
                else
                    AssertStopped(manager);
                Assert.Equal(schedulesBeforeRelease, scheduled.Count);
            }
        }
        finally
        {
            release.Set();
            await StopAndDrain(manager);
        }
    }

    [Fact]
    public void StoppedOomRetry_DoesNotKeepManagerAliveForOneMinute()
    {
        var stopped = CreateStoppedOomRetry(Project("oom-retention"));
        for (var i = 0; i < 5 && stopped.IsAlive; i++)
        {
            GC.Collect();
            GC.WaitForPendingFinalizers();
            GC.Collect();
        }
        Assert.False(
            stopped.IsAlive,
            "Stop must retire the real one-minute retry and release its captured manager"
        );
    }

    [MethodImpl(MethodImplOptions.NoInlining)]
    private static WeakReference CreateStoppedOomRetry(string root)
    {
        var manager = new ExcelIndexManager(
            _ =>
                throw new OutOfMemoryException(
                    "Controlled cache-path failure; not real memory pressure"
                ),
            _ => { },
            (delay, callback) => new Timer(_ => callback(), null, delay, Timeout.InfiniteTimeSpan)
        );
        typeof(ExcelIndexManager)
            .GetField("_excelsRoot", BindingFlags.Instance | BindingFlags.NonPublic)!
            .SetValue(manager, root);
        typeof(ExcelIndexManager)
            .GetMethod("BuildIndex", BindingFlags.Instance | BindingFlags.NonPublic)!
            .Invoke(manager, [CancellationToken.None, 0, root]);
        manager.Stop();
        return new WeakReference(manager);
    }

    private static void RaiseChanged(ExcelIndexManager manager, string root, string name) =>
        typeof(FileSystemWatcher)
            .GetMethod("OnChanged", BindingFlags.Instance | BindingFlags.NonPublic)!
            .Invoke(
                Field(manager, "_watcher"),
                [new FileSystemEventArgs(WatcherChangeTypes.Changed, root, name)]
            );

    private static async Task Ready(ExcelIndexManager manager)
    {
        for (var i = 0; i < 500 && !manager.IsReady; i++)
            await Task.Delay(10);
        Assert.True(manager.IsReady, "Owned scratch project must publish its actual index");
    }

    private string Project(string name)
    {
        var root = Path.Combine(_home, name, "Excels");
        Directory.CreateDirectory(Path.Combine(root, "Tables"));
        return root;
    }

    private ExcelIndexManager Manager(
        Func<string, FileSystemWatcher>? createWatcher = null,
        Func<TimeSpan, Action, IDisposable>? scheduleDebounce = null,
        Func<string, string>? indexPath = null,
        Func<TimeSpan, Action, IDisposable>? scheduleFailureRetry = null
    )
    {
        var manager = new ExcelIndexManager(
            indexPath ?? Cache,
            _ => { },
            scheduleFailureRetry ?? ((_, _) => new EmptyDisposable()),
            createWatcher,
            scheduleDebounce
        );
        manager.WorkerTasksForTest = _workers;
        return manager;
    }

    private string Cache(string root) =>
        Path.Combine(_home, Path.GetFileName(Path.GetDirectoryName(root)) + "-index.json");

    private static object? Field(ExcelIndexManager manager, string name) =>
        typeof(ExcelIndexManager)
            .GetField(name, BindingFlags.Instance | BindingFlags.NonPublic)!
            .GetValue(manager);

    private static void AssertStopped(ExcelIndexManager manager)
    {
        Assert.Null(Field(manager, "_watcher"));
        Assert.Null(Field(manager, "_debounceTimer"));
        Assert.Null(manager.ExcelsRoot);
        Assert.Null(manager.Index);
        Assert.False(manager.IsOutdated);
        Assert.Empty((ConcurrentDictionary<string, byte>)Field(manager, "_pendingRebuild")!);
    }

    private async Task StopAndDrain(ExcelIndexManager manager)
    {
        manager.Stop();
        foreach (var worker in _workers.ToArray())
        {
            try { await worker.WaitAsync(TimeSpan.FromSeconds(10)); }
            catch (OperationCanceledException) when (worker.IsCanceled) { }
        }
    }

    private sealed class OwnedWatcher(string root) : FileSystemWatcher(root, "*.xlsx")
    {
        internal bool WasDisposed { get; private set; }

        protected override void Dispose(bool disposing)
        {
            WasDisposed = true;
            base.Dispose(disposing);
        }
    }

    private sealed class CapturedDebounce(TimeSpan delay, Action callback) : IDisposable
    {
        internal TimeSpan Delay { get; } = delay;
        internal Action Callback { get; } = callback;
        internal bool WasDisposed { get; private set; }

        public void Dispose() => WasDisposed = true;
    }

    private sealed class EmptyDisposable : IDisposable
    {
        public void Dispose() { }
    }

    public void Dispose()
    {
        if (Directory.Exists(_home))
            Directory.Delete(_home, recursive: true);
    }
}
