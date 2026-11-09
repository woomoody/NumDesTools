using System.Reflection;
using Action = System.Action;
using Excel = Microsoft.Office.Interop.Excel;

namespace NumDesTools.Tests;

[CollectionDefinition("Crosslight lifetime", DisableParallelization = true)]
public sealed class CrosslightLifetimeCollection { }

[Collection("Crosslight lifetime")]
public sealed class CrosslightControllerLifetimeTests
{
    [Fact]
    public async Task DisableAndDispose_WhenNeverEnabled_DoNotCreateAnOwnerOrWindow()
    {
        using var f = new Fixture();
        Assert.True(await CrosslightController.DisableAsync());
        CrosslightController.Disable();
        Assert.True(await CrosslightOverlay.DisposeInstanceAsync());
        CrosslightOverlay.DisposeInstance();
        Assert.Empty(f.Owners);
        Assert.True(CrosslightController.IsShutdownComplete);
    }

    [Fact]
    public void Instance_WhenInactive_DoesNotCreateAnOwner()
    {
        using var f = new Fixture();
        Assert.Throws<InvalidOperationException>(() => CrosslightOverlay.Instance);
        Assert.Empty(f.Owners);
    }

    [Fact]
    public void Disable_WhenNeverEnabled_DoesNotCreateAnOwnerOrWindow()
    {
        using var f = new Fixture();
        CrosslightController.Disable();
        Assert.Empty(f.Owners);
    }

    [Fact]
    public async Task DisableBeforeInstall_InvalidatesInstallAndAllPreviouslyQueuedMacros()
    {
        using var f = new Fixture();
        CrosslightController.Enable(f.App);
        var macro = Dequeue(f.Macros);
        var stop = CrosslightController.DisableAsync();
        Assert.False(CrosslightController.IsActive);
        Assert.False(stop.IsCompleted);
        f.DrainOwners();
        Assert.True(await stop);
        var reads = f.Reads;
        macro();
        Assert.Equal(reads, f.Reads);
        Assert.Equal(0, f.Installs);
        Assert.Equal(1, f.Owners[0].ExitCalls);
        Assert.Null(CrosslightOverlay.Existing);
    }

    [Fact]
    public async Task Reenable_OldMacroAndDisplayCannotAffectTheNewGeneration()
    {
        using var f = new Fixture();
        CrosslightController.Enable(f.App);
        var macro = Dequeue(f.Macros);
        var displayed = 0;
        CrosslightOverlay.Existing!.PostDisplay(() => displayed++);
        var stop = CrosslightController.DisableAsync();
        f.DrainOwners();
        Assert.True(await stop);
        CrosslightController.Enable(f.App);
        var reads = f.Reads;
        macro();
        f.DrainOwners();
        Assert.Equal(reads, f.Reads);
        Assert.Equal(0, displayed);
        Assert.Equal(2, f.Owners.Count);
    }

    [Fact]
    public async Task FailedUnhook_DisposeDoesNotCloseOwner_AndDisableRetriesTheSameHook()
    {
        using var f = new Fixture();
        CrosslightController.Enable(f.App);
        f.DrainOwners();
        f.RefuseUnhook = true;
        var first = CrosslightController.DisableAsync();
        f.DrainOwners();
        Assert.False(await first);
        var owner = CrosslightOverlay.Existing;
        Assert.NotNull(owner);
        Assert.False(CrosslightController.IsShutdownComplete);
        Assert.Equal(0, f.Owners[0].ExitCalls);
        var dispose = CrosslightOverlay.DisposeInstanceAsync();
        f.DrainOwners();
        Assert.False(await dispose);
        Assert.Same(owner, CrosslightOverlay.Existing);
        Assert.Equal(0, f.Owners[0].ExitCalls);
        f.RefuseUnhook = false;
        var retry = CrosslightController.DisableAsync();
        f.DrainOwners();
        Assert.True(await retry);
        Assert.Equal(3, f.Removed.Count);
        Assert.All(f.Removed, h => Assert.Equal(new IntPtr(901), h));
        Assert.True(CrosslightController.IsShutdownComplete);
    }

    [Fact]
    public async Task Shutdown_CancelsDeferredReenableAndLeavesBorrowedApplicationAlone()
    {
        using var f = new Fixture();
        CrosslightController.Enable(f.App);
        f.DrainOwners();
        var stop = CrosslightController.DisableAsync();
        CrosslightController.Enable(f.App); // explicit re-enable request waits for old owner retirement
        var shutdown = CrosslightController.ShutdownAsync();
        f.DrainOwners();
        Assert.True(await stop);
        Assert.True(await shutdown);
        // Continuation may only enqueue a generation-guarded macro, never touch COM itself.
        await Task.Yield();
        var reads = f.Reads;
        while (f.Macros.Count > 0)
            Dequeue(f.Macros)();
        CrosslightController.Enable(f.App);
        Assert.False(CrosslightController.IsActive);
        Assert.Single(f.Owners);
        Assert.Equal(reads, f.Reads);
        Assert.Empty(f.Events.Values.SelectMany(v => v));
        Assert.True(CrosslightController.IsShutdownComplete);
    }

    [Fact]
    public async Task FailedEventRemoval_IsRetainedAndRetriedBeforeNewAttachments()
    {
        using var f = new Fixture();
        CrosslightController.Enable(f.App);
        f.DrainOwners();
        f.RefuseEvent = "SheetSelectionChange";
        var stop = CrosslightController.DisableAsync();
        f.DrainOwners();
        Assert.False(await stop);
        Assert.Single(f.Events["SheetSelectionChange"]);
        CrosslightController.Enable(f.App);
        Assert.False(CrosslightController.IsActive);
        Assert.Single(f.Events["SheetSelectionChange"]);
        f.RefuseEvent = null;
        CrosslightController.Enable(f.App);
        Assert.True(CrosslightController.IsActive);
        Assert.All(f.Events.Values, v => Assert.Single(v));
    }

    [Fact]
    public void ResumeDelay_QueueFailureIsContainedAndDoesNotEscapeTimerCallback()
    {
        using var f = new Fixture();
        CrosslightController.Enable(f.App);
        var flags = BindingFlags.NonPublic | BindingFlags.Static;
        var generation = (int)
            typeof(CrosslightController).GetField("_activationGeneration", flags)!.GetValue(null)!;
        var resumeGeneration = (int)
            typeof(CrosslightController).GetField("_resumeGen", flags)!.GetValue(null)!;
        var resume = (Action)
            typeof(CrosslightController)
                .GetMethod("CreateResumeAction", flags)!
                .Invoke(null, [generation, resumeGeneration])!;
        CrosslightController.MacroQueue = _ =>
            throw new InvalidOperationException("injected macro queue refusal");
        Assert.Null(Record.Exception(resume));
    }

    [Fact]
    public async Task OwnerExit_ExceptionIsFalseAndCanRetryWithoutLosingOwner()
    {
        var owner = new CrosslightWinEventLifetimeTests.ManualOwner { ThrowExit = true };
        var overlay = new CrosslightOverlay(owner, _ => IntPtr.Zero, _ => true);
        var first = overlay.ExitAsync();
        owner.Drain();
        Assert.True(first.IsCompletedSuccessfully);
        Assert.False(await first);
        owner.ThrowExit = false;
        var retry = overlay.ExitAsync();
        owner.Drain();
        Assert.True(await retry);
        Assert.Equal(2, owner.ExitCalls);
    }

    [Fact]
    public void PostedOwnerAction_ExceptionCannotEscapeIntoTheUiMessagePump()
    {
        var owner = new CrosslightWinEventLifetimeTests.ManualOwner();
        var overlay = new CrosslightOverlay(owner, _ => IntPtr.Zero, _ => true);
        Assert.True(
            overlay.TryPost(() => throw new InvalidOperationException("injected UI action failure"))
        );
        Assert.Null(Record.Exception(owner.Drain));
    }

    [Fact]
    public async Task OldResumeAndEventDelegates_CannotUnlockOrQueueWorkForTheNewGeneration()
    {
        using var f = new Fixture();
        CrosslightController.Enable(f.App);
        var oldSelection =
            (Microsoft.Office.Interop.Excel.AppEvents_SheetSelectionChangeEventHandler)
                f.Events["SheetSelectionChange"][0];
        var oldActivate = (Microsoft.Office.Interop.Excel.AppEvents_WindowActivateEventHandler)
            f.Events["WindowActivate"][0];
        var oldClose = (Microsoft.Office.Interop.Excel.AppEvents_WorkbookBeforeCloseEventHandler)
            f.Events["WorkbookBeforeClose"][0];
        var flags = BindingFlags.Static | BindingFlags.NonPublic;
        var generation = (int)
            typeof(CrosslightController).GetField("_activationGeneration", flags)!.GetValue(null)!;
        var resumeGeneration = (int)
            typeof(CrosslightController).GetField("_resumeGen", flags)!.GetValue(null)!;
        var oldResume = (Action)
            typeof(CrosslightController)
                .GetMethod("CreateResumeAction", flags)!
                .Invoke(null, [generation, resumeGeneration])!;
        var stopped = CrosslightController.DisableAsync();
        f.DrainOwners();
        Assert.True(await stopped);
        CrosslightController.Enable(f.App);
        CrosslightController.SetEditing(true);
        var reads = f.Reads;
        var macros = f.Macros.Count;
        oldResume();
        oldSelection(null!, null!);
        oldActivate(null!, null!);
        var cancel = true;
        oldClose(null!, ref cancel);
        Assert.True(cancel);
        Assert.True(CrosslightController.IsEditing());
        Assert.Equal(reads, f.Reads);
        Assert.Equal(macros, f.Macros.Count);
    }

    [Fact]
    public async Task EnableWhileRetiring_WaitsThenQueuesExcelThreadInitialization()
    {
        using var f = new Fixture();
        CrosslightController.Enable(f.App);
        f.DrainOwners();
        while (f.Macros.TryDequeue(out _)) { }
        var queued = new TaskCompletionSource<bool>(
            TaskCreationOptions.RunContinuationsAsynchronously
        );
        CrosslightController.MacroQueue = work =>
        {
            f.Macros.Enqueue(work);
            queued.TrySetResult(true);
        };
        var stopped = CrosslightController.DisableAsync();
        CrosslightController.Enable(f.App);
        Assert.False(CrosslightController.IsActive);
        Assert.Single(f.Owners);
        var reads = f.Reads;
        f.DrainOwners();
        Assert.True(await stopped);
        await queued.Task.WaitAsync(TimeSpan.FromSeconds(3));
        Assert.Equal(reads, f.Reads); // deferred completion does not use COM on its worker
        Dequeue(f.Macros)();
        Assert.True(CrosslightController.IsActive);
        Assert.Equal(2, f.Owners.Count);
    }

    [Fact]
    public async Task RepeatedEnableDisable_RetiresEachOwnerWithoutDuplicateListeners()
    {
        using var f = new Fixture();
        for (var cycle = 0; cycle < 12; cycle++)
        {
            CrosslightController.Enable(f.App);
            CrosslightController.Enable(f.App);
            Assert.All(f.Events.Values, handlers => Assert.Single(handlers));
            f.DrainOwners();
            var stopped = CrosslightController.DisableAsync();
            f.DrainOwners();
            Assert.True(await stopped);
            Assert.True(CrosslightController.IsShutdownComplete);
            Assert.Empty(f.Events.Values.SelectMany(v => v));
        }
        Assert.Equal(12, f.Installs);
        Assert.Equal(12, f.Removed.Count);
        Assert.All(f.Owners, owner => Assert.Equal(1, owner.ExitCalls));
    }

    [Fact]
    public async Task DisableReenable_PreservesExplicitPauseUntilResume()
    {
        using var f = new Fixture();
        CrosslightController.Enable(f.App);
        CrosslightController.Pause();
        var stopped = CrosslightController.DisableAsync();
        f.DrainOwners();
        Assert.True(await stopped);
        CrosslightController.Enable(f.App);
        Assert.True(CrosslightController.ShouldSuppressMacro());
        CrosslightController.Resume();
        Assert.False(CrosslightController.ShouldSuppressMacro());
    }

    [Fact]
    public async Task Overlay_WithAlreadyTerminatedOwner_CanRetireWithoutAnotherDispatch()
    {
        using var owner = new CrosslightWinEventLifetimeTests.AutonomousStaOwner();
        var overlay = new CrosslightOverlay(
            owner,
            _ => new IntPtr(62),
            _ => throw new InvalidOperationException("No cross-thread unhook")
        );
        overlay.Bind(-1, _ => IntPtr.Zero, _ => true, (_, _, _, _, _, _, _) => { });
        Assert.True(await owner.EndAutonomouslyAsync().WaitAsync(TimeSpan.FromSeconds(3)));
        Assert.True(await overlay.RetireAsync().WaitAsync(TimeSpan.FromSeconds(3)));
        Assert.Contains("sta-exited=True", overlay.LifetimeStatus);
        Assert.Contains("CallbackRooted = False", overlay.LifetimeStatus);
        Assert.Equal(0, owner.ExitCalls);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task Stop_ReleasesSelectedRangeWhileQueuedMacroDelegatesStayAlive(bool terminal)
    {
        using var f = new Fixture();
        CrosslightController.Enable(f.App);
        CrosslightController.Resume();
        var target = QueueBorrowedRange(f);
        Assert.NotEmpty(f.Macros);
        var stopped = terminal
            ? CrosslightController.ShutdownAsync()
            : CrosslightController.DisableAsync();
        f.DrainOwners();
        Assert.True(await stopped);
        ForceCollection();
        Assert.False(
            target.IsAlive,
            "Stopped Range must not stay rooted by an Excel-DNA queue delegate."
        );
        var reads = f.Reads;
        foreach (var macro in f.Macros.ToArray())
            macro();
        Assert.Equal(reads, f.Reads);
        GC.KeepAlive(f.Macros);
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public async Task Stop_ReleasesDeferredApplicationBeforeRetirementOrQueueDrains(
        bool queuedBeforeStop,
        bool terminal
    )
    {
        using var f = new Fixture();
        CrosslightController.Enable(f.App);
        f.DrainOwners();
        while (f.Macros.TryDequeue(out _)) { }
        var queued = new TaskCompletionSource<bool>(
            TaskCreationOptions.RunContinuationsAsynchronously
        );
        CrosslightController.MacroQueue = macro =>
        {
            f.Macros.Enqueue(macro);
            queued.TrySetResult(true);
        };
        var firstStop = CrosslightController.DisableAsync();
        var app = QueueBorrowedReenable();
        if (queuedBeforeStop)
        {
            f.DrainOwners();
            Assert.True(await firstStop);
            await queued.Task.WaitAsync(TimeSpan.FromSeconds(3));
        }
        var shutdown = terminal
            ? CrosslightController.ShutdownAsync()
            : CrosslightController.DisableAsync();
        ForceCollection();
        Assert.False(
            app.IsAlive,
            "Shutdown must clear the deferred borrowed App even while its wait/queue delegate survives."
        );
        f.DrainOwners();
        Assert.True(await shutdown.WaitAsync(TimeSpan.FromSeconds(3)));
        foreach (var macro in f.Macros.ToArray())
            macro();
        Assert.False(CrosslightController.IsActive);
        GC.KeepAlive(f.Macros);
        GC.KeepAlive(firstStop);
    }

    [Fact]
    public async Task Enable_WhenEventAddReentersDisable_DoesNotPublishAnOwnerOrBecomeActive()
    {
        using var f = new Fixture();
        Task<bool>? nestedStop = null;
        f.OnAdd = () =>
        {
            f.OnAdd = null;
            nestedStop = CrosslightController.DisableAsync();
        };
        CrosslightController.Enable(f.App);
        Assert.NotNull(nestedStop);
        Assert.False(await nestedStop); // The in-flight Add could not yet be detached by that call.
        Assert.False(
            CrosslightController.IsActive,
            "Attach(false) must veto publication after reentrant Stop."
        );
        Assert.Empty(f.Owners);
        Assert.Empty(f.Events.Values.SelectMany(value => value));
        Assert.True(CrosslightController.IsShutdownComplete);
        CrosslightController.Enable(f.App);
        Assert.True(CrosslightController.IsActive); // Ordinary cancellation remains restartable.
        Assert.Single(f.Owners);
        Assert.All(f.Events.Values, value => Assert.Single(value));
    }

    [System.Runtime.CompilerServices.MethodImpl(
        System.Runtime.CompilerServices.MethodImplOptions.NoInlining
    )]
    private static WeakReference QueueBorrowedReenable()
    {
        var app = DispatchProxy.Create<Excel.Application, AppProxy>();
        ((AppProxy)(object)app).Handler = (_, _) =>
            throw new InvalidOperationException("Cancelled deferred App was read");
        CrosslightController.Enable(app);
        return new WeakReference(app);
    }

    [System.Runtime.CompilerServices.MethodImpl(
        System.Runtime.CompilerServices.MethodImplOptions.NoInlining
    )]
    private static WeakReference QueueBorrowedRange(Fixture fixture)
    {
        var target = DispatchProxy.Create<Excel.Range, AppProxy>();
        ((AppProxy)(object)target).Handler = (_, _) =>
            throw new InvalidOperationException("Stopped range was read");
        var selection = (Excel.AppEvents_SheetSelectionChangeEventHandler)
            fixture.Events["SheetSelectionChange"][0];
        selection(null!, target);
        return new WeakReference(target);
    }

    private static void ForceCollection()
    {
        for (var i = 0; i < 3; i++)
        {
            GC.Collect();
            GC.WaitForPendingFinalizers();
            GC.Collect();
        }
    }

    [Theory]
    [InlineData("zero")]
    [InlineData("throw")]
    [InlineData("handle")]
    public async Task CancelledStartup_ProductionOwnerSelfDrainsAndCanRetireAfterItHasEnded(
        string installation
    )
    {
        var installs = 0;
        var overlay = new CrosslightOverlay(
            null!, // Controlled hook adapter only; RunStaOwner itself is the production no-window branch.
            _ =>
            {
                installs++;
                return installation switch
                {
                    "zero" => IntPtr.Zero,
                    "throw" => throw new InvalidOperationException("injected install failure"),
                    _ => new IntPtr(63),
                };
            },
            _ => throw new InvalidOperationException("No cross-thread unhook")
        );
        var flags = BindingFlags.Instance | BindingFlags.NonPublic;
        overlay.Bind(-1, _ => IntPtr.Zero, _ => true, (_, _, _, _, _, _, _) => { });
        typeof(CrosslightOverlay).GetField("_disposeRequested", flags)!.SetValue(overlay, true);
        var exited =
            (TaskCompletionSource<bool>)
                typeof(CrosslightOverlay).GetField("_staExited", flags)!.GetValue(overlay)!;
        var thread = new Thread(() =>
            typeof(CrosslightOverlay).GetMethod("RunStaOwner", flags)!.Invoke(overlay, null)
        )
        {
            IsBackground = true,
            Name = "Crosslight-production-cancelled-startup-no-UI",
        };
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        try
        {
            Assert.True(await exited.Task.WaitAsync(TimeSpan.FromSeconds(3)));
            Assert.Equal(1, installs);
            Assert.True(await overlay.RetireAsync().WaitAsync(TimeSpan.FromSeconds(3)));
            Assert.Contains("sta-exited=True", overlay.LifetimeStatus);
            Assert.Contains("CallbackRooted = False", overlay.LifetimeStatus);
        }
        finally
        {
            Assert.True(thread.Join(TimeSpan.FromSeconds(3)));
        }
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void WorkbookBeforeClose_KnownCancellationPreservesTheLiveOwner(bool alreadyCancelled)
    {
        using var f = new Fixture();
        var books = DispatchProxy.Create<Excel.Workbooks, AppProxy>();
        ((AppProxy)(object)books).Handler = (method, _) => method.Name == "get_Count" ? 1 : null;
        var proxy = (AppProxy)(object)f.App;
        var original = proxy.Handler;
        proxy.Handler = (method, args) =>
        {
            if (method.Name == "get_Workbooks")
            {
                f.Reads++;
                return books;
            }
            return original(method, args);
        };
        CrosslightController.Enable(f.App);
        f.DrainOwners();
        (
            typeof(CrosslightController)
                .GetField("_refreshTimer", BindingFlags.Static | BindingFlags.NonPublic)!
                .GetValue(null) as System.Timers.Timer
        )?.Stop();
        var reads = f.Reads;
        var generation = typeof(CrosslightController)
            .GetField("_activationGeneration", BindingFlags.Static | BindingFlags.NonPublic)!
            .GetValue(null);
        var pending = (System.Collections.Concurrent.ConcurrentQueue<Action>)
            typeof(ControlledStaOwner)
                .GetField("_pending", BindingFlags.Instance | BindingFlags.NonPublic)!
                .GetValue(f.Owners.Single())!;
        var queued = pending.Count;
        var callback = (Excel.AppEvents_WorkbookBeforeCloseEventHandler)
            f.Events["WorkbookBeforeClose"].Single();
        var cancel = alreadyCancelled;
        callback(null!, ref cancel);
        Assert.Equal(alreadyCancelled, cancel);
        Assert.True(CrosslightController.IsActive);
        Assert.Equal(reads, f.Reads);
        Assert.Equal(
            generation,
            typeof(CrosslightController)
                .GetField("_activationGeneration", BindingFlags.Static | BindingFlags.NonPublic)!
                .GetValue(null)
        );
        // This handler only hides bands; it never disables the controller or reads COM.
        Assert.Equal(alreadyCancelled ? queued : queued + 1, pending.Count);
    }

    private static Action Dequeue(System.Collections.Concurrent.ConcurrentQueue<Action> queue)
    {
        Assert.True(queue.TryDequeue(out var work));
        return work;
    }

    private sealed class Fixture : IDisposable
    {
        private readonly Func<CrosslightOverlay> _factory = CrosslightOverlay.Create;
        private readonly Action<Action> _queue = CrosslightController.MacroQueue;
        internal readonly System.Collections.Concurrent.ConcurrentQueue<Action> Macros = new();
        internal readonly List<ControlledStaOwner> Owners = [];
        internal readonly Dictionary<string, List<Delegate>> Events = new();
        internal readonly List<IntPtr> Removed = [];
        internal bool RefuseUnhook;
        internal string? RefuseEvent;
        internal Action? OnAdd;
        internal int Installs;
        internal int Reads;
        internal Excel.Application App;

        internal Fixture()
        {
            Assert.True(CrosslightController.ResetForLoad());
            App = DispatchProxy.Create<Excel.Application, AppProxy>();
            ((AppProxy)(object)App).Handler = (method, args) =>
            {
                var name = method.Name;
                if (name.StartsWith("add_", StringComparison.Ordinal))
                {
                    var key = name[4..];
                    if (!Events.ContainsKey(key))
                        Events[key] = [];
                    Events[key].Add((Delegate)args![0]!);
                    OnAdd?.Invoke();
                    return null;
                }
                if (name.StartsWith("remove_", StringComparison.Ordinal))
                {
                    var key = name[7..];
                    if (key == RefuseEvent)
                        throw new InvalidOperationException("injected event removal refusal");
                    Events[key].Remove((Delegate)args![0]!);
                    return null;
                }
                Reads++;
                return name switch
                {
                    "get_Hwnd" => 0,
                    "get_CutCopyMode" => (Excel.XlCutCopyMode)0,
                    _ => null,
                };
            };
            CrosslightController.MacroQueue = work => Macros.Enqueue(work);
            CrosslightOverlay.Create = () =>
            {
                var owner = new ControlledStaOwner();
                Owners.Add(owner);
                return new CrosslightOverlay(
                    owner,
                    _ =>
                    {
                        Installs++;
                        return new IntPtr(900 + Owners.Count);
                    },
                    h =>
                    {
                        Removed.Add(h);
                        return !RefuseUnhook;
                    }
                );
            };
        }

        internal void DrainOwners()
        {
            foreach (var owner in Owners.ToArray())
                owner.Drain();
        }

        public void Dispose()
        {
            RefuseUnhook = false;
            RefuseEvent = null;
            var stopped = CrosslightController.ShutdownAsync();
            DrainOwners();
            Assert.True(stopped.Wait(TimeSpan.FromSeconds(3)));
            Assert.True(stopped.GetAwaiter().GetResult());
            foreach (var owner in Owners)
                owner.Dispose();
            CrosslightOverlay.Create = _factory;
            CrosslightController.MacroQueue = _queue;
            Assert.True(CrosslightController.ResetForLoad());
        }
    }

    private sealed class ControlledStaOwner : ICrosslightStaOwner, IDisposable
    {
        private readonly CrosslightWinEventLifetimeTests.StaOwner _sta = new();
        private readonly System.Collections.Concurrent.ConcurrentQueue<Action> _pending = new();
        private volatile bool _exiting;
        internal int ExitCalls;

        public bool TryPost(Action action)
        {
            if (_exiting)
                return false;
            _pending.Enqueue(action);
            return true;
        }

        internal void Drain()
        {
            if (_pending.IsEmpty)
                return;
            using var done = new ManualResetEventSlim();
            Assert.True(
                _sta.TryPost(() =>
                {
                    try
                    {
                        while (_pending.TryDequeue(out var action))
                            action();
                    }
                    finally
                    {
                        done.Set();
                    }
                })
            );
            Assert.True(done.Wait(TimeSpan.FromSeconds(3)));
        }

        public Task<bool> ExitAsync()
        {
            _exiting = true;
            ExitCalls++;
            return _sta.ExitAsync();
        }

        public void Dispose() => _sta.Dispose();
    }

    public class AppProxy : DispatchProxy
    {
        internal Func<MethodInfo, object?[]?, object?> Handler = null!;

        protected override object? Invoke(MethodInfo? method, object?[]? args) =>
            Handler(method!, args);
    }
}
