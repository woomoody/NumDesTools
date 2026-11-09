using System.Reflection;
using Action = System.Action;

namespace NumDesTools.Tests;

public sealed class NumDesCtpLifetimeStateTests
{
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void OrdinaryClear_RetiresWorkButKeepsTheSessionOpen(bool wpf)
    {
        var state = new NumDesCtpLifetimeState();
        var epoch = state.Capture();
        var request = state.BeginCreation(wpf, "pane");
        Assert.True(state.IsCurrent(request));
        state.Invalidate();
        Assert.False(state.IsCurrent(epoch));
        Assert.False(state.IsCurrent(request));
        var replacement = state.BeginCreation(wpf, "pane");
        Assert.NotNull(replacement);
        state.Complete(request);
        Assert.True(state.IsCurrent(replacement));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Shutdown_RequiresExplicitInitializeAndNeverRevivesAnOldTicket(bool wpf)
    {
        var state = new NumDesCtpLifetimeState();
        var epoch = state.Capture();
        var request = state.BeginCreation(wpf, "pane");
        state.Shutdown();
        state.Invalidate();
        Assert.Null(state.Capture());
        Assert.Null(state.BeginCreation(wpf, "pane"));
        Assert.False(state.IsCurrent(request));
        state.Initialize();
        Assert.NotNull(state.Capture());
        Assert.False(state.IsCurrent(epoch));
        var next = state.BeginCreation(wpf, "pane");
        Assert.True(state.IsCurrent(next));
        state.Complete(request);
        Assert.True(state.IsCurrent(next));
        state.Initialize();
        Assert.True(state.IsCurrent(next));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void NameCancellation_DoesNotCancelOtherNamesOrTheReplacement(bool wpf)
    {
        var state = new NumDesCtpLifetimeState();
        var old = state.BeginCreation(wpf, "same");
        var other = state.BeginCreation(wpf, "other");
        Assert.Null(state.BeginCreation(wpf, "same"));
        state.CancelCreation(wpf, "same");
        var replacement = state.BeginCreation(wpf, "same");
        Assert.False(state.IsCurrent(old));
        state.Complete(old);
        Assert.True(state.IsCurrent(other));
        Assert.True(state.IsCurrent(replacement));
        state.Complete(replacement);
        Assert.False(state.IsCurrent(replacement));
    }

    [Fact]
    public void PaneKinds_DoNotCancelEachOtherForTheSameName()
    {
        var state = new NumDesCtpLifetimeState();
        var wf = state.BeginCreation(false, "same");
        var wpf = state.BeginCreation(true, "same");
        state.CancelCreation(false, "same");
        Assert.False(state.IsCurrent(wf));
        Assert.True(state.IsCurrent(wpf));
    }
}

public sealed class NumDesCtpDeferredActionTests
{
    [Fact]
    public async Task Cancel_CompletesAnOutstandingDelayWithoutWaitingForItsTimer()
    {
        var never = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var queued = 0;
        var failures = new List<Exception>();
        var work = new NumDesCtpDeferredAction(() => true, () => true, () => { }, failures.Add);
        var pending = work.QueueAfterAsync(() => never.Task, _ => queued++);
        work.Cancel();
        await pending.WaitAsync(TimeSpan.FromSeconds(1));
        Assert.Equal(0, queued);
        Assert.Empty(failures);
    }

    [Fact]
    public async Task CancelDuringVisibilityRead_DoesNotApplyTheRetiredConfirmation()
    {
        var macros = new Queue<Action>();
        var mutations = 0;
        NumDesCtpDeferredAction? work = null;
        work = new(
            () => true,
            () =>
            {
                work!.Cancel();
                return true;
            },
            () => mutations++,
            ex => throw new InvalidOperationException("Unexpected callback failure", ex)
        );
        await work.QueueAfterAsync(() => Task.CompletedTask, macros.Enqueue);
        Assert.Single(macros)();
        Assert.Equal(0, mutations);
    }

    [Fact]
    public async Task FinalMacro_RechecksVisibilityAndDoesNotReadItFromTheDelayWorker()
    {
        var macros = new Queue<Action>();
        var visible = false;
        var reads = 0;
        var mutations = 0;
        var failures = new List<Exception>();
        var work = new NumDesCtpDeferredAction(
            () => true,
            () =>
            {
                reads++;
                return !visible;
            },
            () => mutations++,
            failures.Add
        );
        await work.QueueAfterAsync(() => Task.CompletedTask, macros.Enqueue);
        Assert.Equal(0, reads);
        visible = true;
        Assert.Single(macros)();
        Assert.Equal(1, reads);
        Assert.Equal(0, mutations);
        Assert.Empty(failures);
    }

    [Fact]
    public async Task RetiredOwner_IsNotDereferencedByTheMacro()
    {
        var macros = new Queue<Action>();
        var current = true;
        var reads = 0;
        var mutations = 0;
        var work = new NumDesCtpDeferredAction(
            () => current,
            () =>
            {
                reads++;
                return true;
            },
            () => mutations++,
            _ => { }
        );
        await work.QueueAfterAsync(() => Task.CompletedTask, macros.Enqueue);
        current = false;
        Assert.Single(macros)();
        Assert.Equal(0, reads);
        Assert.Equal(0, mutations);
    }

    [Fact]
    public async Task ValidClose_IsSingleUseEvenIfTheQueueInvokesItTwice()
    {
        var macros = new Queue<Action>();
        var mutations = 0;
        var failures = new List<Exception>();
        var work = new NumDesCtpDeferredAction(
            () => true,
            () => true,
            () => mutations++,
            failures.Add
        );
        await work.QueueAfterAsync(() => Task.CompletedTask, macros.Enqueue);
        var macro = Assert.Single(macros);
        macro();
        macro();
        Assert.Equal(1, mutations);
        Assert.Empty(failures);
    }

    [Fact]
    public async Task QueueAndVisibilityFailures_AreReportedWithoutApplyingTheClose()
    {
        var failures = new List<Exception>();
        var mutations = 0;
        var refused = new InvalidOperationException("queue refused");
        var work = new NumDesCtpDeferredAction(
            () => true,
            () => true,
            () => mutations++,
            failures.Add
        );
        await work.QueueAfterAsync(() => Task.CompletedTask, _ => throw refused);
        Assert.Same(refused, Assert.Single(failures));
        var macros = new Queue<Action>();
        failures.Clear();
        var inaccessible = new InvalidOperationException("pane inaccessible");
        work = new(() => true, () => throw inaccessible, () => mutations++, failures.Add);
        await work.QueueAfterAsync(() => Task.CompletedTask, macros.Enqueue);
        Assert.Single(macros)();
        Assert.Same(inaccessible, Assert.Single(failures));
        Assert.Equal(0, mutations);
    }

    [Fact]
    public void Cancel_DropsTheCapturedOwnerEvenWhenTheMacroQueueNeverDrains()
    {
        var (work, owner) = CreateCancelledOwner();
        for (var i = 0; i < 3; i++)
        {
            GC.Collect();
            GC.WaitForPendingFinalizers();
            GC.Collect();
        }
        Assert.False(owner.IsAlive);
        GC.KeepAlive(work);
    }

    [System.Runtime.CompilerServices.MethodImpl(
        System.Runtime.CompilerServices.MethodImplOptions.NoInlining
    )]
    private static (NumDesCtpDeferredAction Work, WeakReference Owner) CreateCancelledOwner()
    {
        var owner = new object();
        var weak = new WeakReference(owner);
        var work = new NumDesCtpDeferredAction(
            () => owner != null,
            () => owner != null,
            () => GC.KeepAlive(owner),
            _ => { }
        );
        work.Cancel();
        return (work, weak);
    }
}

public sealed class NumDesCtpOwnershipHelperTests
{
    [Fact]
    public void Reservations_UseReferenceIdentityAndCannotBeReleasedByAnOldLease()
    {
        var state = new NumDesCtpContentReservations();
        var content = new string('x', 1);
        var equalButDifferent = new string('x', 1);
        var first = state.Reserve(content);
        Assert.True(state.IsReserved(content));
        Assert.False(state.IsReserved(equalButDifferent));
        Assert.Throws<InvalidOperationException>(() => state.Reserve(content));
        using var independent = state.Reserve(equalButDifferent);
        first.Dispose();
        var replacement = state.Reserve(content);
        first.Dispose();
        Assert.True(state.IsReserved(content));
        replacement.Dispose();
        Assert.False(state.IsReserved(content));
        Assert.True(state.IsReserved(equalButDifferent));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Cleanup_RetainsTheFailedOriginalPhaseWithoutRepeatingTheSuccessfulPhase(
        bool paneFails
    )
    {
        var pane = new object();
        var host = new object();
        var owner = new NumDesCtpCleanupOwner<object, object>(true, "exact-name", pane, host);
        var failure = new InvalidOperationException("original phase failure");
        var deletes = 0;
        var disposals = 0;
        System.Action<object> delete = value =>
        {
            Assert.Same(pane, value);
            deletes++;
            if (paneFails)
                throw failure;
        };
        System.Action<object> dispose = value =>
        {
            Assert.Same(host, value);
            disposals++;
            if (!paneFails)
                throw failure;
        };
        for (var i = 0; i < 2; i++)
        {
            Assert.Same(
                failure,
                Assert.Single(
                    Assert
                        .Throws<AggregateException>(() => owner.Attempt(delete, dispose))
                        .InnerExceptions
                )
            );
            Assert.False(owner.IsComplete);
            Assert.Equal("exact-name", owner.Name);
            Assert.True(owner.Wpf);
        }
        Assert.Equal(paneFails ? 2 : 1, deletes);
        Assert.Equal(paneFails ? 1 : 2, disposals);
        Assert.Same(paneFails ? pane : null, owner.Pane);
        Assert.Same(paneFails ? null : host, owner.Host);
        owner.Attempt(value => Assert.Same(pane, value), value => Assert.Same(host, value));
        Assert.True(owner.IsComplete);
        owner.Attempt(
            _ => throw new Exception("already deleted"),
            _ => throw new Exception("already disposed")
        );
    }

    [Fact]
    public void Cleanup_AttemptsBothPhasesAndPreservesBothOriginalExceptions()
    {
        var owner = new NumDesCtpCleanupOwner<object, object>(false, "both", new(), new());
        var nativeFailure = new InvalidOperationException("native");
        var hostFailure = new InvalidOperationException("host");
        var failure = Assert.Throws<AggregateException>(() =>
            owner.Attempt(_ => throw nativeFailure, _ => throw hostFailure)
        );
        Assert.Equal(new Exception[] { nativeFailure, hostFailure }, failure.InnerExceptions);
        Assert.NotNull(owner.Pane);
        Assert.NotNull(owner.Host);
        Assert.False(owner.IsComplete);
    }

    [Fact]
    public void Cleanup_ReentryRefusesRecursiveNativeDeletionAndRetainsTheOuterOwner()
    {
        var owner = new NumDesCtpCleanupOwner<object, object>(true, "busy", new(), new());
        var deletes = 0;
        var hosts = 0;
        owner.Attempt(
            _ =>
            {
                deletes++;
                Assert.Throws<InvalidOperationException>(() =>
                    owner.Attempt(_ => deletes++, _ => hosts++)
                );
                Assert.False(owner.IsComplete);
            },
            _ => hosts++
        );
        Assert.Equal(1, deletes);
        Assert.Equal(1, hosts);
        Assert.True(owner.IsComplete);
    }

    [Fact]
    public void ReleasedReservation_DoesNotKeepItsContentAlive()
    {
        var (state, lease, weak) = CreateReleasedReservation();
        for (var i = 0; i < 3; i++)
        {
            GC.Collect();
            GC.WaitForPendingFinalizers();
            GC.Collect();
        }
        Assert.False(weak.IsAlive);
        GC.KeepAlive(state);
        GC.KeepAlive(lease);
    }

    [System.Runtime.CompilerServices.MethodImpl(
        System.Runtime.CompilerServices.MethodImplOptions.NoInlining
    )]
    private static (
        NumDesCtpContentReservations,
        IDisposable,
        WeakReference
    ) CreateReleasedReservation()
    {
        var state = new NumDesCtpContentReservations();
        var content = new object();
        var weak = new WeakReference(content);
        var lease = state.Reserve(content);
        lease.Dispose();
        return (state, lease, weak);
    }
}

// The boundary doubles are compiled only by the isolated source-linked harness.
// They never load Excel, WinForms, WPF, add-in configuration or the user logger.
#if CTP_LIFETIME_SOURCE_HARNESS
public sealed class NumDesCtpSourceLifetimeTests
{
    // DisposeAll was the actual unload call before the Shutdown contract existed.
    // Falling back to that path keeps this a behavior RED on the old source.
    private static void StopSession() =>
        (
            typeof(NumDesCTP).GetMethod("Shutdown") ?? typeof(NumDesCTP).GetMethod("DisposeAll")
        )!.Invoke(null, null);

    private static void InitializeSession() =>
        typeof(NumDesCTP).GetMethod("Initialize")?.Invoke(null, null);

    [Fact]
    public void Shutdown_RejectsAndDestroysUnadoptedWpfContent()
    {
        NumDesCTP.DisposeAll();
        CtpHarness.Reset();
        var content = new System.Windows.Controls.UserControl();
        try
        {
            StopSession();
            var result = NumDesCTP.ShowCTP(200, "stopped", true, "content", content, default);
            Assert.Empty(CtpHarness.Created);
            Assert.Null(result);
            Assert.Equal(1, content.Destroyed);
        }
        finally
        {
            NumDesCTP.DisposeAll();
            InitializeSession();
            CtpHarness.Reset();
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ReentrantClearDuringFactory_DestroysTheUnpublishedCandidate(bool wpf)
    {
        InitializeSession();
        NumDesCTP.DisposeAll();
        CtpHarness.Reset();
        var content = new System.Windows.Controls.UserControl();
        try
        {
            CtpHarness.OnCreate = NumDesCTP.DisposeAll;
            NumDesCTP.ShowCTP(200, "reentrant", wpf, "content", content, default);
            CtpHarness.Drain();
            var candidate = Assert.Single(CtpHarness.Created);
            Assert.Equal(1, candidate.Deletes);
            Assert.True(((SelfControl)candidate.Host).IsDisposed);
            if (wpf)
            {
                Assert.False(NumDesCTP.TryGetCTP("reentrant", out _));
                Assert.Equal(1, content.Destroyed);
            }
        }
        finally
        {
            CtpHarness.OnCreate = null;
            NumDesCTP.DisposeAll();
            CtpHarness.Reset();
        }
    }

    [Fact]
    public void QueueFailure_DoesNotPoisonTheNameReservation()
    {
        InitializeSession();
        NumDesCTP.DisposeAll();
        CtpHarness.Reset();
        try
        {
            var failure = new InvalidOperationException("queue refused");
            CtpHarness.QueueFailure = failure;
            Assert.Same(
                failure,
                Assert.Throws<InvalidOperationException>(() =>
                    NumDesCTP.ShowCTP(200, "retry-queue", false, "unused", null, default)
                )
            );
            CtpHarness.QueueFailure = null;
            NumDesCTP.ShowCTP(300, "retry-queue", false, "unused", null, default);
            CtpHarness.Drain();
            Assert.Equal(300, Assert.Single(CtpHarness.Created).Width);
        }
        finally
        {
            CtpHarness.QueueFailure = null;
            NumDesCTP.DisposeAll();
            CtpHarness.Reset();
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void FailedPaneDelete_IsReportedAndRetriedWithoutLeakingAnyOwnedHost(bool wpf)
    {
        InitializeSession();
        NumDesCTP.DisposeAll();
        CtpHarness.Reset();
        try
        {
            NumDesCTP.ShowCTP(200, "delete-fails", wpf, "content", new(), default);
            NumDesCTP.ShowCTP(200, "delete-ok", wpf, "content", new(), default);
            CtpHarness.Drain();
            var failed = CtpHarness.Created[0];
            var other = CtpHarness.Created[1];
            failed.DeleteFailure = new InvalidOperationException("native Delete refused");
            Assert.Throws<AggregateException>(NumDesCTP.DisposeAll);
            Assert.All(CtpHarness.Created, p => Assert.True(((SelfControl)p.Host).IsDisposed));
            Assert.Contains(CtpHarness.Logs, line => line.Contains("native Delete refused"));
            failed.DeleteFailure = null;
            NumDesCTP.DisposeAll();
            Assert.Equal(1, failed.Deletes);
            Assert.Equal(1, other.Deletes);
        }
        finally
        {
            foreach (var pane in CtpHarness.Created)
                pane.DeleteFailure = null;
            NumDesCTP.DisposeAll();
            CtpHarness.Reset();
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void NamedDeleteFailure_RetriesTheExactOriginalOwnerUntilItSucceeds(bool wpf)
    {
        InitializeSession();
        NumDesCTP.DisposeAll();
        CtpHarness.Reset();
        try
        {
            NumDesCTP.ShowCTP(200, "named-retry", wpf, "content", new(), default);
            CtpHarness.Drain();
            var pane = Assert.Single(CtpHarness.Created);
            var refusal = new InvalidOperationException("original native refusal");
            pane.DeleteFailure = refusal;
            Assert.Contains(
                refusal,
                Assert
                    .Throws<AggregateException>(() => NumDesCTP.DeleteCTP(wpf, "named-retry"))
                    .Flatten()
                    .InnerExceptions
            );
            Assert.Contains(
                refusal,
                Assert
                    .Throws<AggregateException>(() => NumDesCTP.DeleteCTP(wpf, "named-retry"))
                    .Flatten()
                    .InnerExceptions
            );
            Assert.Equal(2, pane.DeleteAttempts);
            pane.DeleteFailure = null;
            NumDesCTP.DeleteCTP(wpf, "named-retry");
            Assert.Equal(3, pane.DeleteAttempts);
            Assert.Equal(1, pane.Deletes);
            NumDesCTP.DeleteCTP(wpf, "named-retry");
            Assert.Equal(3, pane.DeleteAttempts);
        }
        finally
        {
            foreach (var pane in CtpHarness.Created)
                pane.DeleteFailure = null;
            NumDesCTP.DisposeAll();
            CtpHarness.Reset();
        }
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public void PendingNativeDelete_RejectsSameKindNameCreationUntilNamedRetryCompletes(
        bool wpf,
        bool externallyDisposed
    )
    {
        InitializeSession();
        NumDesCTP.DisposeAll();
        CtpHarness.Reset();
        try
        {
            NumDesCTP.ShowCTP(200, "blocked-name", wpf, "content", new(), default);
            CtpHarness.Drain();
            var pane = Assert.Single(CtpHarness.Created);
            pane.DeleteFailure = new InvalidOperationException("pending old native owner");
            if (externallyDisposed)
                ((SelfControl)pane.Host).Dispose();
            else
                Assert.Throws<AggregateException>(() => NumDesCTP.DeleteCTP(wpf, "blocked-name"));
            for (var i = 0; i < 2; i++)
            {
                var rejected = new System.Windows.Controls.UserControl();
                var failure = Record.Exception(() =>
                    NumDesCTP.ShowCTP(300, "blocked-name", wpf, "content", rejected, default)
                );
                Assert.True(failure is InvalidOperationException or AggregateException);
                CtpHarness.Drain();
                Assert.Single(CtpHarness.Created);
                if (wpf)
                    Assert.Equal(1, rejected.Destroyed);
            }
            pane.DeleteFailure = null;
            NumDesCTP.DeleteCTP(wpf, "blocked-name");
            NumDesCTP.ShowCTP(400, "blocked-name", wpf, "content", new(), default);
            CtpHarness.Drain();
            Assert.Equal(2, CtpHarness.Created.Count);
            Assert.Equal(1, pane.Deletes);
            Assert.Equal(400, CtpHarness.Created.Last().Width);
        }
        finally
        {
            foreach (var pane in CtpHarness.Created)
                pane.DeleteFailure = null;
            NumDesCTP.DisposeAll();
            CtpHarness.Reset();
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ClearDuringDisposedHostNativeDeletion_CannotUpgradeTheOuterShowToANewEpoch(bool wpf)
    {
        InitializeSession();
        NumDesCTP.DisposeAll();
        CtpHarness.Reset();
        var replacement = new System.Windows.Controls.UserControl();
        try
        {
            NumDesCTP.ShowCTP(200, "delete-epoch", wpf, "content", new(), default);
            CtpHarness.Drain();
            var pane = Assert.Single(CtpHarness.Created);
            ((SelfControl)pane.Host).Dispose();
            var reentered = false;
            pane.OnDelete = () =>
            {
                reentered = true;
                // The native call is already in flight. Clearing must invalidate the epoch,
                // attempt other owners, and refuse recursion rather than wait for this stack.
                Assert.Throws<AggregateException>(NumDesCTP.DisposeAll);
            };
            Assert.Null(
                NumDesCTP.ShowCTP(300, "delete-epoch", wpf, "content", replacement, default)
            );
            CtpHarness.Drain();
            Assert.True(reentered);
            Assert.Single(CtpHarness.Created);
            Assert.Equal(1, pane.Deletes);
            if (wpf)
                Assert.Equal(1, replacement.Destroyed);
            pane.OnDelete = null;
            NumDesCTP.ShowCTP(400, "delete-epoch", wpf, "content", new(), default);
            CtpHarness.Drain();
            Assert.Equal(2, CtpHarness.Created.Count);
            Assert.Equal(400, CtpHarness.Created.Last().Width);
        }
        finally
        {
            foreach (var pane in CtpHarness.Created)
                pane.OnDelete = null;
            NumDesCTP.DisposeAll();
            CtpHarness.Reset();
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void PendingCleanup_SeparatesPaneKindsWithTheSameName(bool wpf)
    {
        InitializeSession();
        NumDesCTP.DisposeAll();
        CtpHarness.Reset();
        try
        {
            NumDesCTP.ShowCTP(200, "kind-isolation", wpf, "content", new(), default);
            CtpHarness.Drain();
            var original = Assert.Single(CtpHarness.Created);
            var refusal = new InvalidOperationException("one kind pending");
            original.DeleteFailure = refusal;
            Assert.Throws<AggregateException>(() => NumDesCTP.DeleteCTP(wpf, "kind-isolation"));
            NumDesCTP.ShowCTP(300, "kind-isolation", !wpf, "content", new(), default);
            CtpHarness.Drain();
            Assert.Equal(2, CtpHarness.Created.Count);
            NumDesCTP.DeleteCTP(!wpf, "kind-isolation");
            Assert.Equal(1, CtpHarness.Created.Last().Deletes);
            Assert.Equal(1, original.DeleteAttempts);
            Assert.Contains(
                refusal,
                Assert
                    .Throws<AggregateException>(() => NumDesCTP.DeleteCTP(wpf, "kind-isolation"))
                    .Flatten()
                    .InnerExceptions
            );
            original.DeleteFailure = null;
            NumDesCTP.DeleteCTP(wpf, "kind-isolation");
            Assert.Equal(1, original.Deletes);
        }
        finally
        {
            foreach (var pane in CtpHarness.Created)
                pane.DeleteFailure = null;
            NumDesCTP.DisposeAll();
            CtpHarness.Reset();
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void DeleteCallbackReentry_RejectsRecursiveDeleteAndSameNameCreation(bool wpf)
    {
        InitializeSession();
        NumDesCTP.DisposeAll();
        CtpHarness.Reset();
        try
        {
            NumDesCTP.ShowCTP(200, "native-reentry", wpf, "content", new(), default);
            CtpHarness.Drain();
            var pane = Assert.Single(CtpHarness.Created);
            var callbacks = 0;
            pane.OnDelete = () =>
            {
                callbacks++;
                Assert.Throws<AggregateException>(() => NumDesCTP.DeleteCTP(wpf, "native-reentry"));
                var rejected = new System.Windows.Controls.UserControl();
                Assert.Throws<InvalidOperationException>(() =>
                    NumDesCTP.ShowCTP(300, "native-reentry", wpf, "content", rejected, default)
                );
                if (wpf)
                    Assert.Equal(1, rejected.Destroyed);
            };
            NumDesCTP.DeleteCTP(wpf, "native-reentry");
            Assert.Equal(1, callbacks);
            Assert.Equal(1, pane.DeleteAttempts);
            Assert.Single(CtpHarness.Created);
            Assert.Empty(CtpHarness.Macros);
        }
        finally
        {
            foreach (var pane in CtpHarness.Created)
                pane.OnDelete = null;
            NumDesCTP.DisposeAll();
            CtpHarness.Reset();
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void UnpublishedNativeDeleteFailure_RetainsTheCandidateKindNameForNamedRetry(bool wpf)
    {
        InitializeSession();
        NumDesCTP.DisposeAll();
        CtpHarness.Reset();
        try
        {
            var refusal = new InvalidOperationException("unpublished native Delete refused");
            CtpHarness.OnCreate = () =>
            {
                CtpHarness.Created.Last().DeleteFailure = refusal;
                NumDesCTP.DeleteCTP(wpf, "candidate-retry");
            };
            var failure = Assert.Throws<AggregateException>(() =>
            {
                NumDesCTP.ShowCTP(200, "candidate-retry", wpf, "content", new(), default);
                CtpHarness.Drain();
            });
            Assert.Contains(refusal, failure.Flatten().InnerExceptions);
            var pane = Assert.Single(CtpHarness.Created);
            Assert.True(((SelfControl)pane.Host).IsDisposed);
            Assert.Throws<InvalidOperationException>(() =>
                NumDesCTP.ShowCTP(300, "candidate-retry", wpf, "content", new(), default)
            );
            pane.DeleteFailure = null;
            CtpHarness.OnCreate = null;
            NumDesCTP.DeleteCTP(wpf, "candidate-retry");
            Assert.Equal(2, pane.DeleteAttempts);
            Assert.Equal(1, pane.Deletes);
        }
        finally
        {
            CtpHarness.OnCreate = null;
            foreach (var pane in CtpHarness.Created)
                pane.DeleteFailure = null;
            NumDesCTP.DisposeAll();
            CtpHarness.Reset();
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ClearOrShutdown_AttemptsEveryPendingAndLiveOwnerAndPreservesOriginalFailures(
        bool shutdown
    )
    {
        InitializeSession();
        NumDesCTP.DisposeAll();
        CtpHarness.Reset();
        try
        {
            NumDesCTP.ShowCTP(200, "all-pending", true, "content", new(), default);
            var pending = Assert.Single(CtpHarness.Created);
            var first = new InvalidOperationException("pending refusal");
            pending.DeleteFailure = first;
            Assert.Throws<AggregateException>(() => NumDesCTP.DeleteCTP(true, "all-pending"));
            NumDesCTP.ShowCTP(200, "all-live-fails", false, "content", null, default);
            NumDesCTP.ShowCTP(200, "all-live-ok", true, "content", new(), default);
            CtpHarness.Drain();
            var live = CtpHarness.Created.Single(p => p.Title == "all-live-fails");
            var ok = CtpHarness.Created.Single(p => p.Title == "all-live-ok");
            var second = new InvalidOperationException("live refusal");
            live.DeleteFailure = second;
            var failure = Assert
                .Throws<AggregateException>(() =>
                {
                    if (shutdown)
                        NumDesCTP.Shutdown();
                    else
                        NumDesCTP.DisposeAll();
                })
                .Flatten();
            Assert.Contains(first, failure.InnerExceptions);
            Assert.Contains(second, failure.InnerExceptions);
            Assert.Equal(2, pending.DeleteAttempts);
            Assert.Equal(1, live.DeleteAttempts);
            Assert.Equal(1, ok.Deletes);
            Assert.All(CtpHarness.Created, p => Assert.True(((SelfControl)p.Host).IsDisposed));
            pending.DeleteFailure = null;
            live.DeleteFailure = null;
            NumDesCTP.DisposeAll();
            Assert.Equal(1, pending.Deletes);
            Assert.Equal(1, live.Deletes);
            Assert.Equal(1, ok.DeleteAttempts);
        }
        finally
        {
            InitializeSession();
            foreach (var pane in CtpHarness.Created)
                pane.DeleteFailure = null;
            NumDesCTP.DisposeAll();
            CtpHarness.Reset();
        }
    }

    [Fact]
    public async Task DelayedClose_DoesNotMutateStateForAReplacedPane()
    {
        InitializeSession();
        NumDesCTP.DisposeAll();
        CtpHarness.Reset();
        try
        {
            NumDesCTP.ShowCTP(200, "close-owner", true, "content", new(), default);
            Assert.True(NumDesCTP.TryGetCTP("close-owner", out var oldPane));
            oldPane.Visible = false;
            var mutations = 0;
            var confirm =
                typeof(NumDesCTP).GetMethod(
                    "ConfirmClosedAsync",
                    [
                        typeof(ExcelDna.Integration.CustomUI.CustomTaskPane),
                        typeof(string),
                        typeof(Action),
                    ]
                ) ?? typeof(NumDesAddIn).GetMethod("ConfirmForTest");
            await (
                (Task)confirm!.Invoke(null, [oldPane, "closed", (Action)(() => mutations++)])!
            ).WaitAsync(TimeSpan.FromSeconds(5));
            Assert.Single(CtpHarness.Macros);
            NumDesCTP.DeleteCTP(true, "close-owner");
            NumDesCTP.ShowCTP(200, "close-owner", true, "content", new(), default);
            CtpHarness.Drain();
            Assert.Equal(0, mutations);
        }
        finally
        {
            NumDesCTP.DisposeAll();
            CtpHarness.Reset();
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void BorrowedContent_IsNeitherAdoptedNorDestroyed(bool stopped)
    {
        InitializeSession();
        NumDesCTP.DisposeAll();
        CtpHarness.Reset();
        var content = new System.Windows.Controls.UserControl
        {
            Parent = new System.Windows.DependencyObject(),
        };
        try
        {
            if (stopped)
            {
                StopSession();
                NumDesCTP.ShowCTP(200, "external", true, "content", content, default);
            }
            else
                Assert.Throws<InvalidOperationException>(() =>
                    NumDesCTP.ShowCTP(200, "external", true, "content", content, default)
                );
            Assert.Empty(CtpHarness.Created);
            Assert.Equal(0, content.Destroyed);
        }
        finally
        {
            InitializeSession();
            NumDesCTP.DisposeAll();
            CtpHarness.Reset();
        }
    }

    [Fact]
    public void WrongElementTag_DestroysOnlyTheRejectedPrecreatedContent()
    {
        InitializeSession();
        NumDesCTP.DisposeAll();
        CtpHarness.Reset();
        var retained = new System.Windows.Controls.UserControl();
        var rejected = new System.Windows.Controls.UserControl();
        try
        {
            NumDesCTP.ShowCTP(200, "reuse-tag", true, "existing", retained, default);
            Assert.Throws<InvalidOperationException>(() =>
                NumDesCTP.ShowCTP(200, "reuse-tag", true, "wrong", rejected, default)
            );
            Assert.Equal(1, rejected.Destroyed);
            Assert.Equal(0, retained.Destroyed);
            Assert.Equal(0, Assert.Single(CtpHarness.Created).Deletes);
            Assert.True(NumDesCTP.TryGetCTP("reuse-tag", out _));
        }
        finally
        {
            NumDesCTP.DisposeAll();
            CtpHarness.Reset();
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void DeleteDuringFactory_RetiresTheExactInFlightName(bool wpf)
    {
        InitializeSession();
        NumDesCTP.DisposeAll();
        CtpHarness.Reset();
        var content = new System.Windows.Controls.UserControl();
        try
        {
            CtpHarness.OnCreate = () => NumDesCTP.DeleteCTP(wpf, "delete-inflight");
            NumDesCTP.ShowCTP(200, "delete-inflight", wpf, "content", content, default);
            CtpHarness.Drain();
            Assert.Equal(1, Assert.Single(CtpHarness.Created).Deletes);
            Assert.False(NumDesCTP.TryGetCTP("delete-inflight", out _));
            if (wpf)
                Assert.Equal(1, content.Destroyed);
        }
        finally
        {
            CtpHarness.OnCreate = null;
            NumDesCTP.DisposeAll();
            CtpHarness.Reset();
        }
    }

    [Fact]
    public void ReentrantClearWhileReplacingContent_DestroysTheUnadoptedReplacement()
    {
        InitializeSession();
        NumDesCTP.DisposeAll();
        CtpHarness.Reset();
        var oldContent = new System.Windows.Controls.UserControl();
        var replacement = new System.Windows.Controls.UserControl();
        try
        {
            NumDesCTP.ShowCTP(200, "reuse-clear", true, "content", oldContent, default);
            oldContent.OnDestroy = NumDesCTP.DisposeAll;
            var result = NumDesCTP.ShowCTP(
                200,
                "reuse-clear",
                true,
                "content",
                replacement,
                default
            );
            Assert.Null(result);
            Assert.Equal(1, oldContent.Destroyed);
            Assert.Equal(1, replacement.Destroyed);
            Assert.False(NumDesCTP.TryGetCTP("reuse-clear", out _));
        }
        finally
        {
            oldContent.OnDestroy = null;
            NumDesCTP.DisposeAll();
            CtpHarness.Reset();
        }
    }

    [Fact]
    public void ExternalReparentingDuringChildSetter_IsNeverPublishedOrDestroyedAsOurContent()
    {
        InitializeSession();
        NumDesCTP.DisposeAll();
        CtpHarness.Reset();
        var content = new System.Windows.Controls.UserControl();
        var externalParent = new System.Windows.DependencyObject();
        try
        {
            NumDesCTP.ShowCTP(200, "external-takeover", true, "content", new(), default);
            var host = (SelfControl)Assert.Single(CtpHarness.Created).Host;
            var element = Assert.IsType<System.Windows.Forms.Integration.ElementHost>(
                Assert.Single(host.Controls)
            );
            element.AfterChildSet = value =>
            {
                if (!ReferenceEquals(value, content))
                    return;
                element.Child = null;
                content.Parent = externalParent;
            };
            Assert.Null(
                NumDesCTP.ShowCTP(200, "external-takeover", true, "content", content, default)
            );
            Assert.Null(host.Tag);
            Assert.Same(externalParent, content.Parent);
            Assert.Equal(0, content.Destroyed);
            NumDesCTP.DeleteCTP(true, "external-takeover");
            Assert.Equal(0, content.Destroyed);
        }
        finally
        {
            NumDesCTP.DisposeAll();
            CtpHarness.Reset();
        }
    }

    [Fact]
    public void PendingRollbackAndNativeFailure_StillAttemptHostDisposalAndRetainNamedRetry()
    {
        InitializeSession();
        NumDesCTP.DisposeAll();
        CtpHarness.Reset();
        var content = new System.Windows.Controls.UserControl();
        try
        {
            NumDesCTP.ShowCTP(200, "all-phases", true, "content", new(), default);
            var pane = Assert.Single(CtpHarness.Created);
            var host = (SelfControl)pane.Host;
            var element = Assert.IsType<System.Windows.Forms.Integration.ElementHost>(
                Assert.Single(host.Controls)
            );
            var primary = new InvalidOperationException("Child refused");
            var rollback = new InvalidOperationException("detach refused");
            element.AfterChildSet = value =>
            {
                if (ReferenceEquals(value, content))
                    throw primary;
            };
            element.BeforeChildSet = value =>
            {
                if (value == null)
                    throw rollback;
            };
            Assert.Throws<AggregateException>(() =>
                NumDesCTP.ShowCTP(200, "all-phases", true, "content", content, default)
            );
            var native = new InvalidOperationException("native also refused");
            pane.DeleteFailure = native;
            var failure = Assert.Throws<AggregateException>(NumDesCTP.DisposeAll).Flatten();
            Assert.Contains(native, failure.InnerExceptions);
            Assert.Contains(rollback, failure.InnerExceptions);
            Assert.True(host.IsDisposed);
            Assert.Equal(0, content.Destroyed);
            pane.DeleteFailure = null;
            element.BeforeChildSet = null;
            element.AfterChildSet = null;
            NumDesCTP.DeleteCTP(true, "all-phases");
            Assert.Equal(1, pane.Deletes);
            Assert.Equal(1, content.Destroyed);
            Assert.Equal(1, host.Disposals);
        }
        finally
        {
            foreach (var pane in CtpHarness.Created)
            {
                pane.DeleteFailure = null;
                foreach (
                    var element in (
                        (SelfControl)pane.Host
                    ).Controls.OfType<System.Windows.Forms.Integration.ElementHost>()
                )
                {
                    element.BeforeChildSet = null;
                    element.AfterChildSet = null;
                }
            }
            NumDesCTP.DisposeAll();
            CtpHarness.Reset();
        }
    }

    [Fact]
    public void UnpublishedRollbackFailure_PreservesAdoptionFailureAndTheNamedHostForRetry()
    {
        InitializeSession();
        NumDesCTP.DisposeAll();
        CtpHarness.Reset();
        var content = new System.Windows.Controls.UserControl();
        System.Windows.Forms.Integration.ElementHost element = null;
        try
        {
            var primary = new InvalidOperationException("unpublished primary");
            var rollback = new InvalidOperationException("unpublished rollback");
            CtpHarness.BeforeElementChildSet = (candidate, value) =>
            {
                if (element != null || !ReferenceEquals(value, content))
                    return;
                element = candidate;
                element.AfterChildSet = value =>
                {
                    if (ReferenceEquals(value, content))
                        throw primary;
                };
                element.BeforeChildSet = value =>
                {
                    if (value == null)
                        throw rollback;
                };
            };
            var failure = Assert
                .Throws<AggregateException>(() =>
                    NumDesCTP.ShowCTP(
                        200,
                        "unpublished-rollback",
                        true,
                        "content",
                        content,
                        default
                    )
                )
                .Flatten();
            Assert.Contains(primary, failure.InnerExceptions);
            Assert.Contains(rollback, failure.InnerExceptions);
            Assert.Empty(CtpHarness.Created);
            Assert.Equal(0, content.Destroyed);
            Assert.Throws<InvalidOperationException>(() =>
                NumDesCTP.ShowCTP(200, "unpublished-rollback", true, "content", new(), default)
            );
            Assert.Throws<AggregateException>(() =>
                NumDesCTP.DeleteCTP(true, "unpublished-rollback")
            );
            element.BeforeChildSet = null;
            element.AfterChildSet = null;
            CtpHarness.BeforeElementChildSet = null;
            NumDesCTP.DeleteCTP(true, "unpublished-rollback");
            Assert.Equal(1, content.Destroyed);
            NumDesCTP.DeleteCTP(true, "unpublished-rollback");
            Assert.Equal(1, content.Destroyed);
        }
        finally
        {
            if (element != null)
            {
                element.BeforeChildSet = null;
                element.AfterChildSet = null;
            }
            CtpHarness.BeforeElementChildSet = null;
            NumDesCTP.DisposeAll();
            CtpHarness.Reset();
        }
    }

    [Fact]
    public void FailedChildRollback_RetainsOnlyTheUncommittedContentAndBothOriginalFailures()
    {
        InitializeSession();
        NumDesCTP.DisposeAll();
        CtpHarness.Reset();
        var content = new System.Windows.Controls.UserControl();
        try
        {
            NumDesCTP.ShowCTP(200, "rollback-pending", true, "content", new(), default);
            var host = (SelfControl)Assert.Single(CtpHarness.Created).Host;
            var element = Assert.IsType<System.Windows.Forms.Integration.ElementHost>(
                Assert.Single(host.Controls)
            );
            var primary = new InvalidOperationException("initial Child setter failure");
            var rollback = new InvalidOperationException("rollback Child setter failure");
            element.AfterChildSet = value =>
            {
                if (ReferenceEquals(value, content))
                    throw primary;
            };
            element.BeforeChildSet = value =>
            {
                if (value == null)
                    throw rollback;
            };
            var failure = Assert
                .Throws<AggregateException>(() =>
                    NumDesCTP.ShowCTP(200, "rollback-pending", true, "content", content, default)
                )
                .Flatten();
            Assert.Contains(primary, failure.InnerExceptions);
            Assert.Contains(rollback, failure.InnerExceptions);
            Assert.Null(host.Tag);
            Assert.Equal(0, content.Destroyed);
            var other = new System.Windows.Controls.UserControl();
            Assert.Throws<InvalidOperationException>(() =>
                NumDesCTP.ShowCTP(200, "rollback-pending", true, "content", other, default)
            );
            Assert.Equal(1, other.Destroyed);
            Assert.Throws<InvalidOperationException>(() =>
                NumDesCTP.ShowCTP(200, "rollback-borrower", true, "content", content, default)
            );
            Assert.Equal(0, content.Destroyed);
            element.BeforeChildSet = null;
            element.AfterChildSet = null;
            NumDesCTP.DeleteCTP(true, "rollback-pending");
            Assert.Equal(1, content.Destroyed);
        }
        finally
        {
            foreach (var pane in CtpHarness.Created)
            foreach (
                var element in (
                    (SelfControl)pane.Host
                ).Controls.OfType<System.Windows.Forms.Integration.ElementHost>()
            )
            {
                element.BeforeChildSet = null;
                element.AfterChildSet = null;
            }
            NumDesCTP.DisposeAll();
            CtpHarness.Reset();
        }
    }

    [Fact]
    public void NewHostChildSetterReentry_CannotStealTheUnpublishedCandidatesContent()
    {
        InitializeSession();
        NumDesCTP.DisposeAll();
        CtpHarness.Reset();
        var content = new System.Windows.Controls.UserControl();
        try
        {
            var entered = false;
            CtpHarness.BeforeElementChildSet = (_, value) =>
            {
                if (entered || !ReferenceEquals(value, content))
                    return;
                entered = true;
                Assert.Throws<InvalidOperationException>(() =>
                    NumDesCTP.ShowCTP(200, "new-content-b", true, "content", content, default)
                );
            };
            Assert.Same(
                content,
                NumDesCTP.ShowCTP(200, "new-content-a", true, "content", content, default)
            );
            Assert.True(entered);
            Assert.Equal(0, content.Destroyed);
            Assert.Single(CtpHarness.Created);
            CtpHarness.BeforeElementChildSet = null;
            NumDesCTP.DeleteCTP(true, "new-content-a");
            Assert.Equal(1, content.Destroyed);
        }
        finally
        {
            CtpHarness.BeforeElementChildSet = null;
            NumDesCTP.DisposeAll();
            CtpHarness.Reset();
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SameHostReplacementReentry_IsRejectedWithoutOrphaningItsContent(bool duringSetter)
    {
        InitializeSession();
        NumDesCTP.DisposeAll();
        CtpHarness.Reset();
        var oldContent = new System.Windows.Controls.UserControl();
        var replacement = new System.Windows.Controls.UserControl();
        var nested = new System.Windows.Controls.UserControl();
        try
        {
            NumDesCTP.ShowCTP(200, "same-host", true, "content", oldContent, default);
            var host = (SelfControl)Assert.Single(CtpHarness.Created).Host;
            var element = Assert.IsType<System.Windows.Forms.Integration.ElementHost>(
                Assert.Single(host.Controls)
            );
            var rejected = false;
            Action reenter = () =>
            {
                Assert.Throws<InvalidOperationException>(() =>
                    NumDesCTP.ShowCTP(200, "same-host", true, "content", nested, default)
                );
                rejected = true;
            };
            if (duringSetter)
                element.BeforeChildSet = value =>
                {
                    if (ReferenceEquals(value, replacement))
                        reenter();
                };
            else
                oldContent.OnDestroy = reenter;
            NumDesCTP.ShowCTP(200, "same-host", true, "content", replacement, default);
            Assert.True(rejected);
            Assert.Equal(1, nested.Destroyed);
            Assert.Same(replacement, host.Tag);
            Assert.Same(replacement, element.Child);
            Assert.Equal(0, replacement.Destroyed);
            element.BeforeChildSet = null;
            NumDesCTP.DeleteCTP(true, "same-host");
            Assert.Equal(1, replacement.Destroyed);
        }
        finally
        {
            oldContent.OnDestroy = null;
            NumDesCTP.DisposeAll();
            CtpHarness.Reset();
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void RetirementDuringReplacementChildSetter_DoesNotCommitToTheRetiredHost(bool shutdown)
    {
        InitializeSession();
        NumDesCTP.DisposeAll();
        CtpHarness.Reset();
        var replacement = new System.Windows.Controls.UserControl();
        try
        {
            NumDesCTP.ShowCTP(200, "setter-retired", true, "content", new(), default);
            var host = (SelfControl)Assert.Single(CtpHarness.Created).Host;
            var element = Assert.IsType<System.Windows.Forms.Integration.ElementHost>(
                Assert.Single(host.Controls)
            );
            element.AfterChildSet = value =>
            {
                if (!ReferenceEquals(value, replacement))
                    return;
                if (shutdown)
                    NumDesCTP.Shutdown();
                else
                    host.Dispose();
            };
            Assert.Null(
                NumDesCTP.ShowCTP(200, "setter-retired", true, "content", replacement, default)
            );
            Assert.Null(host.Tag);
            Assert.Equal(1, replacement.Destroyed);
            Assert.False(NumDesCTP.TryGetCTP("setter-retired", out _));
        }
        finally
        {
            InitializeSession();
            NumDesCTP.DisposeAll();
            CtpHarness.Reset();
        }
    }

    [Fact]
    public void ChildSetterReentry_CannotAdoptTheReservedReplacementForAnotherPane()
    {
        InitializeSession();
        NumDesCTP.DisposeAll();
        CtpHarness.Reset();
        var replacement = new System.Windows.Controls.UserControl();
        try
        {
            NumDesCTP.ShowCTP(200, "reserved-a", true, "content", new(), default);
            var host = (SelfControl)Assert.Single(CtpHarness.Created).Host;
            var element = Assert.IsType<System.Windows.Forms.Integration.ElementHost>(
                Assert.Single(host.Controls)
            );
            var rejected = false;
            element.BeforeChildSet = value =>
            {
                if (ReferenceEquals(value, replacement))
                {
                    Assert.Throws<InvalidOperationException>(() =>
                        NumDesCTP.ShowCTP(200, "reserved-b", true, "content", replacement, default)
                    );
                    rejected = true;
                }
            };
            Assert.Same(
                replacement,
                NumDesCTP.ShowCTP(200, "reserved-a", true, "content", replacement, default)
            );
            Assert.True(rejected);
            Assert.Single(CtpHarness.Created);
            Assert.Same(replacement, host.Tag);
            Assert.Equal(0, replacement.Destroyed);
            element.BeforeChildSet = null;
            NumDesCTP.DeleteCTP(true, "reserved-a");
            Assert.Equal(1, replacement.Destroyed);
        }
        finally
        {
            NumDesCTP.DisposeAll();
            CtpHarness.Reset();
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ReplacementChildSetterFailure_RollsBackTheUncommittedContent(bool afterMutation)
    {
        InitializeSession();
        NumDesCTP.DisposeAll();
        CtpHarness.Reset();
        var oldContent = new System.Windows.Controls.UserControl();
        var replacement = new System.Windows.Controls.UserControl();
        try
        {
            NumDesCTP.ShowCTP(200, "setter-fails", true, "content", oldContent, default);
            var host = (SelfControl)Assert.Single(CtpHarness.Created).Host;
            var element = Assert.IsType<System.Windows.Forms.Integration.ElementHost>(
                Assert.Single(host.Controls)
            );
            var failure = new InvalidOperationException("Child setter refused replacement");
            Action<System.Windows.Controls.UserControl> refuse = value =>
            {
                if (ReferenceEquals(value, replacement))
                    throw failure;
            };
            if (afterMutation)
                element.AfterChildSet = refuse;
            else
                element.BeforeChildSet = refuse;
            Assert.Same(
                failure,
                Assert.Throws<InvalidOperationException>(() =>
                    NumDesCTP.ShowCTP(200, "setter-fails", true, "content", replacement, default)
                )
            );
            Assert.Null(host.Tag);
            Assert.NotSame(replacement, element.Child);
            Assert.Equal(1, oldContent.Destroyed);
            Assert.Equal(1, replacement.Destroyed);
            element.BeforeChildSet = null;
            element.AfterChildSet = null;
            var next = new System.Windows.Controls.UserControl();
            NumDesCTP.ShowCTP(200, "setter-fails", true, "content", next, default);
            Assert.Same(next, host.Tag);
            NumDesCTP.DeleteCTP(true, "setter-fails");
            Assert.Equal(1, replacement.Destroyed);
            Assert.Equal(1, next.Destroyed);
        }
        finally
        {
            NumDesCTP.DisposeAll();
            CtpHarness.Reset();
        }
    }

    [Fact]
    public void ReplacementAdoptedByAnotherPaneDuringOldCleanup_IsNeverPublishedOrDestroyedByTheLoser()
    {
        InitializeSession();
        NumDesCTP.DisposeAll();
        CtpHarness.Reset();
        var oldContent = new System.Windows.Controls.UserControl();
        var replacement = new System.Windows.Controls.UserControl();
        try
        {
            NumDesCTP.ShowCTP(200, "adoption-a", true, "content", oldContent, default);
            var hostA = (SelfControl)Assert.Single(CtpHarness.Created).Host;
            oldContent.OnDestroy = () =>
                NumDesCTP.ShowCTP(200, "adoption-b", true, "content", replacement, default);
            Assert.Throws<InvalidOperationException>(() =>
                NumDesCTP.ShowCTP(200, "adoption-a", true, "content", replacement, default)
            );
            Assert.Null(hostA.Tag);
            Assert.True(NumDesCTP.TryGetCTP("adoption-b", out var paneB));
            Assert.Same(replacement, ((SelfControl)paneB.Host).Tag);
            NumDesCTP.DeleteCTP(true, "adoption-a");
            Assert.Equal(0, replacement.Destroyed);
            Assert.True(NumDesCTP.TryGetCTP("adoption-b", out _));
            NumDesCTP.DeleteCTP(true, "adoption-b");
            Assert.Equal(1, replacement.Destroyed);
        }
        finally
        {
            oldContent.OnDestroy = null;
            NumDesCTP.DisposeAll();
            CtpHarness.Reset();
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ExternallyDisposedPublishedHost_RetainsItsNativePaneUntilExplicitCleanup(bool wpf)
    {
        InitializeSession();
        NumDesCTP.DisposeAll();
        CtpHarness.Reset();
        var content = new System.Windows.Controls.UserControl();
        try
        {
            NumDesCTP.ShowCTP(200, "external-dispose", wpf, "content", content, default);
            CtpHarness.Drain();
            var pane = Assert.Single(CtpHarness.Created);
            ((SelfControl)pane.Host).Dispose();
            Assert.Equal(0, pane.Deletes); // Disposed must not recursively call native Delete.
            Assert.False(NumDesCTP.TryGetCTP("external-dispose", out _));
            NumDesCTP.DisposeAll();
            Assert.Equal(1, pane.Deletes);
            if (wpf)
                Assert.Equal(1, content.Destroyed);
            NumDesCTP.DisposeAll();
            Assert.Equal(1, pane.Deletes);
        }
        finally
        {
            NumDesCTP.DisposeAll();
            CtpHarness.Reset();
        }
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public void DestroyedHost_IsNeverReusedAndItsNativePaneIsDeletedBeforeRecreation(
        bool wpf,
        bool beforePublication
    )
    {
        InitializeSession();
        NumDesCTP.DisposeAll();
        CtpHarness.Reset();
        try
        {
            if (beforePublication)
                CtpHarness.OnCreate = () => ((SelfControl)CtpHarness.Created.Last().Host).Dispose();
            NumDesCTP.ShowCTP(200, "destroyed-host", wpf, "content", new(), default);
            CtpHarness.Drain();
            var oldPane = Assert.Single(CtpHarness.Created);
            if (beforePublication)
                Assert.Equal(1, oldPane.Deletes);
            else
                ((SelfControl)oldPane.Host).Dispose();
            CtpHarness.OnCreate = null;
            NumDesCTP.ShowCTP(300, "destroyed-host", wpf, "content", new(), default);
            CtpHarness.Drain();
            Assert.Equal(1, oldPane.Deletes);
            Assert.Equal(1, oldPane.DeleteAttempts);
            Assert.Equal(2, CtpHarness.Created.Count);
            Assert.Equal(300, CtpHarness.Created.Last().Width);
        }
        finally
        {
            CtpHarness.OnCreate = null;
            NumDesCTP.DisposeAll();
            CtpHarness.Reset();
        }
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public async Task ClearOrShutdown_DropsDelayAndQueuedConfirmations(bool shutdown, bool queued)
    {
        InitializeSession();
        NumDesCTP.DisposeAll();
        CtpHarness.Reset();
        try
        {
            NumDesCTP.ShowCTP(200, "close-delay", true, "content", new(), default);
            NumDesCTP.TryGetCTP("close-delay", out var pane);
            pane.Visible = false;
            var calls = 0;
            var pending = NumDesCTP.ConfirmClosedAsync(pane, "closed", () => calls++);
            if (queued)
                await pending.WaitAsync(TimeSpan.FromSeconds(5));
            if (shutdown)
                NumDesCTP.Shutdown();
            else
                NumDesCTP.DisposeAll();
            await pending.WaitAsync(TimeSpan.FromSeconds(5));
            CtpHarness.Drain();
            Assert.Empty(CtpHarness.Macros);
            Assert.Equal(0, calls);
        }
        finally
        {
            InitializeSession();
            NumDesCTP.DisposeAll();
            CtpHarness.Reset();
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task MacroTimeVisibleOrOwnerChange_RefusesTheCloseMutation(bool ownerChanges)
    {
        InitializeSession();
        NumDesCTP.DisposeAll();
        CtpHarness.Reset();
        try
        {
            NumDesCTP.ShowCTP(200, "close-state", true, "content", new(), default);
            NumDesCTP.TryGetCTP("close-state", out var pane);
            pane.Visible = false;
            var ownerCurrent = true;
            var calls = 0;
            await NumDesCTP
                .ConfirmClosedAsync(pane, "closed", () => calls++, () => ownerCurrent)
                .WaitAsync(TimeSpan.FromSeconds(5));
            if (ownerChanges)
                ownerCurrent = false;
            else
                pane.Visible = true;
            CtpHarness.Drain();
            Assert.Equal(0, calls);
        }
        finally
        {
            NumDesCTP.DisposeAll();
            CtpHarness.Reset();
        }
    }

    [Fact]
    public async Task NewerCloseConfirmation_CancelsThePreviousSamePaneCallback()
    {
        InitializeSession();
        NumDesCTP.DisposeAll();
        CtpHarness.Reset();
        try
        {
            NumDesCTP.ShowCTP(200, "close-debounce", true, "content", new(), default);
            NumDesCTP.TryGetCTP("close-debounce", out var pane);
            pane.Visible = false;
            var oldCalls = 0;
            var newCalls = 0;
            var old = NumDesCTP.ConfirmClosedAsync(pane, "old", () => oldCalls++);
            var current = NumDesCTP.ConfirmClosedAsync(pane, "current", () => newCalls++);
            await Task.WhenAll(old, current).WaitAsync(TimeSpan.FromSeconds(5));
            Assert.Single(CtpHarness.Macros);
            CtpHarness.Drain();
            Assert.Equal(0, oldCalls);
            Assert.Equal(1, newCalls);
        }
        finally
        {
            NumDesCTP.DisposeAll();
            CtpHarness.Reset();
        }
    }

    [Fact]
    public void ShutdownAndInitialize_NeverRevivesTheOldWinFormsCreation()
    {
        InitializeSession();
        NumDesCTP.DisposeAll();
        CtpHarness.Reset();
        try
        {
            NumDesCTP.ShowCTP(200, "reload", false, "unused", null, default);
            NumDesCTP.Shutdown();
            NumDesCTP.ShowCTP(250, "stopped-wf", false, "unused", null, default);
            NumDesCTP.Initialize();
            NumDesCTP.ShowCTP(300, "reload", false, "unused", null, default);
            CtpHarness.Drain();
            Assert.Equal(300, Assert.Single(CtpHarness.Created).Width);
        }
        finally
        {
            InitializeSession();
            NumDesCTP.DisposeAll();
            CtpHarness.Reset();
        }
    }

    [Fact]
    public async Task ExternalPaneAndBorrowedApplication_AreNeverOwnedByCleanupOrConfirmation()
    {
        InitializeSession();
        NumDesCTP.DisposeAll();
        CtpHarness.Reset();
        var externalHost = new SelfControl();
        var external = new ExcelDna.Integration.CustomUI.CustomTaskPane { Host = externalHost };
        var app = AppServices.App;
        await NumDesCTP.ConfirmClosedAsync(
            external,
            "must-not-apply",
            () => throw new InvalidOperationException("external mutation")
        );
        NumDesCTP.DisposeAll();
        Assert.Empty(CtpHarness.Macros);
        Assert.Equal(0, external.Deletes);
        Assert.False(externalHost.IsDisposed);
        Assert.Same(app, AppServices.App);
        externalHost.Dispose();
        CtpHarness.Reset();
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ShutdownDuringConfiguration_DoesNotMakeTheCandidateVisible(bool wpf)
    {
        InitializeSession();
        NumDesCTP.DisposeAll();
        CtpHarness.Reset();
        try
        {
            CtpHarness.OnCreate = () => CtpHarness.Created.Last().OnWidth = NumDesCTP.Shutdown;
            NumDesCTP.ShowCTP(200, "stop-before-show", wpf, "content", new(), default);
            CtpHarness.Drain();
            var candidate = Assert.Single(CtpHarness.Created);
            Assert.Equal(0, candidate.VisibleWrites);
            Assert.Equal(1, candidate.Deletes);
            Assert.True(((SelfControl)candidate.Host).IsDisposed);
        }
        finally
        {
            CtpHarness.OnCreate = null;
            InitializeSession();
            NumDesCTP.DisposeAll();
            CtpHarness.Reset();
        }
    }

    [Fact]
    public void DeletePendingCreation_AllowsOnlyTheReplacementToPublish()
    {
        NumDesCTP.DisposeAll();
        CtpHarness.Reset();
        try
        {
            NumDesCTP.ShowCTP(200, "replace-pending", false, "unused", null, default);
            NumDesCTP.DeleteCTP(false, "replace-pending");
            NumDesCTP.ShowCTP(300, "replace-pending", false, "unused", null, default);
            CtpHarness.Drain();
            Assert.Equal(300, Assert.Single(CtpHarness.Created).Width);
        }
        finally
        {
            NumDesCTP.DisposeAll();
            CtpHarness.Reset();
        }
    }

    [Fact]
    public void ClearingPanels_DoesNotPreventANewWorkbookFromCreatingPanels()
    {
        NumDesCTP.DisposeAll();
        CtpHarness.Reset();
        try
        {
            NumDesCTP.ShowCTP(200, "new-workbook", false, "unused", null, default);
            NumDesCTP.DisposeAll();
            NumDesCTP.ShowCTP(300, "new-workbook", false, "unused", null, default);
            CtpHarness.Drain();
            Assert.Equal(300, Assert.Single(CtpHarness.Created).Width);
        }
        finally
        {
            NumDesCTP.DisposeAll();
            CtpHarness.Reset();
        }
    }

    [Fact]
    public void PendingWinFormsCreation_DoesNotRunAfterDisposeAll()
    {
        NumDesCTP.DisposeAll();
        CtpHarness.Reset();
        try
        {
            NumDesCTP.ShowCTP(200, "queued-clear", false, "unused", null, default);
            Assert.Single(CtpHarness.Macros);
            NumDesCTP.DisposeAll();
            CtpHarness.Drain();
            Assert.Empty(CtpHarness.Created);
        }
        finally
        {
            NumDesCTP.DisposeAll();
            CtpHarness.Reset();
        }
    }
}
#endif
