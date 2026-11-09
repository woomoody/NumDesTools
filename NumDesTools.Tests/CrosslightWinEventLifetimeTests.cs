using System.Collections.Concurrent;
using NumDesTools;
using Action = System.Action;

namespace NumDesTools.Tests;

public sealed class CrosslightWinEventLifetimeTests(Xunit.Abstractions.ITestOutputHelper output)
{
    [System.Runtime.InteropServices.DllImport("kernel32.dll")]
    private static extern uint GetCurrentThreadId();

    [Fact]
    public async Task Stop_UnhooksOnInstallingSta_NotTheCaller()
    {
        using var owner = new StaOwner();
        var installed = new TaskCompletionSource<int>(
            TaskCreationOptions.RunContinuationsAsynchronously
        );
        var removed = new TaskCompletionSource<int>(
            TaskCreationOptions.RunContinuationsAsynchronously
        );
        var hook = new CrosslightWinEventHookLifetime(
            owner,
            callback =>
            {
                installed.SetResult(Environment.CurrentManagedThreadId);
                return new IntPtr(51);
            },
            handle =>
            {
                Assert.Equal(new IntPtr(51), handle);
                removed.SetResult(Environment.CurrentManagedThreadId);
                return true;
            },
            (_, _, _, _, _, _, _) => { },
            output.WriteLine,
            GetCurrentThreadId
        );
        hook.Start();
        var installThread = await installed.Task.WaitAsync(TimeSpan.FromSeconds(3));
        Assert.True(await hook.StopAsync().WaitAsync(TimeSpan.FromSeconds(3)));
        Assert.Equal(installThread, await removed.Task);
        Assert.Equal(ApartmentState.STA, owner.Apartment);
        Assert.True(hook.Status.OwnerNativeThreadId > 0);
        Assert.Equal("retired", hook.Status.Phase);
        Assert.Equal(IntPtr.Zero, hook.Status.Handle);
        Assert.False(hook.Status.CallbackRooted);
    }

    [Fact]
    public async Task Stop_WhenNativeRefuses_KeepsOwnerAndRetriesTheSameHandle()
    {
        var owner = new ManualOwner();
        var attempts = new List<IntPtr>();
        var refuse = true;
        var hook = new CrosslightWinEventHookLifetime(
            owner,
            _ => new IntPtr(52),
            handle =>
            {
                attempts.Add(handle);
                return !refuse;
            },
            (_, _, _, _, _, _, _) => { }
        );
        hook.Start();
        owner.Drain();
        var first = hook.StopAsync();
        owner.Drain();
        Assert.False(await first);
        Assert.Equal(0, owner.ExitCalls);
        Assert.Equal(new IntPtr(52), hook.Status.Handle);
        Assert.True(hook.Status.CallbackRooted);
        Assert.Equal("native-retained", hook.Status.Phase);
        refuse = false;
        var retry = hook.StopAsync();
        owner.Drain();
        Assert.True(await retry);
        Assert.Equal(new[] { new IntPtr(52), new IntPtr(52) }, attempts);
        Assert.Equal(1, owner.ExitCalls);
        Assert.False(hook.Status.CallbackRooted);
    }

    [Fact]
    public async Task Stop_InvalidatesAlreadyQueuedInstall()
    {
        var owner = new ManualOwner();
        var installs = 0;
        var hook = new CrosslightWinEventHookLifetime(
            owner,
            _ =>
            {
                installs++;
                return new IntPtr(53);
            },
            _ => true,
            (_, _, _, _, _, _, _) => { }
        );
        hook.Start();
        var stopped = hook.StopAsync();
        owner.Drain();
        Assert.True(await stopped);
        Assert.Equal(0, installs);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task Stop_QuarantinesLateCallbacksEvenWhenRetirementIsPending(bool nativeRemoved)
    {
        var owner = new ManualOwner
        {
            PendingExit = new(TaskCreationOptions.RunContinuationsAsynchronously),
        };
        CrosslightWinEventCallback? callback = null;
        var effects = 0;
        var hook = new CrosslightWinEventHookLifetime(
            owner,
            c =>
            {
                callback = c;
                return new IntPtr(54);
            },
            _ => nativeRemoved,
            (_, _, _, _, _, _, _) => effects++
        );
        hook.Start();
        owner.Drain();
        callback!(new IntPtr(54), 0x8002, IntPtr.Zero, 0, 0, 0, 0);
        Assert.Equal(1, effects);
        var stopped = hook.StopAsync();
        callback(new IntPtr(54), 0x8002, IntPtr.Zero, 0, 0, 0, 0);
        Assert.Equal(1, effects);
        owner.Drain();
        owner.PendingExit.SetResult(true);
        Assert.Equal(nativeRemoved, await stopped);
        if (!nativeRemoved)
        {
            nativeRemoved = true;
            var retry = hook.StopAsync();
            owner.Drain();
            Assert.True(await retry);
        }
    }

    [Fact]
    public async Task Stop_WhenNativeThrows_CompletesFalseAndRetainsOwnershipForRetry()
    {
        var owner = new ManualOwner();
        var fail = true;
        var attempts = new List<IntPtr>();
        var hook = new CrosslightWinEventHookLifetime(
            owner,
            _ => new IntPtr(55),
            h =>
            {
                attempts.Add(h);
                if (fail)
                    throw new InvalidOperationException("injected unhook failure");
                return true;
            },
            (_, _, _, _, _, _, _) => { }
        );
        hook.Start();
        owner.Drain();
        var first = hook.StopAsync();
        owner.Drain();
        Assert.True(
            first.IsCompleted,
            "A failed owner action must complete the attempt, not hang shutdown."
        );
        Assert.False(await first);
        Assert.Equal(0, owner.ExitCalls);
        fail = false;
        var retry = hook.StopAsync();
        owner.Drain();
        Assert.True(await retry);
        Assert.Equal(new[] { new IntPtr(55), new IntPtr(55) }, attempts);
    }

    [Fact]
    public async Task Stop_RootsCallbackUntilTheOwnerHasActuallyExited()
    {
        var owner = new ManualOwner
        {
            PendingExit = new(TaskCreationOptions.RunContinuationsAsynchronously),
        };
        WeakReference? weak = null;
        var hook = new CrosslightWinEventHookLifetime(
            owner,
            c =>
            {
                weak = new WeakReference(c);
                return new IntPtr(56);
            },
            _ => true,
            (_, _, _, _, _, _, _) => { }
        );
        hook.Start();
        owner.Drain();
        var stopped = hook.StopAsync();
        owner.Drain();
        Assert.False(stopped.IsCompleted);
        GC.Collect();
        GC.WaitForPendingFinalizers();
        GC.Collect();
        Assert.True(
            weak!.IsAlive,
            "Native callback must stay rooted until the message owner exits, not an arbitrary queued barrier."
        );
        owner.PendingExit.SetResult(true);
        Assert.True(await stopped);
        GC.KeepAlive(hook);
    }

    [Fact]
    public async Task Stop_RepeatedWhilePending_SharesOneAttemptAndClosesOnce()
    {
        var owner = new ManualOwner
        {
            PendingExit = new(TaskCreationOptions.RunContinuationsAsynchronously),
        };
        var removes = 0;
        var hook = new CrosslightWinEventHookLifetime(
            owner,
            _ => new IntPtr(57),
            _ =>
            {
                removes++;
                return true;
            },
            (_, _, _, _, _, _, _) => { }
        );
        hook.Start();
        owner.Drain();
        var first = hook.StopAsync();
        Assert.Same(first, hook.StopAsync());
        owner.Drain();
        Assert.False(first.IsCompleted);
        owner.PendingExit.SetResult(true);
        Assert.True(await first);
        Assert.True(await hook.StopAsync());
        Assert.Equal(1, removes);
        Assert.Equal(1, owner.ExitCalls);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task Stop_DispatchFailure_CompletesFalseWithoutLosingTheLiveOwner(bool throws)
    {
        var owner = new ManualOwner();
        var removes = 0;
        var hook = new CrosslightWinEventHookLifetime(
            owner,
            _ => new IntPtr(58),
            _ =>
            {
                removes++;
                return true;
            },
            (_, _, _, _, _, _, _) => { }
        );
        hook.Start();
        owner.Drain();
        owner.ThrowPost = throws;
        owner.RejectPost = !throws;
        var attempt = hook.StopAsync();
        Assert.True(attempt.IsCompletedSuccessfully);
        Assert.False(await attempt);
        Assert.Equal(0, owner.ExitCalls);
        Assert.Equal(new IntPtr(58), hook.Status.Handle);
        Assert.True(hook.Status.CallbackRooted);
        Assert.Equal("dispatch-retained", hook.Status.Phase);
        owner.ThrowPost = false;
        owner.RejectPost = false;
        var retry = hook.StopAsync();
        owner.Drain();
        Assert.True(await retry);
        Assert.Equal(1, removes);
    }

    [Fact]
    public async Task Start_WhenNativeThrows_DoesNotKillTheOwnerAndCanRetire()
    {
        var owner = new ManualOwner();
        var hook = new CrosslightWinEventHookLifetime(
            owner,
            _ => throw new InvalidOperationException("injected install failure"),
            _ => throw new InvalidOperationException("No handle was installed"),
            (_, _, _, _, _, _, _) => { }
        );
        hook.Start();
        owner.Drain();
        var stopped = hook.StopAsync();
        owner.Drain();
        Assert.True(await stopped);
        Assert.Equal(1, owner.ExitCalls);
    }

    [Fact]
    public async Task Stop_DoesNotBlockItsCallerWhileNativeInstallationIsInFlight()
    {
        using var owner = new StaOwner();
        using var release = new ManualResetEventSlim();
        var installing = new TaskCompletionSource<bool>(
            TaskCreationOptions.RunContinuationsAsynchronously
        );
        var returned = new TaskCompletionSource<Task<bool>>(
            TaskCreationOptions.RunContinuationsAsynchronously
        );
        var hook = new CrosslightWinEventHookLifetime(
            owner,
            _ =>
            {
                installing.TrySetResult(true);
                if (!release.Wait(TimeSpan.FromSeconds(5)))
                    throw new TimeoutException("fixture release");
                return new IntPtr(59);
            },
            _ => true,
            (_, _, _, _, _, _, _) => { }
        );
        hook.Start();
        await installing.Task.WaitAsync(TimeSpan.FromSeconds(3));
        ThreadPool.QueueUserWorkItem(_ => returned.TrySetResult(hook.StopAsync()));
        Exception? blocked = null;
        try
        {
            var retirement = await returned.Task.WaitAsync(TimeSpan.FromSeconds(1));
            Assert.False(retirement.IsCompleted);
        }
        catch (Exception ex)
        {
            blocked = ex;
        }
        finally
        {
            release.Set();
        }
        var stopped = await returned.Task.WaitAsync(TimeSpan.FromSeconds(3));
        Assert.True(await stopped.WaitAsync(TimeSpan.FromSeconds(3)));
        Assert.Null(blocked);
    }

    [Fact]
    public async Task Stop_ReturnsPendingWhileCallbackConsumerIsBlocked()
    {
        using var owner = new StaOwner();
        using var release = new ManualResetEventSlim();
        var entered = new TaskCompletionSource<bool>(
            TaskCreationOptions.RunContinuationsAsynchronously
        );
        var returned = new TaskCompletionSource<Task<bool>>(
            TaskCreationOptions.RunContinuationsAsynchronously
        );
        CrosslightWinEventCallback? callback = null;
        var hook = new CrosslightWinEventHookLifetime(
            owner,
            c =>
            {
                callback = c;
                return new IntPtr(60);
            },
            _ => true,
            (_, _, _, _, _, _, _) =>
            {
                entered.TrySetResult(true);
                if (!release.Wait(TimeSpan.FromSeconds(5)))
                    throw new TimeoutException("fixture callback release");
            }
        );
        hook.Start();
        Assert.True(
            owner.TryPost(() => callback!(new IntPtr(60), 0x8002, IntPtr.Zero, 0, 0, 0, 0))
        );
        await entered.Task.WaitAsync(TimeSpan.FromSeconds(3));
        ThreadPool.QueueUserWorkItem(_ => returned.TrySetResult(hook.StopAsync()));
        Exception? blocked = null;
        try
        {
            var retirement = await returned.Task.WaitAsync(TimeSpan.FromSeconds(1));
            Assert.False(
                retirement.IsCompleted,
                "The owner callback is still running, so retirement must be pending."
            );
        }
        catch (Exception ex)
        {
            blocked = ex;
        }
        finally
        {
            // Release before asserting the RED so the fixture cannot deadlock on cleanup.
            release.Set();
        }
        var stopped = await returned.Task.WaitAsync(TimeSpan.FromSeconds(3));
        Assert.True(await stopped.WaitAsync(TimeSpan.FromSeconds(3)));
        Assert.Null(blocked);
    }

    [Theory]
    [InlineData("cancelled")]
    [InlineData("zero")]
    [InlineData("throw")]
    [InlineData("handle")]
    public async Task Stop_WhenCancelledStartupOwnerEndsBeforeStopPost_RetiresAfterNativeTermination(
        string installation
    )
    {
        using var owner = new AutonomousStaOwner(output.WriteLine);
        var installs = 0;
        var removes = 0;
        var hook = new CrosslightWinEventHookLifetime(
            owner,
            _ =>
            {
                installs++;
                return installation switch
                {
                    "zero" => IntPtr.Zero,
                    "throw" => throw new InvalidOperationException("injected install failure"),
                    _ => new IntPtr(61),
                };
            },
            _ =>
            {
                removes++;
                return true;
            },
            (_, _, _, _, _, _, _) => { },
            output.WriteLine,
            GetCurrentThreadId
        );
        hook.Start();
        if (installation == "cancelled")
            owner.EndBeforeNextPost = true; // Stop revokes first; owner drains/exits before its post.
        else
            Assert.True(await owner.EndAutonomouslyAsync().WaitAsync(TimeSpan.FromSeconds(3)));
        var stopped = hook.StopAsync();
        Assert.True(await stopped.WaitAsync(TimeSpan.FromSeconds(3)));
        Assert.True(owner.NativeEnded);
        Assert.Equal(installation == "cancelled" ? 0 : 1, installs);
        Assert.Equal(0, removes); // Thread termination removed its hooks; do not unhook on a new thread.
        Assert.Equal(0, owner.ExitCalls); // Evidence-only recovery must never try to shut down a live owner.
        Assert.False(hook.Status.CallbackRooted);
        Assert.Equal(IntPtr.Zero, hook.Status.Handle);
        Assert.Equal("retired", hook.Status.Phase);
    }

    [Fact]
    public async Task Stop_AfterPumpReturnsButBeforeNativeThreadEnds_KeepsCallbackRootedAndReturnsPending()
    {
        using var owner = new AutonomousStaOwner(output.WriteLine, holdNative: true);
        var hook = new CrosslightWinEventHookLifetime(
            owner,
            _ => new IntPtr(64),
            _ => true,
            (_, _, _, _, _, _, _) => { }
        );
        hook.Start();
        var ending = owner.EndAutonomouslyAsync();
        await owner.PumpReturned.Task.WaitAsync(TimeSpan.FromSeconds(3));
        var stopped = hook.StopAsync();
        try
        {
            Assert.False(
                stopped.IsCompleted,
                "Pump return is not native termination; rejected dispatch must await the OS signal."
            );
            Assert.False(owner.NativeEnded);
            Assert.True(hook.Status.CallbackRooted);
            Assert.Equal(new IntPtr(64), hook.Status.Handle);
            Assert.Equal(0, owner.ExitCalls);
        }
        finally
        {
            owner.ReleaseNative();
        }
        Assert.True(await ending.WaitAsync(TimeSpan.FromSeconds(3)));
        Assert.True(await stopped.WaitAsync(TimeSpan.FromSeconds(3)));
        Assert.False(hook.Status.CallbackRooted);
    }

    // A self-draining, windowless STA. Termination evidence comes from the real OS thread
    // object via the production observer, never from its queue/pump/finally marker.
    internal sealed class AutonomousStaOwner : ICrosslightStaOwner, IDisposable
    {
        private readonly BlockingCollection<Action> _queue = new();
        private readonly ManualResetEventSlim _run = new();
        private readonly ManualResetEventSlim _releaseNative = new(true);
        private readonly TaskCompletionSource<bool> _ended = new(
            TaskCreationOptions.RunContinuationsAsynchronously
        );
        private readonly CrosslightStaTermination _termination;
        private readonly Thread _thread;
        private volatile bool _returning;
        internal bool EndBeforeNextPost;
        internal int ExitCalls;
        internal bool NativeEnded => _termination.ThreadEnded;
        internal readonly TaskCompletionSource<bool> PumpReturned = new(
            TaskCreationOptions.RunContinuationsAsynchronously
        );

        internal AutonomousStaOwner(Action<string>? log = null, bool holdNative = false)
        {
            if (holdNative)
                _releaseNative.Reset();
            _termination = new(_ended, log);
            _thread = new Thread(() =>
            {
                _termination.TrackCurrentThread();
                _run.Wait();
                try
                {
                    foreach (var action in _queue.GetConsumingEnumerable())
                        action();
                }
                finally
                {
                    _returning = true;
                    _termination.PumpReturned(true);
                    PumpReturned.TrySetResult(true);
                    _releaseNative.Wait(TimeSpan.FromSeconds(5));
                }
            })
            {
                IsBackground = true,
                Name = "Crosslight-autonomous-test-STA-no-UI",
            };
            _thread.SetApartmentState(ApartmentState.STA);
            _thread.Start();
        }

        public bool TryPost(Action action)
        {
            if (EndBeforeNextPost)
            {
                EndBeforeNextPost = false;
                Assert.True(EndAutonomouslyAsync().Wait(TimeSpan.FromSeconds(3)));
                return false;
            }
            try
            {
                _queue.Add(action);
                return true;
            }
            catch (InvalidOperationException)
            {
                return false;
            }
        }

        internal Task<bool> EndAutonomouslyAsync()
        {
            _queue.CompleteAdding();
            _run.Set();
            return _ended.Task;
        }

        public Task<bool> ConfirmTerminatedAsync() =>
            _returning ? _ended.Task : Task.FromResult(false);

        public Task<bool> ExitAsync()
        {
            ExitCalls++;
            return EndAutonomouslyAsync();
        }

        internal void ReleaseNative() => _releaseNative.Set();

        public void Dispose()
        {
            ReleaseNative();
            EndAutonomouslyAsync();
            Assert.True(_thread.Join(TimeSpan.FromSeconds(3)));
            _queue.Dispose();
            _run.Dispose();
            _releaseNative.Dispose();
        }
    }

    internal sealed class ManualOwner : ICrosslightStaOwner
    {
        internal readonly Queue<Action> Queue = new();
        internal int ExitCalls;
        internal bool RejectPost = false;
        internal bool ThrowPost = false;
        internal bool ThrowExit = false;
        internal TaskCompletionSource<bool>? PendingExit;

        public bool TryPost(Action action)
        {
            if (ThrowPost)
                throw new InvalidOperationException("injected dispatch failure");
            if (RejectPost)
                return false;
            Queue.Enqueue(action);
            return true;
        }

        public Task<bool> ExitAsync()
        {
            ExitCalls++;
            if (ThrowExit)
                throw new InvalidOperationException("injected owner exit failure");
            return PendingExit?.Task ?? Task.FromResult(true);
        }

        internal void Drain()
        {
            while (Queue.Count > 0)
                Queue.Dequeue()();
        }
    }

    internal sealed class StaOwner : ICrosslightStaOwner, IDisposable
    {
        private readonly BlockingCollection<Action> _queue = new();
        private readonly TaskCompletionSource<bool> _exited = new(
            TaskCreationOptions.RunContinuationsAsynchronously
        );
        private readonly Thread _thread;
        internal ApartmentState Apartment;

        public StaOwner()
        {
            _thread = new Thread(() =>
            {
                Apartment = Thread.CurrentThread.GetApartmentState();
                try
                {
                    foreach (var work in _queue.GetConsumingEnumerable())
                        work();
                }
                finally
                {
                    _exited.TrySetResult(true);
                }
            })
            {
                IsBackground = true,
                Name = "Crosslight-test-STA-no-UI",
            };
            _thread.SetApartmentState(ApartmentState.STA);
            _thread.Start();
        }

        public bool TryPost(Action action)
        {
            try
            {
                _queue.Add(action);
                return true;
            }
            catch (InvalidOperationException)
            {
                return false;
            }
        }

        public Task<bool> ExitAsync()
        {
            _queue.CompleteAdding();
            return _exited.Task;
        }

        public void Dispose()
        {
            _queue.CompleteAdding();
            Assert.True(_thread.Join(TimeSpan.FromSeconds(3)));
            _queue.Dispose();
        }
    }
}
