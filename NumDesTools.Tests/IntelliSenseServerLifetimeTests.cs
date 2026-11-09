using System.Reflection;
using ExcelDna.IntelliSense;

namespace NumDesTools.Tests;

public sealed class IntelliSenseServerLifetimeTests
{
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Uninstall_ReleasesHelperOnlyAfterServerHasStopped(bool remainsActive)
    {
        var method = CleanupMethod();
        var helper = new object();
        StoppedServer._helper = helper;
        StoppedServer._isActive = true;
        var called = false;
        Action stop = () =>
        {
            Assert.Same(helper, StoppedServer._helper);
            called = true;
            StoppedServer._isActive = remainsActive;
        };
        try
        {
            method.Invoke(null, [stop, typeof(StoppedServer)]);
            Assert.True(called);
            if (remainsActive)
                Assert.Same(helper, StoppedServer._helper);
            else
                Assert.Null(StoppedServer._helper);
        }
        finally
        {
            StoppedServer._helper = null;
            StoppedServer._isActive = false;
        }
    }

    [Fact]
    public void Uninstall_FailureRetainsHelperAndOriginalException()
    {
        var method = CleanupMethod();
        var helper = new object();
        StoppedServer._helper = helper;
        StoppedServer._isActive = true;
        var failure = new InvalidOperationException("native stop refused");
        try
        {
            var thrown = Assert.Throws<TargetInvocationException>(() =>
                method.Invoke(null, [(Action)(() => throw failure), typeof(StoppedServer)])
            );
            Assert.Same(failure, thrown.InnerException);
            Assert.Same(helper, StoppedServer._helper);
        }
        finally
        {
            StoppedServer._helper = null;
            StoppedServer._isActive = false;
        }
    }

    [Fact]
    public void PinnedDependency_HasTheReviewedStoppedServerRootShape()
    {
        var type = typeof(IntelliSenseServer);
        var flags = BindingFlags.Static | BindingFlags.NonPublic;
        Assert.Equal(typeof(bool), type.GetField("_isActive", flags)?.FieldType);
        var helper = type.GetField("_helper", flags);
        Assert.NotNull(helper);
        Assert.True(typeof(IDisposable).IsAssignableFrom(helper.FieldType));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void CompleteUninstall_QueuesOneCollectionAfterBorrowedReferencesEnd(bool rootsReleased)
    {
        var method = CompletionMethod();
        var events = new List<string>();
        Action? scheduled = null;
        Action release = () => events.Add("release");
        Action<Action> queue = work =>
        {
            Assert.Null(scheduled);
            events.Add("queue");
            scheduled = work;
        };
        Action collect = () => events.Add("collect");
        method.Invoke(null, [rootsReleased, release, queue, collect]);
        Assert.Equal(rootsReleased ? ["release", "queue"] : new[] { "release" }, events);
        if (rootsReleased)
        {
            Assert.NotNull(scheduled);
            scheduled();
            Assert.Equal(["release", "queue", "collect"], events);
        }
        else
            Assert.Null(scheduled);
    }

    [Fact]
    public void CompleteUninstall_DoesNotCollectAcrossFailedOwnerCleanup()
    {
        var method = CompletionMethod();
        var failure = new InvalidOperationException("owner cleanup refused");
        var queued = 0;
        var thrown = Assert.Throws<TargetInvocationException>(() =>
            method.Invoke(
                null,
                [
                    true,
                    (Action)(() => throw failure),
                    (Action<Action>)(_ => queued++),
                    (Action)(() => { }),
                ]
            )
        );
        Assert.Same(failure, thrown.InnerException);
        Assert.Equal(0, queued);
    }

    [Fact]
    public async Task CollectionWorker_DoesNotRetainCallingExecutionContext()
    {
        var type = typeof(NumDesAddIn).Assembly.GetType("NumDesTools.IntelliSenseServerLifetime")!;
        var queue = type.GetMethod(
            "QueueCollection",
            BindingFlags.Static | BindingFlags.NonPublic
        )!;
        var ambient = new AsyncLocal<string?> { Value = "owned caller context" };
        var wasSuppressed = ExecutionContext.IsFlowSuppressed();
        var result = new TaskCompletionSource<(bool Pool, string? Ambient)>(
            TaskCreationOptions.RunContinuationsAsynchronously
        );
        try
        {
            queue.Invoke(
                null,
                [
                    (Action)(
                        () =>
                            result.SetResult(
                                (Thread.CurrentThread.IsThreadPoolThread, ambient.Value)
                            )
                    ),
                ]
            );
            var observed = await result.Task.WaitAsync(TimeSpan.FromSeconds(5));
            Assert.True(observed.Pool);
            Assert.Null(observed.Ambient);
            Assert.Equal("owned caller context", ambient.Value);
            Assert.Equal(wasSuppressed, ExecutionContext.IsFlowSuppressed());
        }
        finally
        {
            ambient.Value = null;
        }
    }

    private static MethodInfo CompletionMethod()
    {
        var type = typeof(NumDesAddIn).Assembly.GetType("NumDesTools.IntelliSenseServerLifetime");
        Assert.NotNull(type);
        var method = type.GetMethod(
            "CompleteUninstall",
            BindingFlags.Static | BindingFlags.NonPublic,
            [typeof(bool), typeof(Action), typeof(Action<Action>), typeof(Action)]
        );
        Assert.NotNull(method);
        return method;
    }

    private static MethodInfo CleanupMethod()
    {
        var type = typeof(NumDesAddIn).Assembly.GetType("NumDesTools.IntelliSenseServerLifetime");
        Assert.NotNull(type);
        var method = type.GetMethod(
            "Uninstall",
            BindingFlags.Static | BindingFlags.NonPublic,
            [typeof(Action), typeof(Type)]
        );
        Assert.NotNull(method);
        return method;
    }

    private static class StoppedServer
    {
        internal static bool _isActive;
        internal static object? _helper;
    }
}
