using System.Reflection;

namespace NumDesTools.Tests;

public sealed class ShutdownCompletionTests
{
    [Fact]
    public async Task PendingRetirement_DoesNotBlockOrCompleteBeforeAcknowledgement()
    {
        var retirement = new TaskCompletionSource<bool>(
            TaskCreationOptions.RunContinuationsAsynchronously
        );
        var calls = 0;
        var completion = After(retirement.Task, () => calls++);
        Assert.False(completion.IsCompleted);
        Assert.Equal(0, calls);
        retirement.SetResult(true);
        Assert.True(await completion.WaitAsync(TimeSpan.FromSeconds(3)));
        Assert.Equal(1, calls);
    }

    [Fact]
    public async Task RefusedRetirement_DoesNotRunFinalCollection()
    {
        var calls = 0;
        Assert.False(await After(Task.FromResult(false), () => calls++));
        Assert.Equal(0, calls);
    }

    [Fact]
    public async Task RetirementFailure_PreservesTheOriginalErrorWithoutFinalCollection()
    {
        var failure = new InvalidOperationException("native owner exit refused");
        var calls = 0;
        var completion = After(Task.FromException<bool>(failure), () => calls++);
        Assert.Same(failure, await Assert.ThrowsAsync<InvalidOperationException>(() => completion));
        Assert.Equal(0, calls);
    }

    [Fact]
    public async Task FinalizerSchedulingFailure_IsObservedAsItsOriginalError()
    {
        var failure = new InvalidOperationException("collection queue refused");
        var completion = After(Task.FromResult(true), () => throw failure);
        Assert.Same(failure, await Assert.ThrowsAsync<InvalidOperationException>(() => completion));
    }

    [Fact]
    public async Task PendingCompletion_DoesNotFlowTheCallingExecutionContext()
    {
        var ambient = new AsyncLocal<object?>();
        ambient.Value = new object();
        var retirement = new TaskCompletionSource<bool>(
            TaskCreationOptions.RunContinuationsAsynchronously
        );
        object? observed = new object();
        var completion = After(retirement.Task, () => observed = ambient.Value);
        ambient.Value = null;
        retirement.SetResult(true);
        Assert.True(await completion.WaitAsync(TimeSpan.FromSeconds(3)));
        Assert.Null(observed);
    }

    [Fact]
    public void RetiredRootCompletion_RunsOnceAndPreservesFailedSchedulingForRetry()
    {
        var pending = new System.Runtime.CompilerServices.StrongBox<int>(1);
        var calls = 0;
        var failure = new InvalidOperationException("queue refused");
        var thrown = Assert.Throws<TargetInvocationException>(() =>
            CompleteRoot(pending, () => throw failure)
        );
        Assert.Same(failure, thrown.InnerException);
        Assert.Equal(1, pending.Value);
        CompleteRoot(pending, () => calls++);
        CompleteRoot(pending, () => calls++);
        Assert.Equal(1, calls);
        Assert.Equal(0, pending.Value);
    }

    private static void CompleteRoot(
        System.Runtime.CompilerServices.StrongBox<int> pending,
        Action collect
    )
    {
        var type =
            typeof(NumDesAddIn).Assembly.GetType("NumDesTools.ShutdownCompletion")
            ?? typeof(ShutdownCompletionTests).Assembly.GetType("NumDesTools.ShutdownCompletion");
        Assert.NotNull(type);
        var method = type.GetMethod(
            "CompleteRetiredRoot",
            BindingFlags.Static | BindingFlags.NonPublic
        );
        Assert.NotNull(method);
        method.Invoke(null, [pending, collect]);
    }

    private static Task<bool> After(Task<bool> retirement, Action completed)
    {
        var type =
            typeof(NumDesAddIn).Assembly.GetType("NumDesTools.ShutdownCompletion")
            ?? typeof(ShutdownCompletionTests).Assembly.GetType("NumDesTools.ShutdownCompletion");
        Assert.NotNull(type);
        var method = type.GetMethod(
            "AfterRetirement",
            BindingFlags.Static | BindingFlags.NonPublic
        );
        Assert.NotNull(method);
        return (Task<bool>)method.Invoke(null, [retirement, completed])!;
    }
}
