namespace NumDesTools.Tests;

public sealed class CrosslightStaTerminationTests(Xunit.Abstractions.ITestOutputHelper output)
{
    [Fact]
    public void DiagnosticFailure_CannotEscapePumpCleanup()
    {
        var done = new TaskCompletionSource<bool>(
            TaskCreationOptions.RunContinuationsAsynchronously
        );
        var termination = new CrosslightStaTermination(
            done,
            _ => throw new InvalidOperationException("injected logger failure")
        );
        Assert.Null(Record.Exception(() => termination.PumpReturned(false)));
        Assert.False(done.Task.IsCompleted);
    }

    [Fact]
    public async Task Completion_WaitsForNativeThreadSignal_NotJustPumpReturn()
    {
        var done = new TaskCompletionSource<bool>(
            TaskCreationOptions.RunContinuationsAsynchronously
        );
        var pumpReturned = new TaskCompletionSource<bool>(
            TaskCreationOptions.RunContinuationsAsynchronously
        );
        var termination = new CrosslightStaTermination(done, output.WriteLine);
        using var releaseThread = new ManualResetEventSlim();
        Exception? failure = null;
        var thread = new Thread(() =>
        {
            try
            {
                termination.TrackCurrentThread();
                termination.PumpReturned(true);
                pumpReturned.TrySetResult(true);
                if (!releaseThread.Wait(TimeSpan.FromSeconds(5)))
                    throw new TimeoutException("Fixture release was not signaled");
            }
            catch (Exception ex)
            {
                failure = ex;
                pumpReturned.TrySetException(ex);
            }
        })
        {
            IsBackground = true,
            Name = "Crosslight-native-exit-test-no-GUI",
        };
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        try
        {
            await pumpReturned.Task.WaitAsync(TimeSpan.FromSeconds(3));
            Assert.False(done.Task.IsCompleted, "A returned pump is not a terminated native STA.");
            Assert.False(termination.ThreadEnded);
        }
        finally
        {
            releaseThread.Set();
            Assert.True(thread.Join(TimeSpan.FromSeconds(3)));
        }
        Assert.Null(failure);
        Assert.True(await done.Task.WaitAsync(TimeSpan.FromSeconds(3)));
        Assert.True(termination.ThreadEnded);
    }
}
