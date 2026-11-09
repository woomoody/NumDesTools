using System.Reflection;

namespace NumDesTools.Tests;

public sealed class InteractionHistoryLifetimeTests
{
    [Fact]
    public void ClosingAnUnshownBubble_ReleasesSingletonAndInvalidatesGeneration()
    {
        Exception? failure = null;
        var thread = new Thread(() =>
        {
            try
            {
                var instance = typeof(CellGitHistoryTip).GetField(
                    "_instance",
                    BindingFlags.Static | BindingFlags.NonPublic
                )!;
                var cancellation = typeof(CellGitHistoryService).GetField(
                    "_cts",
                    BindingFlags.Static | BindingFlags.NonPublic
                )!;
                var tip = (CellGitHistoryTip)
                    Activator.CreateInstance(typeof(CellGitHistoryTip), nonPublic: true)!;
                var window = (System.Windows.Window)
                    typeof(CellGitHistoryTip)
                        .GetField("_window", BindingFlags.Instance | BindingFlags.NonPublic)!
                        .GetValue(tip)!;
                var timer = (IDisposable)
                    typeof(CellGitHistoryTip)
                        .GetField("_scrollTimer", BindingFlags.Instance | BindingFlags.NonPublic)!
                        .GetValue(tip)!;
                var refresh = (HistoryRefreshQueue)
                    typeof(CellGitHistoryController)
                        .GetField("RefreshQueue", BindingFlags.Static | BindingFlags.NonPublic)!
                        .GetValue(null)!;
                using var pending = new CancellationTokenSource();
                instance.SetValue(null, tip);
                cancellation.SetValue(null, pending);
                var generation = refresh.Begin();
                try
                {
                    Assert.False(window.IsVisible);
                    Assert.Equal(
                        IntPtr.Zero,
                        new System.Windows.Interop.WindowInteropHelper(window).Handle
                    );
                    window.Close(); // object lifetime only: never Show / EnsureHandle / Excel
                    Assert.Null(instance.GetValue(null));
                    Assert.False(refresh.IsCurrent(generation));
                    Assert.True(pending.IsCancellationRequested);
                }
                finally
                {
                    timer.Dispose();
                    instance.SetValue(null, null);
                    cancellation.SetValue(null, null);
                }
            }
            catch (Exception ex)
            {
                failure = ex;
            }
        });
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        Assert.True(thread.Join(10000));
        if (failure != null)
            System.Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(failure).Throw();
    }

    [Fact]
    public void DisableWhileInactive_CancelsAndInvalidatesWithoutCreatingBubble()
    {
        var type = typeof(CellGitHistoryController);
        var active = type.GetProperty(nameof(CellGitHistoryController.IsActive))!;
        Assert.False((bool)active.GetValue(null)!);
        var instance = typeof(CellGitHistoryTip).GetField(
            "_instance",
            BindingFlags.Static | BindingFlags.NonPublic
        )!;
        var cancellation = typeof(CellGitHistoryService).GetField(
            "_cts",
            BindingFlags.Static | BindingFlags.NonPublic
        )!;
        var refresh = (HistoryRefreshQueue)
            type.GetField("RefreshQueue", BindingFlags.Static | BindingFlags.NonPublic)!
                .GetValue(null)!;
        using var pending = new CancellationTokenSource();
        cancellation.SetValue(null, pending);
        var generation = refresh.Begin();
        try
        {
            CellGitHistoryController.Disable();
            Assert.True(pending.IsCancellationRequested);
            Assert.False(refresh.IsCurrent(generation));
            Assert.Null(instance.GetValue(null));
            CellGitHistoryController.Disable();
        }
        finally
        {
            cancellation.SetValue(null, null);
        }
    }

    [Fact]
    public void ClearWithoutWindow_CancelsPendingQuery_WithoutCreatingSingleton()
    {
        var instance = typeof(CellGitHistoryTip).GetField(
            "_instance",
            BindingFlags.Static | BindingFlags.NonPublic
        )!;
        var cancellation = typeof(CellGitHistoryService).GetField(
            "_cts",
            BindingFlags.Static | BindingFlags.NonPublic
        )!;
        Assert.Null(instance.GetValue(null));
        using var pending = new CancellationTokenSource();
        cancellation.SetValue(null, pending);
        try
        {
            CellGitHistoryTip.ClearExistingBubble();
            Assert.True(pending.IsCancellationRequested);
            Assert.Null(instance.GetValue(null));
        }
        finally
        {
            cancellation.SetValue(null, null);
        }
    }
}
