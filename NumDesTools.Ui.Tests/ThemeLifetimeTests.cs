using System.Runtime.CompilerServices;
using System.Windows.Controls;
using NumDesTools.UI;

[assembly: CollectionBehavior(DisableTestParallelization = true)]

public class ThemeLifetimeTests
{
    [Fact]
    public void StaticThemePublisher_DoesNotRetainAbandonedControl()
    {
        ThemeService.Reset();
        WeakReference? weak = null;
        OnSta(() => weak = CreateAbandonedControl());
        Collect();
        Assert.False(weak!.IsAlive);
        ThemeService.Raise(); // prune dead registrations
        Assert.Equal(0, ThemeService.SubscriberCount);
    }

    [Fact]
    public void RepeatedSubscription_HasOneLiveHandler()
    {
        ThemeService.Reset();
        OnSta(() =>
        {
            var control = new UserControl();
            ThemeRefreshHelper.Subscribe(control);
            ThemeRefreshHelper.Subscribe(control);
            Assert.Equal(1, ThemeService.SubscriberCount);
            GC.KeepAlive(control);
        });
    }

    [Fact]
    public void DisposeToken_StopsQueuedRefresh_AndUnsubscribesIdempotently()
    {
        ThemeService.Reset();
        OnSta(() =>
        {
            var control = new ProbeControl();
            var token = ThemeRefreshHelper.Subscribe(control, static p => p.Refreshes++);
            Assert.Same(token, ThemeRefreshHelper.Subscribe(control));
            var publisher = new Thread(ThemeService.Raise);
            publisher.Start();
            Assert.True(publisher.Join(5000)); // must not Dispatcher.Invoke deadlock
            token.Dispose();
            token.Dispose();
            var frame = new System.Windows.Threading.DispatcherFrame();
            control.Dispatcher.BeginInvoke(
                System.Windows.Threading.DispatcherPriority.ApplicationIdle,
                new Action(() => frame.Continue = false)
            );
            System.Windows.Threading.Dispatcher.PushFrame(frame);
            Assert.Equal(0, control.Refreshes);
            Assert.Equal(0, ThemeService.SubscriberCount);
        });
    }

    [Fact]
    public void HiddenOrReparentedControl_KeepsSubscription_UntilExplicitRelease()
    {
        ThemeService.Reset();
        OnSta(() =>
        {
            var control = new ProbeControl();
            ThemeRefreshHelper.Subscribe(control, static p => p.Refreshes++);
            var parent = new Grid();
            parent.Children.Add(control);
            control.Visibility = System.Windows.Visibility.Collapsed;
            control.RaiseEvent(
                new System.Windows.RoutedEventArgs(System.Windows.FrameworkElement.UnloadedEvent)
            );
            parent.Children.Remove(control);
            parent.Children.Add(control);
            ThemeService.Raise();
            Assert.Equal(1, control.Refreshes);
            ThemeRefreshHelper.Release(control);
            ThemeService.Raise();
            Assert.Equal(1, control.Refreshes);
            Assert.Equal(0, ThemeService.SubscriberCount);
        });
    }

    [Fact]
    public void DestroyTree_ReleasesNestedSubscriptions_AndDisposesContent()
    {
        ThemeService.Reset();
        OnSta(() =>
        {
            var root = new ProbeControl();
            var child = new ProbeControl();
            root.Content = child;
            ThemeRefreshHelper.Subscribe(root);
            ThemeRefreshHelper.Subscribe(child);
            TaskPaneContentLifetime.Destroy(root);
            Assert.Equal(0, ThemeService.SubscriberCount);
            Assert.Equal(1, root.Disposals);
            Assert.Equal(1, child.Disposals);
        });
    }

    [Fact]
    public void RepeatedCreationAndDestruction_DoesNotAccumulateSubscribersOrControls()
    {
        ThemeService.Reset();
        var weak = new List<WeakReference>();
        OnSta(() =>
        {
            for (var i = 0; i < 50; i++)
                weak.Add(CreateAndDestroy());
        });
        Collect();
        Assert.All(weak, item => Assert.False(item.IsAlive));
        Assert.Equal(0, ThemeService.SubscriberCount);
    }

    [Fact]
    public void KeptTokenAndBoundCallback_DoNotRootAbandonedControl()
    {
        ThemeService.Reset();
        WeakReference? weak = null;
        IDisposable? token = null;
        OnSta(() => (weak, token) = CreateCapturingSubscription());
        Collect();
        Assert.False(weak!.IsAlive);
        token!.Dispose();
        Assert.Equal(0, ThemeService.SubscriberCount);
        GC.KeepAlive(token);
    }

    [MethodImpl(MethodImplOptions.NoInlining)]
    private static (WeakReference, IDisposable) CreateCapturingSubscription()
    {
        var control = new ProbeControl();
        var token = ThemeRefreshHelper.Subscribe(control, _ => control.Refreshes++);
        return (new WeakReference(control), token);
    }

    [Fact]
    public void FailingChildDispose_DoesNotLeaveOtherThemeSubscriptionsAttached()
    {
        ThemeService.Reset();
        OnSta(() =>
        {
            var root = new ProbeControl();
            var child = new FailingControl();
            root.Content = child;
            ThemeRefreshHelper.Subscribe(root);
            ThemeRefreshHelper.Subscribe(child);
            TaskPaneContentLifetime.Destroy(root);
            Assert.Equal(0, ThemeService.SubscriberCount);
            Assert.Equal(1, root.Disposals);
        });
    }

    private sealed class FailingControl : UserControl, IDisposable
    {
        public void Dispose() => throw new InvalidOperationException("fixture cleanup failure");
    }

    [MethodImpl(MethodImplOptions.NoInlining)]
    private static WeakReference CreateAndDestroy()
    {
        var control = new ProbeControl();
        // A bound closure must also be safe: publisher may not root callback state.
        ThemeRefreshHelper.Subscribe(control, _ => control.Refreshes++);
        TaskPaneContentLifetime.Destroy(control);
        return new WeakReference(control);
    }

    private sealed class ProbeControl : UserControl, IDisposable
    {
        internal int Refreshes;
        internal int Disposals;

        public void Dispose() => Disposals++;
    }

    [MethodImpl(MethodImplOptions.NoInlining)]
    private static WeakReference CreateAbandonedControl()
    {
        var control = new UserControl();
        ThemeRefreshHelper.Subscribe(control);
        return new WeakReference(control);
    }

    internal static void Collect()
    {
        for (int i = 0; i < 3; i++)
        {
            GC.Collect();
            GC.WaitForPendingFinalizers();
            GC.Collect();
        }
    }

    internal static void OnSta(Action body)
    {
        Exception? error = null;
        var thread = new Thread(() =>
        {
            try
            {
                body();
            }
            catch (Exception ex)
            {
                error = ex;
            }
            finally
            {
                System.Windows.Threading.Dispatcher.CurrentDispatcher.InvokeShutdown();
            }
        });
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        Assert.True(thread.Join(TimeSpan.FromSeconds(10)));
        if (error != null)
            System.Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(error).Throw();
    }
}

namespace NumDesTools.UI
{
    internal static class ThemeService
    {
        internal static event Action? ModeChanged;
        internal static int SubscriberCount => ModeChanged?.GetInvocationList().Length ?? 0;

        internal static void Raise() => ModeChanged?.Invoke();

        internal static void Reset() => ModeChanged = null;
    }
}

namespace NumDesTools
{
    internal static class PluginLog
    {
        internal static void Verbose(string message) { }

        internal static void Write(string message) { }
    }
}
