using System.Threading.Tasks;
using System.Windows;
using System.Windows.Forms.Integration;
using NumDesTools.UI;

namespace NumDesTools;

public partial class NumDesCTP
{
    private static readonly Dictionary<CustomTaskPane, NumDesCtpDeferredAction> _closeChecks =
        new();
    private static readonly NumDesCtpContentReservations _contentReservations = new();

    /// <summary>Replacement for the add-in's unowned two-second close check. Call on Excel's thread.</summary>
    public static Task ConfirmClosedAsync(
        CustomTaskPane pane,
        string logMessage,
        System.Action onClosed
    ) => ConfirmClosedAsync(pane, logMessage, onClosed, null);

    /// <summary>The optional owner check must only inspect the caller's current workbook/window on the macro thread.</summary>
    public static Task ConfirmClosedAsync(
        CustomTaskPane pane,
        string logMessage,
        System.Action onClosed,
        Func<bool>? ownerIsCurrent
    )
    {
        var name = ctpsWPF.FirstOrDefault(pair => ReferenceEquals(pair.Value, pane)).Key;
        var generation = _lifetime.Capture();
        if (name == null || generation == null || _clearingPanels)
            return Task.CompletedTask;
        CancelCloseCheck(pane);
        var check = new NumDesCtpDeferredAction(
            () =>
                IsSessionCurrent(generation)
                && ctpsWPF.TryGetValue(name, out var current)
                && ReferenceEquals(current, pane)
                && (ownerIsCurrent?.Invoke() ?? true),
            () => !pane.Visible,
            () =>
            {
                PluginLog.Verbose(logMessage);
                onClosed();
            },
            ex => PluginLog.Write($"[CTP] close confirmation failed (not applied): {ex}")
        );
        _closeChecks[pane] = check;
        return check.QueueAfterAsync(
            () => Task.Delay(2000),
            work => ExcelAsyncUtil.QueueAsMacro(() => work())
        );
    }

    private static void CancelCloseCheck(CustomTaskPane pane)
    {
        if (pane != null && _closeChecks.Remove(pane, out var check))
            check.Cancel();
    }

    private static void CancelCloseChecks()
    {
        foreach (var check in _closeChecks.Values)
            check.Cancel();
        _closeChecks.Clear();
    }

    /// <summary>Call on the Excel thread after AppServices.Init, before attaching UI events.</summary>
    public static void Initialize()
    {
        _lifetime.Initialize();
    }

    /// <summary>End the add-in session. Unlike DisposeAll, only Initialize can reopen it.</summary>
    public static void Shutdown()
    {
        _lifetime.Shutdown();
        DisposeAll();
    }

    private static bool IsSessionCurrent(object generation)
    {
        return !_clearingPanels && _lifetime.IsCurrent(generation);
    }

    private static bool IsCreationCurrent(NumDesCtpLifetimeState.Creation request)
    {
        return !_clearingPanels && _lifetime.IsCurrent(request);
    }

    private static bool ConfigureCandidate(
        CustomTaskPane pane,
        SelfControl host,
        int width,
        MsoCTPDockPosition dockPosition,
        NumDesCtpLifetimeState.Creation request
    )
    {
        if (!IsCreationCurrent(request) || host.IsDisposed)
            return false;
        pane.DockPosition = dockPosition;
        if (!IsCreationCurrent(request) || host.IsDisposed)
            return false;
        pane.Width = width;
        if (!IsCreationCurrent(request) || host.IsDisposed)
            return false;
        pane.Visible = true;
        return IsCreationCurrent(request) && !host.IsDisposed;
    }

    private static bool IsCurrentWpfPane(string name, CustomTaskPane pane, object generation) =>
        IsSessionCurrent(generation)
        && ctpsWPF.TryGetValue(name, out var current)
        && ReferenceEquals(current, pane)
        && _wpfHosts.TryGetValue(name, out var host)
        && !host.IsDisposed;

    private static bool IsBorrowedContent(System.Windows.Controls.UserControl content) =>
        _contentReservations.IsReserved(content)
        || _contentRollbacks.Values.Any(pending => ReferenceEquals(pending.Content, content))
        || content.Parent != null
        || System.Windows.Media.VisualTreeHelper.GetParent(content) != null
        || PresentationSource.FromVisual(content) != null
        || _wpfHosts.Values.Any(host => ReferenceEquals(host.Tag, content));

    private static void DestroyUnadoptedContent(System.Windows.Controls.UserControl content)
    {
        if (!IsBorrowedContent(content))
            TaskPaneContentLifetime.Destroy(content);
    }

    private static void ReleaseWpfContent(SelfControl host, DependencyObject? preserve = null)
    {
        // Keep the content here until Disposed: ElementHost may already have cleared Child.
        var content = host.Tag as DependencyObject;
        host.Tag = null;
        if (content == null || ReferenceEquals(content, preserve))
            return;
        try
        {
            TaskPaneContentLifetime.Destroy(content);
        }
        catch (Exception ex)
        {
            PluginLog.Write($"[CTP] content cleanup failed: {ex}");
        }
    }

    private static void DisposeWpfHost(SelfControl host, DependencyObject? preserve = null)
    {
        var failures = new List<Exception>();
        Attempt(() => RetryContentRollback(host));
        ReleaseWpfContent(host, preserve);
        if (!host.IsDisposed)
        {
            Attempt(() =>
            {
                foreach (Control control in host.Controls)
                    if (control is ElementHost elementHost)
                        elementHost.Child = null;
            });
            Attempt(host.Dispose);
        }
        if (failures.Count != 0)
            throw new AggregateException(
                "CTP host cleanup is incomplete; retry retained.",
                failures
            );
        return;

        void Attempt(System.Action cleanup)
        {
            try
            {
                cleanup();
            }
            catch (Exception ex)
            {
                failures.Add(ex);
            }
        }
    }

    private static void OnWpfHostDisposed(string name, SelfControl host)
    {
        ReleaseWpfContent(host);
        // Host disposal is not confirmation that Office deleted its native pane.
        // Keep both owners until DeleteCTP/DisposeAll explicitly completes cleanup.
        if (_wpfHosts.TryGetValue(name, out var current) && ReferenceEquals(current, host))
        {
            if (ctpsWPF.TryGetValue(name, out var pane))
                CancelCloseCheck(pane);
        }
    }

    private static void OnWinFormsHostDisposed(string name, SelfControl host)
    {
        // Do not call native Delete recursively from the host's Disposed event,
        // and do not discard the pane owner before an explicit cleanup attempt.
    }
}
