namespace NumDesTools;

public partial class CellSelectChangePro
{
    private Application? _app;
    private bool _disposed;
    private bool _enabled;
    private long _generation;
    private InteractionEventSubscriptions? _subscriptions;
    private object? _subscriptionTicket;

    // Keep caption/Ribbon presentation outside the event-ownership tests;
    // the normal Excel path retains the original notification exactly.
    private static System.Action _notifyPreviewDisabled = () =>
    {
        NumDesAddIn.LabelTextRoleDataPreview = "角色数据预览：关闭";
        NumDesAddIn.CustomRibbon.InvalidateControl("Button14");
    };

    /// <summary>
    /// Raised only when leaving the role sheet automatically turns preview off,
    /// after the caption becomes closed. The host may persist that intent;
    /// ordinary Disable/Shutdown must not erase the user's reload preference.
    /// </summary>
    public event System.Action? AutomaticallyDisabled;

    private void NotifyAutomaticallyDisabled(Application app, long generation)
    {
        if (!IsCurrentAutomaticStop(app, generation))
            return;
        _notifyPreviewDisabled();
        if (!IsCurrentAutomaticStop(app, generation))
            return;
        foreach (var callback in AutomaticallyDisabled?.GetInvocationList() ?? [])
        {
            if (!IsCurrentAutomaticStop(app, generation))
                return;
            ((System.Action)callback)();
        }
    }

    public bool IsEnabled => _enabled;
    public IReadOnlyList<Exception> DetachFailures =>
        _subscriptions?.DetachFailures ?? Array.Empty<Exception>();

    /// <summary>Keep this owner until a later stop successfully detaches its listener.</summary>
    public bool HasPendingCleanup => !_enabled && _app is not null;

    public void Enable(Application app)
    {
        ObjectDisposedException.ThrowIf(_disposed, this);
        ArgumentNullException.ThrowIfNull(app);
        if (_enabled && ReferenceEquals(_app, app))
            return;
        var generation = ++_generation;
        _enabled = false;
        if (_app is not null && !ReferenceEquals(_app, app))
        {
            DetachPreviewSubscriptions();
            if (_disposed || generation != _generation)
                return;
            if (_app is not null)
                throw new InvalidOperationException(
                    "Previous role preview listeners still require cleanup."
                );
        }
        _app = app;
        if (_subscriptions is null)
        {
            var ticket = _subscriptionTicket = new object();
            void Selection(object sh, Range range)
            {
                if (ReferenceEquals(ticket, _subscriptionTicket) && ReferenceEquals(_app, app))
                    GetCellValueMulti(sh, range);
            }
            _subscriptions = new(
                (
                    () => app.SheetSelectionChange += Selection,
                    () => app.SheetSelectionChange -= Selection
                )
            );
        }
        var subscriptions = _subscriptions;
        var attached = subscriptions.Attach();
        if (!attached && !subscriptions.HasPendingCleanup && ReferenceEquals(_subscriptions, subscriptions))
            DetachPreviewSubscriptions();
        if (attached && !_disposed && generation == _generation)
            _enabled = true;
    }

    public void Disable() => StopPreview();

    private long StopPreview()
    {
        var generation = ++_generation;
        _enabled = false;
        DetachPreviewSubscriptions();
        return generation;
    }

    private void DetachPreviewSubscriptions()
    {
        if (_subscriptions is not null && !_subscriptions.TryDetach())
            return;
        _subscriptions = null;
        _subscriptionTicket = null;
        _app = null;
    }

    /// <summary>
    /// Permanently stop this preview. Return true only after every listener is
    /// detached; callers must retain this instance and retry while false.
    /// </summary>
    public bool Shutdown()
    {
        _disposed = true;
        Disable();
        return !HasPendingCleanup;
    }

    public void Dispose() => Shutdown();

    private bool IsCurrentPreview(Application app, long generation) =>
        !_disposed && _enabled && generation == _generation && ReferenceEquals(_app, app);

    // A successful detach clears _app, but the stop ticket still binds this
    // synchronous notification to the original owner and exact retired activation.
    private bool IsCurrentAutomaticStop(Application app, long generation) =>
        !_disposed && !_enabled && generation == _generation
        && (_app is null || ReferenceEquals(_app, app));
}
