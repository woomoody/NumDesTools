namespace NumDesTools;

internal static partial class CellGitHistoryController
{
    private static InteractionEventSubscriptions? _subscriptions;
    private static long _activationGeneration;

    private static bool AttachHistorySubscriptions(Application app)
    {
        var generation = ++_activationGeneration;
        if (_app is not null && !ReferenceEquals(_app, app))
        {
            IsActive = false;
            DetachHistorySubscriptions(retireActivation: false);
            if (generation != _activationGeneration)
                return false;
            if (_app is not null)
                throw new InvalidOperationException(
                    "Previous history listeners still require cleanup."
                );
        }
        _app = app;
        _subscriptions ??= new(
            (
                () => app.SheetSelectionChange += OnSelectionChange,
                () => app.SheetSelectionChange -= OnSelectionChange
            ),
            (
                () => app.WindowDeactivate += OnWindowDeactivate,
                () => app.WindowDeactivate -= OnWindowDeactivate
            ),
            (
                () => app.WorkbookDeactivate += OnWorkbookDeactivate,
                () => app.WorkbookDeactivate -= OnWorkbookDeactivate
            ),
            (
                () => app.WorkbookBeforeClose += OnWorkbookBeforeClose,
                () => app.WorkbookBeforeClose -= OnWorkbookBeforeClose
            )
        );
        var subscriptions = _subscriptions;
        var attached = subscriptions.Attach();
        if (!attached && !subscriptions.HasPendingCleanup && ReferenceEquals(_subscriptions, subscriptions))
            DetachHistorySubscriptions(retireActivation: false);
        return attached && generation == _activationGeneration;
    }

    private static void DetachHistorySubscriptions(bool retireActivation = true)
    {
        if (retireActivation)
            _activationGeneration++;
        if (_subscriptions is not null && !_subscriptions.TryDetach())
            return;
        _subscriptions = null;
        _app = null;
    }

    private static void ClearAndRetryHistoryCleanup()
    {
        StopHistoryStep(CellGitHistoryTip.ClearExistingBubble);
        if (!IsActive)
            DetachHistorySubscriptions();
    }

    private static void StopHistoryStep(System.Action cleanup)
    {
        try
        {
            cleanup();
        }
        catch (Exception ex)
        {
            System.Diagnostics.Trace.WriteLine(ex);
        }
    }
}
