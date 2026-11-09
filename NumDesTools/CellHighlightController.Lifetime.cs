namespace NumDesTools;

internal static partial class CellHighlightController
{
    internal static void Shutdown()
    {
        _activationGeneration++;
        _active = false;
        try
        {
            if (CellHighlighter.HasPendingRestoration)
                CellHighlighter.ClearAll();
        }
        finally
        {
            if (CellHighlighter.HasPendingRestoration)
                System.Diagnostics.Trace.WriteLine(
                    "Highlight restoration refused during final unload."
                );
            CellHighlighter.ReleaseSnapshot();
            DetachSubscriptions();
        }
    }

    private static void RetryPendingRestoration()
    {
        if (!_active)
            _activationGeneration++;
        try
        {
            if (CellHighlighter.HasPendingRestoration)
                CellHighlighter.ClearAll();
            else
                CellHighlighter.ReleaseSnapshot(); // Partial/empty owner needs no Host read.
        }
        finally
        {
            if (!_active && !CellHighlighter.HasPendingRestoration)
                DetachSubscriptions();
        }
    }

    private static InteractionEventSubscriptions? _subscriptions;
    private static long _activationGeneration;

    private static bool AttachSubscriptions(Application app)
    {
        var generation = ++_activationGeneration;
        if (_app is not null && !ReferenceEquals(_app, app))
        {
            _active = false;
            DetachSubscriptions();
            if (generation != _activationGeneration)
                return false;
            if (_app is not null)
                throw new InvalidOperationException(
                    "Previous highlight listeners still require cleanup."
                );
        }
        _app = app;
        _subscriptions ??= new(
            (
                () => app.SheetSelectionChange += OnSelectionChange,
                () => app.SheetSelectionChange -= OnSelectionChange
            ),
            (
                () => app.SheetDeactivate += OnSheetDeactivate,
                () => app.SheetDeactivate -= OnSheetDeactivate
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
            DetachSubscriptions();
        return attached && generation == _activationGeneration;
    }

    private static void DetachSubscriptions()
    {
        if (_subscriptions is not null && !_subscriptions.TryDetach())
            return;
        _subscriptions = null;
        _app = null;
    }
}
