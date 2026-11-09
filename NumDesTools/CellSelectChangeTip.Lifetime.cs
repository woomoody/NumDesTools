using ExcelDna.Integration;

namespace NumDesTools;

public sealed partial class CellSelectChangeTip
{
    // Excel/STA owned. Retire tickets on every stop/window disposal, even if
    // no window exists. A subsequent explicit Enable can start a fresh lifetime.
    private static bool _active;
    private static long _generation;
    private static InteractionEventSubscriptions? _subscriptions;
    private static object? _subscriptionTicket;

    public static bool IsActive => _active;
    public static bool HasPendingCleanup => !_active && _app is not null;
    public static IReadOnlyList<Exception> DetachFailures =>
        _subscriptions?.DetachFailures ?? Array.Empty<Exception>();

    private static bool AttachTipSubscriptions(Application app)
    {
        var generation = _generation;
        if (_app is not null && !ReferenceEquals(_app, app))
        {
            HideExistingBubble(); // Enable already retired the previous requests.
            DetachTipSubscriptions();
            if (generation != _generation)
                return false;
            if (_app is not null)
                throw new InvalidOperationException("Previous zoom listeners still require cleanup.");
        }
        _app = app;
        if (_subscriptions is null)
        {
            var ticket = _subscriptionTicket = new object();
            bool OwnsSubscription() =>
                ReferenceEquals(ticket, _subscriptionTicket) && ReferenceEquals(_app, app);
            void Selection(object sh, Range target)
            {
                if (OwnsSubscription())
                    OnSelectionChange(sh, target);
            }
            void WindowDeactivated(Workbook wb, Microsoft.Office.Interop.Excel.Window wn)
            {
                if (OwnsSubscription())
                    OnWindowDeactivate(wb, wn);
            }
            void WorkbookDeactivated(Workbook wb)
            {
                if (OwnsSubscription())
                    OnWorkbookDeactivate(wb);
            }
            _subscriptions = new(
                (
                    () => app.SheetSelectionChange += Selection,
                    () => app.SheetSelectionChange -= Selection
                ),
                (
                    () => app.WindowDeactivate += WindowDeactivated,
                    () => app.WindowDeactivate -= WindowDeactivated
                ),
                (
                    () => app.WorkbookDeactivate += WorkbookDeactivated,
                    () => app.WorkbookDeactivate -= WorkbookDeactivated
                )
            );
        }
        var subscriptions = _subscriptions;
        var attached = subscriptions.Attach();
        if (!attached && !subscriptions.HasPendingCleanup && ReferenceEquals(_subscriptions, subscriptions))
            DetachTipSubscriptions();
        return attached && generation == _generation;
    }

    private static void DetachTipSubscriptions()
    {
        if (_subscriptions is not null && !_subscriptions.TryDetach())
            return;
        _subscriptions = null;
        _subscriptionTicket = null;
        _app = null;
    }

    /// <summary>Hide only an existing bubble and retire pending macro callbacks.</summary>
    public static void ClearExistingBubble()
    {
        RetireTipRequests();
        HideExistingBubble();
    }

    private static void HideExistingBubble()
    {
        if (_instance is { IsDisposed: false } tip)
            tip.ClearBubble();
    }

    private static void OnTipDeactivate()
    {
        ClearExistingBubble();
        if (!_active)
            DetachTipSubscriptions();
    }

    private static readonly HashSet<PendingTipShow> PendingTipShows = [];

    private sealed class PendingTipShow(Range target, Application app, long generation)
    {
        internal Range? Target = target;
        internal Application? App = app;
        internal readonly long Generation = generation;
        internal void Retire()
        {
            Target = null;
            App = null;
        }
    }

    private static void RetireTipRequests()
    {
        _generation++;
        foreach (var pending in PendingTipShows)
            pending.Retire();
        PendingTipShows.Clear();
    }

    private static void QueueTipShow(Range target, Application app, long generation)
    {
        var pending = new PendingTipShow(target, app, generation);
        PendingTipShows.Add(pending);
        try
        {
            // Capture the revocable request, not Range/Application directly:
            // Excel-DNA may retain this delegate after Disable or unload.
            _queueMacro(() => RunQueuedTipShow(pending));
        }
        catch
        {
            PendingTipShows.Remove(pending);
            pending.Retire();
            throw;
        }
    }

    private static void RunQueuedTipShow(PendingTipShow pending)
    {
        var app = pending.App;
        var target = pending.Target;
        try
        {
            if (app is not null && target is not null && IsCurrentTipRequest(app, pending.Generation))
                TryShow(target, app, pending.Generation);
        }
        finally
        {
            PendingTipShows.Remove(pending);
            pending.Retire();
        }
    }

    private static bool IsCurrentTipRequest(Application app, long generation) =>
        _active && generation == _generation && ReferenceEquals(_app, app);

    private static System.Action<System.Action> _queueMacro = callback =>
        ExcelAsyncUtil.QueueAsMacro(() => callback());
}
