using System.Threading;
using System.Threading.Tasks;

namespace NumDesTools;

public partial class NumDesAddIn
{
    private bool _unloading;
    private Task? _spotlightObservation;
    private Task<bool>? _spotlightRetirement;
    private Task? _finalShutdownObservation;
    private System.Runtime.CompilerServices.StrongBox<int>? _retiredIntelliSenseRoot;
    private Application? _lifetimeApplication = App;
    private Application? _hostEventOwner;
    private Application? _hostShortcutOwner;
    private InteractionEventSubscriptions? _hostEvents;
    private InteractionEventSubscriptions? _hostShortcuts;

    private void AttachMainHostEvents(Application app)
    {
        EnsureHostRegistrationCurrent();
        if (_hostEventOwner != null && !ReferenceEquals(_hostEventOwner, app))
            DetachMainHostEvents();
        EnsureHostRegistrationCurrent();
        _lifetimeApplication = app;
        _hostEventOwner = app;
        _hostEvents ??= new(
            (
                () => app.WorkbookActivate += ExcelApp_WorkbookActivate,
                () => app.WorkbookActivate -= ExcelApp_WorkbookActivate
            ),
            (
                () => app.WorkbookBeforeClose += ExcelApp_WorkbookBeforeClose,
                () => app.WorkbookBeforeClose -= ExcelApp_WorkbookBeforeClose
            ),
            (
                () => app.SheetBeforeRightClick += OnSheetRightClick,
                () => app.SheetBeforeRightClick -= OnSheetRightClick
            ),
            (
                () => app.SheetSelectionChange += OnMenuSelectionChange,
                () => app.SheetSelectionChange -= OnMenuSelectionChange
            )
        );
        if (!_hostEvents.Attach() || _unloading)
            throw new OperationCanceledException(
                "Host event registration retired during attachment."
            );
    }

    private void AttachMainHostShortcuts(Application app)
    {
        EnsureHostRegistrationCurrent();
        if (_hostShortcutOwner != null && !ReferenceEquals(_hostShortcutOwner, app))
            DetachMainHostShortcuts();
        EnsureHostRegistrationCurrent();
        _hostShortcutOwner = app;
        _hostShortcuts ??= new(
            (() => app.OnKey("^%l", "ShowDnaLog"), () => app.OnKey("^%l")),
            (() => app.OnKey("^%+b", "BreakReminderControl"), () => app.OnKey("^%+b"))
        );
        if (!_hostShortcuts.Attach() || _unloading)
            throw new OperationCanceledException(
                "Shortcut registration retired during attachment."
            );
    }

    private void EnsureHostRegistrationCurrent()
    {
        if (_unloading)
            throw new OperationCanceledException(
                "Host registration was retired during prerequisite cleanup."
            );
    }

    private void DetachMainHostEvents()
    {
        if (_hostEvents is not null && !_hostEvents.TryDetach())
            throw new AggregateException(
                "Owned host events still require cleanup.",
                _hostEvents.DetachFailures
            );
        _hostEvents = null;
        _hostEventOwner = null;
    }

    private void DetachMainHostShortcuts()
    {
        if (_hostShortcuts is not null && !_hostShortcuts.TryDetach())
            throw new AggregateException(
                "Owned shortcuts still require cleanup.",
                _hostShortcuts.DetachFailures
            );
        _hostShortcuts = null;
        _hostShortcutOwner = null;
    }

    private void ShutdownOwnedServices()
    {
        if (!_unloading)
        {
            _unloading = true;
            _lifetimeApplication ??= App;
        }
        InvalidatePaneCallbacks();
        try
        {
            ShutdownCleanup.Run(
                ("cancel templates", TemplateRequests.CancelAll),
                ("clear lookup cache", LookupQueryCache.Clear),
                ("stop interaction controllers", StopOptionalInteractionControllers),
                ("stop Excel index", StopOwnedIndex),
                ("dispose task panes", NumDesCTP.Shutdown),
                ("stop IntelliSense", RetireIntelliSenseRoot),
                ("menu performance report", () => _menuManager?.PrintPerformanceReport()),
                ("dispose menus", StopOwnedMenus),
                ("detach host events", DetachMainHostEvents),
                ("unregister shortcuts", DetachMainHostShortcuts),
                ("end borrowed reference", ReleaseComObjects)
            );
        }
        catch (AggregateException ex)
        {
            PluginLog.Write($"[lifecycle] AutoClose cleanup incomplete: {ex}");
            throw;
        }
        ScheduleFinalUninstall();
        PluginLog.Write(
            "[lifecycle] AutoClose synchronous stages completed; native completion is reported separately"
        );
    }

    private void StopOptionalInteractionControllers() =>
        ShutdownCleanup.Run(
            ("stop highlight", CellHighlightController.Shutdown),
            ("stop history controller", CellGitHistoryController.Disable),
            ("dispose history window", CellGitHistoryTip.DisposeInstance),
            ("stop magnifier", StopMagnifier),
            ("dispose magnifier", CellSelectChangeTip.DisposeInstance),
            ("stop spotlight", BeginSpotlightShutdown),
            ("stop role preview", StopRolePreview),
            ("stop break reminder", StopBreakReminder)
        );

    private void StopOwnedMenus()
    {
        if (_menuManager is not { } manager)
            return;
        manager.Dispose();
        if (manager.HasPendingCleanup)
            throw new AggregateException(
                "Owned menus retained for retry.",
                manager.CleanupFailures
            );
    }

    private void InitializeOwnedMenus(Application app)
    {
        StopOwnedMenus();
        _menuManager = new ExcelRightClickMenuManager(app);
    }

    private static void StopMagnifier()
    {
        CellSelectChangeTip.Disable();
        if (CellSelectChangeTip.HasPendingCleanup)
            throw new AggregateException(
                "Magnifier listeners retained for retry.",
                CellSelectChangeTip.DetachFailures
            );
    }

    private void StopRolePreview()
    {
        if (_cellSelectChangePro is not { } preview)
            return;
        preview.Disable();
        if (preview.HasPendingCleanup)
            throw new AggregateException(
                "Role preview listeners retained for retry.",
                preview.DetachFailures
            );
    }

    private void BeginSpotlightShutdown()
    {
        var completion = _spotlightRetirement = CrosslightController.ShutdownAsync();
        // Only the observer is context-free. Native/event teardown above begins on Excel's STA.
        if (ExecutionContext.IsFlowSuppressed())
            _spotlightObservation = ObserveSpotlightShutdownAsync(completion);
        else
        {
            using (ExecutionContext.SuppressFlow())
                _spotlightObservation = ObserveSpotlightShutdownAsync(completion);
        }
    }

    private static async Task ObserveSpotlightShutdownAsync(Task<bool> completion)
    {
        try
        {
            var complete = await completion.ConfigureAwait(false);
            PluginLog.Write(
                $"[lifecycle] spotlight async cleanup complete={complete} {CrosslightController.LifetimeStatus}"
            );
        }
        catch (Exception ex)
        {
            PluginLog.Write($"[lifecycle] spotlight async cleanup failed; owner retained: {ex}");
        }
    }

    private void RetireIntelliSenseRoot()
    {
        if (IntelliSenseServerLifetime.Uninstall())
        {
            var pending = _retiredIntelliSenseRoot ??= new();
            Interlocked.Exchange(ref pending.Value, 1);
        }
    }

    private void ScheduleFinalUninstall()
    {
        var pending = _retiredIntelliSenseRoot ??= new();
        var retirement = _spotlightRetirement ?? Task.FromResult(true);
        if (ExecutionContext.IsFlowSuppressed())
            _finalShutdownObservation = ObserveFinalUninstallAsync(pending, retirement);
        else
        {
            using (ExecutionContext.SuppressFlow())
                _finalShutdownObservation = ObserveFinalUninstallAsync(pending, retirement);
        }
    }

    private static async Task ObserveFinalUninstallAsync(
        System.Runtime.CompilerServices.StrongBox<int> pending,
        Task<bool> retirement
    )
    {
        try
        {
            var complete = await ShutdownCompletion
                .AfterRetirement(
                    retirement,
                    () =>
                        ShutdownCompletion.CompleteRetiredRoot(
                            pending,
                            static () =>
                                IntelliSenseServerLifetime.CompleteUninstall(true, static () => { })
                        )
                )
                .ConfigureAwait(false);
            PluginLog.Write(
                $"[lifecycle] final cleanup acknowledged={complete}; pending-root={Volatile.Read(ref pending.Value)}"
            );
        }
        catch (Exception ex)
        {
            PluginLog.Write(
                $"[lifecycle] final cleanup incomplete; retirement retained for retry: {ex}"
            );
        }
    }

    private static void StopBreakReminder()
    {
        _breakReminderController?.Dispose();
        _breakReminderController = null;
    }
}
