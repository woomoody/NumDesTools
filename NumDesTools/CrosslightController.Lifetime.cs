using System;
using System.Threading;
using System.Threading.Tasks;
using ExcelDna.Integration;
using Excel = Microsoft.Office.Interop.Excel;

namespace NumDesTools;

internal static partial class CrosslightController
{
    private static readonly object WorkGate = new();
    private static int _activationGeneration;
    private static volatile bool _shutdown;
    private static InteractionEventSubscriptions? _subscriptions;
    internal static System.Action<System.Action> MacroQueue = callback =>
        ExcelAsyncUtil.QueueAsMacro(() => callback());
    internal static bool IsShutdownComplete =>
        !_active && _app is null && _subscriptions is null && CrosslightOverlay.Existing is null;
    internal static string LifetimeStatus =>
        $"generation={Volatile.Read(ref _activationGeneration)} active={_active} shutdown={_shutdown} events-pending={_subscriptions is not null} detach-failures={_subscriptions?.DetachFailures.Count ?? 0} overlay={CrosslightOverlay.Existing?.LifetimeStatus ?? "none"}";

    internal static bool ResetForLoad()
    {
        lock (WorkGate)
        {
            if (!IsShutdownComplete)
                return false;
            _shutdown = false;
            return true;
        }
    }

    internal static bool RunCurrent(int expected, System.Action action)
    {
        lock (WorkGate)
        {
            if (_shutdown || !_active || expected != _activationGeneration)
                return false;
            action();
            return true;
        }
    }

    private static void QueueCurrentMacro(System.Action action) =>
        QueueMacroFor(Volatile.Read(ref _activationGeneration), action);

    private static readonly System.Collections.Generic.HashSet<MacroRequest> PendingMacros = new();

    private sealed class MacroRequest(int expected, System.Action action)
    {
        private System.Action? _action = action;

        internal void Cancel() => _action = null; // WorkGate owns the request and execution.

        internal void Run()
        {
            lock (WorkGate)
            {
                PendingMacros.Remove(this);
                var work = _action;
                _action = null;
                if (!_shutdown && _active && expected == _activationGeneration)
                    work?.Invoke();
            }
        }
    }

    private static void QueueMacroFor(int expected, System.Action action)
    {
        MacroRequest request;
        lock (WorkGate)
        {
            if (_shutdown || !_active || expected != _activationGeneration)
                return;
            request = new(expected, action);
            PendingMacros.Add(request);
        }
        try
        {
            // The Excel-DNA queue owns only a revocable request, not its Range-bearing work.
            MacroQueue(request.Run);
        }
        catch
        {
            lock (WorkGate)
            {
                PendingMacros.Remove(request);
                request.Cancel();
            }
            throw;
        }
    }

    private static EnableRequest? _pendingEnable;

    private sealed class EnableRequest(int expected, Excel.Application application)
    {
        private Excel.Application? _application = application;
        internal int Generation => expected;

        internal void Cancel() => _application = null; // WorkGate owns all reads/writes.

        internal void Run()
        {
            lock (WorkGate)
            {
                var current = ReferenceEquals(_pendingEnable, this);
                if (current)
                    _pendingEnable = null;
                var app = _application;
                _application = null;
                if (current && app is not null && !_shutdown && expected == _activationGeneration)
                    EnableCore(app, expected);
            }
        }
    }

    private static void CancelPendingEnable()
    {
        _pendingEnable?.Cancel();
        _pendingEnable = null;
    }

    public static void Enable(Excel.Application app)
    {
        lock (WorkGate)
        {
            if (_shutdown)
                return;
            if (_active)
            {
                TriggerCurrent();
                return;
            }
            var expected = Interlocked.Increment(ref _activationGeneration);
            CancelPendingEnable();
            if (!DetachSubscriptions())
            {
                PluginLog.Write(
                    "[crosslight-lifetime] enable-refused: old Excel listeners still require cleanup"
                );
                return;
            }
            if (CrosslightOverlay.Existing is { } old)
            {
                var request = _pendingEnable = new(expected, app);
                _ = EnableAfterRetirementAsync(request, old.RetireAsync());
                return;
            }
            EnableCore(app, expected);
        }
    }

    private static async Task EnableAfterRetirementAsync(
        EnableRequest request,
        Task<bool> retirement
    )
    {
        var retired = await retirement.ConfigureAwait(false);
        lock (WorkGate)
        {
            if (!ReferenceEquals(_pendingEnable, request))
                return;
            if (!retired || _shutdown || request.Generation != _activationGeneration)
            {
                CancelPendingEnable();
                if (!retired)
                    PluginLog.Write(
                        "[crosslight-lifetime] enable-deferred: native owner retained; explicit stop/enable may retry"
                    );
                return;
            }
            try
            {
                // Neither the async state machine nor the queued delegate captures Application.
                MacroQueue(request.Run);
            }
            catch (Exception ex)
            {
                CancelPendingEnable();
                PluginLog.Write($"[crosslight-lifetime] enable-queue-failed {ex}");
            }
        }
    }

    private static void EnableCore(Excel.Application app, int expected)
    {
        lock (WorkGate)
        {
            if (_shutdown || expected != _activationGeneration)
                return;
            try
            {
                _app = app; // borrowed; never ReleaseComObject/FinalReleaseComObject
                _excelHwnd = (IntPtr)app.Hwnd;
                _lastTarget = null;
                _editing = false;
                _nativeDialogActive = false;
                if (!AttachSubscriptions(app, expected))
                    return;
                _active = true;
                var hwnd = _excelHwnd;
                var overlay = CrosslightOverlay.Instance;
                overlay.Bind(
                    expected,
                    callback =>
                    {
                        if (hwnd == IntPtr.Zero)
                            return IntPtr.Zero;
                        var excelThread = GetWindowThreadProcessId(hwnd, IntPtr.Zero);
                        return SetWinEventHook(
                            EventObjectShow,
                            EventObjectHide,
                            IntPtr.Zero,
                            callback,
                            0,
                            excelThread,
                            WinEventOutofcontext | WinEventSkipownprocess
                        );
                    },
                    UnhookWinEvent,
                    (ev, window, obj, child, thread, time, hook) =>
                        RunCurrent(
                            expected,
                            () => OnWinEvent(hook, ev, window, obj, child, thread, time)
                        )
                );
                _refreshTimer = new System.Timers.Timer(250) { AutoReset = true };
                _refreshTimer.Elapsed += (_, _) => RefreshTick(expected);
                _refreshTimer.Start();
                TriggerCurrent();
                PluginLog.Write($"[crosslight-lifetime] enabled generation={expected}");
            }
            catch (Exception ex)
            {
                PluginLog.Write($"[crosslight-lifetime] enable-failed {ex}");
                _ = DisableAsync();
            }
        }
    }

    private static void RefreshTick(int expected)
    {
        RunCurrent(
            expected,
            () =>
            {
                try
                {
                    if (_lastTarget is null || _app is null)
                        return;
                    if (ShouldSuppressMacro())
                    {
                        Interlocked.Increment(ref _suppressedTotal);
                        return;
                    }
                    QueueMacroFor(
                        expected,
                        () =>
                        {
                            if (_lastTarget is null || _app is null)
                                return;
                            try
                            {
                                Interlocked.Increment(ref _updateCrossTotal);
                                if (ShouldSuppressMacro() || !IsExcelForeground(_excelHwnd))
                                    return;
                                CrosslightOverlay.Existing?.UpdateCross(_lastTarget, forced: true);
                            }
                            catch (Exception ex)
                            {
                                PluginLog.Write($"[crosslight] refreshTimer QueueAsMacro EX: {ex}");
                            }
                        }
                    );
                }
                catch (Exception ex)
                {
                    PluginLog.Write($"[crosslight] refreshTimer Elapsed EX: {ex}");
                }
            }
        );
    }

    private static void InvalidateWork()
    {
        Interlocked.Increment(ref _activationGeneration);
        _active = false;
        CancelPendingEnable();
        foreach (var request in PendingMacros)
            request.Cancel();
        PendingMacros.Clear();
        Interlocked.Increment(ref _resumeGen);
        StopTimer(ref _resumeDelayTimer);
        StopTimer(ref _refreshTimer);
        _lastTarget = null;
        _editing = false;
        _nativeDialogActive = false;
        _excelHwnd = IntPtr.Zero;
    }

    internal static void InvalidateOwner(int generation)
    {
        lock (WorkGate)
            if (generation == _activationGeneration)
                InvalidateWork();
    }

    private static void StopTimer(ref System.Timers.Timer? timer)
    {
        var old = timer;
        timer = null;
        if (old is null)
            return;
        try
        {
            old.Stop();
            old.Dispose();
        }
        catch (Exception ex)
        {
            PluginLog.Write($"[crosslight-lifetime] timer-stop-failed {ex}");
        }
    }

    // Invoke on Excel/STA: detaches borrowed Excel events synchronously; native retirement is asynchronous.
    internal static Task<bool> DisableAsync()
    {
        bool detached;
        lock (WorkGate)
        {
            InvalidateWork();
            detached = DetachSubscriptions();
        }
        return CompleteDisableAsync(CrosslightOverlay.DisposeInstanceAsync(), detached);
    }

    public static void Disable() => _ = DisableAsync();

    internal static Task<bool> ShutdownAsync()
    {
        _shutdown = true; // terminal until an explicit, clean ResetForLoad
        return DisableAsync();
    }

    internal static void Shutdown() => _ = ShutdownAsync();

    private static async Task<bool> CompleteDisableAsync(Task<bool> retirement, bool detached)
    {
        var retired = await retirement.ConfigureAwait(false);
        var complete = retired && detached;
        PluginLog.Write(
            $"[crosslight-lifetime] shutdown-attempt complete={complete} {LifetimeStatus}"
        );
        return complete;
    }

    private static System.Action CreateResumeAction(int expected, int resumeGeneration) =>
        () =>
        {
            try
            {
                RunCurrent(
                    expected,
                    () =>
                    {
                        if (_resumeGen != resumeGeneration)
                            return;
                        SetEditing(false);
                        Resume();
                    }
                );
            }
            catch (Exception ex)
            {
                PluginLog.Write($"[crosslight] resumeDelayTimer EX: {ex}");
            }
        };

    private static bool AttachSubscriptions(Excel.Application app, int expected)
    {
        Excel.AppEvents_SheetSelectionChangeEventHandler selection = (sh, target) =>
            RunCurrent(expected, () => OnSelectionChange(sh, target));
        Excel.AppEvents_SheetBeforeDoubleClickEventHandler doubleClick = (
            object sh,
            Excel.Range target,
            ref bool cancel
        ) =>
        {
            var value = cancel;
            RunCurrent(expected, () => OnSheetBeforeDoubleClick(sh, target, ref value));
            cancel = value;
        };
        Excel.AppEvents_WindowDeactivateEventHandler windowOff = (wb, wn) =>
            RunCurrent(expected, () => OnWindowDeactivate(wb, wn));
        Excel.AppEvents_WorkbookDeactivateEventHandler bookOff = wb =>
            RunCurrent(expected, () => OnWorkbookDeactivate(wb));
        Excel.AppEvents_WindowActivateEventHandler windowOn = (wb, wn) =>
            RunCurrent(expected, () => OnWindowActivate(wb, wn));
        Excel.AppEvents_SheetActivateEventHandler sheetOn = sh =>
            RunCurrent(expected, () => OnSheetActivate(sh));
        Excel.AppEvents_SheetDeactivateEventHandler sheetOff = sh =>
            RunCurrent(expected, () => OnSheetDeactivate(sh));
        Excel.AppEvents_WorkbookBeforeCloseEventHandler beforeClose = (
            Excel.Workbook wb,
            ref bool cancel
        ) =>
        {
            if (cancel)
                return;
            var value = cancel;
            RunCurrent(expected, () => OnWorkbookBeforeClose(wb, ref value));
            cancel = value;
        };
        var subscriptions = _subscriptions = new(
            (
                () => app.SheetSelectionChange += selection,
                () => app.SheetSelectionChange -= selection
            ),
            (
                () => app.SheetBeforeDoubleClick += doubleClick,
                () => app.SheetBeforeDoubleClick -= doubleClick
            ),
            (() => app.WindowDeactivate += windowOff, () => app.WindowDeactivate -= windowOff),
            (() => app.WorkbookDeactivate += bookOff, () => app.WorkbookDeactivate -= bookOff),
            (() => app.WindowActivate += windowOn, () => app.WindowActivate -= windowOn),
            (() => app.SheetActivate += sheetOn, () => app.SheetActivate -= sheetOn),
            (() => app.SheetDeactivate += sheetOff, () => app.SheetDeactivate -= sheetOff),
            (
                () => app.WorkbookBeforeClose += beforeClose,
                () => app.WorkbookBeforeClose -= beforeClose
            )
        );
        var attached = subscriptions.Attach();
        if (
            attached
            && !_shutdown
            && expected == _activationGeneration
            && ReferenceEquals(_subscriptions, subscriptions)
        )
            return true;
        // An Add accessor may reenter Stop. Its in-flight ledger must finish cleanup,
        // but this retired attempt must never publish _active or clear a newer owner.
        if (ReferenceEquals(_subscriptions, subscriptions))
            DetachSubscriptions();
        else
            subscriptions.TryDetach();
        return false;
    }

    private static bool DetachSubscriptions()
    {
        if (_subscriptions is not null && !_subscriptions.TryDetach())
            return false;
        _subscriptions = null;
        _app = null;
        return true;
    }
}
