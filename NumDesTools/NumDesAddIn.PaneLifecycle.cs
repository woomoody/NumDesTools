using System.Threading;

namespace NumDesTools;

public partial class NumDesAddIn
{
    private static int _paneCallbackGeneration;

    private static void InvalidatePaneCallbacks() =>
        Interlocked.Increment(ref _paneCallbackGeneration);

    private static Func<bool> CapturePaneOwner(string name, CustomTaskPane pane)
    {
        var generation = Volatile.Read(ref _paneCallbackGeneration);
        var app = App;
        var book = app.ActiveWorkbook;
        var window = app.ActiveWindow?.Hwnd;
        bool IsTracked() =>
            generation == Volatile.Read(ref _paneCallbackGeneration)
            && ReferenceEquals(App, app)
            && NumDesCTP.TryGetCTP(name, out var current)
            && ReferenceEquals(current, pane);
        return () =>
        {
            try
            {
                if (!IsTracked())
                    return false;
                if (app.Workbooks.Count == 0 || !ReferenceEquals(app.ActiveWorkbook, book))
                    return false;
                var currentWindow = app.ActiveWindow?.Hwnd;
                return currentWindow == window && IsTracked();
            }
            catch (Exception ex)
            {
                PluginLog.Write($"[CTP] retired owner callback ignored: {ex.Message}");
                return false;
            }
        };
    }

    private static void WatchPaneClose(
        string name,
        CustomTaskPane pane,
        string logMessage,
        System.Action onClosed
    )
    {
        var ownerIsCurrent = CapturePaneOwner(name, pane);
        pane.VisibleStateChange += _ =>
        {
            // Check managed identity before touching a stale pane or shared App.
            if (ownerIsCurrent())
                StartConfirmCtpClosed(pane, logMessage, onClosed, ownerIsCurrent);
        };
    }
}
