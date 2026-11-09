namespace NumDesTools;

/// <summary>
/// 视口范围工具：union 当前窗口所有窗格的可见区域，再裁剪到 UsedRange。
/// </summary>
internal static class ViewportHelper
{
    public static Range GetViewportRange(Worksheet ws)
    {
        var usedRange = ws.UsedRange;
        if (usedRange is null)
            return null;

        var win = AppServices.App.ActiveWindow;
        if (win == null)
            return usedRange;

        Range visible = null;
        for (int i = 1; i <= win.Panes.Count; i++)
        {
            try
            {
                var pr = win.Panes[i].VisibleRange;
                visible = visible == null ? pr : AppServices.App.Union(visible, pr);
            }
            catch { }
        }

        if (visible == null)
            return usedRange;

        return AppServices.App.Intersect(usedRange, visible);
    }
}

/// <summary>
/// 用 Interior.Color 直接染色实现同值高亮，不使用条件格式，不影响单元格编辑。
/// 染色前记录每格原始颜色，清除时精确还原，不破坏用户已有背景色。
/// 搜索范围限制在当前视口，避免大表卡顿。
/// </summary>
internal static partial class CellHighlighter
{
    private static HighlightColorSession? _session;
    private static CellHighlightComSurface? _surface;

    internal static bool HasPendingRestoration => _session?.HasPendingRestoration == true;

    public static void Highlight(Worksheet ws, Range target)
    {
        var screenUpdating = App.ScreenUpdating;
        App.ScreenUpdating = false;
        try
        {
            ClearPrevious();
            if (_session is not null)
                return; // Preserve a pending restoration before starting another highlight.
            var searchValue = target.Cells[1, 1].Text as string;
            if (string.IsNullOrEmpty(searchValue))
                return;
            var searchRange = ViewportHelper.GetViewportRange(ws);
            if (searchRange is null)
                return;
            var first = searchRange.Find(
                searchValue,
                LookIn: XlFindLookIn.xlValues,
                LookAt: XlLookAt.xlWhole,
                MatchCase: AppServices.Config.Ui.HighlightMatchCase
            );
            if (first == null)
                return;
            var matches = new List<HighlightCell>();
            var firstAddress = first.Address;
            var current = first;
            do
            {
                matches.Add(new(current.Row, current.Column));
                current = searchRange.FindNext(current);
            } while (current != null && current.Address != firstAddress);
            var surface = new CellHighlightComSurface(App, ws);
            _surface = surface;
            _session = new HighlightColorSession(surface.Read, surface.Write);
            _session.Refresh(matches, new(false, AppServices.Config.Ui.HighlightColor));
        }
        finally
        {
            App.ScreenUpdating = screenUpdating;
        }
    }

    public static void ClearAll()
    {
        var screenUpdating = App.ScreenUpdating;
        App.ScreenUpdating = false;
        try
        {
            ClearPrevious();
        }
        finally
        {
            App.ScreenUpdating = screenUpdating;
        }
    }

    private static void ClearPrevious()
    {
        try
        {
            if (_surface?.IsOwnerOpen() == false)
                _session?.Discard();
            else
                _session?.Clear();
        }
        finally
        {
            if (_session?.HasPendingRestoration != true)
            {
                _session = null;
                _surface = null;
            }
        }
    }

    private static Application App => AppServices.App;
}

internal static partial class CellHighlightController
{
    private static Application? _app;
    private static bool _active;

    public static void Enable(Application app)
    {
        if (_active && ReferenceEquals(_app, app))
            return;
        if (AttachSubscriptions(app))
            _active = true;
    }

    public static void Disable()
    {
        _active = false;
        if (_app is null)
            return;
        RetryPendingRestoration();
    }

    private static void OnSelectionChange(object sh, Range target)
    {
        if (!_active)
        {
            RetryPendingRestoration();
            return;
        }
        if (AppServices.App.CutCopyMode != 0)
            return;
        if (sh is Worksheet ws)
            CellHighlighter.Highlight(ws, target);
    }

    private static void OnSheetDeactivate(object sh) => RetryPendingRestoration();

    private static void OnWorkbookDeactivate(object wb) => RetryPendingRestoration();

    private static void OnWorkbookBeforeClose(Workbook wb, ref bool cancel)
    {
        if (!cancel)
            RetryPendingRestoration();
    }
}
