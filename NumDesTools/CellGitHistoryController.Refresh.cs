using ExcelDna.Integration;

namespace NumDesTools;

internal static partial class CellGitHistoryController
{
    private static readonly HistoryRefreshQueue RefreshQueue = new(
        action => ExcelAsyncUtil.QueueAsMacro(() => action()),
        results => CellGitHistoryTip.Instance.ShowBubble(results)
    );

    internal static void InvalidateRefresh()
    {
        RefreshQueue.Begin();
        CellGitHistoryService.CancelPending();
    }
}
