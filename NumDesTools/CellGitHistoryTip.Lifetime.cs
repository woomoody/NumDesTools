namespace NumDesTools;

public sealed partial class CellGitHistoryTip
{
    private bool _windowResourcesReleased;

    private void OnWindowClosed(object? sender, EventArgs args) => ReleaseWindowResources();

    private void ReleaseWindowResources()
    {
        if (_windowResourcesReleased)
            return;
        _windowResourcesReleased = true;
        CellGitHistoryController.InvalidateRefresh();
        _scrollTimer.Stop();
        _scrollTimer.Tick -= OnScrollCheck;
        _scrollTimer.Dispose();
        _window.Closed -= OnWindowClosed;
        _hasAnchor = false;
        if (ReferenceEquals(_instance, this))
            _instance = null;
    }

    // Closing/unloading must never instantiate another window just to clear it.
    internal static void ClearExistingBubble()
    {
        if (_instance is null)
            CellGitHistoryController.InvalidateRefresh();
        else
            _instance.ClearBubble();
    }

    internal static bool IsExistingBubbleActive => _instance?.IsBubbleActive == true;
}
