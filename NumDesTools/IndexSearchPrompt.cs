namespace NumDesTools;

internal sealed class IndexSearchCancelledException : OperationCanceledException { }

internal static class IndexSearchPrompt
{
    // Controlled boundary for no-window tests; production uses the existing warning dialog.
    internal static Func<string, bool>? OverrideForTest;

    internal static bool ConfirmSlowSearch(string message) =>
        OverrideForTest?.Invoke(message)
        ?? System.Windows.MessageBox.Show(
            message,
            "搜索索引未就绪",
            System.Windows.MessageBoxButton.YesNo,
            System.Windows.MessageBoxImage.Warning
        ) == System.Windows.MessageBoxResult.Yes;
}
