using System.Windows;
using System.Windows.Controls;

namespace NumDesTools.XlsxEditor;

public partial class MainWindow
{
    // Tests capture the real child window without creating a visible/native window.
    internal Action<Window>? FullValuePresenter { get; set; }
    internal Action? BeforeSearchWork { get; set; }
    internal Action? AfterSearchWork { get; set; }
    private long _searchGeneration;

    private void InvalidateSearchResults()
    {
        _searchGeneration++;
        SearchResults.ItemsSource = null;
        SearchResults.Visibility = Visibility.Collapsed;
        SearchResultText.Text = "0 条结果";
    }

    private sealed record FullValueEdit(SheetState Owner, Window Window, Func<bool, bool> Commit);
    private readonly List<FullValueEdit> _fullValueEdits = [];

    private void RetireFullValueEdits(IEnumerable<SheetState> sheets)
    {
        var owners = sheets.ToHashSet();
        foreach (var edit in _fullValueEdits.Where(edit => owners.Contains(edit.Owner)).ToArray())
        {
            // The sheet state has already been removed; Closed can no longer write it.
            // A separate Closing handler may veto the close, so prevent misleading
            // new edits even if WPF leaves this child open.
            if (edit.Window.Content is TextBox text)
                text.IsReadOnly = true;
            edit.Window.Title = "工作簿已关闭（只读）";
            try { edit.Window.Close(); }
            catch (Exception ex)
            {
                // Keep the retired window read-only and finish cleaning the workbook;
                // report the failure without opening a modal dialog or hiding it.
                edit.Window.Title = "工作簿已关闭（只读，窗口未能关闭）";
                StatusText.Text = $"完整值窗口未能关闭：{ex.Message}";
            }
        }
    }

    private bool TryCommitFullValueEdits(IEnumerable<SheetState> sheets)
    {
        var owners = sheets.ToHashSet();
        var edits = _fullValueEdits.Where(edit => owners.Contains(edit.Owner)).ToArray();
        // Validate before publishing any child text; leave all child windows open on refusal.
        if (edits.Any(edit => !edit.Commit(false)))
            return false;
        foreach (var edit in edits)
            if (!edit.Commit(true))
                return false;
        return true;
    }
}
