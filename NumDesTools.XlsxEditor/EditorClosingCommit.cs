using System.Windows;

namespace NumDesTools.XlsxEditor;

public partial class MainWindow
{
    private bool TryCommitClosingEdits(IEnumerable<SheetState> closingSheets)
    {
        var sheets = closingSheets.ToList();
        var previouslyDirty = _dirtyFiles.ToHashSet();
        var committed = TryCommitSaveEdits(sheets);

        // Keep prior file markers and reconcile store dirtiness even when grid validation
        // refuses after publishing an edit. Never clear a pre-existing marker here.
        var dirtyStores = _sheets
            .Values.Where(s => s.Store.StructureChanged || s.Store.DirtyCells.Count > 0)
            .Select(s => s.FilePath)
            .OfType<string>()
            .ToHashSet();
        _dirtyFiles.RemoveWhere(path =>
            !previouslyDirty.Contains(path) && !dirtyStores.Contains(path)
        );
        foreach (var sheet in sheets)
        {
            if (sheet.FilePath is { } path && dirtyStores.Contains(path))
                _dirtyFiles.Add(path);
        }
        UpdateTitle();

        if (!committed)
            StatusText.Text = "无法关闭：单元格或行编辑尚未通过验证，请更正后重试（文件未写入）";
        return committed;
    }

    // No-window STA tests replace only the modal choice, never Closing, tab cleanup or save.
    internal Func<string, string, MessageBoxResult>? CloseConfirmation { get; set; }

    private MessageBoxResult AskToSaveChanges(string message, string caption) =>
        CloseConfirmation is { } confirm
            ? confirm(message, caption)
            : MessageBox.Show(
                this,
                message,
                caption,
                MessageBoxButton.YesNoCancel,
                MessageBoxImage.Question
            );
}
