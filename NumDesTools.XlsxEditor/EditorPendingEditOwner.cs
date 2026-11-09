using System.Windows.Controls;

namespace NumDesTools.XlsxEditor;

public partial class MainWindow
{
    // Save/close can commit an inactive grid. Selection is not the edit's owner.
    private SheetState? FindEditOwner(DataGrid grid, ColumnStore store) =>
        _sheets.Values.FirstOrDefault(state =>
            ReferenceEquals(state.Store, store)
            && (ReferenceEquals(state.MainGrid, grid) || ReferenceEquals(state.FrozenGrid, grid))
        );

    private void MarkEditedFileDirty(SheetState owner)
    {
        if (owner.FilePath is { } path)
            _dirtyFiles.Add(path);
        UpdateTitle();
    }
}
