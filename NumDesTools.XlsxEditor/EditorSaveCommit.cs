using System.ComponentModel;
using System.IO;
using System.Windows;
using System.Windows.Controls;

namespace NumDesTools.XlsxEditor;

public partial class MainWindow
{
    /// <summary>
    /// End every grid transaction in this file on the UI thread, before reading DirtyCells.
    /// Cell commit publishes the editor text; row commit ends EditItem so success refresh is safe.
    /// Never cancel a rejected edit or bypass DataGrid validation through Items.CommitEdit().
    /// </summary>
    private static bool TryCommitSaveEdits(IEnumerable<SheetState> sheets)
    {
        foreach (var sheet in sheets)
        {
            if (
                !TryCommitSaveGrid(sheet.MainGrid)
                || (sheet.FrozenGrid is { } frozen && !TryCommitSaveGrid(frozen))
            )
                return false;
        }
        return true;
    }

    private static bool TryCommitSaveGrid(DataGrid grid)
    {
        if (
            !grid.CommitEdit(DataGridEditingUnit.Cell, true)
            || !grid.CommitEdit(DataGridEditingUnit.Row, true)
        )
            return false;

        // CommitEdit can report success without a realized current cell. Do not write or
        // clear dirty state while an inactive/virtualized view still owns an edit transaction.
        IEditableCollectionView items = grid.Items;
        return !items.IsEditingItem && !items.IsAddingNew;
    }

    // No-window STA regressions replace only presentation/logging, never the save pipeline.
    internal Action<Exception>? SaveFailureReporter { get; set; }

    // Test-only synchronization at the real worker boundary; never set by the application.
    internal Action? BeforeSaveWrite { get; set; }
    private bool _isSaving;

    private void ReportSaveFailure(Exception ex)
    {
        if (SaveFailureReporter is { } report)
        {
            report(ex);
            return;
        }

        var logPath = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments),
            "workspace",
            "xlsx-editor-save-error.log"
        );
        try
        {
            Directory.CreateDirectory(Path.GetDirectoryName(logPath)!);
            File.AppendAllText(
                logPath,
                $"[{DateTime.Now:yyyy-MM-dd HH:mm:ss}] {ex.GetType().Name}: {ex.Message}\n{ex.StackTrace}\n\n"
            );
        }
        catch { }

        MessageBox.Show(
            this,
            $"保存失败：{ex.Message}\n\n详细信息已写入：{logPath}",
            "保存错误",
            MessageBoxButton.OK,
            MessageBoxImage.Error
        );
    }
}
