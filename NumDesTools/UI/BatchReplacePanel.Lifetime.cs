using System.Windows;
using Action = System.Action;

namespace NumDesTools.UI;

public partial class BatchReplacePanel : IDisposable
{
    private BatchReplaceExcelOperation? _operation;
    private bool _disposed;
    internal event Action? LifetimeEnded;

    internal void StartReplacement(Application app, IReadOnlyList<(string From, string To)> rules)
    {
        if (_disposed || _operation != null)
            return;
        _operation = new BatchReplaceExcelOperation(app, this, rules);
        ExecuteButton.IsEnabled = false;
        CancelButton.IsEnabled = true;
        SetStatus("准备读取选区与 UsedRange 的交集…", true);
        _operation.Start();
    }

    internal void ReportOperation(
        BatchReplaceExcelOperation operation,
        string message,
        bool finished,
        bool success
    )
    {
        if (_disposed || !ReferenceEquals(_operation, operation))
            return; // old results must not update a newer run or a replacement pane
        SetStatus(message, !finished || success);
        if (!finished)
            return;
        _operation = null;
        ExecuteButton.IsEnabled = true;
        CancelButton.IsEnabled = false;
    }

    private void Cancel_Click(object sender, RoutedEventArgs e)
    {
        _operation?.Cancel();
        CancelButton.IsEnabled = false;
        SetStatus("正在取消；已写入结果不会自动回滚…", true);
    }

    public void Dispose()
    {
        if (_disposed)
            return;
        _disposed = true;
        _operation?.Dispose();
        _operation = null;
        OnExecute = null;
        _rows.CollectionChanged -= OnRowsCollectionChanged;
        foreach (var row in _rows)
            row.PropertyChanged -= OnRowPropertyChanged;
        ThemeRefreshHelper.Release(this);
        LifetimeEnded?.Invoke();
        LifetimeEnded = null;
    }
}
