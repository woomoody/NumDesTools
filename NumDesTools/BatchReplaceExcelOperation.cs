using System.Threading;
using System.Threading.Tasks;
using NumDesTools.Core.Editing;
using NumDesTools.UI;
using Action = System.Action;

namespace NumDesTools;

/// <summary>
/// Owns one fixed selection. All Excel access runs on the calling STA / queued macros;
/// only the managed Value2/Formula snapshot enters Task.Run. Cancellation is partial, not rollback.
/// </summary>
internal sealed class BatchReplaceExcelOperation : IDisposable
{
    private readonly Application _app;
    private readonly WeakReference<BatchReplacePanel> _panel;
    private readonly BatchReplaceMacroQueue _macroQueue;
    private readonly (string From, string To)[] _rules;
    private readonly CancellationTokenSource _cancel = new();
    private readonly CancellationToken _token;
    private Workbook? _workbook;
    private Worksheet? _sheet;
    private string? _workbookPath;
    private string? _sheetName;
    private IReadOnlyList<BatchReplaceRectangle> _areas = [];
    private IReadOnlyList<BatchReplaceRectangle> _blocks = [];
    private BatchReplaceWriteCursor? _cursor;
    private int _blockIndex;
    private long _total,
        _scanned,
        _completedChanges;
    private bool _finished,
        _attached,
        _writing;
    private string _stopReason = "已取消";
    private long Changed => _completedChanges + (_cursor?.WrittenCells ?? 0);

    internal BatchReplaceExcelOperation(
        Application app,
        BatchReplacePanel panel,
        IReadOnlyList<(string From, string To)> rules
    )
    {
        _app = app;
        _panel = new(panel);
        _macroQueue = new(panel.Dispatcher, macro => ExcelAsyncUtil.QueueAsMacro(() => macro()));
        _rules = rules.Where(rule => !string.IsNullOrEmpty(rule.From)).ToArray();
        _token = _cancel.Token;
    }

    internal void Start()
    {
        try
        {
            // Capture identity and selection BEFORE queuing; a late macro must never pick up
            // whichever workbook/sheet/selection happens to be active when it eventually runs.
            if (Thread.CurrentThread.GetApartmentState() != ApartmentState.STA)
                throw new InvalidOperationException("批量替换必须从 Excel UI 线程启动。");
            if (_rules.Length == 0 || _rules.Length > BatchReplaceScope.MaxRules)
                throw new InvalidOperationException(
                    $"请填写 1–{BatchReplaceScope.MaxRules} 条非空查找规则。"
                );
            if (_app.Selection is not Range selection)
                throw new InvalidOperationException("未选中任何单元格。");
            _sheet = selection.Worksheet;
            _workbook = (Workbook)_sheet.Parent;
            _workbookPath = _workbook.FullName;
            _sheetName = _sheet.Name;
            if (_app.ActiveWindow.SelectedSheets.Count != 1)
                throw new InvalidOperationException("请先取消工作表分组，避免同时修改其他工作表。");
            var areas = selection.Areas;
            if (areas.Count > BatchReplaceScope.MaxAreas)
                throw new InvalidOperationException(
                    $"最多支持 {BatchReplaceScope.MaxAreas} 个选区。"
                );
            var rectangles = new List<BatchReplaceRectangle>();
            for (var i = 1; i <= areas.Count; i++)
                rectangles.Add(Bounds(areas[i]));
            _areas = rectangles;
            Attach();
            Queue(() =>
            {
                EnsureCurrent();
                _blocks = BatchReplaceScope.Create(_areas, Bounds(_sheet.UsedRange));
                _total = _blocks.Sum(block => block.CellCount);
                ReadNext();
            });
        }
        catch (Exception ex)
        {
            Finish($"未执行：{ex.Message}", false);
        }
    }

    private static BatchReplaceRectangle Bounds(Range range) =>
        new(range.Row, range.Column, range.Rows.Count, range.Columns.Count);

    private Range RangeFor(BatchReplaceRectangle rectangle) =>
        _sheet!.Range[
            _sheet.Cells[rectangle.Row, rectangle.Column],
            _sheet.Cells[
                rectangle.Row + rectangle.Rows - 1,
                rectangle.Column + rectangle.Columns - 1
            ]
        ];

    private void ReadNext()
    {
        EnsureCurrent();
        if (_blockIndex == _blocks.Count)
        {
            Finish($"替换完成：扫描 {_scanned:N0} 格，{Changed:N0} 格已更新", true);
            return;
        }
        var bounds = _blocks[_blockIndex];
        var range = RangeFor(bounds);
        var block = new BatchReplaceCellBlock(bounds, range.Value2, range.Formula);
        _scanned += bounds.CellCount;
        Report($"读取/规划 {_scanned:N0}/{_total:N0} 格；已更新 {Changed:N0} 格", false);
        // This task catches all failures and only schedules Excel work; it never reads COM.
        _ = PlanAndQueue(block, _rules, _token);
    }

    private async Task PlanAndQueue(
        BatchReplaceCellBlock block,
        IReadOnlyList<(string From, string To)> rules,
        CancellationToken token
    )
    {
        try
        {
            var plan = await Task.Run(() => BatchReplacePlanner.Plan(block, rules, token), token)
                .ConfigureAwait(false);
            Queue(() =>
            {
                EnsureCurrent();
                _cursor = new BatchReplaceWriteCursor(plan, token);
                WriteNext();
            });
        }
        catch (Exception ex)
        {
            Queue(() => throw ex);
        }
    }

    private void WriteNext()
    {
        EnsureCurrent();
        _cursor!.Drain(
            32,
            IsTargetCurrent,
            run =>
            {
                var target = RangeFor(new(run.Row, run.Column, 1, run.Values.Length));
                // Refuse writes that could modify outside the planned segment (merged/array cells).
                if (target.MergeCells is not false || target.HasArray is not false)
                    throw new InvalidOperationException(
                        "变化格包含合并单元格或数组公式，请缩小选区。"
                    );
                if (!run.MatchesSnapshot(target.Value2, target.Formula))
                    throw new InvalidOperationException("单元格值或公式已变化，剩余替换已停止。");
                EnsureCurrent();
                _writing = true;
                try
                {
                    target.Value2 = run.ToValueMatrix();
                }
                finally
                {
                    _writing = false;
                }
            }
        );
        Report($"已扫描 {_scanned:N0}/{_total:N0} 格；已更新 {Changed:N0} 格", false);
        if (_cursor.IsComplete)
        {
            _completedChanges += _cursor.WrittenCells;
            _cursor = null;
            _blockIndex++;
            Queue(ReadNext);
        }
        else
            Queue(WriteNext);
    }

    private void Queue(Action action)
    {
        try
        {
            _macroQueue.Enqueue(
                () =>
                {
                    if (_finished)
                        return;
                    try
                    {
                        action();
                    }
                    catch (OperationCanceledException)
                    {
                        Finish($"{_stopReason}；已更新 {Changed:N0} 格（不自动回滚）", false);
                    }
                    catch (Exception ex)
                    {
                        PluginLog.Write($"[BatchReplace] {ex}");
                        Finish($"已停止：{ex.Message} 已更新 {Changed:N0} 格（不自动回滚）", false);
                    }
                },
                ex =>
                {
                    PluginLog.Write($"[BatchReplace] macro scheduling failed: {ex}");
                    Finish($"宿主不可用；已更新 {Changed:N0} 格（不自动回滚）", false);
                }
            );
        }
        catch (Exception ex)
        {
            // Queue may fail during host shutdown. Do not touch Excel from this continuation.
            PluginLog.Write($"[BatchReplace] macro queue unavailable: {ex}");
            if (_panel.TryGetTarget(out var panel) && !panel.Dispatcher.HasShutdownStarted)
                panel.Dispatcher.InvokeAsync(() => Finish("宿主不可用，替换已停止", false));
        }
    }

    private bool IsTargetCurrent() =>
        !_finished
        && !_token.IsCancellationRequested
        && _workbook != null
        && _sheet != null
        && SameComObject(_app.ActiveWorkbook, _workbook)
        && SameComObject(_app.ActiveSheet, _sheet)
        && _workbook.FullName == _workbookPath
        && _sheet.Name == _sheetName
        && _app.ActiveWindow.SelectedSheets.Count == 1;

    private void EnsureCurrent()
    {
        _token.ThrowIfCancellationRequested();
        if (!IsTargetCurrent())
            throw new InvalidOperationException("原工作簿/工作表已关闭或切换，目标失效。");
    }

    private static bool SameComObject(object? current, object expected)
    {
        if (current == null)
            return false;
        var left = Marshal.GetIUnknownForObject(current);
        try
        {
            var right = Marshal.GetIUnknownForObject(expected);
            try
            {
                return left == right;
            }
            finally
            {
                Marshal.Release(right);
            }
        }
        finally
        {
            Marshal.Release(left);
        }
    }

    private void Attach()
    {
        _attached = true;
        _app.SheetDeactivate += OnDeactivate;
        _app.WorkbookDeactivate += OnWorkbookDeactivate;
        _app.WorkbookBeforeClose += OnWorkbookBeforeClose;
        _app.SheetSelectionChange += OnSelectionChange;
        _app.SheetChange += OnSheetChange;
    }

    private void OnDeactivate(object sheet) => Invalidate("工作表已切换，目标失效");

    private void OnWorkbookDeactivate(Workbook workbook) => Invalidate("工作簿已切换，目标失效");

    private void OnWorkbookBeforeClose(Workbook workbook, ref bool cancel) =>
        Invalidate("工作簿正在关闭，目标失效");

    private void OnSelectionChange(object sheet, Range range) => Invalidate("选区已变化，目标失效");

    private void OnSheetChange(object sheet, Range range)
    {
        if (!_writing)
            Invalidate("工作表数据已变化，目标失效");
    }

    internal void Cancel() => Invalidate("已取消");

    private void Invalidate(string reason)
    {
        if (_finished || _token.IsCancellationRequested)
            return;
        _stopReason = reason;
        _cancel.Cancel();
    }

    private void Report(string message, bool finished, bool success = false)
    {
        if (_panel.TryGetTarget(out var panel))
            panel.ReportOperation(this, message, finished, success);
    }

    private void Finish(string message, bool success)
    {
        if (_finished)
            return;
        Report(message, true, success);
        Dispose();
    }

    public void Dispose()
    {
        if (_finished)
            return;
        _finished = true;
        _cancel.Cancel();
        if (_attached)
        {
            _attached = false;
            Unhook(() => _app.SheetDeactivate -= OnDeactivate);
            Unhook(() => _app.WorkbookDeactivate -= OnWorkbookDeactivate);
            Unhook(() => _app.WorkbookBeforeClose -= OnWorkbookBeforeClose);
            Unhook(() => _app.SheetSelectionChange -= OnSelectionChange);
            Unhook(() => _app.SheetChange -= OnSheetChange);
        }
        _cancel.Dispose();
        _sheet = null;
        _workbook = null;
    }

    private static void Unhook(Action action)
    {
        try
        {
            action();
        }
        catch (Exception ex)
        {
            PluginLog.Write($"[BatchReplace] event cleanup: {ex.Message}");
        }
    }
}
