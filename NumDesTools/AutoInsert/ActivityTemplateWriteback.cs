using ExcelDna.Integration;
using System.Threading;

namespace NumDesTools.AutoInsert;

/// <summary>Excel-thread writeback. Compensation is not a transaction and cannot undo event/format effects.</summary>
internal static class ActivityTemplateWriteback
{
    private static long _latestRequest;
    private static readonly string[] Fields =
    [
        "活动id", "活动名称", "前端可获取活动时间", "活动关闭时间", "是否活动组",
        "活动开启条件", "生命周期类型", "活动枚举类型", "活动组id",
    ];
    private const int MaxSnapshotCells = 1_000_000;

    internal static long BeginRequest() => Interlocked.Increment(ref _latestRequest);

    internal static void Schedule(long request, object appObject, object workbookObject, object listObject,
        IReadOnlyDictionary<string, List<object>> rows, System.Action<string> report)
    {
        try
        {
            dynamic app = appObject;
            dynamic book = workbookObject;
            dynamic table = listObject;
            dynamic sheet = table.Parent;
            EnsureIdentity(appObject, workbookObject, listObject, (object)sheet);
            if ((bool)table.ShowTotals)
                throw new InvalidOperationException("活动模板包含汇总行，无法安全更新。");
            dynamic range = table.Range;
            int top = range.Row, left = range.Column, count = range.Rows.Count, cols = range.Columns.Count;
            if (cols != Fields.Length)
                throw new InvalidOperationException("活动模板必须恰好包含九个目标字段，其他列暂不支持安全更新。");
            int oldRows = checked(count - 1), newRows = rows.Count;
            if (newRows <= 0)
                throw new InvalidOperationException("活动源数据为空，保留原活动模板。");
            int extent = Math.Max(oldRows, newRows);
            if (top < 1 || left < 1 || extent > (int)sheet.Rows.Count - top || left > (int)sheet.Columns.Count - cols + 1 || (long)extent * cols > MaxSnapshotCells)
                throw new InvalidOperationException("活动模板写入超出工作表边界或安全快照上限。");
            var headers = Matrix((object)table.HeaderRowRange.Value2, 1, cols);
            EnsureConsumerLayout((object)sheet, top, left, headers);
            var order = new int[cols];
            for (var c = 0; c < cols; c++)
            {
                var matches = Enumerable.Range(0, cols).Where(i => string.Equals(Convert.ToString(headers[0, i]), Fields[c], StringComparison.Ordinal)).ToArray();
                if (matches.Length != 1)
                    throw new InvalidOperationException($"活动模板缺少或重复字段：{Fields[c]}");
                order[c] = matches[0];
            }
            var expected = new object[newRows, cols];
            var index = 0;
            foreach (var row in rows.Values)
            {
                if (row.Count != cols) throw new InvalidOperationException("生成的活动行字段数错误。");
                for (var c = 0; c < cols; c++) expected[index, order[c]] = row[c];
                index++;
            }
            dynamic area = sheet.Range[sheet.Cells[top + 1, left], sheet.Cells[top + extent, left + cols - 1]];
            EnsureSimple(area);
            var before = Matrix((object)area.Value2, extent, cols);
            for (var r = oldRows; r < extent; r++)
                for (var c = 0; c < cols; c++)
                    if (before[r, c] != null) throw new InvalidOperationException("活动模板扩展区域已有数据，无法安全覆盖。");
            ExcelAsyncUtil.QueueAsMacro(() => Apply(request, appObject, workbookObject, listObject, (object)sheet,
                top, left, oldRows, cols, headers, before, expected, report));
        }
        catch (Exception ex) { report($"活动模板更新已取消：{ex.Message}"); }
    }

    private static void Apply(long request, object appObject, object workbookObject, object listObject, object sheetObject,
        int top, int left, int oldRows, int cols, object[,] headers, object[,] before, object[,] expected, System.Action<string> report)
    {
        dynamic table = listObject;
        dynamic sheet = sheetObject;
        dynamic area = null;
        try
        {
            if (request != Volatile.Read(ref _latestRequest)) throw new InvalidOperationException("更新请求已被新请求取代。");
            EnsureIdentity(appObject, workbookObject, listObject, sheetObject);
            dynamic current = table.Range;
            if ((int)current.Row != top || (int)current.Column != left || (int)current.Rows.Count != oldRows + 1 || (int)current.Columns.Count != cols || !Equal(headers, Matrix((object)table.HeaderRowRange.Value2, 1, cols)))
                throw new InvalidOperationException("活动模板范围或表头已变化。");
            EnsureConsumerLayout(sheetObject, top, left, headers);
            area = sheet.Range[sheet.Cells[top + 1, left], sheet.Cells[top + before.GetLength(0), left + cols - 1]];
            EnsureSimple(area);
            if (!Equal(before, Matrix((object)area.Value2, before.GetLength(0), cols)))
                throw new InvalidOperationException("活动模板数据已变化。");
        }
        catch (Exception ex) { report($"活动模板更新已取消：{ex.Message}"); return; }

        try
        {
            area.ClearContents();
            dynamic first = sheet.Cells[top, left];
            dynamic last = sheet.Cells[top + expected.GetLength(0), left + cols - 1];
            table.Resize(sheet.Range[first, last]);
            dynamic output = sheet.Range[sheet.Cells[top + 1, left], sheet.Cells[top + expected.GetLength(0), left + cols - 1]];
            output.Value2 = OneBased(expected);
            EnsureIdentity(appObject, workbookObject, listObject, sheetObject);
            dynamic written = table.Range;
            if ((int)written.Row != top || (int)written.Column != left ||
                (int)written.Rows.Count != expected.GetLength(0) + 1 || (int)written.Columns.Count != cols)
                throw new InvalidOperationException("写入后名称表范围不一致。");
            if (!Equal(headers, Matrix((object)table.HeaderRowRange.Value2, 1, cols)))
                throw new InvalidOperationException("写入后表头或字段顺序不一致。");
            if (!Equal(expected, Matrix((object)output.Value2, expected.GetLength(0), cols)))
                throw new InvalidOperationException("写入后的值与预期不一致。");
        }
        catch (Exception ex)
        {
            var errors = new List<string>();
            try { table.Resize(sheet.Range[sheet.Cells[top, left], sheet.Cells[top + oldRows, left + cols - 1]]); }
            catch (Exception restore) { errors.Add("表范围恢复失败：" + restore.Message); }
            try { area.Value2 = OneBased(before); }
            catch (Exception restore) { errors.Add("单元格恢复失败：" + restore.Message); }
            try
            {
                dynamic restored = table.Range;
                if ((int)restored.Row != top || (int)restored.Column != left || (int)restored.Rows.Count != oldRows + 1 || (int)restored.Columns.Count != cols || !Equal(headers, Matrix((object)table.HeaderRowRange.Value2, 1, cols)) || !Equal(before, Matrix((object)area.Value2, before.GetLength(0), cols)))
                    errors.Add("恢复读回不一致");
            }
            catch (Exception verify) { errors.Add("恢复读回失败：" + verify.Message); }
            report(errors.Count == 0
                ? $"活动模板更新失败：{ex.Message}；已尽力恢复并核对值及表范围，格式、事件等副作用可能无法撤销。"
                : $"活动模板更新失败：{ex.Message}；恢复未确认，可能存在残留：{string.Join("；", errors)}");
        }
    }

    private static void EnsureConsumerLayout(object sheetObject, int top, int left, object[,] headers)
    {
        dynamic sheet = sheetObject;
        dynamic used = sheet.UsedRange;
        var first = Convert.ToString(headers[0, 0]);
        var second = Convert.ToString(headers[0, 1]);
        if ((int)used.Row != top || (int)used.Column != left ||
            !((first == "活动id" && second == "活动名称") || (first == "活动名称" && second == "活动id")))
            throw new InvalidOperationException("活动模板布局与消费者不兼容：表头必须位于 UsedRange 起点，前两列必须为活动id和活动名称。");
    }

    private static void EnsureIdentity(object appObject, object bookObject, object tableObject, object sheetObject)
    {
        dynamic app = appObject, book = bookObject, sheet = sheetObject;
        if (!ReferenceEquals((object)app.ActiveWorkbook, bookObject) || !ReferenceEquals((object)book.Worksheets["活动模板"], sheetObject) || !ReferenceEquals((object)sheet.ListObjects["活动模板"], tableObject))
            throw new InvalidOperationException("目标工作簿、工作表或名称表已变化。");
    }

    private static void EnsureSimple(dynamic area)
    {
        // Unknown/mixed COM states are rejected rather than risking formula, spill or merge loss.
        if (!IsFalse((object)area.HasFormula) || !IsFalse((object)area.HasArray) || !IsFalse((object)area.MergeCells) || !IsFalse((object)area.HasSpill))
            throw new InvalidOperationException("目标包含公式、数组、溢出或合并单元格，或无法验证其状态。");
    }
    private static bool IsFalse(object value) => value is bool b && !b;
    private static object[,] Matrix(object value, int rows, int cols)
    {
        var result = new object[rows, cols];
        if (value is Array array)
        {
            if (array.Rank != 2 || array.GetLength(0) != rows || array.GetLength(1) != cols) throw new InvalidOperationException("Excel 返回范围尺寸异常。");
            for (var r = 0; r < rows; r++) for (var c = 0; c < cols; c++) result[r, c] = array.GetValue(array.GetLowerBound(0) + r, array.GetLowerBound(1) + c);
        }
        else if (rows == 1 && cols == 1) result[0, 0] = value;
        else throw new InvalidOperationException("Excel 返回范围不是二维数组。");
        return result;
    }
    private static object[,] OneBased(object[,] input)
    {
        var result = (object[,])Array.CreateInstance(typeof(object), new[] { input.GetLength(0), input.GetLength(1) }, new[] { 1, 1 });
        for (var r = 0; r < input.GetLength(0); r++) for (var c = 0; c < input.GetLength(1); c++) result[r + 1, c + 1] = input[r, c];
        return result;
    }
    private static bool Equal(object[,] a, object[,] b)
    {
        if (a.GetLength(0) != b.GetLength(0) || a.GetLength(1) != b.GetLength(1)) return false;
        for (var r = 0; r < a.GetLength(0); r++) for (var c = 0; c < a.GetLength(1); c++) if (!Equals(a[r, c], b[r, c])) return false;
        return true;
    }
}
