using System;
using System.Collections.Generic;
using System.Collections.Concurrent;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using NumDesTools.ConflictResolver;
using OfficeOpenXml;

namespace NumDesTools;

public sealed record RedundantColumnFailure(string File, string Reason);

public sealed class RedundantColumnBatchResult
{
    public List<(string, string, int, int)> Changes { get; } = new();
    public List<RedundantColumnFailure> Failures { get; } = new();
    public int UnchangedFiles { get; internal set; }
}

internal static class RedundantColumnCleanup
{
    // A controlled observation point for deterministic scratch-file race tests.
    internal static Action<string>? AfterOpenForTest;
    internal static System.Action? PreflightDimensionReadForTest;

    internal static RedundantColumnBatchResult Run(string rootPath, bool isMulti)
    {
        var files = new SelfExcelFileCollector(rootPath).GetAllExcelFilesPath();
        var changes = new ConcurrentBag<(string, string, int, int)>();
        var failures = new ConcurrentBag<RedundantColumnFailure>();
        int unchanged = 0;
        using var batch = LargeTableSave.BeginBatch("清理冗余列");
        void Process(string file)
        {
            if (file.Contains("#")) return;
            var local = new List<(string, string, int, int)>();
            var stage = "读取";
            try
            {
                var version = FileVersionSnapshot.Capture(file);
                if (!version.Exists) throw new IOException("文件不存在");
                using var package = new ExcelPackage(new FileInfo(file));
                AfterOpenForTest?.Invoke(file);
                PluginLog.Verbose($"检查：{file}");
                stage = "处理";
                var wk = package.Workbook;
                var activeSheet = wk.Worksheets[wk.View.ActiveTab];
                var hasDeletion = ValidateAmbiguousColumns(wk, file);
                if (hasDeletion) RejectChartsForColumnDeletion(wk);
                var oldFormulaErrors = hasDeletion ? CaptureFormulaErrors(wk) : null;
                var deletedColumns = new Dictionary<string, List<int>>(StringComparer.Ordinal);
                var isWrite = false;
                for (var sheetIndex = 0; sheetIndex < wk.Worksheets.Count; sheetIndex++)
                {
                    var sheet = wk.Worksheets[sheetIndex];
                    if (sheet.Name.Contains("#")) continue;
                    if (sheet.Name == "Chart1")
                    {
                        if (wk.Worksheets.Count == 1)
                            throw new InvalidOperationException("不能删除工作簿中唯一的工作表 Chart1。");
                        local.Add((file, sheet.Name + "：非法表", 2, 1));
                        bool wasActive = ReferenceEquals(sheet, activeSheet);
                        wk.Worksheets.Delete(sheet.Name);
                        if (wasActive)
                            activeSheet = wk.Worksheets[Math.Clamp(wk.View.ActiveTab, 0, wk.Worksheets.Count - 1)];
                        sheetIndex--; // Deletion shifts the following worksheet into this index.
                        isWrite = true;
                        continue;
                    }
                    if (sheet.Name.Contains("Sheet") && file.Contains("$")) continue;
                    if (sheet.Cells[2, 1].Value?.ToString() != "#") continue;
                    int colMax = Math.Max(sheet.Dimension.End.Column, 2);
                    for (var col = colMax; col >= 1; col--)
                    {
                        var cellValue = sheet.Cells[2, col].Value;
                        if (cellValue is string text && (text == "" || text == " "))
                        {
                            PluginLog.Verbose($"{file}:[{sheet.Name}]冗余列{col}/{colMax}");
                            local.Add((file, sheet.Name + "：冗余列", 2, col));
                            sheet.DeleteColumn(col);
                            if (!deletedColumns.TryGetValue(sheet.Name, out var deleted))
                                deletedColumns[sheet.Name] = deleted = new List<int>();
                            deleted.Add(col);
                            isWrite = true;
                        }
                        var colObj = sheet.Column(col);
                        if (colObj.Hidden)
                        {
                            PluginLog.Verbose($"{file}:[{sheet.Name}]隐藏列{col}/{colMax}");
                            local.Add((file, sheet.Name + "：隐藏列", 2, col));
                            colObj.Hidden = false;
                            isWrite = true;
                        }
                    }
                    if (isWrite) sheet.View.TabSelected = false;
                }
                if (deletedColumns.Count > 0)
                    RejectNewFormulaErrors(wk, deletedColumns, oldFormulaErrors!);
                stage = "版本校验";
                version.EnsureUnchanged("目标");
                if (isWrite)
                {
                    activeSheet.View.TabSelected = true;
                    stage = "保存";
                    var save = LargeTableSave.SaveAtomicAndNotify(package, file, version, "清理冗余列");
                    if (!save.Succeeded) throw save.Error ?? new IOException("原子保存失败");
                    foreach (var change in local) changes.Add(change);
                }
                else Interlocked.Increment(ref unchanged);
            }
            catch (Exception ex)
            {
                failures.Add(new RedundantColumnFailure(file, $"{stage}失败：{ex.Message}"));
                PluginLog.Write($"[清理冗余列] {file} {stage}失败: {ex}");
            }
        }
        if (isMulti) Parallel.ForEach(files, new ParallelOptions { MaxDegreeOfParallelism = 2 }, Process);
        else foreach (var file in files) Process(file);
        var result = new RedundantColumnBatchResult { UnchangedFiles = unchanged };
        result.Changes.AddRange(changes);
        result.Failures.AddRange(failures);
        return result;
    }

    // Validate every eligible sheet before any in-memory deletion so diagnostics use
    // original column coordinates and one ambiguous column rejects the entire file.
    private static bool ValidateAmbiguousColumns(ExcelWorkbook workbook, string file)
    {
        bool hasDeletion = false;
        foreach (var sheet in workbook.Worksheets)
        {
            if (sheet.Name.Contains("#") || sheet.Name == "Chart1" ||
                (sheet.Name.Contains("Sheet") && file.Contains("$")) ||
                sheet.Cells[2, 1].Value?.ToString() != "#" || sheet.Dimension is null)
                continue;

            var candidates = new HashSet<int>();
            var endColumn = PreflightEndColumn(sheet);
            for (int col = 1; col <= endColumn; col++)
            {
                var header = sheet.Cells[2, col].Value;
                if (header is null || header is string text && (text == "" || text == " "))
                {
                    candidates.Add(col);
                    if (header is string) hasDeletion = true;
                    if (sheet.Column(col).StyleID != 0)
                        throw Ambiguous(sheet.Name, col, "列样式");
                }
            }

            foreach (var thread in sheet.ThreadedComments)
                if (candidates.Contains(thread.CellAddress.Column))
                    throw Ambiguous(sheet.Name, thread.CellAddress.Column, "批注");

            foreach (var rule in sheet.ConditionalFormatting)
                foreach (var part in rule.Address.Address.Split(new[] { ',', ' ' }, StringSplitOptions.RemoveEmptyEntries))
                    CheckOverlappingColumns(sheet.Name, candidates, new ExcelAddress(part), "条件格式样式");

            foreach (var address in sheet.MergedCells)
                CheckOverlappingColumns(sheet.Name, candidates, new ExcelAddress(address), "合并区域");

            foreach (ExcelComment comment in sheet.Comments)
            {
                var col = new ExcelAddress(comment.Address).Start.Column;
                if (candidates.Contains(col)) throw Ambiguous(sheet.Name, col, "批注");
            }

            foreach (var cell in sheet.Cells[sheet.Dimension.Address])
            {
                if (!candidates.Contains(cell.Start.Column)) continue;
                if (cell.Hyperlink is not null)
                    throw Ambiguous(sheet.Name, cell.Start.Column, "链接");
                if (!string.IsNullOrEmpty(cell.Formula))
                    throw Ambiguous(sheet.Name, cell.Start.Column, "公式");
                if (cell.Start.Row != 2 && cell.Value is not null)
                    throw Ambiguous(sheet.Name, cell.Start.Column, "内容");
                if (cell.StyleID != 0)
                    throw Ambiguous(sheet.Name, cell.Start.Column, "单元格样式");
            }
        }
        return hasDeletion;
    }

    // EPPlus may silently erase chart-series references when their column is
    // deleted. Chart dependencies are not fully enumerable here: fail closed.
    private static void RejectChartsForColumnDeletion(ExcelWorkbook workbook)
    {
        foreach (var sheet in workbook.Worksheets)
        {
            if (sheet.Name == "Chart1") continue; // Existing policy removes this sheet.
            if (sheet is ExcelChartsheet)
                throw new InvalidOperationException($"工作簿含图表工作表 [{sheet.Name}]，无法确认删列对图表的影响；已拒绝保存整个文件。");
            foreach (var drawing in sheet.Drawings)
                if (drawing is OfficeOpenXml.Drawing.Chart.ExcelChart)
                    throw new InvalidOperationException($"工作表 [{sheet.Name}] 含图表 [{drawing.Name}]，无法确认删列对图表的影响；已拒绝保存整个文件。");
        }
    }

    private static int PreflightEndColumn(ExcelWorksheet sheet)
    {
        PreflightDimensionReadForTest?.Invoke();
        return sheet.Dimension.End.Column;
    }

    // Record only pre-existing #REF! occurrences; most workbooks therefore need no
    // per-formula snapshot. Both scans use EPPlus's sparse cell enumerator.
    private static Dictionary<(string Sheet, int Row, int Column), int> CaptureFormulaErrors(ExcelWorkbook workbook)
    {
        var errors = new Dictionary<(string, int, int), int>();
        foreach (var sheet in workbook.Worksheets)
        {
            if (sheet.Name == "Chart1" || sheet is ExcelChartsheet || sheet.Dimension is null) continue;
            foreach (var cell in sheet.Cells[sheet.Dimension.Address])
            {
                var count = CountReferenceErrors(cell.Formula);
                if (count > 0) errors[(sheet.Name, cell.Start.Row, cell.Start.Column)] = count;
            }
        }
        return errors;
    }

    private static void RejectNewFormulaErrors(ExcelWorkbook workbook, Dictionary<string, List<int>> deletedColumns,
        Dictionary<(string Sheet, int Row, int Column), int> oldErrors)
    {
        foreach (var sheet in workbook.Worksheets)
        {
            if (sheet is ExcelChartsheet || sheet.Dimension is null) continue;
            deletedColumns.TryGetValue(sheet.Name, out var deleted);
            foreach (var cell in sheet.Cells[sheet.Dimension.Address])
            {
                var count = CountReferenceErrors(cell.Formula);
                if (count == 0) continue;
                var originalColumn = cell.Start.Column;
                if (deleted is not null)
                {
                    foreach (var column in deleted.OrderBy(x => x))
                        if (column <= originalColumn) originalColumn++;
                }
                oldErrors.TryGetValue((sheet.Name, cell.Start.Row, originalColumn), out var oldCount);
                if (count > oldCount)
                    throw new InvalidOperationException($"删除列会使工作表 [{sheet.Name}] 单元格 {cell.Address} 的公式新增 #REF!；已拒绝保存整个文件。");
            }
        }
    }

    private static int CountReferenceErrors(string? formula)
    {
        if (string.IsNullOrEmpty(formula)) return 0;
        int count = 0, index = 0;
        while ((index = formula.IndexOf("#REF!", index, StringComparison.OrdinalIgnoreCase)) >= 0)
        {
            count++;
            index += 5;
        }
        return count;
    }

    private static void CheckOverlappingColumns(string sheet, HashSet<int> candidates, ExcelAddress range, string reason)
    {
        foreach (var col in candidates)
            if (col >= range.Start.Column && col <= range.End.Column)
                throw Ambiguous(sheet, col, reason);
    }

    private static InvalidOperationException Ambiguous(string sheet, int col, string reason) =>
        new($"工作表 [{sheet}] 的列 {ExcelCellBase.GetAddress(2, col)} 无字段但包含{reason}，用途无法判定；已拒绝保存整个文件。");
}
