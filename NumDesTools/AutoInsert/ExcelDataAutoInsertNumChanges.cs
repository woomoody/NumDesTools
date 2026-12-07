using System.Windows;
using MessageBox = System.Windows.MessageBox;

#pragma warning disable CA1416

namespace NumDesTools.AutoInsert;

public partial class ExcelDataAutoInsertNumChanges
{
    private string _excelPath;
    private readonly Action<string> _log;
    private readonly Action<string> _error;
    private readonly NumChangesPerformanceMetrics _metrics;
    private readonly List<string> _lastSavedFiles = new();

    private sealed class NumChangesWriteException(string message, Exception inner = null)
        : Exception(message, inner);

    private NumChangesWriteException WriteFailure(string message) => new(
        $"数值替换失败：{message}。本次已保存文件：{(_lastSavedFiles.Count == 0 ? "无" : string.Join("、", _lastSavedFiles))}；已保存内容不会自动回滚。"
    );

    public ExcelDataAutoInsertNumChanges()
    {
        _log = text => LogDisplay.RecordLine(text);
        _error = text => MessageBox.Show(text);
        _metrics = new NumChangesPerformanceMetrics();
    }

    internal ExcelDataAutoInsertNumChanges(
        string excelPath,
        Action<string> log,
        Action<string> error,
        NumChangesPerformanceMetrics metrics
    )
    {
        _excelPath = excelPath;
        _log = log;
        _error = error;
        _metrics = metrics;
    }

    private Dictionary<string, (List<object>, List<List<object>>)> GetNumChangesData(
        int startRow,
        dynamic indexSheet,
        dynamic startValue,
        dynamic workBook
    )
    {
        var usedRange = indexSheet.UsedRange;
        var rowMax = usedRange.Rows.Count;
        var colMax = usedRange.Columns.Count;

        var dataList = new Dictionary<string, (List<object>, List<List<object>>)>();

        for (int col = startValue.Item2 + 2; col <= colMax; col++)
        {
            var isCurrentCol = (col - startValue.Item2) % 4;
            if (isCurrentCol == 2)
            {
                var startCell = indexSheet.Cells[startRow + 2, col];
                var endCell = indexSheet.Cells[rowMax, col + 3];
                var dataRange = indexSheet.Range[startCell, endCell];

                var startHeadCell = indexSheet.Cells[startRow + 1, col];
                var endHeadCell = indexSheet.Cells[startRow + 1, col + 3];
                var headRange = indexSheet.Range[startHeadCell, endHeadCell];

                var data = workBook.Read(dataRange, headRange, 1);

                var targetBookRange = indexSheet.Cells[startRow, col];
                var targetBookRangeName = targetBookRange.Value?.ToString();

                if (targetBookRangeName != null)
                    dataList.Add(targetBookRangeName, data);
            }
        }

        return dataList;
    }

    public void SetNumChangesData(Dictionary<string, (List<object>, List<List<object>>)> data)
    {
        _lastSavedFiles.Clear();
        if (_excelPath == null)
        {
            var wk = AppServices.App.ActiveWorkbook;
            _excelPath = wk.Path;
        }
        using var batch = LargeTableSave.BeginBatch("数值替换");
        foreach (var eachExcelData in data)
        {
            OfficeOpenXml.ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
            var workBookName = eachExcelData.Key;
            var excelObj = new ExcelDataByEpplus();
            excelObj.GetExcelObj(_excelPath, workBookName);
            if (excelObj.ErrorList.Count > 0)
            {
                _log($"[{DateTime.Now}] , {workBookName} 不存在，已跳过（少个#?）");
                continue; // 跳过不存在的工作簿，继续处理后续条目
            }

            var changeValueCount = 0;

            var sheetTarget = excelObj.Sheet;
            using var excelTarget = excelObj.Excel;
            _metrics.PackageOpens++;
            var keyIndex = eachExcelData.Value.Item1[0]?.ToString();
            var keyIndexRowCount = eachExcelData.Value.Item2.Count;
            var keyIndexCol = excelObj.FindFromCol(sheetTarget, 2, keyIndex);
            var keyRows = new NumChangesPerformanceRowIndex(sheetTarget, keyIndexCol, _metrics);

            for (int j = 1; j < eachExcelData.Value.Item1.Count; j++)
            {
                var keyTarget = eachExcelData.Value.Item1[j]?.ToString();
                if (string.IsNullOrEmpty(keyTarget) || keyTarget.Contains('$'))
                {
                    continue;
                }
                var keyTargetCol = excelObj.FindFromCol(sheetTarget, 2, keyTarget);
                if (keyIndexCol == -1 || keyTargetCol == -1)
                {
                    var message = $"{workBookName} 找不到字段：{(keyIndexCol == -1 ? keyIndex : keyTarget)}";
                    _error(message);
                    throw WriteFailure(message);
                }

                var declaredType = NumChangesDeclaredType.BaseType(sheetTarget.Cells[3, keyTargetCol].Value);
                var textField = NumChangesDeclaredType.IsText(declaredType);

                for (var i = 0; i < keyIndexRowCount; i++)
                {
                    var keyIndexValue = eachExcelData.Value.Item2[i][0]?.ToString();
                    var sourceValue = eachExcelData.Value.Item2[i][j];
                    var keyTargetValue = sourceValue?.ToString();

                    if (keyIndexValue != null && keyTargetValue != null && keyIndexValue != "")
                    {
                        var keyIndexRow = keyRows.Find(keyIndexValue);
                        _log($"[{DateTime.Now}] , {keyIndexValue}");
                        if (keyIndexRow == -1)
                        {
                            _error($"{workBookName} 找不到Id：{keyIndexValue}");
                            _log(
                                $"[{DateTime.Now}] , {$"{workBookName} 找不到Id：{keyIndexValue}"}"
                            );
                            throw WriteFailure($"{workBookName} 找不到Id：{keyIndexValue}");
                        }
                        var original = sheetTarget.Cells[keyIndexRow, keyTargetCol].Value;
                        var baseValue = original?.ToString();
                        // ReSharper disable once StringLiteralTypo
                        if (keyTargetValue != "nofix" && (baseValue != keyTargetValue || (textField && original is not string)))
                        {
                            object value = keyTargetValue;
                            if (!textField && double.TryParse(keyTargetValue, out double number))
                            {
                                if (NumChangesDeclaredType.IsNumber(declaredType) && NumChangesDeclaredType.LosesExcelPrecision(keyTargetValue, number, sourceValue is double))
                                    throw WriteFailure($"{workBookName} 字段 {keyTarget} 的 Id {keyIndexValue} 数值 {keyTargetValue} 超出 Excel 精度，未保存此文件");
                                value = number;
                            }
                            sheetTarget.Cells[keyIndexRow, keyTargetCol].Value = value;
                            if (keyTargetCol == keyIndexCol)
                                keyRows.Invalidate();
                            changeValueCount++;
                        }
                    }
                }
            }

            if (changeValueCount > 0)
            {
                LargeTableSave.SaveAndNotify(excelTarget, "数值替换");
                _metrics.Saves++;
                _lastSavedFiles.Add(workBookName);
            }
        }
    }

    public void OutDataIsAll()
    {
        var workBook = new ExcelDataByVsto();
        workBook.GetExcelObj();
        var indexSheet = workBook.ActiveSheet;
        var indexRange = indexSheet.UsedRange;
        var startValue = workBook.FindValue(indexRange, "*自动填表*");
        int startRow = startValue.Item1;
        if (startRow == -1)
        {
            MessageBox.Show("表格中找不到【*自动填表*】");
        }
        var activityRankRange = indexSheet.Cells[startRow - 1, startValue.Item2 + 1];
        var activityRankCountRange = indexSheet.Cells[startRow - 2, startValue.Item2 + 1];
        var activityRank = (int)activityRankRange.Value;
        var activityRankCount = (int)activityRankCountRange.Value;
        _excelPath = workBook.ActiveWorkbookPath;

        var tips = MessageBox.Show(
            "是否导出全部活动数据（Y：全部；N：当前）",
            "确认",
            MessageBoxButton.YesNo,
            MessageBoxImage.Question
        );
        // 导出全部活动时每个活动都会写一遍相同的表，包一层让条件格式清除提示只在全部结束后弹一次
        using var batch = LargeTableSave.BeginBatch("数值替换");
        ExportPeriods(
            tips == MessageBoxResult.Yes,
            activityRank,
            activityRankCount,
            period => activityRankRange.Value = period,
            () => CalculatePeriodDependencies(workBook),
            () => GetNumChangesData(startRow, indexSheet, startValue, workBook)
        );
    }
}
