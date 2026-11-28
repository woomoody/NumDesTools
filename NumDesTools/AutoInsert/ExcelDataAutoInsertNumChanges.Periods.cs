using Workbook = Microsoft.Office.Interop.Excel.Workbook;

namespace NumDesTools.AutoInsert;

public partial class ExcelDataAutoInsertNumChanges
{
    // Kept separate from host discovery/dialogs so Manual-mode cache behavior can be
    // exercised through the same production period orchestration and target writer.
    internal void ExportPeriods(
        bool exportAll,
        int activityRank,
        int activityRankCount,
        Action<int> setActivityRank,
        System.Action calculateDependencies,
        Func<Dictionary<string, (List<object>, List<List<object>>)>> readData
    )
    {
        if (exportAll)
        {
            Exception exportError = null;
            var completedPeriods = new List<string>();
            try
            {
                for (var i = activityRank; i <= activityRankCount; i++)
                {
                    setActivityRank(i);
                    calculateDependencies();
                    var data = readData();
                    try
                    {
                        SetNumChangesData(data);
                    }
                    catch (NumChangesWriteException error)
                    {
                        var completed = completedPeriods.Count == 0 ? "无" : string.Join("；", completedPeriods);
                        throw new NumChangesWriteException(
                            $"第 {i} 期失败：{error.Message}。已完成期及其已保存文件：{completed}；后续期未执行。", error
                        );
                    }
                    completedPeriods.Add($"第 {i} 期（已保存文件：{(_lastSavedFiles.Count == 0 ? "无" : string.Join("、", _lastSavedFiles))}）");
                }
            }
            catch (Exception error)
            {
                exportError = error;
                throw;
            }
            finally
            {
                try
                {
                    setActivityRank(activityRank);
                    calculateDependencies();
                }
                catch (Exception restoreError) when (exportError != null)
                {
                    // A cleanup failure must not hide the original business error.
                    throw new AggregateException(
                        "数值替换失败，且恢复原期号并重算失败。",
                        exportError,
                        restoreError
                    );
                }
            }
        }
        else
        {
            var data = readData();
            SetNumChangesData(data);
        }
    }

    private static void CalculatePeriodDependencies(ExcelDataByVsto workBook)
    {
        // Period formulas can depend on other sheets or other open workbooks.
        // Recalculate dirty dependencies on the owning Excel instance, not only
        // the export range/sheet; retain the caller's Calculation mode.
        ((Workbook)workBook.ActiveWorkbook).Application.Calculate();
    }
}
