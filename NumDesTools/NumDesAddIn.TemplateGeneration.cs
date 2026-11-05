using System.Threading.Tasks;
using NumDesTools.Threading;

namespace NumDesTools;

public partial class NumDesAddIn
{
    private static readonly LatestRequestGate<string> TemplateRequests = new(
        StringComparer.OrdinalIgnoreCase
    );

    private sealed record TemplateRequest(
        Workbook Workbook,
        Worksheet Sheet,
        string WorkbookPath,
        string SheetName,
        string Key,
        long Version
    );

    public async void ModelDataCreat_Click(IRibbonControl control)
    {
        TemplateRequest? request = null;
        try
        {
            request = BeginTemplateRequest("常规模版");
            if (request is null)
                return;
            var path = request.Workbook.Path;
            var files = new SelfExcelFileCollector(path).GetAllExcelFilesPath();
            var ids = _excelSeachStr
                .Split([',', '\n', '\r', ' '], StringSplitOptions.RemoveEmptyEntries)
                .Select(s => s.Trim())
                .Where(s => s.Length > 0)
                .Distinct()
                .ToList();

            App.StatusBar = $"正在扫描 {files.Length} 个文件...";
            var values = await Task.Run(() =>
            {
                var merged = PubMetToExcelFunc.SearchModelKeyMiniExcelMulti(ids, files, true);
                var target = merged
                    .OrderBy(x => x.Key, StringComparer.Ordinal)
                    .ToDictionary(x => x.Key, x => x.Value);
                return PubMetToExcel.DictionaryTo2DArrayKey(
                    target,
                    target.Values.Sum(list => list.Count),
                    3
                );
            });
            QueueTemplateCompletion(request, values, 2, 3);
        }
        catch (Exception ex)
        {
            if (request is not null)
                QueueTemplateCompletion(request, null, 2, 3, ex);
            else
                PluginLog.Write($"[ModelDataCreat] 无法开始任务: {ex}");
        }
    }

    public async void ModelDataCreat2_Click(IRibbonControl control)
    {
        TemplateRequest? request = null;
        try
        {
            request = BeginTemplateRequest("特殊模版");
            if (request is null)
                return;
            var path = request.Workbook.Path;
            var sheetData = PubMetToExcel.ExcelDataToList(request.Sheet);
            var title = sheetData.Item1;
            List<List<object>> data = sheetData.Item2;
            var sheetNameCol = title.IndexOf("表名");
            if (sheetNameCol < 0 || title.Count < 2)
                throw new InvalidOperationException("模板缺少「表名」列或查找字段。");
            var sheetNames = data.Select(row => row[sheetNameCol])
                .OfType<string>()
                .Where(name => !string.IsNullOrEmpty(name))
                .ToList();
            var searchValue = $"*{title[1]}";
            var files = sheetNames
                .Select(sheetName => (string)PubMetToExcel.AliceFilePathFix(path, sheetName).Item1)
                .ToArray();

            App.StatusBar = $"正在扫描 {files.Length} 个文件...";
            var values = await Task.Run(() =>
            {
                var target = PubMetToExcelFunc.SearchModelKeyMiniExcel(
                    searchValue,
                    files,
                    false,
                    false
                );
                return PubMetToExcel.DictionaryTo2DArrayKey(
                    target,
                    target.Values.Sum(list => list.Count),
                    3
                );
            });
            QueueTemplateCompletion(request, values, 3, 17);
        }
        catch (Exception ex)
        {
            if (request is not null)
                QueueTemplateCompletion(request, null, 3, 17, ex);
            else
                PluginLog.Write($"[ModelDataCreat2] 无法开始任务: {ex}");
        }
    }

    // Only called by Ribbon on the Excel thread. No COM objects are read by the worker lambdas.
    private static TemplateRequest? BeginTemplateRequest(string operation)
    {
        var workbook = App?.ActiveWorkbook;
        if (workbook?.ActiveSheet is not Worksheet sheet)
        {
            MessageBox.Show("请先激活数据模板工作表。", "生成模板数据");
            return null;
        }
        var sheetName = sheet.Name;
        if (!sheetName.Contains("【模板】"))
        {
            MessageBox.Show($"{sheetName}不是数据模板表，不能生成数据");
            return null;
        }
        var workbookPath = workbook.FullName;
        var key = $"{workbookPath}\0{sheetName}\0{operation}";
        return new TemplateRequest(
            workbook,
            sheet,
            workbookPath,
            sheetName,
            key,
            TemplateRequests.Begin(key)
        );
    }

    private static void QueueTemplateCompletion(
        TemplateRequest request,
        object[,]? values,
        int startRow,
        int startColumn,
        Exception? failure = null
    )
    {
        if (!TemplateRequests.IsCurrent(request.Key, request.Version))
            return;
        try
        {
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                try
                {
                    TemplateRequests.TryApply(
                        request.Key,
                        request.Version,
                        () =>
                        {
                            if (!IsTemplateTargetAlive(request))
                                return;
                            if (failure is not null)
                                throw new InvalidOperationException("扫描模板数据失败。", failure);
                            if (
                                values is null
                                || values.GetLength(0) == 0
                                || values.GetLength(1) == 0
                            )
                                return; // 没有匹配时不创建反向 Range，也不覆盖已有数据。

                            using var state = new ExcelStateScope(App);
                            var sheet = request.Sheet;
                            sheet
                                .Range[
                                    sheet.Cells[startRow, startColumn],
                                    sheet.Cells[
                                        startRow + values.GetLength(0) - 1,
                                        startColumn + values.GetLength(1) - 1
                                    ]
                                ]
                                .Value2 = values;
                        }
                    );
                }
                catch (Exception ex)
                {
                    PluginLog.Write($"[TemplateGeneration] {ex}");
                    if (
                        TemplateRequests.IsCurrent(request.Key, request.Version)
                        && IsTemplateTargetAlive(request)
                    )
                        MessageBox.Show(
                            ex.InnerException?.Message ?? ex.Message,
                            "生成模板数据出错"
                        );
                }
                finally
                {
                    // A late completion must neither remove a newer request nor clear its status.
                    if (TemplateRequests.Complete(request.Key, request.Version))
                    {
                        try
                        {
                            if (ReferenceEquals(App?.ActiveWorkbook, request.Workbook))
                                App.StatusBar = false;
                        }
                        catch (Exception ex)
                        {
                            PluginLog.Write($"[TemplateGeneration] 清理状态栏失败: {ex.Message}");
                        }
                    }
                }
            });
        }
        catch (Exception ex)
        {
            TemplateRequests.Complete(request.Key, request.Version);
            PluginLog.Write($"[TemplateGeneration] 无法排入 Excel 写回队列: {ex}");
        }
    }

    private static bool IsTemplateTargetAlive(TemplateRequest request)
    {
        try
        {
            return ReferenceEquals(App?.ActiveWorkbook, request.Workbook)
                && string.Equals(
                    request.Workbook.FullName,
                    request.WorkbookPath,
                    StringComparison.OrdinalIgnoreCase
                )
                && ReferenceEquals(request.Workbook.Worksheets[request.SheetName], request.Sheet);
        }
        catch (COMException)
        {
            return false;
        }
        catch (InvalidComObjectException)
        {
            return false;
        }
    }
}
