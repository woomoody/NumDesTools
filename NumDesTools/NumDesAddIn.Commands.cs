namespace NumDesTools;


using System.Text.RegularExpressions;
using System.Threading.Tasks;
using NumDesTools.Config;
using NumDesTools.UI;

public partial class NumDesAddIn
{
    #pragma warning disable CA1416
    #region Ribbon快捷键命令，固定快捷键，不可自定义修改

    //Ctrl+Alt+F，超级查找替换
    [ExcelCommand(ShortCut = "^%f")]
    public static void SuperFindAndReplace()
    {
        //Com获取带地址的单元格集合
        Range selectedRange = App.Selection;

        if (selectedRange.Count > 1000)
        {
            MessageBox.Show(@"选择单元格太多，无法显示");
            return;
        }

        try
        {
            // Multiarea ordering is not a reliable cell identity.
            if (selectedRange.Areas.Count != 1)
                throw new InvalidOperationException("暂不支持多区域选择，未写入。");

            // Snapshot identity and the original scalar before the modal editor can yield control.
            var targetSheet = selectedRange.Worksheet;
            var targetWorkbook = targetSheet.Parent;
            if (!object.ReferenceEquals(targetWorkbook, App.ActiveWorkbook) ||
                !object.ReferenceEquals(targetSheet, App.ActiveSheet))
                throw new InvalidOperationException("目标工作簿或工作表不是当前活动对象，未写入。");
            var cells = selectedRange.Cast<Range>().ToArray();
            if (cells.Length != selectedRange.Count)
                throw new InvalidOperationException("无法确认选区单元格身份，未写入。");
            var originalValues = cells.Select(cell => (object?)cell.Value2).ToArray();
            var originalFormulas = cells.Select(cell => (object?)cell.Formula).ToArray();
            var originalHasFormulas = cells.Select(cell => (object?)cell.HasFormula).ToArray();
            var originalFormats = cells.Select(cell => (object?)cell.NumberFormat).ToArray();
            var originalRows = cells.Select(cell => cell.Row).ToArray();
            var originalColumns = cells.Select(cell => cell.Column).ToArray();

            // Capture the exact same cell objects used for the snapshot and write.
            var matchedTexts = cells.Select(cell => cell.Text.ToString() ?? "").ToList();

            if (matchedTexts.Any(text => ((string)text).IndexOfAny(new[] { '\r', '\n' }) >= 0))
                throw new InvalidOperationException("所选单元格含换行，无法安全区分单元格边界，未写入。");

            // 打开自定义窗口进行编辑
            var editorWindow = new SuperFindAndReplaceWindow(matchedTexts);

            if (editorWindow.ShowDialog() == true)
            {
                var sw = new Stopwatch();
                sw.Start();

                // 用户完成编辑后，将修改的内容同步回 Excel
                var updatedTexts = editorWindow.UpdatedTexts;
                if (updatedTexts.Count == matchedTexts.Count &&
                    updatedTexts.Select((text, i) => string.Equals(text, (string)matchedTexts[i], StringComparison.Ordinal)).All(equal => equal))
                    return;

                if (updatedTexts.Count != cells.Length)
                    throw new InvalidOperationException("编辑后的行数与所选单元格数量不一致，未写入。");
                var changed = Enumerable.Range(0, cells.Length)
                    .Where(i => !string.Equals(updatedTexts[i], (string)matchedTexts[i], StringComparison.Ordinal))
                    .ToArray();
                foreach (var index in changed)
                {
                    var cell = cells[index];
                    if (cell.MergeCells is not bool merged || merged)
                        throw new InvalidOperationException("合并单元格无法安全写入。");
                    if (cell.HasArray is not bool hasArray || hasArray)
                        throw new InvalidOperationException("数组公式区域无法安全写入。");
                    object spillState = ((dynamic)cell).HasSpill;
                    if (spillState is not bool hasSpill || hasSpill)
                        throw new InvalidOperationException("溢出区域无法安全写入。");
                    if (cell.HasFormula is not bool hasFormula || hasFormula)
                        throw new InvalidOperationException("不能修改公式单元格，未写入。");
                    if (originalValues[index] is not string)
                        throw new InvalidOperationException("仅支持修改原本为文本的单元格，数字、日期和空单元格不会写入。");
                    if (string.IsNullOrEmpty(updatedTexts[index]) || "=+-@'".IndexOf(updatedTexts[index][0]) >= 0)
                        throw new InvalidOperationException("为空或以公式/特殊前缀开头的文本无法安全写入。");
                    if (!object.Equals(originalFormats[index], "@"))
                        throw new InvalidOperationException("仅支持原本为文本格式(@)的单元格。");
                }
                if (!object.ReferenceEquals(targetWorkbook, App.ActiveWorkbook) ||
                    !object.ReferenceEquals(targetSheet, App.ActiveSheet) ||
                    !object.ReferenceEquals(targetSheet, selectedRange.Worksheet) ||
                    !object.ReferenceEquals(targetWorkbook, targetSheet.Parent))
                    throw new InvalidOperationException("编辑期间工作簿或工作表已切换，未写入。");
                for (var i = 0; i < cells.Length; i++)
                    if (!object.ReferenceEquals(targetSheet, cells[i].Worksheet) ||
                        cells[i].Row != originalRows[i] || cells[i].Column != originalColumns[i] ||
                        !object.Equals(originalValues[i], cells[i].Value2) ||
                        !object.Equals(originalFormulas[i], cells[i].Formula) ||
                        !object.Equals(originalHasFormulas[i], cells[i].HasFormula) ||
                        !object.Equals(originalFormats[i], cells[i].NumberFormat))
                        throw new InvalidOperationException("编辑期间选区内容或格式已变化，未写入。");
                bool TargetCurrent() =>
                    object.ReferenceEquals(targetWorkbook, App.ActiveWorkbook) &&
                    object.ReferenceEquals(targetSheet, App.ActiveSheet) &&
                    object.ReferenceEquals(targetSheet, selectedRange.Worksheet) &&
                    object.ReferenceEquals(targetWorkbook, targetSheet.Parent);
                bool OriginalAt(int i) =>
                    object.ReferenceEquals(targetSheet, cells[i].Worksheet) &&
                    cells[i].Row == originalRows[i] && cells[i].Column == originalColumns[i] &&
                    object.Equals(originalValues[i], cells[i].Value2) &&
                    object.Equals(originalFormulas[i], cells[i].Formula) &&
                    object.Equals(originalHasFormulas[i], cells[i].HasFormula) &&
                    object.Equals(originalFormats[i], cells[i].NumberFormat);
                string AddressAt(int i) => $"R{originalRows[i]}C{originalColumns[i]}";
                var attempted = new List<int>();
                try
                {
                    foreach (var index in changed)
                    {
                        if (!TargetCurrent() || !OriginalAt(index) ||
                            !object.Equals((object?)cells[index].MergeCells, false) ||
                            !object.Equals((object?)cells[index].HasArray, false) ||
                            !object.Equals((object?)((dynamic)cells[index]).HasSpill, false))
                            throw new InvalidOperationException($"{AddressAt(index)} 写前状态已变化或无法验证，未覆盖该格。");
                        // Record before calling COM: a setter can mutate and then throw.
                        attempted.Add(index);
                        cells[index].Value2 = updatedTexts[index];
                        if (!TargetCurrent() ||
                            !object.Equals(updatedTexts[index], cells[index].Value2) ||
                            !object.Equals((object?)cells[index].HasFormula, false) ||
                            !object.Equals(originalFormats[index], cells[index].NumberFormat))
                            throw new InvalidOperationException($"{AddressAt(index)} 写后结果无法验证。");
                    }
                }
                catch (Exception ex)
                {
                    var outcomes = new List<string>();
                    for (var n = attempted.Count - 1; n >= 0; n--)
                    {
                        var i = attempted[n];
                        try
                        {
                            if (!TargetCurrent() || !object.ReferenceEquals(targetSheet, cells[i].Worksheet) ||
                                cells[i].Row != originalRows[i] || cells[i].Column != originalColumns[i])
                                throw new InvalidOperationException("身份不可验证");
                            if (!OriginalAt(i))
                            {
                                if (!object.Equals(cells[i].Value2, updatedTexts[i]) ||
                                    !object.Equals((object?)cells[i].MergeCells, false) ||
                                    !object.Equals((object?)cells[i].HasArray, false) ||
                                    !object.Equals((object?)((dynamic)cells[i]).HasSpill, false) ||
                                    !object.Equals((object?)cells[i].HasFormula, false) ||
                                    !object.Equals(originalFormats[i], cells[i].NumberFormat))
                                    throw new InvalidOperationException("当前值已被其他操作改变");
                                try { cells[i].Value2 = originalValues[i]; }
                                catch (Exception setterError)
                                {
                                    // A restore setter can also write and then throw.
                                    // Only readback can distinguish that from a residual.
                                    if (!TargetCurrent() || !OriginalAt(i))
                                        throw new InvalidOperationException("恢复写入异常且原值未确认：" + setterError.Message, setterError);
                                }
                            }
                            if (!TargetCurrent() || !OriginalAt(i))
                                throw new InvalidOperationException("恢复后读回不符");
                            outcomes.Add($"{AddressAt(i)} 已恢复（读回核对）");
                        }
                        catch (Exception restoreError)
                        {
                            outcomes.Add($"{AddressAt(i)} 未恢复或无法验证，可能残留（{restoreError.Message}）");
                        }
                    }
                    throw new InvalidOperationException($"批量写入失败：{ex.Message}；{string.Join("；", outcomes)}", ex);
                }

                LogDisplay.RecordLine(
                    $"[{DateTime.Now}] , 替换完成，共处理{selectedRange.Count} 个单元格"
                );

                sw.Stop();
                var ts2 = sw.ElapsedMilliseconds;
                App.StatusBar = $"替换完成用时：{ts2}";
            }
        }
        catch (Exception ex)
        {
            LogDisplay.RecordLine($"[{DateTime.Now}] , 替换失败，错误信息：{ex.Message}");
            MessageBox.Show(ex.Message);
        }
    }

    private static UI.BatchReplacePanel? _batchReplacePanel;
    private const string BatchReplaceCtpName = "批量替换";

    // Ribbon 按钮入口（IRibbonControl 上下文可正确创建 CTP）
    public void BatchReplaceInSelection_Click(IRibbonControl control) =>
        BatchReplaceInSelectionCore();

    // Ctrl+Alt+H 快捷键入口
    [ExcelCommand(ShortCut = "^%h")]
    public static void BatchReplaceInSelection() =>
        ExcelAsyncUtil.QueueAsMacro(BatchReplaceInSelectionCore);

    private static void BatchReplaceInSelectionCore()
    {
        if (_batchReplacePanel != null)
        {
            NumDesCTP.DeleteCTP(true, BatchReplaceCtpName);
            _batchReplacePanel = null;
            return;
        }

        var panel = new UI.BatchReplacePanel();
        panel.OnExecute = rules => panel.StartReplacement(App, rules);
        panel.LifetimeEnded += () =>
        {
            if (ReferenceEquals(_batchReplacePanel, panel))
                _batchReplacePanel = null;
        };
        _batchReplacePanel = panel;
        int ctpWidth = (int)(System.Windows.SystemParameters.PrimaryScreenWidth / 3);
        NumDesCTP.ShowCTP(
            ctpWidth,
            BatchReplaceCtpName,
            true,
            BatchReplaceCtpName,
            _batchReplacePanel,
            MsoCTPDockPosition.msoCTPDockPositionRight
        );
    }

    //Ctrl+Alt+N，查找资源Icon
    [ExcelCommand(ShortCut = "^%n")]
    public static void ExtractLongNumberAndSearchImage()
    {
        try
        {
            // 获取当前选中区域
            Range selectedRange = App.Selection;
            if (selectedRange.Count > 1000)
            {
                MessageBox.Show("所选区域超过1000单元格，请缩小范围");
                return;
            }

            //提取长数字（>5位）
            var longNumbers = selectedRange
                .Cast<Range>()
                .Select(cell =>
                {
                    string text = cell.Text.ToString();
                    // 使用正则匹配连续5位以上纯数字
                    return Regex.Matches(text, @"\d{6,}").Select(m => m.Value);
                })
                .Where(nums => nums.Any())
                .SelectMany(x => x)
                .Distinct()
                .ToList();

            if (!longNumbers.Any())
            {
                MessageBox.Show("未找到6位以上的数字");
                return;
            }

            //构建相对路径-搜索
            var workbookPath = App.ActiveWorkbook.Path;
            var levelsToGoUp = 3;
            if (
                workbookPath.Contains("二合")
                || workbookPath.Contains("工会")
                || workbookPath.Contains("克朗代克")
            )
                levelsToGoUp = 4;

            var contentPath =
                string.Concat(Enumerable.Repeat("../", levelsToGoUp))
                + "public/excels/tables/icon.xlsx";
            var searchContent = Path.GetFullPath(Path.Combine(workbookPath, contentPath))
                .Replace("\\", "/");

            // 存储ID对应的Type
            Dictionary<string, List<string>> typeDict;
            var returnColNames = new List<string> { "C", "F", "G" };
            typeDict = PubMetToExcelFunc.SearchKeysFrom1ExcelMulti(
                searchContent,
                longNumbers,
                false,
                returnColNames
            );

            //构建相对路径-资源
            var relativePath = string.Concat(Enumerable.Repeat("../", levelsToGoUp)) + "code/";
            var searchFolder = Path.GetFullPath(Path.Combine(workbookPath, relativePath));
            if (!Directory.Exists(searchFolder))
                searchFolder = searchFolder.Replace("code", "coder");

            //表格中的资源路径不完整，需要搜索
            Dictionary<string, List<string>> imageDict;
            imageDict = PubMetToExcel.FindResourceFile(typeDict, searchFolder);

            var ctpName = "图片预览";
            NumDesCTP.DeleteCTP(true, ctpName);
            var _ = (ImagePreviewControl)
                NumDesCTP.ShowCTP(
                    600,
                    ctpName,
                    true,
                    ctpName,
                    new ImagePreviewControl(imageDict),
                    MsoCTPDockPosition.msoCTPDockPositionLeft
                );

            // 步骤5：记录操作日志（参考原始代码）
            LogDisplay.RecordLine($"[{DateTime.Now}] 提取到{imageDict.Count}张匹配图片");
        }
        catch (Exception ex)
        {
            MessageBox.Show($"操作失败：{ex.Message}");
            LogDisplay.RecordLine($"[{DateTime.Now}] 错误：{ex.Message}");
        }
    }

    //Ctrl+Alt+G，帮助GIF
    [ExcelCommand(ShortCut = "^%g")]
    public static void LteItemTypeHelpGifShow()
    {
        try
        {
            //构建相对路径-搜索
            var workbookPath = App.ActiveWorkbook.Path;
            var contentPath = string.Concat(Enumerable.Repeat("../", 1)) + "/tablestools/alicehelp";
            var searchContent = Path.GetFullPath(Path.Combine(workbookPath, contentPath))
                .Replace("/", @"\");

            // 获取当前选中区域
            Range selectedRange = App.Selection;

            var selectDic = new Dictionary<string, List<string>>();

            foreach (Range cell in selectedRange)
            {
                string selectValue = cell.Value2?.ToString();
                if (!string.IsNullOrEmpty(selectValue) && !selectDic.ContainsKey(selectValue))
                {
                    selectDic[selectValue] = new List<string>
                    {
                        "图片备注",
                        "点击↓↓链接打开图片",
                        Path.Combine(searchContent, $"{selectValue}.gif"),
                    };
                }
            }

            var ctpName = "图片预览";
            NumDesCTP.DeleteCTP(true, ctpName);
            var _ = (ImagePreviewControl)
                NumDesCTP.ShowCTP(
                    600,
                    ctpName,
                    true,
                    ctpName,
                    new ImagePreviewControl(selectDic),
                    MsoCTPDockPosition.msoCTPDockPositionLeft
                );

            // 步骤5：记录操作日志（参考原始代码）
            LogDisplay.RecordLine($"[{DateTime.Now}] 提取到{selectDic.Count}张匹配图片");
        }
        catch (Exception ex)
        {
            MessageBox.Show($"操作失败：{ex.Message}");
            LogDisplay.RecordLine($"[{DateTime.Now}] 错误：{ex.Message}");
        }
    }

    #endregion
}
