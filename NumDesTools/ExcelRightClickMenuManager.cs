using System.Collections.Concurrent;
using System.Runtime.Versioning;
using Microsoft.Office.Core;
using NumDesTools.Activity;
using NumDesTools.AutoInsert;
using NumDesTools.Battle;
using CommandBar = Microsoft.Office.Core.CommandBar;

namespace NumDesTools;

[SupportedOSPlatform("windows")]
public class ExcelRightClickMenuManager(Application excelApp) : IDisposable
{
    private readonly Application _excelApp =
        excelApp ?? throw new ArgumentNullException(nameof(excelApp));

    // 按钮 Tag 各自独立防抖，不能用一个全局时间戳——那样点任意一个按钮都会刷新时间戳，
    // 导致 500ms 内点别的按钮也被无声吞掉（cancel=true 没有任何提示），表现就是"点好几次才响应"。
    private readonly ConcurrentDictionary<string, DateTime> _lastClickTimeByTag = new();
    private const int ClickDelayMs = 500;

    // 性能统计
    private readonly ConcurrentDictionary<string, long> _performanceStats = new();

    // 强引用住当前挂在菜单上的按钮，防止 .NET GC 在"创建到被点击"这段窗口期把 RCW 收走
    // 导致 Click 事件派发不到 —— 见 AddSafeButton 里的详细说明。
    private readonly List<CommandBarButton> _liveButtons = [];

    // 记录"上次实际应用到 CommandBar 上"的按钮集合（含目标是哪个bar），SelectionChange 和
    // BeforeRightClick 都靠它判断这次要不要真的碰 COM。初始为 null，保证第一次一定重建一次。
    // 曾试过 cancel=true + 手动 ShowPopup 让重建和弹出严格顺序执行（绕开 BeforeRightClick 里改
    // CommandBar 不保证赶上"这一次"弹出菜单的时序缺陷），但实测：在 BeforeRightClick 事件内部
    // 同步调用 ShowPopup 属于在 Excel 自己的事件调用栈里再回调它显示UI，这种嵌套/重入场景下按钮的
    // Click 事件没能正常派发回来——菜单弹出了但点了不执行，比原问题更严重，已撤回。
    // 现在改成把重建挪到更早触发的 SheetSelectionChange（选中单元格变化时，通常早于右键），
    // BeforeRightClick 只在"上下文没变"时什么都不做——菜单在选中时就已经是最新状态，右键时
    // 不用再碰 CommandBar，从根上避开"这次改的下次才显示"的时序错位，也不涉及手动 ShowPopup。
    private string? _lastAppliedTagsKey;

    public void OnSelectionChange(object sender, Range target)
    {
        try
        {
            RebuildIfContextChanged(sender, target, "SelectionChange");
        }
        catch (Exception ex)
        {
            PluginLog.Write($"右键菜单预建错误(SelectionChange): {ex.Message}");
        }
    }

    public void UD_RightClickButton(object sender, Range target, ref bool cancel)
    {
        try
        {
            RebuildIfContextChanged(sender, target, "BeforeRightClick");
        }
        catch (Exception ex)
        {
            PluginLog.Write($"右键菜单初始化错误: {ex.Message}");
            cancel = true;
        }
    }

    private void RebuildIfContextChanged(object sender, Range target, string source)
    {
        var sw = Stopwatch.StartNew();

        // 判断选择范围类型 → 对应菜单栏
        var isEntireColumn = target.EntireColumn.Address == target.Address;
        var isEntireRow = target.EntireRow.Address == target.Address;
        var barKind =
            isEntireColumn ? "Column"
            : isEntireRow ? "Row"
            : "Cell";
        CommandBar currentBar = _excelApp.CommandBars[barKind];

        if (sender is not Worksheet sheet)
            return;

        var validConfigs = ComputeValidConfigs(sheet, target);
        // key带上目标bar种类：右键单元格和右键列/行头分别对应不同的CommandBar对象，
        // 即使按钮集合刚好一样也不能当"没变"跳过——那个bar可能压根还没被建过。
        var key = $"{barKind}|{string.Join(",", validConfigs.Select(c => c.Tag))}";

        if (key == _lastAppliedTagsKey)
        {
            PluginLog.Verbose($"[右键菜单][{source}] 上下文未变，跳过重建 key={key}");
            return;
        }

        PluginLog.Verbose(
            $"[右键菜单][{source}] 上下文变化，重建 sheet={sheet.Name} target={target.Address} "
                + $"old={_lastAppliedTagsKey} new={key}"
        );
        ApplyButtons(currentBar, validConfigs);
        _lastAppliedTagsKey = key;
        PluginLog.Verbose($"[右键菜单][{source}] 重建完成 耗时={sw.ElapsedMilliseconds}ms");
    }

    private const string BtnTagPrefix = "NumDesTools_";

    // 不手动调用 Marshal.ReleaseComObject：对 foreach 枚举拿到的 COM 对象强制释放引用计数是
    // Office 互操作里的已知反模式——同一个底层 COM 接口指针可能还被别的 RCW（比如 Excel 自己内部
    // 的缓存）引用着，强制释放会导致那些引用变成"已从 RCW 分离"而报错，报错又被下面 catch{} 静默
    // 吞掉，表现就是这次清理/重建没有真正成功但看不出来——多次右键里偶尔正常、偶尔失败，正好对应
    // "点好几次才响应"这个症状。这里的 CommandBarButton 对象让 .NET GC 自然回收即可，插件是长驻
    // 进程，不差这点 RCW 释放延迟。
    private void CleanExistingButtons(CommandBar commandBar)
    {
        var toDelete = new List<CommandBarControl>();
        foreach (var item in commandBar.Controls)
        {
            try
            {
                if (
                    item is CommandBarControl control
                    && control.Tag?.StartsWith(BtnTagPrefix) == true
                )
                    toDelete.Add(control);
            }
            catch (Exception ex)
            {
                PluginLog.Verbose($"扫描右键菜单旧按钮失败: {ex.Message}");
            }
        }
        foreach (var control in toDelete)
        {
            try
            {
                control.Delete();
            }
            catch (Exception ex)
            {
                PluginLog.Verbose($"删除右键菜单旧按钮失败: {ex.Message}");
            }
        }
        // 旧按钮已经从 CommandBar 上删掉了，强引用也一起放开，允许被 GC 回收
        _liveButtons.Clear();
    }

    // 纯计算，不碰 CommandBar：只算出"这次上下文应该显示哪些按钮"，供上层跟"当前菜单上
    // 已经挂的是不是一样"做比对，一样就不用碰 COM。
    private List<ButtonConfig> ComputeValidConfigs(Worksheet sheet, Range target)
    {
        var book = sheet.Parent as Workbook;
        if (book == null)
            return [];

        var sheetName = sheet.Name;
        var bookName = book.Name;

        // 判断是否是全选列或全选行
        var isEntireColumn = target.EntireColumn.Address == target.Address;
        var isEntireRow = target.EntireRow.Address == target.Address;
        // 获取单元格值（非全选行列时）
        var targetValue = target.Value2?.ToString();
        if (!isEntireColumn && !isEntireRow)
            if (string.IsNullOrEmpty(targetValue))
                return [];
        // 按钮配置列表
        var buttonConfigs = new List<ButtonConfig>
        {
            new(
                Condition: sheetName.Contains("【模板】"),
                Tag: "自选表格写入",
                Caption: "自选表格写入",
                Handler: ExcelDataAutoInsertMulti.RightClickInsertData,
                FaceId: 3183
            ),
            new(
                Condition: bookName.Contains("#【自动填表】多语言对话"),
                Tag: "当前项目Lan",
                Caption: "当前项目Lan",
                Handler: PubMetToExcelFunc.OpenBaseLanExcel,
                FaceId: 23
            ),
            new(
                Condition: bookName.Contains("#【自动填表】多语言对话"),
                Tag: "合并项目Lan",
                Caption: "合并项目Lan",
                Handler: PubMetToExcelFunc.OpenMergeLanExcel,
                FaceId: 755
            ),
            new(
                Condition: bookName.Contains("#【A自动填表】创新活动【数值模板】")
                    && sheetName == "大文件备份",
                Tag: "大文件备份-删除选中",
                Caption: "大文件备份-删除选中",
                Handler: ActivityDataBackupTool.DeleteSelected_Click,
                FaceId: 0
            ),
            new(
                Condition: bookName.Contains("#【A自动填表】创新活动【数值模板】")
                    && sheetName == "大文件备份",
                Tag: "大文件备份-还原选中",
                Caption: "大文件备份-还原选中",
                Handler: ActivityDataBackupTool.RestoreSelected_Click,
                FaceId: 459
            ),
            new(
                Condition: bookName.Contains("#【A自动填表】创新活动【数值模板】")
                    && sheetName == "大文件备份",
                Tag: "大文件备份-全量删除",
                Caption: "大文件备份-全量删除",
                Handler: ActivityDataBackupTool.DeleteAll_Click,
                FaceId: 0
            ),
            new(
                Condition: bookName.Contains("#【A自动填表】创新活动【数值模板】")
                    && sheetName == "大文件备份",
                Tag: "大文件备份-全量还原",
                Caption: "大文件备份-全量还原",
                Handler: ActivityDataBackupTool.RestoreAll_Click,
                FaceId: 459
            ),
            new(
                Condition: bookName.Contains("#【A自动填表】创新活动【数值模板】")
                    && sheetName == "大文件备份",
                Tag: "大文件备份设置",
                Caption: "大文件备份设置",
                Handler: ActivityDataBackupTool.OpenSettings_Click,
                FaceId: 0
            ),
            new(
                Condition: (targetValue != null && targetValue.Contains(".xlsx")),
                Tag: "打开表格",
                Caption: "打开表格",
                Handler: new _CommandBarButtonEvents_ClickEventHandler(
                    PubMetToExcelFunc.RightOpenExcelByActiveCell
                ),
                FaceId: 23
            ),
            new(
                Condition: sheetName == "多语言对话【模板】",
                Tag: "对话写入",
                Caption: "对话写入(末尾)",
                Handler: ExcelDataAutoInsertLanguage.AutoInsertDataByUd,
                FaceId: 3183
            ),
            new(
                Condition: sheetName == "多语言对话【模板】",
                Tag: "对话写入（new）",
                Caption: "对话写入(末尾)(new)",
                Handler: ExcelDataAutoInsertLanguage.AutoInsertDataByUdNew,
                FaceId: 3183
            ),
            new(
                Condition: !bookName.Contains("#") && target.Column > 2,
                Tag: "打开关联表格",
                Caption: "打开关联表格",
                Handler: PubMetToExcelFunc.RightOpenLinkExcelByActiveCell,
                FaceId: 23
            ),
            new(
                Condition: sheetName == "LTE【基础】"
                    || sheetName == "LTE【任务】"
                    || sheetName == "LTE【通用】"
                    || sheetName == "LTE【寻找】"
                    || sheetName == "LTE【地组】",
                Tag: "LTE配置导出-首次",
                Caption: "LTE配置导出-首次",
                Handler: LteData.ExportLteDataConfigFirst,
                FaceId: 3
            ),
            new(
                Condition: sheetName == "LTE【基础】"
                    || sheetName == "LTE【任务】"
                    || sheetName == "LTE【通用】"
                    || sheetName == "LTE【寻找】"
                    || sheetName == "LTE【地组】",
                Tag: "LTE配置导出-更新（-*#）",
                Caption: "LTE配置导出-更新（-*#）",
                Handler: LteData.ExportLteDataConfigUpdate,
                FaceId: 459
            ),
            new(
                Condition: sheetName.Contains("【模板】"),
                Tag: "自选表格写入（new）",
                Caption: "自选表格写入（new）",
                Handler: ExcelDataAutoInsertMultiNew.RightClickInsertDataNew,
                FaceId: 3183
            ),
            new(
                Condition: bookName.Contains("RechargeGP") && target.Column == 1,
                Tag: "克隆数据",
                Caption: "克隆数据-Recharge",
                Handler: ExcelDataAutoInsertCopyActivity.RightClickCloneData,
                FaceId: 19
            ),
            new(
                Condition: bookName.Contains("RechargeGP") && target.Column == 1,
                Tag: "克隆数据All",
                Caption: "克隆数据-Recharge-All",
                Handler: ExcelDataAutoInsertCopyActivity.RightClickCloneAllData,
                FaceId: 19
            ),
            new(
                Condition: bookName.Contains("#【A-LTE】配置模版")
                    && sheetName.Contains("【设计】"),
                Tag: "LTE基础数据-首次",
                Caption: "LTE基础数据-首次",
                Handler: LteData.FirstCopyValue,
                FaceId: 3
            ),
            new(
                Condition: bookName.Contains("#【A-LTE】配置模版")
                    && sheetName.Contains("【设计】"),
                Tag: "LTE基础数据-更新",
                Caption: "LTE基础数据-更新",
                Handler: LteData.UpdateCopyValue,
                FaceId: 459
            ),
            new(
                Condition: bookName.Contains("#【A-LTE】配置模版")
                    && sheetName.Contains("【任务】"),
                Tag: "LTE任务数据-首次",
                Caption: "LTE任务数据-首次",
                Handler: LteData.FirstCopyTaskValue,
                FaceId: 3
            ),
            new(
                Condition: bookName.Contains("#【A-LTE】配置模版")
                    && sheetName.Contains("【任务】"),
                Tag: "LTE任务数据-更新",
                Caption: "LTE任务数据-更新",
                Handler: LteData.UpdateCopyTaskValue,
                FaceId: 459
            ),
            new(
                Condition: bookName.Contains("#【A-LTE】配置模版")
                    && sheetName.Contains("【地组】"),
                Tag: "LTE地组数据-首次",
                Caption: "LTE地组数据-首次",
                Handler: LteData.FirstCopyFieldValue,
                FaceId: 3
            ),
            new(
                Condition: bookName.Contains("#【A-LTE】配置模版")
                    && sheetName.Contains("【地组】"),
                Tag: "LTE地组数据-更新",
                Caption: "LTE地组数据-更新",
                Handler: LteData.UpdateCopyFieldValue,
                FaceId: 459
            ),
            new(
                Condition: bookName.Contains("地上"),
                Tag: "LTE生成地组",
                Caption: "LTE生成地组",
                Handler: LteData.GroundDataSim,
                FaceId: 1032
            ),
            new(
                Condition: true,
                Tag: "自定义复制",
                Caption: "去重复制",
                Handler: LteData.FilterRepeatValueCopy,
                FaceId: 19
            ),
        };

        return buttonConfigs.Where(b => b.Condition).ToList();
    }

    // 真正碰 CommandBar 的部分：删旧按钮+按 validConfigs 加新按钮+补分隔线。
    // 只在 validConfigs 的 Tag 集合跟当前菜单上已经挂的不一样时才应该被调用。
    private void ApplyButtons(CommandBar commandBar, List<ButtonConfig> validConfigs)
    {
        CleanExistingButtons(commandBar);
        if (validConfigs.Count == 0)
            return;

        // 自定义按钮顺序插入菜单顶部，自定义按钮之间无分隔线
        for (int i = 0; i < validConfigs.Count; i++)
            AddSafeButton(commandBar, validConfigs[i], position: i + 1);

        // 分隔线加在紧接自定义按钮后的第一个原生项上，与系统菜单区隔
        try
        {
            var nativeFirst = commandBar.Controls[validConfigs.Count + 1] as CommandBarControl;
            if (nativeFirst != null)
                nativeFirst.BeginGroup = true;
        }
        catch (Exception ex)
        {
            PluginLog.Verbose($"设置右键菜单分隔线失败: {ex.Message}");
        }
    }

    private void AddSafeButton(CommandBar commandBar, ButtonConfig config, int position = 1)
    {
        try
        {
            var control = commandBar.Controls.Add(
                MsoControlType.msoControlButton,
                Type.Missing,
                Type.Missing,
                position,
                true
            );

            var button = control as CommandBarButton;
            if (button == null)
                return;

            // 挪到 SelectionChange 预建之后，按钮创建到被点击之间可能隔好几秒（原来在
            // BeforeRightClick 里几乎创建完立刻被点，间隔极短）。button 只是局部变量，方法
            // 返回后没有任何 .NET 侧的强引用继续持有它，只靠 COM 那边的事件订阅撑着——.NET GC
            // 可能在这个更长的窗口期把它的 RCW 收走，导致 Click 事件在 COM 层面根本没派发过来
            // （实测现象：菜单显示正确但点击不执行，日志里连 Click 触发都没记录到）。
            // 用这份列表强引用住，防止被回收；CleanExistingButtons 时清空，让已删除的旧按钮可回收。
            _liveButtons.Add(button);

            button.Tag = BtnTagPrefix + config.Tag;
            button.Caption = "[策] " + config.Caption;

            if (config.FaceId > 0)
            {
                button.FaceId = config.FaceId;
                button.Style = MsoButtonStyle.msoButtonIconAndCaption;
            }
            else
            {
                button.Style = MsoButtonStyle.msoButtonCaption;
            }

            // 包装点击事件
            var buttonTag = config.Tag;
            button.Click += (CommandBarButton btn, ref bool cancel) =>
            {
                PluginLog.Verbose($"[右键菜单][Click] 触发 tag={buttonTag}");
                // 防抖检查——只防同一个按钮的连续误触发，不跟其它按钮共享时间戳。
                var now = DateTime.Now;
                if (
                    _lastClickTimeByTag.TryGetValue(buttonTag, out var lastClick)
                    && (now - lastClick).TotalMilliseconds < ClickDelayMs
                )
                {
                    cancel = true;
                    return;
                }
                _lastClickTimeByTag[buttonTag] = now;

                SafeExecuteWithCommonControls(config.Handler, btn, ref cancel);
            };
        }
        catch (Exception ex)
        {
            PluginLog.Verbose($"添加按钮[{config.Tag}]失败: {ex.Message}");
        }
    }

    private void SafeExecuteWithCommonControls(
        _CommandBarButtonEvents_ClickEventHandler handler,
        CommandBarButton button,
        ref bool cancel
    )
    {
        var stopwatch = Stopwatch.StartNew();
        XlCalculation originalCalculation = XlCalculation.xlCalculationAutomatic;
        bool originalScreenUpdating = true;

        try
        {
            // 公共前置操作
            _excelApp.StatusBar = false;
            originalCalculation = _excelApp.Calculation;
            originalScreenUpdating = _excelApp.ScreenUpdating;

            _excelApp.Calculation = XlCalculation.xlCalculationManual;
            _excelApp.ScreenUpdating = false;
            _excelApp.EnableEvents = false;

            // 执行原事件
            handler(button, ref cancel);

            // 记录性能
            _performanceStats.AddOrUpdate(
                button.Tag,
                stopwatch.ElapsedMilliseconds,
                (_, old) => (old + stopwatch.ElapsedMilliseconds) / 2
            );
        }
        catch (InvalidCastException ex)
        {
            cancel = true;
            PluginLog.Verbose($"[{button.Tag}] 类型转换错误: {ex.Message}");
            MessageBox.Show(
                $"类型转换错误: {ex.Message}\n\n请检查对象类型是否匹配",
                "类型错误",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error
            );
        }
        catch (Exception ex)
        {
            cancel = true;
            PluginLog.Verbose($"[{button.Tag}] 执行错误: {ex.Message}");
            MessageBox.Show(
                $"操作失败: {ex.Message}\n\n{ex.StackTrace}",
                "错误",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error
            );
        }
        finally
        {
            // 恢复设置
            _excelApp.ScreenUpdating = originalScreenUpdating;
            _excelApp.Calculation = originalCalculation;
            _excelApp.EnableEvents = true;
            stopwatch.Stop();
            _excelApp.StatusBar =
                $"[执行完成] {button.Tag} 耗时： {(double)stopwatch.ElapsedMilliseconds / 1000}s";
            PluginLog.Verbose($"[执行完成] {button.Tag} 耗时： {stopwatch.ElapsedMilliseconds}ms");
        }
    }

    public void PrintPerformanceReport()
    {
        PluginLog.Verbose("=== 按钮性能报告 ===");
        foreach (var stat in _performanceStats.OrderByDescending(x => x.Value))
        {
            PluginLog.Verbose($"{stat.Key.PadRight(20)}: {stat.Value}ms");
        }
    }

    public void Dispose()
    {
        if (_excelApp != null)
        {
            try
            {
                _excelApp.ScreenUpdating = true;
                _excelApp.Calculation = XlCalculation.xlCalculationAutomatic;
            }
            catch (COMException) { }
            Marshal.ReleaseComObject(_excelApp);
        }
    }

    private record ButtonConfig(
        bool Condition,
        string Tag,
        string Caption,
        _CommandBarButtonEvents_ClickEventHandler Handler,
        int FaceId = 0
    );
}
