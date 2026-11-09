using System.Runtime.Versioning;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using System.Windows.Documents;
using Microsoft.VisualBasic;
using NumDesTools.Config;
using NumDesTools.UI;
using NumDesTools.Xlsx;
using OfficeOpenXml;

namespace NumDesTools.Battle;

[SupportedOSPlatform("windows")]
public partial class LteData
{
    //导出LTE数据配置
    public static void ExportLteDataConfigFirst(CommandBarButton ctrl, ref bool cancelDefault) =>
        RunLteCommand(
            ctrl,
            ref cancelDefault,
            nameof(ExportLteDataConfigFirst),
            () => ExportLteDataConfig(true, GitConfig.Name)
        );

    public static void ExportLteDataConfigUpdate(CommandBarButton ctrl, ref bool cancelDefault) =>
        RunLteCommand(
            ctrl,
            ref cancelDefault,
            nameof(ExportLteDataConfigUpdate),
            () => ExportLteDataConfig(false, GitConfig.Name)
        );

    public static void ExportLteDataConfig(bool isFirst, string userName)
    {
        // 导出前后固定开销的分段计时：弹窗等待（用户点选）单独记，不混进机器耗时
        var edge = Stopwatch.StartNew();
        void Mark(string stage)
        {
            PluginLog.Write($"[Timing] LTE前置 {stage}: {edge.ElapsedMilliseconds}ms");
            edge.Restart();
        }

        //Epplus获取[LTE配置【导出】]表的ListObject
        var sheet = Wk.ActiveSheet;
        var sheetName = sheet.Name;
        var outputData = PubMetToExcel.GetExcelListObjects(
            WkPath,
            "#【A-LTE】数值大纲.xlsx",
            "LTE配置【导出】"
        );
        Mark("读数值大纲 LTE配置【导出】");

        // 自动匹配不同用户名的配置
        if (userName == null)
        {
            userName = String.Empty;
        }
        var listName = $"{sheetName}_通配符{userName}";
        if (!outputData.ContainsKey(listName))
        {
            var choose1 = MessageBox.Show(
                $"配置表没有包含【{userName}】的配置，是否使用默认用户配置Yes",
                "确认",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Question
            );
            if (choose1 == DialogResult.Yes)
            {
                listName = $"{sheetName}_通配符";
            }
            else
            {
                var selfInputName = Interaction.InputBox("输入使用的配置用户名", "自定义用户名");

                listName = $"{sheetName}_通配符{selfInputName}";

                if (!outputData.ContainsKey(listName))
                {
                    var choose2 = MessageBox.Show(
                        $"输入的用户名【{selfInputName}】配置不存在，使用默认配置Yes,终止导出操作No",
                        "确认",
                        MessageBoxButtons.YesNo,
                        MessageBoxIcon.Question
                    );
                    if (choose2 == DialogResult.Yes)
                    {
                        listName = $"{sheetName}_通配符";
                    }
                    else
                    {
                        return;
                    }
                }
            }
        }

        Mark("用户配置选择（含弹窗等待）");
        var outputWildcardArray = outputData[listName];
        var outputWildcardDic = PubMetToExcel.TwoDArrayToDicFirstKeyStr(outputWildcardArray);
        var outputWildDic = outputWildcardDic
            .Concat(OutputWildcardPubDic)
            .GroupBy(k => k.Key)
            .ToDictionary(g => g.Key, g => g.Last().Value);

        Mark("通配符字典");
        //Epplus获取[#LTE数据模版]表的ListObject
        if (GetModelValue(out var modelValueAll, "#LTE数据模版"))
        {
            return;
        }
        Mark("读 #LTE数据模版");

        if (_sheetTypeMap.ContainsKey(sheetName))
        {
            var kv = _sheetTypeMap[sheetName];
            string id = kv.Item1;
            string idType = kv.Item2;
            //获取【当前表】ListObject
            var sheetListObject = sheet.ListObjects[sheetName];
            if (sheetListObject == null)
            {
                MessageBox.Show($"{sheetName}不存在{sheetName}的名称，请检查");
                return;
            }

            Range sheetListObjectRange = sheetListObject.Range;

            // 获取基础数据
            object[,] sheetBaseArray = sheetListObjectRange.Value2;
            Mark("读当前表 ListObject（COM Value2）");

            // 获取更新标识数据
            int isFirstTagStartRow = sheetListObjectRange.Row;
            int isFirstTagStartCol = sheetListObjectRange.Column;
            int isFirstTagEndRow = sheetListObjectRange.Rows.Count - 1 + isFirstTagStartRow;

            Range firstTagRange = sheet.Range[
                sheet.Cells[isFirstTagStartRow, isFirstTagStartCol - 1],
                sheet.Cells[isFirstTagEndRow, isFirstTagStartCol - 1]
            ];

            object[,] firstTagArray = firstTagRange.Value2;

            // 合并数据
            var mergeBaseArray = PubMetToExcel.Merge2DArrays1(sheetBaseArray, firstTagArray);

            var sheetBaseDic = PubMetToExcel.TwoDArrayToDictionaryFirstRowKey(mergeBaseArray);
            Mark("读状态列+合并+转字典");
            //执行导出逻辑
            BaseSheet(sheetBaseDic, outputWildDic, modelValueAll, id, idType, isFirst);
            Mark("BaseSheet（写表+保存+收尾，细分见 LTE收尾）");
        }
        else
        {
            MessageBox.Show($"{sheetName}有误，请对比#【A-LTE】配置模版");
        }
    }

    private static bool GetModelValue(
        out Dictionary<string, Dictionary<(object, object), string>> modelValueAll,
        string sheetName
    )
    {
        PubMetToExcel.SetExcelObjectEpPlusNormal(
            WkPath,
            "#【A-LTE】数值大纲.xlsx",
            sheetName,
            out ExcelWorksheet modelSheet,
            out ExcelPackage modelExcel
        );

        modelValueAll = new Dictionary<string, Dictionary<(object, object), string>>();
        foreach (var table in modelSheet.Tables)
        {
            if (table != null)
            {
                var modeName = table.Name;

                object[,] tableData =
                    modelSheet
                        .Cells[
                            table.Address.Start.Row,
                            table.Address.Start.Column,
                            table.Address.End.Row,
                            table.Address.End.Column
                        ]
                        .Value as object[,];

                if (tableData is not null)
                {
                    int rowCount = tableData.GetLength(0);
                    int colCount = tableData.GetLength(1);

                    // 将二维数组的数据存储到字典中
                    var modelValue = PubMetToExcel.Array2DToDic2D0(rowCount, colCount, tableData);
                    if (modelValue == null)
                    {
                        return true;
                    }
                    modelValueAll[modeName] = modelValue;
                }
            }
            else
            {
                PluginLog.Write("[LteData][GetModelValue] 表格不存在");
            }
        }
        modelExcel?.Dispose();
        return false;
    }

    //个别导出LTE数据配置
    private sealed record RowWriteContext(
        ExcelWorksheet TargetSheet,
        ExcelPackage TargetExcel,
        int WriteCol,
        string[] ColTitles,
        string[] ColTypes,
        KeyValuePair<string, Dictionary<(object, object), string>> ModelSheet,
        Dictionary<string, string> ExportWildcardData,
        Dictionary<string, string> ExportWildcardDyData,
        Dictionary<string, Dictionary<string, List<string>>> StrDictionary,
        Dictionary<string, List<string>> BaseData,
        string Id,
        HashSet<string> DataRepeatWritten,
        List<(string, int, int, string, string, string)> CheckResult,
        GlobalVariable CheckConfig,
        SurgicalJournal Journal,
        LteCollectRowContext CollectRowContext
    );

    // 记下对每个工作簿的全部写格操作，保存时能用手术式写回代替 EPPlus 全量保存。
    // 一旦出现插行/删行，该文件标记为 Structural，只能走 EPPlus。
    private sealed class SurgicalJournal
    {
        private readonly Dictionary<ExcelWorkbook, string> _paths = [];
        private readonly Dictionary<string, Dictionary<string, List<CellWrite>>> _byFile = new(
            StringComparer.OrdinalIgnoreCase
        );
        private readonly HashSet<string> _structural = new(StringComparer.OrdinalIgnoreCase);

        public void Track(ExcelPackage package) => _paths[package.Workbook] = package.File.FullName;

        public void Cell(ExcelWorksheet sheet, int row, int col, string? value)
        {
            var file = _paths[sheet.Workbook];
            if (!_byFile.TryGetValue(file, out var sheets))
                _byFile[file] = sheets = [];
            if (!sheets.TryGetValue(sheet.Name, out var list))
                sheets[sheet.Name] = list = [];
            list.Add(new CellWrite(row, col, value));
        }

        public void Structural(ExcelWorksheet sheet) => _structural.Add(_paths[sheet.Workbook]);

        public IReadOnlyDictionary<string, IReadOnlyList<CellWrite>>? For(string file) =>
            _structural.Contains(file) || !_byFile.TryGetValue(file, out var sheets)
                ? null
                : sheets.ToDictionary(kv => kv.Key, kv => (IReadOnlyList<CellWrite>)kv.Value);
    }

    private static void BaseSheet(
        Dictionary<string, List<string>> baseData,
        Dictionary<string, string> exportWildcardData,
        Dictionary<string, Dictionary<(object, object), string>> modelValueAll,
        string id,
        string idType,
        bool isFirst = true
    )
    {
        var strDictionary = new Dictionary<string, Dictionary<string, List<string>>>();
        var collectRowContext = new LteCollectRowContext();
        var stage = Stopwatch.StartNew();

        var idList = baseData[id];
        var typeList = baseData[idType];

        //过滤id和type，只针对有增删改的数据进行导出
        List<string> dataStatusList = null;
        List<string> dataStatusListNew = null;

        // 检查Excel单元格值是否非法
        var checkResult = new List<(string, int, int, string, string, string)>();

        if (!isFirst)
        {
            if (baseData.ContainsKey("数据状态"))
            {
                dataStatusList = baseData["数据状态"];
            }
            if (dataStatusList != null)
            {
                var combined = idList
                    .Zip(typeList, (dataId, type) => new { id = dataId, type })
                    .Zip(
                        dataStatusList,
                        (first, status) =>
                            new
                            {
                                first.id,
                                first.type,
                                status,
                            }
                    )
                    .Where(x => x.status?.ToString() is "+" or "-" or "*")
                    .ToList();
                dataStatusListNew = combined.Select(x => x.status).ToList();
            }
        }

        // 同一个物理文件常被多个模版条目重复引用（如帮助表在#LTE数据模版里出现十几次，
        // 靠No1/No2这种后缀区分导出多套数据）——不缓存的话每条目都会重新开关同一个文件，
        // 前一次Save+Dispose的handle还没释放，下一条目就撞上自己的锁。这里按文件路径缓存，
        // 循环内只写数据，全部写完后统一存一次、关一次。
        var packageCache = new Dictionary<string, ExcelPackage>();
        var dirtyPaths = new HashSet<string>();

        //替换通配符生成数据
        // 首次导出日志中位 32s，按文件记打开/写入/保存三段，下次跑完就能定位瓶颈
        var timing = new Dictionary<string, (long Open, long Write, long Save)>();
        var phase = new Dictionary<string, (long Index, long Plan, long Rows)>();
        var sw = Stopwatch.StartNew();
        var phaseSw = new Stopwatch();

        // 本批数据里实际出现的类型（更新模式只算带 +/-/* 标记的行），与下面各阶段的行过滤条件一致
        var activeTypes = new HashSet<object>();
        for (int i = 0; i < idList.Count; i++)
        {
            if (string.IsNullOrEmpty(idList[i]))
                continue;
            if (dataStatusListNew != null && (dataStatusList[i] ?? "") is not ("+" or "-" or "*"))
                continue;
            activeTypes.Add(typeList[i] ?? "");
        }

        // 格式检查规则整次导出只读一次；原来每格 new GlobalVariable() 重读 JSON，Item 写入 8s 大半耗在这
        var checkConfig = new GlobalVariable();
        var journal = new SurgicalJournal();
        // 首次导出只追加行：大表不开 EPPlus，读表头/id 用流式探测，写入直接记账后手术式写回
        var probeWrites = new Dictionary<string, Dictionary<string, List<CellWrite>>>(
            StringComparer.OrdinalIgnoreCase
        );
        var probeRows = new Dictionary<(string File, string Sheet), ProbeState>();
        sw.Restart();
        PreloadProbes(modelValueAll, activeTypes, probeRows);
        PluginLog.Write($"[Timing] LTE收尾 并行预读大表: {sw.ElapsedMilliseconds}ms");

        var skipped = 0;
        foreach (var modelSheet in modelValueAll)
        {
            // 同名表格需要导出多套数据时，需要过滤正确的文件名称
            string modelSheetName = Regex.Replace(modelSheet.Key, @"No\d+", "");

            // 这批数据没有该模版覆盖的类型时，打开工作簿也不会写任何一行，直接跳过
            if (!modelSheet.Value.Keys.Any(k => activeTypes.Contains(k.Item1)))
            {
                skipped++;
                continue;
            }

            sw.Restart();
            if (
                !isFirst
                && dataStatusListNew != null
                && TryUpdateByProbe(
                    modelSheet,
                    modelSheetName,
                    idList,
                    typeList,
                    dataStatusList,
                    exportWildcardData,
                    strDictionary,
                    baseData,
                    id,
                    checkResult,
                    checkConfig,
                    probeWrites,
                    probeRows,
                    packageCache,
                    collectRowContext
                )
            )
            {
                timing.TryGetValue(modelSheetName, out var pu);
                timing[modelSheetName] = (pu.Open, pu.Write + sw.ElapsedMilliseconds, 0);
                continue;
            }
            if (
                isFirst
                && TryAppendByProbe(
                    modelSheet,
                    modelSheetName,
                    idList,
                    typeList,
                    exportWildcardData,
                    strDictionary,
                    baseData,
                    id,
                    checkResult,
                    checkConfig,
                    probeWrites,
                    probeRows,
                    packageCache,
                    collectRowContext
                )
            )
            {
                timing.TryGetValue(modelSheetName, out var pt);
                timing[modelSheetName] = (pt.Open, pt.Write + sw.ElapsedMilliseconds, 0);
                continue;
            }
            if (
                probeWrites.ContainsKey(PubMetToExcel.ResolveLteTarget(WkPath, modelSheetName).Path)
            )
                throw new InvalidOperationException(
                    $"{modelSheetName} 所在文件已走流式写入，不能再用 EPPlus 打开（会覆盖流式写入的行）"
                );
            PubMetToExcel.SetExcelObjectEpPlus(
                WkPath,
                modelSheetName,
                out ExcelWorksheet targetSheet,
                out ExcelPackage targetExcel,
                packageCache
            );
            var openMs = sw.ElapsedMilliseconds;
            sw.Restart();
            if (targetExcel is not null)
                journal.Track(targetExcel);

            if (targetSheet == null)
            {
                LogDisplay.RecordLine(
                    $"[{DateTime.Now}] , {modelSheetName}【#LTE数据模版】中创建的文件名不存在"
                );
            }

            if (targetSheet != null)
            {
                AppServices.App.StatusBar = $"导出：{modelSheetName}";

                var writeCol = targetSheet.Dimension.End.Column;

                // 预读标题行和类型行，避免内层循环重复读 Cells
                var colTitles = new string[writeCol + 1];
                var colTypes = new string[writeCol + 1];
                for (int j = 2; j <= writeCol; j++)
                {
                    colTitles[j] = targetSheet.Cells[2, j].Value?.ToString() ?? "";
                    colTypes[j] = targetSheet.Cells[3, j].Value?.ToString() ?? "";
                }

                phaseSw.Restart();
                // 预建 ID→行号索引，消灭 FindSourceRow 的 O(n) 循环
                var idRowIndex = new Dictionary<string, int>(StringComparer.Ordinal);
                var endRow = targetSheet.Dimension.End.Row;
                for (int r = 2; r <= endRow; r++)
                {
                    var v = targetSheet.Cells[r, 2].Value?.ToString() ?? "";
                    if (v != "")
                        idRowIndex[v] = r;
                }

                var exportWildcardDyData = new Dictionary<string, string>(exportWildcardData);
                bool dataWritten = false;
                var dataRepeatWritten = new HashSet<string>();
                var modelSheetTypes = new HashSet<object>(
                    modelSheet.Value.Keys.Select(k => k.Item1)
                );
                var rowCtx = new RowWriteContext(
                    targetSheet,
                    targetExcel,
                    writeCol,
                    colTitles,
                    colTypes,
                    modelSheet,
                    exportWildcardData,
                    exportWildcardDyData,
                    strDictionary,
                    baseData,
                    id,
                    dataRepeatWritten,
                    checkResult,
                    checkConfig,
                    journal,
                    collectRowContext
                );

                var indexMs = phaseSw.ElapsedMilliseconds;
                phaseSw.Restart();
                // 阶段一：收集操作意图，不修改表
                var deleteRows = new List<int>(); // 要删除的行号
                var updateOps = new List<(int rowIndex, int idCount)>(); // 原地覆写
                var insertOps = new List<(string itemId, int idCount)>(); // 新增（insert after 相似ID）
                var appendOps = new List<int>(); // 追加到末尾（无相似ID）

                if (dataStatusListNew != null)
                {
                    for (int idCount = 0; idCount < idList.Count; idCount++)
                    {
                        string itemId = idList[idCount] ?? "";
                        if (itemId == "")
                            continue;
                        string itemType = typeList[idCount] ?? "";
                        if (!modelSheetTypes.Contains(itemType))
                            continue;

                        string status = dataStatusList[idCount] ?? "";
                        if (status is not ("+" or "-" or "*"))
                            continue;

                        // 用构造 ID 查索引：帮助表等场景 id 列模版展开后与原表 itemId 不同
                        foreach (var wildcardDy in exportWildcardData)
                            GetDyWildcardValue(
                                baseData,
                                exportWildcardDyData,
                                wildcardDy.Key,
                                wildcardDy.Value,
                                idCount
                            );
                        var idColModelValue =
                            colTitles[2] != ""
                            && modelSheet.Value.TryGetValue(
                                (itemType, (object)colTitles[2]),
                                out var idModel
                            )
                                ? idModel
                                : null;
                        var lookupId =
                            idColModelValue != null
                                ? AnalyzeWildcard(
                                    idColModelValue,
                                    exportWildcardData,
                                    exportWildcardDyData,
                                    strDictionary,
                                    baseData,
                                    id,
                                    itemId,
                                    collectRowContext
                                )
                                : itemId;
                        if (string.IsNullOrEmpty(lookupId))
                            lookupId = itemId;

                        idRowIndex.TryGetValue(lookupId, out int existingRow);

                        if (existingRow != 0)
                        {
                            if (status == "-")
                                deleteRows.Add(existingRow);
                            else if (status == "*")
                                updateOps.Add((existingRow, idCount));
                            // status == "+" 且已存在：跳过（已写入过）
                        }
                        else
                        {
                            if (status == "-")
                                continue; // 目标表不存在，跳过
                            // "+" 或 "*"：需要新增
                            if (itemId.Length >= 6)
                                insertOps.Add((itemId, idCount));
                            else
                                appendOps.Add(idCount);
                        }
                    }
                }
                else
                {
                    // 首次模式：全量追加
                    for (int idCount = 0; idCount < idList.Count; idCount++)
                    {
                        string itemId = idList[idCount] ?? "";
                        if (itemId == "")
                            continue;
                        if (!modelSheetTypes.Contains(typeList[idCount] ?? ""))
                            continue;
                        appendOps.Add(idCount);
                    }
                }

                var planMs = phaseSw.ElapsedMilliseconds;
                phaseSw.Restart();
                // 阶段二执行：先删（倒序），再更新，最后插入/追加

                // 2a. 删除：倒序，避免行号偏移
                deleteRows.Sort((a, b) => b.CompareTo(a));
                foreach (var rowToDel in deleteRows)
                {
                    targetSheet.DeleteRow(rowToDel);
                    journal.Structural(targetSheet);
                    // 修正 updateOps 中受影响的行号
                    for (int i = 0; i < updateOps.Count; i++)
                    {
                        if (updateOps[i].rowIndex > rowToDel)
                            updateOps[i] = (updateOps[i].rowIndex - 1, updateOps[i].idCount);
                    }
                    idRowIndex = idRowIndex
                        .Where(kv => kv.Value != rowToDel)
                        .ToDictionary(
                            kv => kv.Key,
                            kv => kv.Value > rowToDel ? kv.Value - 1 : kv.Value,
                            StringComparer.Ordinal
                        );
                    dataWritten = true;
                }

                // 2b. 原地更新
                foreach (var (rowIndex, idCount) in updateOps)
                {
                    string itemId = idList[idCount] ?? "";
                    string itemType = typeList[idCount] ?? "";

                    foreach (var wildcardDy in exportWildcardData)
                        GetDyWildcardValue(
                            baseData,
                            exportWildcardDyData,
                            wildcardDy.Key,
                            wildcardDy.Value,
                            idCount
                        );

                    bool rowChanged = false;
                    var rowWriteData = new List<(int col, string val, string colType)>();
                    for (int j = 2; j <= writeCol; j++)
                    {
                        var cellTitle = colTitles[j];
                        if (cellTitle == "")
                            continue;
                        if (
                            !modelSheet.Value.TryGetValue(
                                (itemType, (object)cellTitle),
                                out var cellModelValue
                            )
                        )
                            continue;

                        var cellRealValue = AnalyzeWildcard(
                            cellModelValue,
                            exportWildcardData,
                            exportWildcardDyData,
                            strDictionary,
                            baseData,
                            id,
                            itemId,
                            collectRowContext
                        );

                        if (j == 2 && cellRealValue == string.Empty)
                            break;
                        if (j == 2 && dataRepeatWritten.Contains(cellRealValue))
                            break;
                        if (j == 2)
                            dataRepeatWritten.Add(cellRealValue);

                        var existingVal = targetSheet.Cells[rowIndex, j].Value?.ToString() ?? "";
                        if (existingVal != cellRealValue)
                        {
                            rowWriteData.Add((j, cellRealValue, colTypes[j]));
                            rowChanged = true;
                        }
                    }

                    if (!rowChanged)
                        continue;

                    foreach (var (col, val, colType) in rowWriteData)
                    {
                        var newErrors = PubMetToExcel.ExcelCellValueFormatCheck(
                            val,
                            colType,
                            targetSheet.Name,
                            targetExcel.File.FullName,
                            rowIndex - 1,
                            col - 1,
                            checkConfig
                        );
                        foreach (var e in newErrors)
                            PluginLog.Write(
                                $"[LTEData][格式错误] itemId={itemId} {e.Item4} R{e.Item2}C{e.Item3}: {e.Item5} = {e.Item1}"
                            );
                        checkResult.AddRange(
                            newErrors.Select(e =>
                                (
                                    $"itemId={itemId} {e.Item1}",
                                    e.Item2,
                                    e.Item3,
                                    e.Item4,
                                    e.Item5,
                                    e.Item6
                                )
                            )
                        );
                        // val 来自 AnalyzeWildcard，永远是 string；本该是数字的字段直接写会
                        // 落成 sharedStrings 引用，纯数字大多不重复，去重零收益，纯体积浪费。
                        CellValueNormalizer.ApplyTo(targetSheet.Cells[rowIndex, col], val);
                        journal.Cell(targetSheet, rowIndex, col, val);
                    }
                    dataWritten = true;
                }

                // 2c. 新增（insert after 相似ID）
                // 插入时行号会变，记录累计偏移
                var insertsSorted = insertOps
                    .Select(op =>
                    {
                        var activeId = op.itemId.Substring(0, 6);
                        var regex = new Regex($"^{activeId}\\d{{4}}$");
                        int baseRow = PubMetToExcel.FindSourceRowBlur(targetSheet, 2, regex);
                        return (baseRow, op.itemId, op.idCount);
                    })
                    .Where(x => x.baseRow != -1)
                    .OrderBy(x => x.baseRow)
                    .ToList();

                // 无相似ID的追加到末尾
                var tailInserts = insertOps
                    .Select(op =>
                    {
                        var activeId = op.itemId.Substring(0, 6);
                        var regex = new Regex($"^{activeId}\\d{{4}}$");
                        int baseRow = PubMetToExcel.FindSourceRowBlur(targetSheet, 2, regex);
                        return (baseRow, op.idCount);
                    })
                    .Where(x => x.baseRow == -1)
                    .Select(x => x.idCount)
                    .Concat(appendOps)
                    .ToList();

                int rowOffset = 0;
                foreach (var (baseRow, itemId, idCount) in insertsSorted)
                {
                    string itemType = typeList[idCount] ?? "";
                    int writeRow = baseRow + 1 + rowOffset;
                    targetSheet.InsertRow(writeRow, 1);
                    journal.Structural(targetSheet);
                    rowOffset++;

                    foreach (var wildcardDy in exportWildcardData)
                        GetDyWildcardValue(
                            baseData,
                            exportWildcardDyData,
                            wildcardDy.Key,
                            wildcardDy.Value,
                            idCount
                        );

                    bool wrote = WriteRowData(
                        rowCtx,
                        writeRow,
                        itemId,
                        itemType,
                        idCount,
                        isFirst: true
                    );
                    if (wrote)
                        dataWritten = true;
                }

                foreach (var idCount in tailInserts)
                {
                    string itemId = idList[idCount] ?? "";
                    string itemType = typeList[idCount] ?? "";
                    int writeRow = targetSheet.Dimension.End.Row + 1;

                    foreach (var wildcardDy in exportWildcardData)
                        GetDyWildcardValue(
                            baseData,
                            exportWildcardDyData,
                            wildcardDy.Key,
                            wildcardDy.Value,
                            idCount
                        );

                    bool wrote = WriteRowData(
                        rowCtx,
                        writeRow,
                        itemId,
                        itemType,
                        idCount,
                        isFirst: true
                    );
                    if (wrote)
                        dataWritten = true;
                }

                if (dataWritten)
                    dirtyPaths.Add(targetExcel.File.FullName);
                phase.TryGetValue(modelSheetName, out var ph);
                phase[modelSheetName] = (
                    ph.Index + indexMs,
                    ph.Plan + planMs,
                    ph.Rows + phaseSw.ElapsedMilliseconds
                );
            }
            timing.TryGetValue(modelSheetName, out var t);
            timing[modelSheetName] = (t.Open + openMs, t.Write + sw.ElapsedMilliseconds, 0);
        }

        // 全部条目写完后，每个文件只存一次、关一次。存失败（比如真的被用户手动打开着）就
        // 另存一份备份，不让这一个文件的问题拖垮其他本该正常导出的文件。
        PluginLog.Write(
            $"[Timing] LTE收尾 写表循环（全部模版条目）: {stage.ElapsedMilliseconds}ms"
        );
        stage.Restart();
        var cfRemoved = new Dictionary<string, int>();
        // 各文件互不相干、都是先写临时文件再替换，并行写（10 张大表串行 5.9s → 并行 1.7s）。
        // 只并行流式写回；失败的文件之后串行用 EPPlus 重放，避免多个 EPPlus 大包同时进内存
        var surgical = probeWrites
            .Where(kv => !kv.Value.Values.All(w => w.Count == 0))
            .Select(kv =>
                (Path: kv.Key, Sheets: kv.Value, Removed: 0, Ms: 0L, Error: (Exception?)null)
            )
            .ToArray();
        Parallel.For(
            0,
            surgical.Length,
            i =>
            {
                var item = surgical[i];
                var fileSw = Stopwatch.StartNew();
                try
                {
                    item.Removed = SurgicalXlsxWriter.Write(
                        item.Path,
                        item.Sheets.ToDictionary(
                            kv => kv.Key,
                            kv => (IReadOnlyList<CellWrite>)kv.Value
                        ),
                        removeConditionalFormats: true
                    );
                }
                catch (Exception ex)
                {
                    item.Error = ex;
                }
                item.Ms = fileSw.ElapsedMilliseconds;
                surgical[i] = item;
            }
        );
        foreach (var (path, sheets, removed, ms, error) in surgical)
        {
            sw.Restart();
            if (error is null)
            {
                cfRemoved[Path.GetFileName(path)] = removed;
                PluginLog.Write($"[LTEData] 流式追加写回: {Path.GetFileName(path)} {ms}ms");
            }
            else
            {
                // 流式写回失败时还没动过原文件（先写临时文件再替换），改用 EPPlus 重放同样的写入
                PluginLog.Write(
                    $"[LTEData] 流式追加写回失败，改用 EPPlus: {Path.GetFileName(path)} ({error.Message})"
                );
                using var pkg = new ExcelPackage(new FileInfo(path));
                foreach (var (sheetName, writes) in sheets)
                {
                    var ws = pkg.Workbook.Worksheets[sheetName];
                    foreach (var w in writes)
                        CellValueNormalizer.ApplyTo(ws.Cells[w.Row, w.Col], w.Value);
                }
                cfRemoved[Path.GetFileName(path)] = LargeTableSave.Save(pkg, null);
            }
            var name = Path.GetFileNameWithoutExtension(path);
            timing.TryGetValue(name, out var t);
            timing[name] = (t.Open, t.Write, ms + sw.ElapsedMilliseconds);
        }
        PluginLog.Write($"[Timing] LTE收尾 流式写回段: {stage.ElapsedMilliseconds}ms");
        foreach (var (path, package) in packageCache)
        {
            sw.Restart();
            try
            {
                if (dirtyPaths.Contains(path))
                    cfRemoved[Path.GetFileName(path)] = LargeTableSave.Save(
                        package,
                        journal.For(path)
                    );
                var name = Path.GetFileNameWithoutExtension(path);
                timing.TryGetValue(name, out var t);
                timing[name] = (t.Open, t.Write, sw.ElapsedMilliseconds);
            }
            catch (Exception ex)
            {
                var backupPath = SaveBackupCopy(package, path);
                PluginLog.Write(
                    $"[LTEData] save failed for {path}, backup saved to {backupPath}: {ex.Message}"
                );
                MessageBox.Show(
                    $"「{Path.GetFileName(path)}」写入失败（可能被其他程序占用），这张表的数据没能写入原文件。\n\n"
                        + $"已把这次要写入的数据另存为备份文件，你可以手动打开对比、合并进去：\n{backupPath}\n\n"
                        + "其余表格不受影响，已正常导出。",
                    "文件写入失败 —— 已生成备份",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning
                );
            }
            finally
            {
                var saveMs = sw.ElapsedMilliseconds;
                // EPPlus 默认每次 Dispose 都 GC.Collect()，Excel 进程堆大，一次 ~250ms，十几个包就是几秒；
                // 关掉逐个回收，循环结束统一收一次
                package.Settings.DoGarbageCollectOnDispose = false;
                package.Dispose();
                PluginLog.Write(
                    $"[Timing] LTE保存 {Path.GetFileName(path)}: dirty={dirtyPaths.Contains(path)} save={saveMs}ms dispose={sw.ElapsedMilliseconds - saveMs}ms"
                );
            }
        }
        if (packageCache.Count > 0)
            GC.Collect();
        PluginLog.Write($"[Timing] LTE收尾 保存全部文件: {stage.ElapsedMilliseconds}ms");
        PluginLog.Write($"[Timing] LTE导出 按类型跳过 {skipped} 个模版条目（未打开工作簿）");
        foreach (var (name, ph) in phase.OrderByDescending(kv => kv.Value.Rows).Take(8))
            PluginLog.Write(
                $"[Timing] LTE写入细分 {name}: idIndex={ph.Index}ms plan={ph.Plan}ms rows={ph.Rows}ms"
            );
        foreach (
            var (name, t) in timing.OrderByDescending(kv =>
                kv.Value.Open + kv.Value.Write + kv.Value.Save
            )
        )
            PluginLog.Write(
                $"[Timing] LTE导出 {name}: open={t.Open}ms write={t.Write}ms save={t.Save}ms"
            );

        var tail = Stopwatch.StartNew();
        void TailMark(string stage)
        {
            PluginLog.Write($"[Timing] LTE收尾 {stage}: {tail.ElapsedMilliseconds}ms");
            tail.Restart();
        }
        TailMark("计时日志输出");

        if (LargeTableSave.Notice(cfRemoved) is { } notice)
            MessageBox.Show(
                notice,
                "LTE导出 —— 已清除大表条件格式",
                MessageBoxButtons.OK,
                MessageBoxIcon.Information
            );

        TailMark("清除条件格式提示弹窗（含等待用户点确定）");

        // 展示Excel单元格数据格式错误
        if (checkResult.Count > 0)
        {
            var ctpCheckValueName = "单元格数据格式检查";
            NumDesCTP.DeleteCTP(true, ctpCheckValueName);
            _ = (SheetCellSeachResult)
                NumDesCTP.ShowCTP(
                    800,
                    ctpCheckValueName,
                    true,
                    ctpCheckValueName,
                    new SheetCellSeachResult(checkResult),
                    MsoCTPDockPosition.msoCTPDockPositionRight
                );
        }

        TailMark($"格式检查面板 CTP（{checkResult.Count} 条）");

        // 输出字典数据
        if (strDictionary.Count > 0)
        {
            string documentsPath = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);
            string filePath = Path.Combine(documentsPath, "strDic.csv");
            SaveDictionaryToFile(strDictionary, filePath);
        }
        TailMark($"strDic.csv（{strDictionary.Count} 组）");
    }

    // 原文件写不进去时，把这次要写入的数据另存一份，方便用户手动打开对比、合并进原文件
    private static string SaveBackupCopy(ExcelPackage package, string originalPath)
    {
        var dir = Path.GetDirectoryName(originalPath) ?? "";
        var name = Path.GetFileNameWithoutExtension(originalPath);
        var backupPath = Path.Combine(dir, $"{name}_导出备份_{DateTime.Now:yyyyMMdd_HHmmss}.xlsx");
        try
        {
            package.SaveAs(new FileInfo(backupPath));
            return backupPath;
        }
        catch (Exception ex)
        {
            PluginLog.Write($"[LTEData] backup save also failed for {originalPath}: {ex.Message}");
            return "（备份也失败了，具体原因见插件日志）";
        }
    }

    // 同一文件同一 sheet 被多个模版条目写入时共享的"当前表状态"：下一空行（对应 EPPlus 路径的
    // Dimension.End.Row+1），以及本次已写过的格子——后面的条目比对旧值、查 id 时要看到它们，
    // 与 EPPlus 路径在同一个 package 上连续写的效果一致。
    private sealed class ProbeState(SheetProbe probe)
    {
        public readonly SheetProbe Probe = probe;
        public int NextRow = probe.EndRow + 1;
        public readonly Dictionary<(int Row, int Col), string> Written = [];

        public void Record(List<CellWrite> writes, int row, int col, string value)
        {
            writes.Add(new CellWrite(row, col, value));
            Written[(row, col)] = value;
        }
    }

    /// <summary>
    /// 首次导出的流式快路径：首次模式本来就只往表尾追加（不插行、不删行、不读旧值），
    /// 所以只要表够大（&gt;1.2MB）且这次导出里还没被 EPPlus 打开过，就不开 EPPlus。
    /// 探测失败返回 false，走原 EPPlus 路径，行为不变。
    /// </summary>
    private static bool TryAppendByProbe(
        KeyValuePair<string, Dictionary<(object, object), string>> modelSheet,
        string modelSheetName,
        List<string> idList,
        List<string> typeList,
        Dictionary<string, string> exportWildcardData,
        Dictionary<string, Dictionary<string, List<string>>> strDictionary,
        Dictionary<string, List<string>> baseData,
        string id,
        List<(string, int, int, string, string, string)> checkResult,
        GlobalVariable checkConfig,
        Dictionary<string, Dictionary<string, List<CellWrite>>> probeWrites,
        Dictionary<(string File, string Sheet), ProbeState> probeRows,
        Dictionary<string, ExcelPackage> packageCache,
        LteCollectRowContext collectRowContext
    )
    {
        var (path, sheetName, _) = PubMetToExcel.ResolveLteTarget(WkPath, modelSheetName);
        // 同一文件要么全程 EPPlus，要么全程流式：混用会让后写的一方覆盖先写的
        if (packageCache.ContainsKey(path) || !LargeTableSave.IsLarge(path))
            return false;

        var modelTypes = new HashSet<object>(modelSheet.Value.Keys.Select(k => k.Item1));
        var rows = Enumerable
            .Range(0, idList.Count)
            .Where(i => !string.IsNullOrEmpty(idList[i]) && modelTypes.Contains(typeList[i] ?? ""))
            .ToList();
        if (rows.Count == 0)
            return probeWrites.ContainsKey(path);

        ProbeState state;
        try
        {
            state = LoadProbe(probeRows, path, sheetName);
        }
        catch (Exception ex) when (ex is SurgicalWriteUnsupportedException or IOException)
        {
            if (probeWrites.ContainsKey(path))
                throw new InvalidOperationException(
                    $"{Path.GetFileName(path)} 已走流式写入，另一 sheet 却无法探测（{ex.Message}）",
                    ex
                );
            PluginLog.Write(
                $"[LTEData] 流式探测不支持，走 EPPlus: {modelSheetName} ({ex.Message})"
            );
            return false;
        }

        var probe = state.Probe;
        var writeCol = probe.EndCol;
        var colTitles = new string[writeCol + 1];
        var colTypes = new string[writeCol + 1];
        for (var j = 2; j <= writeCol; j++)
        {
            colTitles[j] = probe.HeaderValue(2, j);
            colTypes[j] = probe.HeaderValue(3, j);
        }

        if (!probeWrites.TryGetValue(path, out var sheets))
            probeWrites[path] = sheets = new Dictionary<string, List<CellWrite>>();
        if (!sheets.TryGetValue(sheetName, out var writes))
            sheets[sheetName] = writes = [];

        AppServices.App.StatusBar = $"导出：{modelSheetName}";
        var dyData = new Dictionary<string, string>(exportWildcardData);
        // 与 EPPlus 路径一致：id 去重按模版条目算，不跨条目
        var written = new HashSet<string>();
        foreach (var i in rows)
        {
            var itemId = idList[i];
            var itemType = typeList[i] ?? "";
            foreach (var wildcardDy in exportWildcardData)
                GetDyWildcardValue(baseData, dyData, wildcardDy.Key, wildcardDy.Value, i);

            var writeRow = state.NextRow;
            var wroteAny = false;
            for (var j = 2; j <= writeCol; j++)
            {
                var title = colTitles[j];
                if (
                    title == ""
                    || !modelSheet.Value.TryGetValue((itemType, (object)title), out var model)
                )
                    continue;
                var value = AnalyzeWildcard(
                    model,
                    exportWildcardData,
                    dyData,
                    strDictionary,
                    baseData,
                    id,
                    itemId,
                    collectRowContext
                );
                if (j == 2 && (value == string.Empty || !written.Add(value)))
                    break;

                foreach (
                    var e in PubMetToExcel.ExcelCellValueFormatCheck(
                        value,
                        colTypes[j],
                        sheetName,
                        path,
                        writeRow - 1,
                        j - 1,
                        checkConfig
                    )
                )
                {
                    PluginLog.Write(
                        $"[LTEData][格式错误] itemId={itemId} {e.Item4} R{e.Item2}C{e.Item3}: {e.Item5} = {e.Item1}"
                    );
                    checkResult.Add(
                        ($"itemId={itemId} {e.Item1}", e.Item2, e.Item3, e.Item4, e.Item5, e.Item6)
                    );
                }
                state.Record(writes, writeRow, j, value);
                wroteAny = true;
            }
            // EPPlus 路径下行号取 Dimension.End.Row+1，写了才会推进
            if (wroteAny)
                state.NextRow++;
        }
        return true;
    }

    /// <summary>
    /// 更新导出（+/-/*）的流式快路径。只覆盖不改表结构的情况：已有 id 的 * 原地改值、
    /// 新 id 没有同前缀组可插（落到表尾）。出现 - 删行或需要插到相似 id 组后面的新行，
    /// 返回 false 走 EPPlus（它负责行号平移）。计划与写入规则逐条对照 BaseSheet 的 EPPlus 路径。
    /// </summary>
    private static bool TryUpdateByProbe(
        KeyValuePair<string, Dictionary<(object, object), string>> modelSheet,
        string modelSheetName,
        List<string> idList,
        List<string> typeList,
        List<string> dataStatusList,
        Dictionary<string, string> exportWildcardData,
        Dictionary<string, Dictionary<string, List<string>>> strDictionary,
        Dictionary<string, List<string>> baseData,
        string id,
        List<(string, int, int, string, string, string)> checkResult,
        GlobalVariable checkConfig,
        Dictionary<string, Dictionary<string, List<CellWrite>>> probeWrites,
        Dictionary<(string File, string Sheet), ProbeState> probeRows,
        Dictionary<string, ExcelPackage> packageCache,
        LteCollectRowContext collectRowContext
    )
    {
        var (path, sheetName, _) = PubMetToExcel.ResolveLteTarget(WkPath, modelSheetName);
        if (packageCache.ContainsKey(path) || !LargeTableSave.IsLarge(path))
            return false;

        ProbeState state;
        try
        {
            state = LoadProbe(probeRows, path, sheetName);
        }
        catch (Exception ex) when (ex is SurgicalWriteUnsupportedException or IOException)
        {
            if (probeWrites.ContainsKey(path))
                throw new InvalidOperationException(
                    $"{Path.GetFileName(path)} 已走流式写入，另一 sheet 却无法探测（{ex.Message}）",
                    ex
                );
            PluginLog.Write(
                $"[LTEData] 流式探测不支持，走 EPPlus: {modelSheetName} ({ex.Message})"
            );
            return false;
        }

        var probe = state.Probe;

        var writeCol = probe.EndCol;
        var colTitles = new string[writeCol + 1];
        var colTypes = new string[writeCol + 1];
        for (var j = 2; j <= writeCol; j++)
        {
            colTitles[j] = Current(probe, state, 2, j);
            colTypes[j] = Current(probe, state, 3, j);
        }

        // 当前表的 id 列（原文件 + 本次已追加/改过的），同一 id 多行时后出现的覆盖前面的，与 EPPlus 路径建索引一致
        var idColumn = new SortedDictionary<int, string>();
        foreach (var (row, value) in probe.Keys)
            idColumn[row] = value;
        foreach (var ((row, col), value) in state.Written)
            if (col == 2)
                idColumn[row] = value;
        var idRowIndex = new Dictionary<string, int>(StringComparer.Ordinal);
        foreach (var (row, value) in idColumn)
            if (value != "")
                idRowIndex[value] = row;

        // ── 计划（照抄 EPPlus 路径的阶段一）──────────────────────────────────
        var modelTypes = new HashSet<object>(modelSheet.Value.Keys.Select(k => k.Item1));
        var dyData = new Dictionary<string, string>(exportWildcardData);
        var updateOps = new List<(int Row, int IdCount)>();
        var insertOps = new List<(string ItemId, int IdCount)>();
        var appendOps = new List<int>();
        for (var idCount = 0; idCount < idList.Count; idCount++)
        {
            var itemId = idList[idCount] ?? "";
            if (itemId == "")
                continue;
            var itemType = typeList[idCount] ?? "";
            if (!modelTypes.Contains(itemType))
                continue;
            var status = dataStatusList[idCount] ?? "";
            if (status is not ("+" or "-" or "*"))
                continue;

            foreach (var wildcardDy in exportWildcardData)
                GetDyWildcardValue(baseData, dyData, wildcardDy.Key, wildcardDy.Value, idCount);
            var lookupId =
                colTitles[2] != ""
                && modelSheet.Value.TryGetValue((itemType, (object)colTitles[2]), out var idModel)
                    ? AnalyzeWildcard(
                        idModel,
                        exportWildcardData,
                        dyData,
                        strDictionary,
                        baseData,
                        id,
                        itemId,
                        collectRowContext
                    )
                    : itemId;
            if (string.IsNullOrEmpty(lookupId))
                lookupId = itemId;

            if (idRowIndex.TryGetValue(lookupId, out var existingRow))
            {
                if (status == "-")
                    return Decline(modelSheetName, "有删除行");
                if (status == "*")
                    updateOps.Add((existingRow, idCount));
            }
            else if (status != "-")
            {
                if (itemId.Length >= 6)
                    insertOps.Add((itemId, idCount));
                else
                    appendOps.Add(idCount);
            }
        }

        // 新行能找到同前缀组时 EPPlus 路径会插到组后面（结构变更），交给它
        foreach (var (itemId, _) in insertOps)
        {
            var prefix = new Regex($"^{itemId[..6]}\\d{{4}}$");
            if (idColumn.Values.Any(prefix.IsMatch))
                return Decline(modelSheetName, $"新行 {itemId} 需插到相似 id 组后");
        }
        var tail = insertOps.Select(o => o.IdCount).Concat(appendOps).ToList();
        if (updateOps.Count == 0 && tail.Count == 0)
            return probeWrites.ContainsKey(path) || Claim();

        Claim();
        var writes = probeWrites[path][sheetName];
        AppServices.App.StatusBar = $"导出：{modelSheetName}";
        var repeat = new HashSet<string>();

        // ── 2b. 原地更新 ──────────────────────────────────────────────────
        foreach (var (row, idCount) in updateOps)
        {
            var itemId = idList[idCount] ?? "";
            var itemType = typeList[idCount] ?? "";
            foreach (var wildcardDy in exportWildcardData)
                GetDyWildcardValue(baseData, dyData, wildcardDy.Key, wildcardDy.Value, idCount);

            var changes = new List<(int Col, string Value)>();
            for (var j = 2; j <= writeCol; j++)
            {
                var title = colTitles[j];
                if (
                    title == ""
                    || !modelSheet.Value.TryGetValue((itemType, (object)title), out var model)
                )
                    continue;
                var value = AnalyzeWildcard(
                    model,
                    exportWildcardData,
                    dyData,
                    strDictionary,
                    baseData,
                    id,
                    itemId,
                    collectRowContext
                );
                if (j == 2 && (value == string.Empty || !repeat.Add(value)))
                    break;
                if (Current(probe, state, row, j) != value)
                    changes.Add((j, value));
            }
            foreach (var (col, value) in changes)
            {
                CheckFormat(
                    value,
                    colTypes[col],
                    sheetName,
                    path,
                    row,
                    col,
                    itemId,
                    checkResult,
                    checkConfig
                );
                state.Record(writes, row, col, value);
            }
        }

        // ── 表尾追加（与 WriteRowData(isFirst: true) 同规则）─────────────
        foreach (var idCount in tail)
        {
            var itemId = idList[idCount] ?? "";
            var itemType = typeList[idCount] ?? "";
            foreach (var wildcardDy in exportWildcardData)
                GetDyWildcardValue(baseData, dyData, wildcardDy.Key, wildcardDy.Value, idCount);
            var row = state.NextRow;
            var wroteAny = false;
            for (var j = 2; j <= writeCol; j++)
            {
                var title = colTitles[j];
                if (
                    title == ""
                    || !modelSheet.Value.TryGetValue((itemType, (object)title), out var model)
                )
                    continue;
                var value = AnalyzeWildcard(
                    model,
                    exportWildcardData,
                    dyData,
                    strDictionary,
                    baseData,
                    id,
                    itemId,
                    collectRowContext
                );
                if (j == 2 && (value == string.Empty || !repeat.Add(value)))
                    break;
                CheckFormat(
                    value,
                    colTypes[j],
                    sheetName,
                    path,
                    row,
                    j,
                    itemId,
                    checkResult,
                    checkConfig
                );
                state.Record(writes, row, j, value);
                wroteAny = true;
            }
            if (wroteAny)
                state.NextRow++;
        }
        return true;

        bool Claim()
        {
            if (!probeWrites.TryGetValue(path, out var sheets))
                probeWrites[path] = sheets = new Dictionary<string, List<CellWrite>>();
            if (!sheets.ContainsKey(sheetName))
                sheets[sheetName] = [];
            return true;
        }

        bool Decline(string entry, string reason)
        {
            if (probeWrites.ContainsKey(path))
                throw new InvalidOperationException(
                    $"{Path.GetFileName(path)} 已走流式写入，{entry} 却需要 EPPlus（{reason}）"
                );
            PluginLog.Write($"[LTEData] 更新走 EPPlus: {entry}（{reason}）");
            return false;
        }
    }

    // 写表循环里第一次碰到大表才读会串行排队（10 张约 6s），这里按同样的过滤条件先并行读好（约 2.7s）。
    // 读失败的不放进缓存，留给循环里的 LoadProbe 按原逻辑处理（报错/改走 EPPlus）
    private static void PreloadProbes(
        Dictionary<string, Dictionary<(object, object), string>> modelValueAll,
        HashSet<object> activeTypes,
        Dictionary<(string File, string Sheet), ProbeState> probeRows
    )
    {
        var targets = modelValueAll
            .Where(m => m.Value.Keys.Any(k => activeTypes.Contains(k.Item1)))
            .Select(m =>
            {
                var (path, sheetName, _) = PubMetToExcel.ResolveLteTarget(
                    WkPath,
                    Regex.Replace(m.Key, @"No\d+", "")
                );
                return (Path: path, Sheet: sheetName);
            })
            .Distinct()
            .Where(t => File.Exists(t.Path) && LargeTableSave.IsLarge(t.Path))
            .ToArray();
        var loaded = new ProbeState?[targets.Length];
        Parallel.For(
            0,
            targets.Length,
            i =>
            {
                try
                {
                    loaded[i] = new ProbeState(
                        SheetProbe.Read(
                            targets[i].Path,
                            targets[i].Sheet,
                            [2, 3],
                            keyCol: 2,
                            keyFromRow: 2,
                            allRows: true
                        )
                    );
                }
                catch (Exception ex)
                {
                    PluginLog.Write(
                        $"[LTEData] 预读跳过 {Path.GetFileName(targets[i].Path)}: {ex.Message}"
                    );
                }
            }
        );
        for (var i = 0; i < targets.Length; i++)
            if (loaded[i] is { } state)
                probeRows[targets[i]] = state;
    }

    // 同一文件同一 sheet 整次导出只扫一遍：大表单次全表扫描约 2.5s，带全部行和只带表头几乎一样快，
    // 所以第一次就把所有行读进来，后续条目（比对旧值、查 id）直接用
    private static ProbeState LoadProbe(
        Dictionary<(string File, string Sheet), ProbeState> probeRows,
        string path,
        string sheetName
    )
    {
        if (probeRows.TryGetValue((path, sheetName), out var state))
            return state;
        var probe = SheetProbe.Read(
            path,
            sheetName,
            [2, 3],
            keyCol: 2,
            keyFromRow: 2,
            allRows: true
        );
        return probeRows[(path, sheetName)] = new ProbeState(probe);
    }

    // 本次导出写过的值优先，否则取原文件
    private static string Current(SheetProbe probe, ProbeState state, int row, int col) =>
        state.Written.TryGetValue((row, col), out var v) ? v : probe.HeaderValue(row, col);

    private static void CheckFormat(
        string value,
        string colType,
        string sheetName,
        string path,
        int row,
        int col,
        string itemId,
        List<(string, int, int, string, string, string)> checkResult,
        GlobalVariable checkConfig
    )
    {
        foreach (
            var e in PubMetToExcel.ExcelCellValueFormatCheck(
                value,
                colType,
                sheetName,
                path,
                row - 1,
                col - 1,
                checkConfig
            )
        )
        {
            PluginLog.Write(
                $"[LTEData][格式错误] itemId={itemId} {e.Item4} R{e.Item2}C{e.Item3}: {e.Item5} = {e.Item1}"
            );
            checkResult.Add(
                ($"itemId={itemId} {e.Item1}", e.Item2, e.Item3, e.Item4, e.Item5, e.Item6)
            );
        }
    }

    private static bool WriteRowData(
        RowWriteContext ctx,
        int writeRow,
        string itemId,
        string itemType,
        int idCount,
        bool isFirst
    )
    {
        bool wrote = false;
        for (int j = 2; j <= ctx.WriteCol; j++)
        {
            var cellTitle = ctx.ColTitles[j];
            if (cellTitle == "")
                continue;
            if (
                !ctx.ModelSheet.Value.TryGetValue(
                    (itemType, (object)cellTitle),
                    out var cellModelValue
                )
            )
                continue;

            var cellRealValue = AnalyzeWildcard(
                cellModelValue,
                ctx.ExportWildcardData,
                ctx.ExportWildcardDyData,
                ctx.StrDictionary,
                ctx.BaseData,
                ctx.Id,
                itemId,
                ctx.CollectRowContext
            );

            if (j == 2 && cellRealValue == string.Empty)
                break;
            if (j == 2 && ctx.DataRepeatWritten.Contains(cellRealValue))
                break;
            if (j == 2)
                ctx.DataRepeatWritten.Add(cellRealValue);

            if (!isFirst && ctx.TargetSheet.Cells[writeRow, j].Value?.ToString() == cellRealValue)
                continue;

            var newErrors = PubMetToExcel.ExcelCellValueFormatCheck(
                cellRealValue,
                ctx.ColTypes[j],
                ctx.TargetSheet.Name,
                ctx.TargetExcel.File.FullName,
                writeRow - 1,
                j - 1,
                ctx.CheckConfig
            );
            foreach (var e in newErrors)
                PluginLog.Write(
                    $"[LTEData][格式错误] itemId={itemId} {e.Item4} R{e.Item2}C{e.Item3}: {e.Item5} = {e.Item1}"
                );
            ctx.CheckResult.AddRange(
                newErrors.Select(e =>
                    ($"itemId={itemId} {e.Item1}", e.Item2, e.Item3, e.Item4, e.Item5, e.Item6)
                )
            );
            CellValueNormalizer.ApplyTo(ctx.TargetSheet.Cells[writeRow, j], cellRealValue);
            ctx.Journal.Cell(ctx.TargetSheet, writeRow, j, cellRealValue);
            wrote = true;
        }
        return wrote;
    }

    // delegate pure-logic helper implementations to LteCore to centralize logic and enable testing
    //分析Cell中通配符构成
    private static string AnalyzeWildcard(
        string cellModelValue,
        Dictionary<string, string> exportWildcardData,
        Dictionary<string, string> exportWildcardDyData,
        Dictionary<string, Dictionary<string, List<string>>> strDictionary,
        Dictionary<string, List<string>> baseData,
        string id,
        string itemId,
        LteCollectRowContext? collectRowContext = null
    )
    {
        // delegate to LteCore for pure logic
        return LteCore.AnalyzeWildcard(
            cellModelValue,
            exportWildcardData,
            exportWildcardDyData,
            strDictionary,
            baseData,
            id,
            itemId,
            collectRowContext
        );
    }

    //获取动态值
    private static void GetDyWildcardValue(
        Dictionary<string, List<string>> baseData,
        Dictionary<string, string> exportWildcardDyData,
        string wildcard,
        string funDepends,
        int idCount
    )
    {
        LteCore.GetDyWildcardValue(baseData, exportWildcardDyData, wildcard, funDepends, idCount);
    }

    //自定义字典初始化
    internal static void InitializeDictionary(
        Dictionary<string, Dictionary<string, List<string>>> strDictionary,
        string key,
        string subKey
    )
    {
        LteCore.InitializeDictionary(strDictionary, key, subKey);
    }

    //循环数字
    internal static List<int> LoopNumber(int start, int max)
    {
        return LteCore.LoopNumber(start, max);
    }

    //strDic输出到文件
    private static void SaveDictionaryToFile(
        Dictionary<string, Dictionary<string, List<string>>> dictionary,
        string filePath
    )
    {
        LteCore.SaveDictionaryToFile(dictionary, filePath);
    }
}
