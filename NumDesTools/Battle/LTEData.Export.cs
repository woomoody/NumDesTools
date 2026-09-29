using System.Runtime.Versioning;
using System.Text;
using System.Text.RegularExpressions;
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
        //Epplus获取[LTE配置【导出】]表的ListObject
        var sheet = Wk.ActiveSheet;
        var sheetName = sheet.Name;
        var outputData = PubMetToExcel.GetExcelListObjects(
            WkPath,
            "#【A-LTE】数值大纲.xlsx",
            "LTE配置【导出】"
        );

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

        var outputWildcardArray = outputData[listName];
        var outputWildcardDic = PubMetToExcel.TwoDArrayToDicFirstKeyStr(outputWildcardArray);
        var outputWildDic = outputWildcardDic
            .Concat(OutputWildcardPubDic)
            .GroupBy(k => k.Key)
            .ToDictionary(g => g.Key, g => g.Last().Value);

        //Epplus获取[#LTE数据模版]表的ListObject
        if (GetModelValue(out var modelValueAll, "#LTE数据模版"))
        {
            return;
        }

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
            //执行导出逻辑
            BaseSheet(sheetBaseDic, outputWildDic, modelValueAll, id, idType, isFirst);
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
        SurgicalJournal Journal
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
                    journal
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
                                    itemId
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
                            itemId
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
        foreach (var (path, package) in packageCache)
        {
            try
            {
                sw.Restart();
                if (dirtyPaths.Contains(path))
                    SaveFast(package, path, journal.For(path));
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
                package.Dispose();
            }
        }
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

        // 输出字典数据
        if (strDictionary.Count > 0)
        {
            string documentsPath = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);
            string filePath = Path.Combine(documentsPath, "strDic.csv");
            SaveDictionaryToFile(strDictionary, filePath);
        }
    }

    // 大表只追加/覆盖格子时，EPPlus 全量保存要十几秒（Item.xlsx 约 15s），手术式写回约 4s。
    // 任何不支持的结构都回退 EPPlus，结果以 EPPlus 为准。
    private static void SaveFast(
        ExcelPackage package,
        string path,
        IReadOnlyDictionary<string, IReadOnlyList<CellWrite>>? writes
    )
    {
        if (writes is { Count: > 0 } && new FileInfo(path).Length >= SurgicalMinBytes)
        {
            try
            {
                SurgicalXlsxWriter.Write(path, writes);
                PluginLog.Write($"[LTEData] 手术式写回: {Path.GetFileName(path)}");
                return;
            }
            catch (Exception ex) when (ex is SurgicalWriteUnsupportedException or IOException)
            {
                PluginLog.Write(
                    $"[LTEData] 手术式写回不支持，回退 EPPlus: {Path.GetFileName(path)} ({ex.Message})"
                );
            }
        }
        FileLockHelper.SaveWithRetry(package);
    }

    // 小表 EPPlus 保存本来就只要几十毫秒，没必要冒险
    private const long SurgicalMinBytes = 1_000_000;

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
                itemId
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
        string itemId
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
            itemId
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
