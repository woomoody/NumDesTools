using System.Runtime.Versioning;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows.Documents;
using Microsoft.VisualBasic;
using NumDesTools.UI;
using OfficeOpenXml;

namespace NumDesTools.Battle;

[SupportedOSPlatform("windows")]
public partial class LteData
{
    public static void GroundDataSim(CommandBarButton ctrl, ref bool cancelDefault) =>
        RunLteCommand(
            ctrl,
            ref cancelDefault,
            nameof(GroundDataSim),
            () =>
            {
                var selectedRange = AppServices.App.Selection;
                var targetWorkbookName = "地组工具.xlsx";
                var selectedSheet = AppServices.App.ActiveSheet;
                string targetSheetName = selectedSheet.Name;

                Workbook targetWorkbook = null;

                if (selectedRange == null)
                    throw new InvalidOperationException("没有选中的单元格");

                // 3. 查找已打开的目标工作簿（按名称匹配）
                foreach (Workbook workbook in AppServices.App.Workbooks)
                {
                    if (
                        workbook.Name.Equals(targetWorkbookName, StringComparison.OrdinalIgnoreCase)
                    )
                    {
                        targetWorkbook = workbook;
                        break;
                    }
                }

                if (targetWorkbook == null)
                    throw new FileNotFoundException($"工作簿 '{targetWorkbookName}' 未打开");

                // 4. 获取目标工作表
                var targetSheet = targetWorkbook.Sheets[targetSheetName] as Worksheet;
                if (targetSheet == null)
                    throw new ArgumentException($"目标工作表 '{targetSheetName}' 不存在");

                // 5. 写入值和背景色到目标位置
                var targetRange = targetSheet.Range[selectedRange.Address];

                //// 同步值
                //targetRange.Value = "1";

                //// 同步背景色（使用RGB颜色）
                //targetRange.Interior.Color = 0xFFFF00;

                //// 颜色和数值怎么同步过去？要兼容target已经填的值和颜色

                var targetSheetNameSplit = targetSheetName.Split("_");
                var mapIndex = targetSheetNameSplit.Last();

                // 组成导出的字符串并复制到剪切板
                try
                {
                    // 使用字典存储每个selectedValue对应的所有targetValue
                    var valueMapping = new Dictionary<string, HashSet<string>>();

                    // 遍历所有单元格
                    for (int i = 1; i <= selectedRange.Rows.Count; i++)
                    {
                        for (int j = 1; j <= selectedRange.Columns.Count; j++)
                        {
                            try
                            {
                                // 获取源单元格的值
                                var cell = selectedRange.Cells[i, j];
                                var selectedValue = cell.Value?.ToString()?.Trim() ?? "";

                                // 获取目标区域对应单元格的值
                                var targetCell = targetRange.Cells[i, j];
                                var targetValue = targetCell.Value?.ToString()?.Trim() ?? "";

                                // 添加到字典
                                if (!string.IsNullOrEmpty(selectedValue))
                                {
                                    if (!valueMapping.ContainsKey(selectedValue))
                                    {
                                        valueMapping[selectedValue] = new HashSet<string>();
                                    }
                                    valueMapping[selectedValue].Add(targetValue);
                                }
                            }
                            catch (Exception cellEx)
                            {
                                LogDisplay.RecordLine(
                                    $"处理单元格[{i},{j}]时出错: {cellEx.Message}"
                                );
                                PluginLog.Write($"[LTEData] 单元格异常 [{i},{j}]: {cellEx}");
                            }
                        }
                    }

                    // 构建输出字符串
                    var valueString = new StringBuilder();

                    foreach (var kvp in valueMapping)
                    {
                        string selectedValue = kvp.Key;
                        var targetValues = kvp.Value;

                        if (targetValues.Count == 1)
                        {
                            // 只有一个对应值
                            valueString.AppendLine(
                                $"{selectedValue}\t{mapIndex}\t{targetValues.First()}"
                            );
                        }
                        else
                        {
                            // 多个对应值，用逗号分隔
                            string combinedTargetValues = string.Join("\t", targetValues);
                            valueString.AppendLine(
                                $"{selectedValue}\t{mapIndex}\t{combinedTargetValues}"
                            );
                        }
                    }

                    // 复制到剪切板
                    if (valueString.Length > 0)
                    {
                        ClipboardHelper.SetTextSafe(valueString.ToString());
                    }
                    else
                    {
                        MessageBox.Show(
                            "没有有效数据可复制",
                            "提示",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Warning
                        );
                    }
                }
                catch (Exception ex)
                {
                    PluginLog.Write($"[LTEData] 复制剪切板失败: {ex}");
                    MessageBox.Show(
                        $"复制到剪切板失败: {ex.Message}",
                        "错误",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error
                    );
                }
            }
        );

    public static void FirstCopyFieldValue(CommandBarButton ctrl, ref bool cancelDefault) =>
        RunLteCommand(
            ctrl,
            ref cancelDefault,
            nameof(FirstCopyFieldValue),
            () => CopyFieldValueCore(isFirst: true)
        );

    public static void UpdateCopyFieldValue(CommandBarButton ctrl, ref bool cancelDefault) =>
        RunLteCommand(
            ctrl,
            ref cancelDefault,
            nameof(UpdateCopyFieldValue),
            () => CopyFieldValueCore(isFirst: false)
        );

    private static void CopyFieldValueCore(bool isFirst)
    {
        var sheetName = "LTE【地组】";
        var colIndexArray = PubMetToExcel.ReadExcelDataC(sheetName, 0, 0, 1, 1);
        double activtiyId = colIndexArray?[0, 0] is double d2 ? d2 : 0;

        object[,] copyFieldArray = FilterRepeatValue(
            ActivityDataMinIndex,
            ActivityDataMaxIndex,
            false,
            false
        );

        var fieldList = RequireListObject("LTE【地组】", "LTE【地组】");
        if (fieldList == null)
            return;

        var baseList = RequireListObject("LTE【基础】", "LTE【基础】");
        if (baseList == null)
            return;
        object[,] baseArray = GetBodyRange(baseList, "LTE【基础】");
        if (baseArray == null)
            return;
        if (baseList.HeaderRowRange?.Value2 is not object[,] baseTitleArray)
        {
            MessageBox.Show("LTE【基础】标题行读取失败");
            return;
        }

        var fieldGroupList = RequireListObject("#道具信息", "道具信息");
        if (fieldGroupList == null)
            return;
        object[,] fieldGroupArray = GetBodyRange(fieldGroupList, "道具信息");
        if (fieldGroupArray == null)
            return;

        var listObjectsDic = PubMetToExcel.GetExcelListObjects(
            WkPath,
            "#【A-LTE】数值大纲.xlsx",
            "#各类枚举"
        );
        object[,] fieldDataTypeArray = GetTableData(listObjectsDic, "#各类枚举", "地组类型");
        if (fieldDataTypeArray == null)
            return;
        object[,] dataTypeArray = GetTableData(listObjectsDic, "#各类枚举", "数据类型");
        if (dataTypeArray == null)
            return;

        var findRanklistObjectsDic = PubMetToExcel.GetExcelListObjects(
            WkPath,
            "#【A-LTE】数值大纲.xlsx",
            "#寻找优先级"
        );
        var findRankDataArray = GetTableData(findRanklistObjectsDic, "#寻找优先级", "寻找方案");
        if (findRankDataArray == null)
            return;

        var copyFiledData = FiledData(
            copyFieldArray,
            fieldDataTypeArray,
            baseArray,
            activtiyId,
            fieldGroupArray,
            baseTitleArray,
            findRankDataArray,
            dataTypeArray
        );
        copyFieldArray = copyFiledData.fieldArray;
        var errorTypeList = copyFiledData.errorTypeList;
        if (errorTypeList.Count != 0)
        {
            var errorTypeListOnly = new HashSet<string>(errorTypeList);
            MessageBox.Show($"地组数据中存在以下错误类型：{string.Join(",", errorTypeListOnly)}");
        }

        if (isFirst)
        {
            var rowMax = copyFieldArray.GetLength(0);
            PubMetToExcel.WriteExcelDataC(
                sheetName,
                1,
                10000,
                FieldDataStartCol,
                FieldDataEndCol,
                null
            );
            PubMetToExcel.WriteExcelDataC(
                sheetName,
                1,
                rowMax,
                FieldDataStartCol,
                FieldDataEndCol,
                copyFieldArray
            );
            fieldList.Resize(fieldList.Range.Resize[rowMax + 1, fieldList.Range.Columns.Count]);
            PubMetToExcel.WriteExcelDataC(
                sheetName,
                1,
                10000,
                FieldDataTagCol,
                FieldDataTagCol,
                null
            );
            object[,] writeArray = new object[rowMax, 1];
            for (int i = 0; i < rowMax; i++)
                writeArray[i, 0] = "+";
            PubMetToExcel.WriteExcelDataC(
                sheetName,
                1,
                rowMax,
                FieldDataTagCol,
                FieldDataTagCol,
                writeArray
            );
        }
        else
        {
            WriteDymaicData(
                copyFieldArray,
                fieldList,
                sheetName,
                FieldDataStartCol,
                FieldDataEndCol,
                FieldDataTagCol
            );
        }
    }

    //原始数据改造
    private static (object[,] fieldArray, List<string> errorTypeList) FiledData(
        object[,] copyFieldArray,
        object[,] filedDataTypeArray,
        object[,] baseArray,
        double activtiyId,
        object[,] fieldGroupArray,
        object[,] baseTitleArray,
        object[,] findRankDataArray,
        object[,] dataTypeArray
    )
    {
        var baseDic = PubMetToExcel.TwoDArrayToDictionaryFirstKey1(baseArray);
        var fieldDataTypeDic = PubMetToExcel.TwoDArrayToDictionaryFirstKey(filedDataTypeArray);
        var fieldGroupDic = PubMetToExcel.TwoDArrayToDictionaryFirstKey1(fieldGroupArray);
        var findRankDataDic = PubMetToExcel.TwoDArrayToDictionaryFirstKey(findRankDataArray);

        var baseTitleDic = PubMetToExcel.TwoDArrayToDictionaryFirstKey1(baseTitleArray);

        var dataTypeDic = PubMetToExcel.TwoDArrayToDictionaryFirstKey(dataTypeArray);

        var titleList = baseTitleDic["数据编号"];

        var fieldFieldArrayCount = copyFieldArray.GetLength(0);
        var fieldList = new List<List<string>>();

        var errorTypeList = new List<string>();

        var fieldIdList = new List<string>();
        for (int i = 1; i <= fieldFieldArrayCount; i++)
        {
            var fieldId = copyFieldArray[i, 1]?.ToString() ?? String.Empty;
            if (fieldId != string.Empty)
            {
                fieldIdList.Add(fieldId);
            }
        }

        for (int i = 1; i <= fieldFieldArrayCount; i++)
        {
            var fieldColDataList = new List<string>();

            var fieldId = copyFieldArray[i, 1]?.ToString() ?? String.Empty;

            if (fieldId == string.Empty)
            {
                break;
            }

            var matchFieldIdEnd = fieldId.Substring(fieldId.Length - 1, 1);
            var fieldCount = string.Empty;
            if (matchFieldIdEnd == "1")
            {
                var matchFieldId = fieldId.Substring(0, fieldId.Length - 2);
                var matchCount = fieldIdList.Count(id => id.StartsWith(matchFieldId));

                if (matchCount > 1)
                {
                    if (double.TryParse(fieldId, out double fieldIdDouble))
                    {
                        for (int j = 1; j < matchCount; j++)
                        {
                            fieldCount += (fieldIdDouble + j) + ",";
                        }
                    }
                }
            }
            if (fieldCount != string.Empty)
            {
                fieldCount = fieldCount.Substring(0, fieldCount.Length - 1);
            }

            var fieldDes = copyFieldArray[i, 2]?.ToString() ?? String.Empty;
            var fieldType = copyFieldArray[i, 3]?.ToString() ?? String.Empty;

            if (fieldType != string.Empty)
            {
                if (!fieldDataTypeDic.ContainsKey(fieldType))
                {
                    MessageBox.Show($"地组类型{fieldType}不存在");
                    return (null, null);
                }
            }

            var fieldConditonTarget = copyFieldArray[i, 8]?.ToString() ?? String.Empty;
            var fieldConditonTargetRank = copyFieldArray[i, 5]?.ToString() ?? String.Empty;
            var fieldConditonTargetType = copyFieldArray[i, 9]?.ToString() ?? String.Empty;

            var fieldCost = copyFieldArray[i, 11]?.ToString() ?? String.Empty;

            //改造数据
            string fieldConditon = string.Empty;
            string fieldFindId = string.Empty;

            string findLinks = String.Empty;

            if (fieldConditonTarget != String.Empty)
            {
                var fieldFix = FixFieldData(
                    fieldConditonTarget,
                    fieldConditonTargetRank,
                    fieldConditonTargetType,
                    baseDic
                );
                fieldConditon = fieldFix.fixData;
                fieldFindId = fieldFix.findData;
                var fieldConditonTargetId = fieldFix.fieldConditonTargetId;
                if (
                    !string.IsNullOrEmpty(fieldConditonTargetId)
                    && baseDic.ContainsKey(fieldConditonTargetId)
                )
                {
                    //目标寻找关系
                    var findTargetType = SafeGet(
                        baseDic,
                        fieldConditonTargetId,
                        titleList.IndexOf("寻找类型")
                    );
                    var findTargetDetailType = SafeGet(
                        baseDic,
                        fieldConditonTargetId,
                        titleList.IndexOf("寻找细类")
                    );

                    var findLinksGroup = FindLinks(
                        findTargetDetailType,
                        findTargetType,
                        fieldConditonTargetId,
                        baseDic,
                        out _,
                        fieldGroupDic,
                        titleList,
                        findRankDataDic,
                        dataTypeDic
                    );
                    findLinks = findLinksGroup.findLinks;
                    var findLinks31 = findLinksGroup.findLinks31;

                    var taskTargetMapName = SafeGet(
                        baseDic,
                        fieldConditonTargetId,
                        titleList.IndexOf("首次出现")
                    );
                    taskTargetMapName = MapPrefix(taskTargetMapName);
                    var match = _digitsRegex.Match(taskTargetMapName);
                    var taskTargetMapId = match.Success ? match.Value : "0";

                    if (double.TryParse(taskTargetMapId, out double taskTargetMapIdDouble))
                    {
                        taskTargetMapId = (taskTargetMapIdDouble + activtiyId).ToString(
                            CultureInfo.InvariantCulture
                        );
                    }
                    var fieldMapEntrance =
                        taskTargetMapId != "0"
                            ? FindLinkMapEntrance + taskTargetMapId + FindLinkEndNormal
                            : string.Empty;
                    findLinks = findLinks + findLinks31 + fieldMapEntrance;
                }
            }

            // 消耗寻找
            var fieldCostTarget = copyFieldArray[i, 10]?.ToString() ?? String.Empty;
            string fieldFindId2 =
                baseDic
                    .FirstOrDefault(kv =>
                        kv.Value.Count > BaseDicColName
                        && kv.Value[BaseDicColName] == fieldCostTarget
                    )
                    .Key
                ?? baseDic
                    .FirstOrDefault(kv =>
                        kv.Value.Count > BaseDicColOnlyName
                        && kv.Value[BaseDicColOnlyName] == fieldCostTarget
                    )
                    .Key;

            string findLinks2 = string.Empty;

            if (
                fieldFindId2 != null
                && fieldFindId2 != fieldFindId
                && fieldCostTarget != string.Empty
                && baseDic.ContainsKey(fieldFindId2)
            )
            {
                var findTarget2Type = SafeGet(baseDic, fieldFindId2, titleList.IndexOf("寻找类型"));
                var findTarget2DetailType = SafeGet(
                    baseDic,
                    fieldFindId2,
                    titleList.IndexOf("寻找细类")
                );

                var findLinks2Group = FindLinks(
                    findTarget2DetailType,
                    findTarget2Type,
                    fieldFindId2,
                    baseDic,
                    out _,
                    fieldGroupDic,
                    titleList,
                    findRankDataDic,
                    dataTypeDic
                );
                findLinks2 = findLinks2Group.findLinks;
                var findLinks231 = findLinks2Group.findLinks31;

                var taskTarget2MapName = baseDic[fieldFindId2][titleList.IndexOf("首次出现")];
                taskTarget2MapName = MapPrefix(taskTarget2MapName);
                var match2 = _digitsRegex.Match(taskTarget2MapName);
                var taskTarget2MapId = match2.Success ? match2.Value : "0";

                if (double.TryParse(taskTarget2MapId, out double taskTarget2MapIdDouble))
                {
                    taskTarget2MapId = (taskTarget2MapIdDouble + activtiyId).ToString(
                        CultureInfo.InvariantCulture
                    );
                }
                findLinks2 =
                    findLinks2
                    + findLinks231
                    + FindLinkMapEntrance
                    + taskTarget2MapId
                    + FindLinkEndNormal;
            }
            else
            {
                fieldFindId2 = string.Empty;
            }

            if (fieldId != string.Empty)
            {
                fieldColDataList.Add(fieldId);
                fieldColDataList.Add(fieldType);
                fieldColDataList.Add(fieldDes);
                fieldColDataList.Add(fieldConditon);
                fieldColDataList.Add(fieldCost);
                fieldColDataList.Add(fieldFindId);
                fieldColDataList.Add(findLinks);
                fieldColDataList.Add(fieldFindId2);
                fieldColDataList.Add(findLinks2);
                fieldColDataList.Add(fieldCount);
            }

            if (fieldColDataList.Count != 0)
            {
                fieldList.Add(fieldColDataList);
            }
        }
        var fieldArray = PubMetToExcel.ConvertListToArray(fieldList);
        return (fieldArray, errorTypeList);
    }

    internal static (string fixData, string findData, string fieldConditonTargetId) FixFieldData(
        string fieldConditonTarget,
        string fieldConditonTargetRank,
        string fieldConditonTargetType,
        Dictionary<string, List<string>> baseDic
    )
    {
        var fixData = string.Empty;
        var findData = string.Empty;
        var fixIcon = string.Empty;

        var fieldConditonTargetId =
            baseDic
                .FirstOrDefault(kv =>
                    kv.Value.Count > BaseDicColName
                    && kv.Value[BaseDicColName] == fieldConditonTarget
                )
                .Key
            ?? baseDic
                .FirstOrDefault(kv =>
                    kv.Value.Count > BaseDicColOnlyName
                    && kv.Value[BaseDicColOnlyName] == fieldConditonTarget
                )
                .Key;

        if (fieldConditonTargetId == null)
        {
            MessageBox.Show($"{fieldConditonTarget}:找不到ID，检查【基础】表");
            return (string.Empty, string.Empty, string.Empty);
        }

        var fieldConditonTargetName = baseDic[fieldConditonTargetId][BaseDicColPackage];
        var fieldConditonTargetLast = baseDic
            .LastOrDefault(kv =>
                kv.Value.Count > BaseDicColPackage
                && kv.Value[BaseDicColPackage] == fieldConditonTargetName
            )
            .Key;

        var fieldConditonTargetPic = fieldConditonTargetId.Substring(0, 8) + "00";

        if (fieldConditonTargetRank != string.Empty || fieldConditonTarget != String.Empty)
        {
            if (double.TryParse(fieldConditonTargetRank, out double fieldConditonTargetRankDouble))
            {
                if (double.TryParse(fieldConditonTargetId, out double fieldConditonTargetIdDouble))
                {
                    fixIcon = Convert.ToString(
                        fieldConditonTargetIdDouble + fieldConditonTargetRankDouble,
                        CultureInfo.InvariantCulture
                    );
                }
            }

            if (fieldConditonTargetType.Contains("地标"))
            {
                fixData = $"[[14,{fieldConditonTargetId},{fieldConditonTargetRank},{fixIcon}]]";
                findData = fieldConditonTargetId;
            }
            else if (fieldConditonTargetType.Contains("链"))
            {
                fixData = $"[[7,{fieldConditonTargetId},{fieldConditonTargetPic}]]";
            }
            else if (fieldConditonTargetType.StartsWith("修"))
            {
                fixData = $"[[8,{fieldConditonTargetId},{fieldConditonTargetLast}]]";
            }
            else if (fieldConditonTargetType.StartsWith("兑-篝火"))
            {
                fixData = $"[[12,{fieldConditonTargetId},-1]]";
            }
            else
            {
                fixData = $"[[7,{fieldConditonTargetId}]]";
                findData = fieldConditonTargetId;
            }
        }
        return (fixData, findData, fieldConditonTargetId);
    }
}
