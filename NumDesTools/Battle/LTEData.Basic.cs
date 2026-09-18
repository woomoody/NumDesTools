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
    //去重复制
    public static void FilterRepeatValueCopy(CommandBarButton ctrl, ref bool cancelDefault) =>
        RunLteCommand(
            ctrl,
            ref cancelDefault,
            nameof(FilterRepeatValueCopy),
            () =>
            {
                var mergedArray = FilterRepeatValue("", "", true);
                PubMetToExcel.CopyArrayToClipboard(mergedArray);
            }
        );

    //首次写入数据（指定范围内数据去重）
    public static void FirstCopyValue(CommandBarButton ctrl, ref bool cancelDefault) =>
        RunLteCommand(
            ctrl,
            ref cancelDefault,
            nameof(FirstCopyValue),
            () =>
            {
                object[,] copyArray = FilterRepeatValue(ActivityDataMinIndex, ActivityDataMaxIndex);
                object[,] copyTilteArray = ColTitleValue(
                    ActivityDataMinIndex,
                    ActivityDataMaxIndex
                );

                var baseList = RequireListObject("LTE【基础】", "LTE【基础】");
                if (baseList == null)
                    return;
                var findList = RequireListObject("LTE【寻找】", "LTE【寻找】");
                if (findList == null)
                    return;
                //基础数据修改依赖数据
                var listObjectsDic = PubMetToExcel.GetExcelListObjects(
                    WkPath,
                    "#【A-LTE】数值大纲.xlsx",
                    "#各类枚举"
                );
                var dataTypeArray = GetTableData(listObjectsDic, "#各类枚举", "数据类型");
                if (dataTypeArray == null)
                    return;

                //基础数据整理
                var copyData = BaseData(copyArray, dataTypeArray, copyTilteArray);
                copyArray = copyData.fixArray;
                copyTilteArray = copyData.fixTitleArray;
                var colCount = copyTilteArray.Length;
                var errorTypeList = copyData.errorTypeList;

                if (errorTypeList.Count != 0)
                {
                    var emptyKeyErrors = errorTypeList.Where(e => e.StartsWith('[')).ToList();
                    var unknownTypeErrors = errorTypeList.Where(e => !e.StartsWith('[')).ToList();
                    var sb = new StringBuilder("基础数据存在以下问题，请修复后重试：\n");
                    if (emptyKeyErrors.Count > 0)
                        sb.AppendLine(
                            $"\n【类型字段为空】共 {emptyKeyErrors.Count} 行：\n"
                                + string.Join("\n", emptyKeyErrors)
                        );
                    if (unknownTypeErrors.Count > 0)
                    {
                        var unknownOnly = new HashSet<string>(unknownTypeErrors);
                        sb.AppendLine($"\n【类型不在枚举中】{string.Join(", ", unknownOnly)}");
                    }
                    MessageBox.Show(sb.ToString());
                    return;
                }
                ////基础List数据清理
                ////baseList.DataBodyRange.ClearContents();
                ////基础List行数刷新
                ////int newRowCount = copyArray.GetLength(0);
                ////baseList.Resize(baseList.Range.Resize[newRowCount + 1, baseList.Range.Columns.Count]);
                ////baseList.DataBodyRange.Value2 = copyArray;

                ////基础标记数据删除
                ////var sheet = Wk.Worksheets["LTE【基础】"];
                ////var oldTagRange = sheet.Range["A2:A10000"];
                ////oldTagRange.Value2 = null;
                ////基础标记数据写入
                ////var tagRange = sheet.Range[sheet.Cells[2, 1], sheet.Cells[copyArray.GetLength(0) + 1, 1]];
                ////tagRange.Value2 = "+";

                //非Com写入数据,索引从0开始,效率确实更高,读取还是ListObject更方便
                var sheetName = "LTE【基础】";
                var rowMax = copyArray.GetLength(0);

                PubMetToExcel.WriteExcelDataC(
                    sheetName,
                    1,
                    ClearToLastRow,
                    BaseDataStartCol,
                    colCount,
                    null
                );
                PubMetToExcel.WriteExcelDataC(
                    sheetName,
                    1,
                    rowMax,
                    BaseDataStartCol,
                    colCount,
                    copyArray
                );

                PubMetToExcel.WriteExcelDataC(sheetName, 0, 0, BaseDataStartCol, colCount, null);
                PubMetToExcel.WriteExcelDataC(
                    sheetName,
                    0,
                    0,
                    BaseDataStartCol,
                    colCount,
                    copyTilteArray
                );

                baseList.Resize(baseList.Range.Resize[rowMax + 1, baseList.Range.Columns.Count]);

                PubMetToExcel.WriteExcelDataC(
                    sheetName,
                    1,
                    ClearToLastRow,
                    BaseDataTagCol,
                    BaseDataTagCol,
                    null
                );
                object[,] writeArray = new object[rowMax, 1];
                for (int i = 0; i < rowMax; i++)
                    writeArray[i, 0] = "+";
                PubMetToExcel.WriteExcelDataC(
                    sheetName,
                    1,
                    rowMax,
                    BaseDataTagCol,
                    BaseDataTagCol,
                    writeArray
                );

                var fieldGroupList = RequireListObject("#道具信息", "道具信息");
                if (fieldGroupList == null)
                    return;
                object[,] fieldGroupArray = GetBodyRange(fieldGroupList, "道具信息");
                if (fieldGroupArray == null)
                    return;

                // 寻找优先级数据
                var findRanklistObjectsDic = PubMetToExcel.GetExcelListObjects(
                    WkPath,
                    "#【A-LTE】数值大纲.xlsx",
                    "#寻找优先级"
                );
                var findRankDataArray = GetTableData(
                    findRanklistObjectsDic,
                    "#寻找优先级",
                    "寻找方案"
                );
                if (findRankDataArray == null)
                    return;

                // 设计表 B1 = 活动编号 × 10000；寻找关系地图 id 基数 = 活动编号 × 100，故 ÷100。
                // 不能读 LTE【任务】B1——生成寻找数据时任务表未必已创建新数据
                var baseActivityIdArray = PubMetToExcel.ReadExcelDataC("LTE【设计】", 0, 0, 1, 1);
                double baseActivityId = baseActivityIdArray?[0, 0] is double d ? d / 100d : 0;

                //寻找数据整理
                var findArray = FindData(
                    copyArray,
                    dataTypeArray,
                    fieldGroupArray,
                    copyTilteArray,
                    findRankDataArray,
                    baseActivityId
                );
                var sheetFindName = "LTE【寻找】";
                var rowFindMax = findArray.GetLength(0);

                PubMetToExcel.WriteExcelDataC(
                    sheetFindName,
                    1,
                    ClearToLastRow,
                    FindDataStartCol,
                    FindDataEndCol,
                    null
                );
                PubMetToExcel.WriteExcelDataC(
                    sheetFindName,
                    1,
                    rowFindMax,
                    FindDataStartCol,
                    FindDataEndCol,
                    findArray
                );

                findList.Resize(
                    findList.Range.Resize[rowFindMax + 1, findList.Range.Columns.Count]
                );

                object[,] writeFindArray = new object[rowFindMax, 1];
                for (int i = 0; i < rowFindMax; i++)
                    writeFindArray[i, 0] = "+";
                PubMetToExcel.WriteExcelDataC(
                    sheetFindName,
                    1,
                    ClearToLastRow,
                    FindDataTagCol,
                    FindDataTagCol,
                    null
                );
                PubMetToExcel.WriteExcelDataC(
                    sheetFindName,
                    1,
                    rowFindMax,
                    FindDataTagCol,
                    FindDataTagCol,
                    writeFindArray
                );
            }
        );

    //更新写入数据（指定范围内数据去重），比对数据，更新数据状态
    public static void UpdateCopyValue(CommandBarButton ctrl, ref bool cancelDefault) =>
        RunLteCommand(
            ctrl,
            ref cancelDefault,
            nameof(UpdateCopyValue),
            () =>
            {
                object[,] copyArray = FilterRepeatValue(ActivityDataMinIndex, ActivityDataMaxIndex);
                object[,] copyTitleArray = ColTitleValue(
                    ActivityDataMinIndex,
                    ActivityDataMaxIndex
                );

                var list = RequireListObject("LTE【基础】", "LTE【基础】");
                if (list == null)
                    return;
                var findList = RequireListObject("LTE【寻找】", "LTE【寻找】");
                if (findList == null)
                    return;

                //基础数据修改依赖数据
                var listObjectsDic = PubMetToExcel.GetExcelListObjects(
                    WkPath,
                    "#【A-LTE】数值大纲.xlsx",
                    "#各类枚举"
                );
                var dataTypeArray = GetTableData(listObjectsDic, "#各类枚举", "数据类型");
                if (dataTypeArray == null)
                    return;

                //基础数据整理
                var copyData = BaseData(copyArray, dataTypeArray, copyTitleArray);
                copyArray = copyData.fixArray;
                copyTitleArray = copyData.fixTitleArray;
                var colCount = copyTitleArray.Length;
                var errorTypeList = copyData.errorTypeList;

                if (errorTypeList.Count != 0)
                {
                    var emptyKeyErrors = errorTypeList.Where(e => e.StartsWith('[')).ToList();
                    var unknownTypeErrors = errorTypeList.Where(e => !e.StartsWith('[')).ToList();
                    var sb = new StringBuilder("基础数据存在以下问题，请修复后重试：\n");
                    if (emptyKeyErrors.Count > 0)
                        sb.AppendLine(
                            $"\n【类型字段为空】共 {emptyKeyErrors.Count} 行：\n"
                                + string.Join("\n", emptyKeyErrors)
                        );
                    if (unknownTypeErrors.Count > 0)
                    {
                        var unknownOnly = new HashSet<string>(unknownTypeErrors);
                        sb.AppendLine($"\n【类型不在枚举中】{string.Join(", ", unknownOnly)}");
                    }
                    MessageBox.Show(sb.ToString());
                    return;
                }

                WriteDymaicData(copyArray, list, "LTE【基础】", 1, colCount);

                PubMetToExcel.WriteExcelDataC(
                    "LTE【基础】",
                    0,
                    0,
                    BaseDataStartCol,
                    colCount,
                    null
                );
                PubMetToExcel.WriteExcelDataC(
                    "LTE【基础】",
                    0,
                    0,
                    BaseDataStartCol,
                    colCount,
                    copyTitleArray
                );

                var fieldGroupList = RequireListObject("#道具信息", "道具信息");
                if (fieldGroupList == null)
                    return;
                object[,] fieldGroupArray = GetBodyRange(fieldGroupList, "道具信息");
                if (fieldGroupArray == null)
                    return;

                // 寻找优先级数据
                var findRanklistObjectsDic = PubMetToExcel.GetExcelListObjects(
                    WkPath,
                    "#【A-LTE】数值大纲.xlsx",
                    "#寻找优先级"
                );
                var findRankDataArray = GetTableData(
                    findRanklistObjectsDic,
                    "#寻找优先级",
                    "寻找方案"
                );
                if (findRankDataArray == null)
                    return;

                //寻找数据整理
                var baseActivityIdArray2 = PubMetToExcel.ReadExcelDataC("LTE【设计】", 0, 0, 1, 1);
                double baseActivityId2 = baseActivityIdArray2?[0, 0] is double d2 ? d2 / 100d : 0;
                var findArray = FindData(
                    copyArray,
                    dataTypeArray,
                    fieldGroupArray,
                    copyTitleArray,
                    findRankDataArray,
                    baseActivityId2
                );
                WriteDymaicData(findArray, findList, "LTE【寻找】", 1, 9);
            }
        );

    // "图1-1" → "图1"；null 或无 "-" 时安全返回空字符串
    private static string MapPrefix(string val) =>
        string.IsNullOrEmpty(val) ? string.Empty : val.Split('-')[0];

    // baseDic[id][col]；id 不存在或列不足时返回空字符串而非崩溃
    private static string SafeGet(Dictionary<string, List<string>> dic, string id, int col)
    {
        if (id == null || !dic.TryGetValue(id, out var row) || col >= row.Count)
            return string.Empty;
        return row[col] ?? string.Empty;
    }

    // 从 GetExcelListObjects 字典里取指定 key；为 null 或 key 不存在时弹提示并返回 null
    private static object[,] GetTableData(
        Dictionary<string, object[,]> dic,
        string dicName,
        string key
    )
    {
        if (dic == null)
        {
            MessageBox.Show($"找不到数据表「{dicName}」，请确认文件已打开");
            return null;
        }
        if (!dic.TryGetValue(key, out var arr) || arr == null)
        {
            MessageBox.Show($"「{dicName}」中找不到名称为「{key}」的列表，请确认表名正确");
            return null;
        }
        return arr;
    }

    // 读 ListObject 数据区；DataBodyRange 为空时弹提示并返回 null
    private static object[,] GetBodyRange(ListObject list, string listDesc)
    {
        var range = list.DataBodyRange;
        if (range == null)
        {
            MessageBox.Show($"「{listDesc}」数据区为空，请先确认表中有数据行");
            return null;
        }
        if (range.Value2 is not object[,] val)
        {
            MessageBox.Show($"「{listDesc}」数据区读取失败（Value2 为空）");
            return null;
        }
        return val;
    }

    private static void WriteDymaicData(
        object[,] copyArray,
        ListObject list,
        string sheetName,
        int firstCol,
        int lastCol,
        int tagCol = 0
    )
    {
        //基础List数据清理
        object[,] oldListData = GetBodyRange(list, sheetName) ?? new object[0, 0];
        //基础数据和基础List数据对比
        var copyDic = PubMetToExcel.TwoDArrayToDictionaryFirstKey(copyArray);
        var oldListDic = PubMetToExcel.TwoDArrayToDictionaryFirstKey1(oldListData);

        var tagDataGroup = TagData(copyDic, oldListDic);
        //基础数据对比后写入List
        object[,] data = PubMetToExcel.ConvertListToArray(tagDataGroup.Item1);

        var listRowCount = copyDic.Keys.Count;
        PubMetToExcel.WriteExcelDataC(sheetName, 1, listRowCount, firstCol, lastCol, null);
        int newRowCount = data.GetLength(0);
        PubMetToExcel.WriteExcelDataC(sheetName, 1, newRowCount, firstCol, lastCol, data);
        //整理原List大小
        list.Resize(list.Range.Resize[newRowCount + 1, list.Range.Columns.Count]);

        //基础数据对比标识写入Range
        PubMetToExcel.WriteExcelDataC(sheetName, 1, listRowCount, tagCol, tagCol, null);
        object[,] tagData = PubMetToExcel.ConvertList1ToArray(tagDataGroup.Item2);
        int tagRowCount = tagDataGroup.Item2.Count;
        PubMetToExcel.WriteExcelDataC(sheetName, 1, tagRowCount, tagCol, tagCol, tagData);
    }

    private static Tuple<List<List<string>>, List<string>> TagData(
        Dictionary<string, List<string>> copyDic,
        Dictionary<string, List<string>> oldListDic
    )
    {
        // 分类处理
        var added = new List<List<string>>();
        var deleted = new List<List<string>>();
        var modified = new List<List<string>>();
        var unchanged = new List<List<string>>();

        var addedTag = new List<string>();
        var deletedTag = new List<string>();
        var modifiedTag = new List<string>();
        var unchangedTag = new List<string>();

        // 新增项
        foreach (var key in copyDic.Keys.Where(k => !oldListDic.ContainsKey(k)))
        {
            added.Add(copyDic[key]);
            addedTag.Add("+");
        }
        // 删除项
        foreach (var key in oldListDic.Keys.Where(k => !copyDic.ContainsKey(k)))
        {
            deleted.Add(oldListDic[key]);
            deletedTag.Add("-");
        }
        // 修改/不变项
        foreach (var key in copyDic.Keys.Intersect(oldListDic.Keys))
        {
            var rowNew = copyDic[key];
            var rowOld = oldListDic[key];
            bool isModified = false;

            // 从第二列开始比较
            for (int i = 1; i < rowNew.Count; i++)
            {
                var newValue = rowNew[i];
                var oldValue = rowOld[i];
                if (newValue == null)
                {
                    newValue = "";
                }
                if (oldValue == null)
                {
                    oldValue = "";
                }

                if (newValue != oldValue)
                {
                    isModified = true;
                    break;
                }
            }

            if (isModified)
            {
                modified.Add(rowNew);
                modifiedTag.Add("*");
            }
            else
            {
                unchanged.Add(rowNew);
                unchangedTag.Add("#");
            }
        }
        //合并数据转数组
        List<List<string>> dataList = added
            .Concat(deleted)
            .Concat(modified)
            .Concat(unchanged)
            .ToList();
        List<string> tagList = addedTag
            .Concat(deletedTag)
            .Concat(modifiedTag)
            .Concat(unchangedTag)
            .ToList();
        return Tuple.Create(dataList, tagList);
    }

    //指定列范围的数据去重
    private static object[,] FilterRepeatValue(
        string min,
        string max,
        bool isSelect = false,
        bool isFilter = true
    )
    {
        var excel = AppServices.App;

        var sheet = excel.ActiveSheet as Worksheet;

        var usedRange = sheet?.UsedRange;
        Debug.Assert(usedRange != null, nameof(usedRange) + " != null");
        // ReSharper disable once PossibleNullReferenceException
        var usedMaxRow = usedRange.Rows.Count;

        Range copyRange;
        if (!isSelect)
        {
            /*
                        if (false)
                        {
                            MessageBox.Show("未找到表");
                            return null;
                        }
            */
            // ReSharper disable once PossibleNullReferenceException
            var copyColMin = sheet.Range[min].Value2;
            var copyColMax = sheet.Range[max].Value2;
            copyRange = sheet.Range[
                sheet.Cells[3, copyColMin],
                sheet.Cells[usedMaxRow + 10, copyColMax]
            ];
        }
        else
        {
            copyRange = excel.Selection;
        }
        if (copyRange == null)
        {
            // 如果没有选择任何内容，直接返回
            return null;
        }

        object[,] mergedArray;
        int index = 0;
        int baseIndex = 0;

        if (copyRange.Areas.Count > 1)
        {
            object[] areas = new object[copyRange.Areas.Count];

            // 获取每个区域的数据
            for (int i = 1; i <= copyRange.Areas.Count; i++)
            {
                areas[i - 1] = copyRange.Areas[i].Value2;
            }

            // 按列合并
            mergedArray = PubMetToExcel.MergeRanges(areas, false);
        }
        else
        {
            mergedArray = copyRange.Value2;
            index = 1;
            baseIndex = 1;
        }

        //去重
        if (isFilter)
        {
            mergedArray = PubMetToExcel.CleanRepeatValue(mergedArray, index, false, baseIndex);
        }
        return mergedArray;
    }

    //指定列范围的数据[字段名]
    private static object[,] ColTitleValue(string min, string max)
    {
        var excel = AppServices.App;

        var sheet = excel.ActiveSheet as Worksheet;

        if (sheet is not null)
        {
            var copyColMin = sheet.Range[min].Value2;
            var copyColMax = sheet.Range[max].Value2;

            Range colTitleRange = sheet.Range[
                sheet.Cells[2, copyColMin],
                sheet.Cells[2, copyColMax]
            ];
            object[,] colTitleArray = colTitleRange.Value2;

            return colTitleArray;
        }
        return null;
    }

    //原始数据改造
    private static (
        object[,] fixArray,
        List<string> errorTypeList,
        object[,] fixTitleArray
    ) BaseData(object[,] baseArray, object[,] dataTypeArray, object[,] baseTilteArray)
    {
        var baseDic = PubMetToExcel.TwoDArrayToDictionaryFirstKey(baseArray);
        var dataTypeDic = PubMetToExcel.TwoDArrayToDictionaryFirstKey(dataTypeArray);
        var baseTitleDic = PubMetToExcel.TwoDArrayToDictionaryFirstKey1(baseTilteArray);

        baseTitleDic["数据编号"].Add("寻找类型");
        baseTitleDic["数据编号"].Add("寻找细类");
        baseTitleDic["数据编号"].Add("链长");
        baseTitleDic["数据编号"].Add("五合提示");
        baseTitleDic["数据编号"].Add("消耗ID组");
        baseTitleDic["数据编号"].Add("产出ID组");
        baseTitleDic["数据编号"].Add("消耗量组");
        baseTitleDic["数据编号"].Add("产出量组");
        baseTitleDic["数据编号"].Add("转化ID组");

        var errorTypeList = new List<string>();

        foreach (var baseList in baseDic)
        {
            var key = baseList.Key;
            if (string.IsNullOrEmpty(key))
                continue;

            PluginLog.Write($"[LteData][BaseData] 数据编号：{key}");

            // 资源编号和图片编号
            string prefabId = baseDic[key][BaseDicColPrefabId];
            if (string.IsNullOrEmpty(prefabId))
            {
                baseDic[key][BaseDicColPrefabId] = key;
            }
            string iconId = baseDic[key][BaseDicColIconId];
            if (string.IsNullOrEmpty(iconId))
            {
                baseDic[key][BaseDicColIconId] = key;
            }

            //寻找类型、寻找细类
            string findType;
            string findDetailType;

            string itemType = baseDic[key][BaseDicColType];

            if (string.IsNullOrEmpty(itemType))
            {
                errorTypeList.Add($"[{key}] 类型字段为空");
                continue;
            }

            //判断类型是否存在
            if (dataTypeDic.ContainsKey(itemType))
            {
                findType = dataTypeDic[itemType][2];
                findDetailType = dataTypeDic[itemType][3];
            }
            else
            {
                errorTypeList.Add(itemType);
                continue;
            }
            baseDic[key].Add(findType);
            baseDic[key].Add(findDetailType);

            //链长
            string linkMax = string.Empty;
            string currentName = SafeGet(baseDic, key, BaseDicColPackage);
            int countCurrent = baseDic
                .Values.Where(list => list.Count > BaseDicColPackage)
                .Count(list => list[BaseDicColPackage] == currentName);

            if (itemType.Contains("链"))
            {
                if (countCurrent > 1)
                {
                    linkMax = countCurrent.ToString();
                }
            }
            baseDic[key].Add(linkMax);

            //五合提示
            string fiveMergeTip = string.Empty;
            string rank = SafeGet(baseDic, key, BaseDicColLevel);

            if (int.TryParse(rank, out int rankNum))
            {
                if (rankNum >= 6 && rankNum < countCurrent)
                {
                    fiveMergeTip = "35";
                }
            }
            baseDic[key].Add(fiveMergeTip);

            //消耗ID组、产出ID组、消耗量组、产出量组

            var consumeIdList = new List<string>();
            var productIdList = new List<string>();
            var consumeCountList = new List<string>();
            var productCountList = new List<string>();

            var idNameList = new List<int> { 11, 13, 15, 17, 19, 21, 23, 25 };
            var countNumList = new List<int> { 12, 14, 16, 18, 20, 22, 24, 26 };

            string firstPos = SafeGet(baseDic, key, BaseDicColFirstMap);
            var firstPosPre = MapPrefix(firstPos);

            int onlyNum = BaseDicColOnlyName;
            int num = BaseDicColName;

            int countNum = 0;
            foreach (var idName in idNameList)
            {
                if (baseDic[key][idName] != null)
                {
                    var name = baseDic[key][idName];
                    if (name != string.Empty)
                    {
                        //先在唯一ID中查找
                        string matchId = baseDic
                            .FirstOrDefault(kv =>
                                kv.Value.Count > onlyNum && kv.Value[onlyNum] == firstPosPre + name
                            )
                            .Key;
                        if (matchId == null)
                        {
                            //先在唯一ID中查找 name
                            matchId = baseDic
                                .FirstOrDefault(kv =>
                                    kv.Value.Count > onlyNum && kv.Value[onlyNum] == name
                                )
                                .Key;
                        }
                        if (matchId == null)
                        {
                            //后在ID中查找
                            matchId = baseDic
                                .FirstOrDefault(kv => kv.Value.Count > num && kv.Value[num] == name)
                                .Key;
                        }
                        if (matchId != null)
                        {
                            if (countNum < 4)
                            {
                                consumeIdList.Add(matchId);
                                consumeCountList.Add(baseDic[key][countNumList[countNum]]);
                            }
                            else
                            {
                                productIdList.Add(matchId);
                                productCountList.Add(baseDic[key][countNumList[countNum]]);
                            }
                        }
                    }
                }
                countNum++;
            }

            //如果没有消耗ID组则尝试查找谁消耗该ID(只针对确定需要寻找的物品）
            //用来建立道具关系,此时组成的消耗组，只是为了建立寻找关系

            if (consumeIdList.Count == 0)
            {
                // 该ID的类型是否需要寻找（针对修复物）
                var isFind = dataTypeDic[itemType][4];
                if (isFind == "1" && itemType.Contains("修"))
                {
                    // 该ID的代号和唯一代号
                    var orginNum = baseDic[key][num];
                    var orginOnlyNum = baseDic[key][onlyNum];
                    string matchId = baseDic
                        .FirstOrDefault(kv =>
                            kv.Value.Count > 17
                            && MapPrefix(kv.Value[BaseDicColFirstMap]) + kv.Value[11]
                                == orginOnlyNum
                        )
                        .Key;
                    if (matchId == null)
                    {
                        matchId = baseDic
                            .FirstOrDefault(kv =>
                                kv.Value.Count > 17
                                && MapPrefix(kv.Value[BaseDicColFirstMap]) + kv.Value[13]
                                    == orginOnlyNum
                            )
                            .Key;
                    }
                    if (matchId == null)
                    {
                        matchId = baseDic
                            .FirstOrDefault(kv =>
                                kv.Value.Count > 17
                                && MapPrefix(kv.Value[BaseDicColFirstMap]) + kv.Value[15]
                                    == orginOnlyNum
                            )
                            .Key;
                    }
                    if (matchId == null)
                    {
                        matchId = baseDic
                            .FirstOrDefault(kv =>
                                kv.Value.Count > 17
                                && MapPrefix(kv.Value[BaseDicColFirstMap]) + kv.Value[17]
                                    == orginOnlyNum
                            )
                            .Key;
                    }
                    //唯一代号找不到尝试寻找代号
                    if (matchId == null)
                    {
                        matchId = baseDic
                            .FirstOrDefault(kv => kv.Value.Count > 11 && kv.Value[11] == orginNum)
                            .Key;
                    }
                    if (matchId != null)
                    {
                        consumeIdList.Add(matchId);
                        consumeCountList.Add("1");
                    }
                }
            }

            var consumeIdGroup = string.Join("#", consumeIdList);
            var productIdGroup = string.Join("#", productIdList);
            var consumeCountGroup = string.Join("#", consumeCountList);
            var productCountGroup = string.Join("#", productCountList);

            baseDic[key].Add(consumeIdGroup);
            baseDic[key].Add(productIdGroup);
            baseDic[key].Add(consumeCountGroup);
            baseDic[key].Add(productCountGroup);

            // 转换组
            var spawnIndex = 27;
            var spawnName = SafeGet(baseDic, key, spawnIndex);

            //先在唯一ID中查找
            var spawnMatchId = string.Empty;

            if (!string.IsNullOrEmpty(spawnName))
            {
                spawnMatchId = baseDic
                    .FirstOrDefault(kv =>
                        kv.Value.Count > onlyNum && kv.Value[onlyNum] == firstPosPre + spawnName
                    )
                    .Key;
                if (spawnMatchId == null)
                {
                    //先在唯一ID中查找 name
                    spawnMatchId = baseDic
                        .FirstOrDefault(kv =>
                            kv.Value.Count > onlyNum && kv.Value[onlyNum] == spawnName
                        )
                        .Key;
                }
                if (spawnMatchId == null)
                {
                    //后在ID中查找
                    spawnMatchId = baseDic
                        .FirstOrDefault(kv => kv.Value.Count > num && kv.Value[num] == spawnName)
                        .Key;
                }
            }

            baseDic[key].Add(spawnMatchId);
        }
        var fixArray = PubMetToExcel.DictionaryTo2DArray(
            baseDic,
            baseDic.Count,
            baseDic[baseDic.Keys.First()].Count
        );

        var fixTitleArray = PubMetToExcel.DictionaryTo2DArray(
            baseTitleDic,
            baseTitleDic.Count,
            baseTitleDic[baseTitleDic.Keys.First()].Count
        );
        return (fixArray, errorTypeList, fixTitleArray);
    }
}
