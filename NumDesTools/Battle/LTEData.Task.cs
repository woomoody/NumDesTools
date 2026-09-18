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

    public static void FirstCopyTaskValue(CommandBarButton ctrl, ref bool cancelDefault) =>
        RunLteCommand(
            ctrl,
            ref cancelDefault,
            nameof(FirstCopyTaskValue),
            () => CopyTaskValueCore(isFirst: true)
        );

    public static void UpdateCopyTaskValue(CommandBarButton ctrl, ref bool cancelDefault) =>
        RunLteCommand(
            ctrl,
            ref cancelDefault,
            nameof(UpdateCopyTaskValue),
            () => CopyTaskValueCore(isFirst: false)
        );

    private static void CopyTaskValueCore(bool isFirst)
    {
        var sheetName = "LTE【任务】";
        var colIndexArray = PubMetToExcel.ReadExcelDataC(sheetName, 0, 0, 1, 1);
        double activtiyId = colIndexArray?[0, 0] is double d1 ? d1 : 0;

        object[,] copyTaskArray = FilterRepeatValue(
            ActivityDataMinIndex,
            ActivityDataMaxIndex,
            false,
            false
        );

        var taskList = RequireListObject("LTE【任务】", "LTE【任务】");
        if (taskList == null)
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
        object[,] taskDataTypeArray = GetTableData(listObjectsDic, "#各类枚举", "任务类型");
        if (taskDataTypeArray == null)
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

        var copyTaskData = TaskData(
            copyTaskArray,
            taskDataTypeArray,
            baseArray,
            activtiyId,
            fieldGroupArray,
            baseTitleArray,
            findRankDataArray,
            dataTypeArray
        );
        copyTaskArray = copyTaskData.taskArray;
        var errorTypeList = copyTaskData.errorTypeList;
        if (errorTypeList.Count != 0)
        {
            var errorTypeListOnly = new HashSet<string>(errorTypeList);
            MessageBox.Show($"任务数据中存在以下错误类型：{string.Join(",", errorTypeListOnly)}");
        }

        if (isFirst)
        {
            var rowMax = copyTaskArray.GetLength(0);
            PubMetToExcel.WriteExcelDataC(
                sheetName,
                1,
                10000,
                TaskDataStartCol,
                TaskDataEndCol,
                null
            );
            PubMetToExcel.WriteExcelDataC(
                sheetName,
                1,
                rowMax,
                TaskDataStartCol,
                TaskDataEndCol,
                copyTaskArray
            );
            object[,] newTitleArray = PubMetToExcel.ConvertList1ToArrayRow(_taskTitleArray);
            PubMetToExcel.WriteExcelDataC(
                sheetName,
                0,
                0,
                TaskDataStartCol,
                TaskDataEndCol,
                newTitleArray
            );
            taskList.Resize(taskList.Range.Resize[rowMax + 1, taskList.Range.Columns.Count]);
            PubMetToExcel.WriteExcelDataC(
                sheetName,
                1,
                10000,
                TaskDataTagCol,
                TaskDataTagCol,
                null
            );
            object[,] writeArray = new object[rowMax, 1];
            for (int i = 0; i < rowMax; i++)
                writeArray[i, 0] = "+";
            PubMetToExcel.WriteExcelDataC(
                sheetName,
                1,
                rowMax,
                TaskDataTagCol,
                TaskDataTagCol,
                writeArray
            );
        }
        else
        {
            WriteDymaicData(
                copyTaskArray,
                taskList,
                sheetName,
                TaskDataStartCol,
                TaskDataEndCol,
                TaskDataTagCol
            );
        }
    }

    private static bool CheckLandmarkIdExists(
        Dictionary<string, List<string>> baseDic,
        string id,
        string rank
    )
    {
        if (baseDic.ContainsKey(id))
            return true;
        var sourceId = Convert.ToDouble(id) + Convert.ToDouble(rank) - 1;
        MessageBox.Show($"{sourceId}物品的级别标错了");
        return false;
    }

    //原始数据改造
    private static (object[,] taskArray, List<string> errorTypeList) TaskData(
        object[,] copyTaskArray,
        object[,] taskDataTypeArray,
        object[,] baseArray,
        double activtiyId,
        object[,] fieldGroupArray,
        object[,] baseTitleArray,
        object[,] findRankDataArray,
        object[,] dataTypeArray
    )
    {
        var baseDic = PubMetToExcel.TwoDArrayToDictionaryFirstKey1(baseArray);
        var taskDataTypeDic = PubMetToExcel.TwoDArrayToDictionaryFirstKey(taskDataTypeArray);
        var fieldGroupDic = PubMetToExcel.TwoDArrayToDictionaryFirstKey1(fieldGroupArray);
        var findRankDataDic = PubMetToExcel.TwoDArrayToDictionaryFirstKey(findRankDataArray);

        var baseTitleDic = PubMetToExcel.TwoDArrayToDictionaryFirstKey1(baseTitleArray);

        var dataTypeDic = PubMetToExcel.TwoDArrayToDictionaryFirstKey(dataTypeArray);

        var titleList = baseTitleDic["数据编号"];

        var taskTaskArrayCount = copyTaskArray.GetLength(0);
        var taskList = new List<List<string>>();

        var errorTypeList = new List<string>();

        for (int i = 1; i <= taskTaskArrayCount; i++)
        {
            var taskColDataList = new List<string>();
            var taskSubColDataList = new List<string>();

            var taskId = copyTaskArray[i, 1]?.ToString() ?? String.Empty;
            var taskDes = copyTaskArray[i, 2]?.ToString() ?? String.Empty;
            var taskTypeName = copyTaskArray[i, 3]?.ToString() ?? String.Empty;
            var taskDialogId = copyTaskArray[i, 4]?.ToString() ?? String.Empty;
            var taskTagetName = copyTaskArray[i, 5]?.ToString() ?? String.Empty;
            var taskTimeLimit = copyTaskArray[i, 6]?.ToString() ?? String.Empty;

            var taskSubId = copyTaskArray[i, 7]?.ToString() ?? String.Empty;
            var taskSubDes = copyTaskArray[i, 8]?.ToString() ?? String.Empty;
            var taskSubTypeName = copyTaskArray[i, 9]?.ToString() ?? String.Empty;
            var taskSubDialogId = copyTaskArray[i, 10]?.ToString() ?? String.Empty;
            var taskSubTagetName = copyTaskArray[i, 11]?.ToString() ?? String.Empty;
            var taskSubTimeLimit = copyTaskArray[i, 12]?.ToString() ?? String.Empty;

            //改造数据

            var fixMainData = FixTaskData(
                taskTypeName,
                taskDialogId,
                taskTagetName,
                activtiyId,
                taskDataTypeDic,
                baseDic,
                titleList
            );
            if (fixMainData is null)
                continue;
            string taskTypeId = fixMainData[0];
            string taskTagetId = fixMainData[1];
            taskDialogId = fixMainData[2];
            string taskTagetRank = fixMainData[3];

            var fixSubData = FixTaskData(
                taskSubTypeName,
                taskSubDialogId,
                taskSubTagetName,
                activtiyId,
                taskDataTypeDic,
                baseDic,
                titleList
            );
            if (fixSubData is null)
                continue;
            string taskSubTypeId = fixSubData[0];
            string taskSubTagetId = fixSubData[1];
            taskSubDialogId = fixSubData[2];
            string taskSubTagetRank = fixSubData[3];

            var taskNextId = string.Empty;

            //主线数据
            if (taskDes != string.Empty)
            {
                if (!taskDataTypeDic.ContainsKey(taskTypeName))
                {
                    errorTypeList.Add(taskTypeName);
                    continue;
                }
                taskColDataList.Add(taskId);
                taskColDataList.Add(taskDes);
                taskColDataList.Add(taskTypeName);
                taskColDataList.Add(taskTagetName);
                taskColDataList.Add(taskDialogId);
                taskColDataList.Add(taskTypeId);
                taskColDataList.Add(taskTagetId);

                //解锁下一个任务ID
                if (i != taskTaskArrayCount)
                {
                    if (double.TryParse(taskId, out double taskIdDouble))
                    {
                        taskIdDouble++;
                        if (taskSubId != string.Empty)
                        {
                            taskNextId = taskIdDouble + "," + taskSubId;
                        }
                        else
                        {
                            taskNextId = taskIdDouble.ToString(CultureInfo.InvariantCulture);
                        }
                    }
                }
                taskColDataList.Add(taskNextId);

                //目标所在地图
                if (taskTagetId == null)
                {
                    continue;
                }

                // 检查地标类ID经过修正后是否真实存在
                if (!CheckLandmarkIdExists(baseDic, taskTagetId, taskTagetRank))
                    continue;

                var taskTargetMapName = baseDic[taskTagetId][titleList.IndexOf("首次出现")];
                taskColDataList.Add(taskTargetMapName);

                //目标寻找关系
                var findTargetType = baseDic[taskTagetId][titleList.IndexOf("寻找类型")];
                var findTargetDetailType = baseDic[taskTagetId][titleList.IndexOf("寻找细类")];

                var findLinksGroup = FindLinks(
                    findTargetDetailType,
                    findTargetType,
                    taskTagetId,
                    baseDic,
                    out _,
                    fieldGroupDic,
                    titleList,
                    findRankDataDic,
                    dataTypeDic
                );
                var findLinks = findLinksGroup.findLinks;
                var findLinks31 = findLinksGroup.findLinks31;

                taskTargetMapName = MapPrefix(taskTargetMapName);
                var match = _digitsRegex.Match(taskTargetMapName);
                var taskTargetMapId = match.Success ? match.Value : "0";

                if (double.TryParse(taskTargetMapId, out double taskTargetMapIdDouble))
                {
                    taskTargetMapId = (taskTargetMapIdDouble + activtiyId).ToString(
                        CultureInfo.InvariantCulture
                    );
                }

                var taskMapEntrance =
                    taskTargetMapId != "0"
                        ? FindLinkMapEntrance + taskTargetMapId + FindLinkEndNormal
                        : string.Empty;
                findLinks = findLinks + findLinks31 + taskMapEntrance;
                taskColDataList.Add(findLinks);

                // 限时任务数据
                taskColDataList.Add(taskTimeLimit);

                taskColDataList.Add(taskTagetRank);
            }

            var taskSubNextId = string.Empty;
            //支线数据
            if (taskSubId != string.Empty)
            {
                if (!taskDataTypeDic.ContainsKey(taskSubTypeName))
                {
                    errorTypeList.Add(taskSubTypeName);
                    continue;
                }
                taskSubColDataList.Add(taskSubId);
                taskSubColDataList.Add(taskSubDes);
                taskSubColDataList.Add(taskSubTypeName);
                taskSubColDataList.Add(taskSubTagetName);
                taskSubColDataList.Add(taskSubDialogId);
                taskSubColDataList.Add(taskSubTypeId);
                taskSubColDataList.Add(taskSubTagetId);

                //解锁下一个任务ID
                if (i != taskTaskArrayCount)
                {
                    taskSubNextId = copyTaskArray[i + 1, 7]?.ToString() ?? string.Empty;
                }
                taskSubColDataList.Add(taskSubNextId);

                // 检查地标类ID经过修正后是否真实存在
                if (!CheckLandmarkIdExists(baseDic, taskSubTagetId, taskSubTagetRank))
                    continue;

                //目标所在地图
                var taskSubTargetMapName = baseDic[taskSubTagetId][titleList.IndexOf("首次出现")];
                taskSubColDataList.Add(taskSubTargetMapName);

                //目标寻找关系
                var findSubTargetType = baseDic[taskSubTagetId][titleList.IndexOf("寻找类型")];
                var findSubTargetDetailType = baseDic[taskSubTagetId][
                    titleList.IndexOf("寻找细类")
                ];

                var findSubLinksGroup = FindLinks(
                    findSubTargetDetailType,
                    findSubTargetType,
                    taskSubTagetId,
                    baseDic,
                    out _,
                    fieldGroupDic,
                    titleList,
                    findRankDataDic,
                    dataTypeDic
                );
                var findSubLinks = findSubLinksGroup.findLinks;
                var findSubLinks31 = findSubLinksGroup.findLinks31;

                taskSubTargetMapName = MapPrefix(taskSubTargetMapName);
                var match = _digitsRegex.Match(taskSubTargetMapName);
                var taskSubTargetMapId = match.Success ? match.Value : "0";

                if (double.TryParse(taskSubTargetMapId, out double taskSubTargetMapIdDouble))
                {
                    taskSubTargetMapId = (taskSubTargetMapIdDouble + activtiyId).ToString(
                        CultureInfo.InvariantCulture
                    );
                }
                findSubLinks =
                    findSubLinks
                    + findSubLinks31
                    + FindLinkMapEntrance
                    + taskSubTargetMapId
                    + FindLinkEndNormal;
                taskSubColDataList.Add(findSubLinks);

                // 限时任务数据
                taskSubColDataList.Add(taskSubTimeLimit);

                taskSubColDataList.Add(taskSubTagetRank);
            }

            if (taskColDataList.Count != 0)
            {
                taskList.Add(taskColDataList);
            }
            if (taskSubColDataList.Count != 0)
            {
                taskList.Add(taskSubColDataList);
            }
        }
        var taskArray = PubMetToExcel.ConvertListToArray(taskList);
        return (taskArray, errorTypeList);
    }

    internal static List<string> FixTaskData(
        string taskTypeName,
        string taskDialogId,
        string taskTagetName,
        double activtiyId,
        Dictionary<string, List<string>> taskDataTypeDic,
        Dictionary<string, List<string>> baseDic,
        List<string> titleList
    )
    {
        var fixData = new List<string>();

        string taskTypeId = string.Empty;
        string taskTagetId = string.Empty;
        string taskTagetRank = string.Empty;

        if (taskTypeName != string.Empty)
        {
            if (!taskDataTypeDic.ContainsKey(taskTypeName))
            {
                MessageBox.Show($"任务类型{taskTypeName}不存在");
                return null;
            }
        }
        if (taskTypeName != string.Empty)
        {
            taskTypeId = taskDataTypeDic[taskTypeName][1] ?? string.Empty;
        }
        if (taskTagetName != string.Empty)
        {
            taskTagetId =
                baseDic
                    .FirstOrDefault(kv =>
                        kv.Value.Count > BaseDicColName && kv.Value[BaseDicColName] == taskTagetName
                    )
                    .Key
                ?? string.Empty;
            if (taskTagetId == string.Empty)
                taskTagetId =
                    baseDic
                        .FirstOrDefault(kv =>
                            kv.Value.Count > BaseDicColOnlyName
                            && kv.Value[BaseDicColOnlyName] == taskTagetName
                        )
                        .Key
                    ?? string.Empty;
            if (taskTagetId == string.Empty)
            {
                MessageBox.Show($"目标名\"{taskTagetName}\"在基础数据中不存在");
                return null;
            }
            var taskTagetType = baseDic.ContainsKey(taskTagetId)
                ? baseDic[taskTagetId][titleList.IndexOf("类型")]
                : string.Empty;

            PluginLog.Write($"[LteData][FixTaskData] 原始目标ID：{taskTagetId}");

            if (
                taskTagetType.Contains("地标-3")
                || taskTagetType == "地标"
                || taskTagetType == "地标-结果"
                || taskTagetType == "地标-结束"
            )
            {
                taskTagetRank = baseDic[taskTagetId][titleList.IndexOf("级别")];
                taskTagetId = (
                    Convert.ToDouble(taskTagetId) - Convert.ToDouble(taskTagetRank) + 1
                ).ToString(CultureInfo.InvariantCulture);

                PluginLog.Write($"[LteData][FixTaskData] 改造目标ID：{taskTagetId}");
            }
        }
        if (taskDialogId != string.Empty)
        {
            if (double.TryParse(taskDialogId, out double taskTagetIdDouble))
            {
                taskDialogId = Convert.ToString(
                    taskTagetIdDouble + activtiyId,
                    CultureInfo.InvariantCulture
                );
            }
        }

        fixData.Add(taskTypeId);
        fixData.Add(taskTagetId);
        fixData.Add(taskDialogId);

        if (string.IsNullOrEmpty(taskTagetRank))
        {
            taskTagetRank = "1";
        }

        fixData.Add(taskTagetRank);

        return fixData;
    }
}
