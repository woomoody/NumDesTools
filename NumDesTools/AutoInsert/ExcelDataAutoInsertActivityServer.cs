using System.Text;
using MiniExcelLibs;
using NumDesTools;
using NumDesTools.Activity;
using NumDesTools.AutoInsert;
using NumDesTools.Export;
using OfficeOpenXml;
using MessageBox = System.Windows.MessageBox;

#pragma warning disable CA1416

namespace NumDesTools.AutoInsert;

public static class ExcelDataAutoInsertActivityServer
{
    private const double SecondsInADay = 86400;
    private const double OneMinuteInDays = 60 / SecondsInADay;

    public static void Source(bool isNames, bool isMGroup)
    {
        // 如果isMGroup为true，则使用26，否则是N组的18
        var groupId = isMGroup ? 26 : 18;

        var indexWk = AppServices.App.ActiveWorkbook;

        // 「#【A自动填表】创新活动【数值模板】.xlsm」跟这个表在同一个目录，查一下有没有被"大文件备份"
        // 功能标记成"已删除"——数据（Type/Icon/Item）都被删了还生成新的排期，容易生成出引用不到资源的活动。
        var deletedActivityStatus = ActivityDataBackupTool.LoadActivityStatusById(indexWk.Path);

        // 加载续开链路数据：target→predecessors 和 predecessor→targets
        var followUpTargetMap = BuildFollowUpTargetMap(indexWk.Path);
        var followUpPredMap = BuildFollowUpPredecessorMap(indexWk.Path);

        var sourceSheet = indexWk.Worksheets["运营排期"];
        var targetSheet = indexWk.Worksheets["Sheet1"];
        var fixSheet = indexWk.Worksheets["活动模板"];
        var lifeTypeSheet = indexWk.Worksheets["生命周期"];

        var fixData = PubMetToExcel.ExcelDataToList(fixSheet);
        var fixTitle = fixData.Item1;
        List<List<object>> fixDataList = fixData.Item2;
        //删除活动名或者活动id列为空的数据
        fixDataList = fixDataList.Where(row => row[0] != null && row[1] != null).ToList();

        var fixNames = fixTitle.IndexOf("活动名称");
        var fixIds = fixTitle.IndexOf("活动id");
        var fixPush = fixTitle.IndexOf("前端可获取活动时间");
        //var fixPushEnds = fixTitle.IndexOf("停止向前端发送活动时间");
        //var fixPreHeats = fixTitle.IndexOf("预热期开始时间");
        //var fixOpens = fixTitle.IndexOf("活动开启时间");
        //var fixEnds = fixTitle.IndexOf("活动结束时间");
        var fixCloses = fixTitle.IndexOf("活动关闭时间");
        var isActGroup = fixTitle.IndexOf("是否活动组");
        var openCondition = fixTitle.IndexOf("活动开启条件");
        var lifeType = fixTitle.IndexOf("生命周期类型");

        var lifeTypeData = PubMetToExcel.ExcelDataToList(lifeTypeSheet);
        var lifeTypeTitle = lifeTypeData.Item1;
        List<List<object>> lifeTypeDataList = lifeTypeData.Item2;
        var lifeTypeIndex = lifeTypeTitle.IndexOf("类型");
        var lifeTypeValue = lifeTypeTitle.IndexOf("内容");

        var sourceMaxCol = sourceSheet.UsedRange.Columns.Count;
        var sourceMaxRow = sourceSheet.UsedRange.Rows.Count;
        var sourceRange = sourceSheet.Range[
            sourceSheet.Cells[3, 5],
            sourceSheet.Cells[sourceMaxRow, sourceMaxCol]
        ];
        var sourceDateRange = sourceSheet.Range[
            sourceSheet.Cells[3, 3],
            sourceSheet.Cells[sourceMaxRow, 3]
        ];
        var sourceOutRange = sourceSheet.Range[
            sourceSheet.Cells[2, 5],
            sourceSheet.Cells[2, sourceMaxCol]
        ];

        int nameOrId = isNames ? fixNames : fixIds;
        string nameOrIdString = isNames ? "活动名" : "活动ID";

        Array sourceDataArr = sourceDateRange.Value2;
        var sourceData = new List<(string, double, double, int, int, int, string)>();
        var errorLog = new StringBuilder();

        for (int col = 1; col <= sourceMaxCol - 3 + 1; col++)
        {
            for (int row = 1; row <= sourceMaxRow - 3 + 1; row++)
            {
                var cell = sourceRange[row, col];

                // 过滤已删除活动。单元格内文字删除线格式不统一时，Excel 返回 Null（非 true/false），
                // 此时不当作已删除处理，但记录该单元格地址供用户排查
                object strikethroughRaw = cell.Font.Strikethrough;
                if (strikethroughRaw is not bool hasStrikethrough)
                {
                    errorLog.Append(
                        $"运营排期-单元格【{cell.Address}】文字删除线格式不统一（部分文字划线部分未划线），已按未删除处理，请检查\r\n"
                    );
                    hasStrikethrough = false;
                }
                if (hasStrikethrough)
                    continue;

                var cellOutValue = sourceOutRange[1, col].Value2?.ToString() ?? "";
                if (cellOutValue != "#导出")
                    continue;

                if (cell.MergeCells)
                {
                    var mergeRange = cell.MergeArea;
                    if (cell.Address == mergeRange.Cells[1, 1].Address)
                    {
                        var mergeValue = mergeRange.Cells[1, 1].Value2;
                        if (mergeValue == null)
                            continue;
                        var activityName = mergeValue.ToString();
                        var activityCondition = "";
                        if (activityName.Contains("："))
                        {
                            var parts = activityName.Split("：");
                            activityCondition = parts[0];
                            activityName = parts.Length > 1 ? parts[1] : string.Empty;
                        }

                        sourceData.Add(
                            (
                                activityName,
                                (double)sourceDataArr.GetValue(mergeRange.Row - 2, 1),
                                (double)
                                    sourceDataArr.GetValue(
                                        mergeRange.Row + mergeRange.Rows.Count - 3,
                                        1
                                    ),
                                mergeRange.Column,
                                mergeRange.Row,
                                mergeRange.Row + mergeRange.Rows.Count - 1,
                                activityCondition
                            )
                        );
                    }
                }
                else if (cell.Value != null)
                {
                    var activityName = cell.Value.ToString();
                    var activityCondition = "";
                    if (activityName.Contains("："))
                    {
                        var parts = activityName.Split("：");
                        activityCondition = parts[0];
                        activityName = parts.Length > 1 ? parts[1] : string.Empty;
                    }
                    sourceData.Add(
                        (
                            activityName,
                            (double)sourceDataArr.GetValue(cell.Row - 2, 1),
                            (double)sourceDataArr.GetValue(cell.Row + cell.Rows.Count - 3, 1),
                            cell.Column,
                            cell.Row,
                            cell.Row + cell.Rows.Count - 1,
                            activityCondition
                        )
                    );
                }
            }
        }

        if (sourceData.Count == 0)
        {
            MessageBox.Show(
                "运营排期表中未找到需要导出的活动，请检查：\n"
                    + "1. 目标活动所在列第2行是否精确填写「#导出」标记\n"
                    + "2. 该活动是否被打上了删除线（视为已删除）",
                "生成活动"
            );
            return;
        }

        var duplicateGroupPrefixWarning = "";
        if (isNames)
        {
            duplicateGroupPrefixWarning =
                ActivityServerGenerationHelper.BuildNumericCombinationDuplicateWarning(
                    sourceData
                        .Select(activity => new ActivityNameParts(activity.Item1, activity.Item7))
                        .ToList()
                );
        }

        // 构建本次批量处理的活动ID集合（用于续开链路检测）
        var batchIds = new HashSet<string>();
        foreach (var a in sourceData)
        {
            var match = fixDataList.FirstOrDefault(b => b[nameOrId].ToString() == a.Item1);
            if (match != null)
                batchIds.Add(match[fixIds].ToString() ?? "");
        }

        var targetDataList = new List<List<string>>();
        var unixEpoch = new DateTime(1970, 1, 1, 0, 0, 0, DateTimeKind.Utc);

        foreach (var a in sourceData)
        {
            var fixDataMatch = fixDataList.FirstOrDefault(b => b[nameOrId].ToString() == a.Item1);
            if (fixDataMatch == null)
            {
                var activeName = a.Item1;
                if (a.Item7 != "")
                {
                    activeName = $"{a.Item7}：{a.Item1}";
                }
                errorLog.Append($"运营排期-未找到-活动模版【{nameOrIdString}】：{activeName}\r\n");
                targetDataList.Add([
                    "targetId",
                    a.Item1,
                    "targetPushTimeString",
                    "targetPushTimeLong",
                    "targetPushEndTimeString",
                    "targetPushEndTimeLong",
                    "targetPreHeatTimeString",
                    "targetPreHeatTimeLong",
                    "targetOpenTimeString",
                    "targetOpenTimeLong",
                    "targetEndTimeString",
                    "targetEndTimeLong",
                    "targetCloseTimeString",
                    "targetCloseTimeLong",
                    "targetActGroup",
                    "targetOpenCondition",
                    "targetLifeType",
                ]);
                continue;
            }

            var sourceStartTimeLong = (long)
                (DateTime.FromOADate(a.Item2).ToUniversalTime() - unixEpoch).TotalSeconds;
            var sourceEndTimeLong = (long)
                (
                    DateTime
                        .FromOADate(a.Item2 + a.Item6 - a.Item5 + 1 - OneMinuteInDays)
                        .ToUniversalTime() - unixEpoch
                ).TotalSeconds;

            string ConvertToDateString(double oaDate, object hoursOffset)
            {
                double hoursOffsetDou = Convert.ToDouble(hoursOffset);
                return DateTime
                    .FromOADate(oaDate)
                    .AddHours(hoursOffsetDou * 24)
                    .ToString(CultureInfo.InvariantCulture);
            }

            long ConvertToUnixTime(long baseTime, object hoursOffset)
            {
                double hoursOffsetDou = Convert.ToDouble(hoursOffset);
                return baseTime + (long)(hoursOffsetDou * 24 * 3600);
            }

            var targetId = fixDataMatch[fixIds].ToString();
            var targetName = a.Item1;
            if (a.Item7 != "")
            {
                targetName = $"{a.Item7}：{a.Item1}";
            }
            // targetId 是从 fixDataMatch 动态索引取出来的，静态类型是 dynamic；GetValueOrDefault
            // 是扩展方法，动态绑定解析不了，用 TryGetValue（Dictionary 自己的实例方法）绕开这个限制。
            if (
                deletedActivityStatus.TryGetValue((string)targetId, out var activityStatus)
                && activityStatus == "已删除"
            )
            {
                errorLog.Append(
                    $"运营排期-活动【{nameOrIdString}】：{targetName}（id={targetId}）在「大文件备份」里数据状态是「已删除」，Type/Icon/Item 数据可能还没还原，请检查\r\n"
                );
            }

            // 续开链路检测：前驱在同批但目标不在 → 警告
            if (
                followUpTargetMap.TryGetValue((string)targetId, out var predecessors)
                && predecessors.Count > 0
            )
            {
                var missingTargets = new List<string>();
                foreach (var pred in predecessors)
                {
                    if (followUpPredMap.TryGetValue(pred, out var predTargets))
                    {
                        foreach (var t in predTargets)
                        {
                            if (t != (string)targetId && !batchIds.Contains(t))
                                missingTargets.Add(t);
                        }
                    }
                }
                if (missingTargets.Count > 0)
                {
                    errorLog.Append(
                        $"运营排期-活动【{nameOrIdString}】：{targetName}（id={targetId}）是续开目标，其续开链中 {string.Join("、", missingTargets.Distinct())} 未同批处理，续开可能触发这些活动重新读取 Type/Icon/Item 配置，请确认数据完整\r\n"
                    );
                }
            }
            var targetPushTimeString = ConvertToDateString(a.Item2, fixDataMatch[fixPush]);
            var targetPushTimeLong = ConvertToUnixTime(sourceStartTimeLong, fixDataMatch[fixPush]);
            var targetPushEndTimeString = ConvertToDateString(
                a.Item2 + a.Item6 - a.Item5 + 1 - OneMinuteInDays,
                0
            //fixDataMatch[fixPushEnds]
            );
            var targetPushEndTimeLong = ConvertToUnixTime(
                sourceEndTimeLong,
                0
            //fixDataMatch[fixPushEnds]
            );
            var targetPreHeatTimeString = ConvertToDateString(
                a.Item2,
                0 /*fixDataMatch[fixPreHeats]*/
            );
            var targetPreHeatTimeLong = ConvertToUnixTime(
                sourceStartTimeLong,
                0
            //fixDataMatch[fixPreHeats]
            );
            var targetOpenTimeString = ConvertToDateString(
                a.Item2,
                0 /*fixDataMatch[fixOpens]*/
            );
            var targetOpenTimeLong = ConvertToUnixTime(
                sourceStartTimeLong,
                0 /*fixDataMatch[fixOpens]*/
            );
            var targetEndTimeString = ConvertToDateString(
                a.Item3 - OneMinuteInDays,
                0
                    /*fixDataMatch[fixEnds] */+ 1
            );
            var targetEndTimeLong = ConvertToUnixTime(
                sourceEndTimeLong,
                0 /*fixDataMatch[fixEnds]*/
            );
            var targetCloseTimeString = ConvertToDateString(
                a.Item3 - OneMinuteInDays,
                fixDataMatch[fixCloses] + 1
            );
            var targetCloseTimeLong = ConvertToUnixTime(sourceEndTimeLong, fixDataMatch[fixCloses]);
            var targetActGroup = fixDataMatch[isActGroup].ToString();
            var targetOpenCondition = fixDataMatch[openCondition]?.ToString() ?? "";
            if (targetOpenCondition == "\"{}\"" || targetOpenCondition == "")
            {
                if (a.Item7 != "")
                {
                  targetOpenCondition = "\"{{"+ groupId + ",{" + a.Item7.Replace("、", ",") + "}}}\"";
                }
            }
            var targetLifeType = fixDataMatch[lifeType];
            string targetLifeValue;
            if (targetLifeType == null)
            {
                targetLifeValue = "";
            }
            else
            {
                var lifeTypeMatch = lifeTypeDataList.FirstOrDefault(l =>
                    l[lifeTypeIndex].ToString() == targetLifeType.ToString()
                );
                if (lifeTypeMatch == null)
                {
                    var activeName = a.Item1;
                    if (a.Item7 != "")
                    {
                        activeName = $"{a.Item7}：{a.Item1}";
                    }
                    errorLog.Append(
                        $"运营排期-活动模版【{nameOrIdString}】：{activeName}**生命周期类型错误[{targetLifeType}]，搜索不到\r\n"
                    );
                    targetLifeValue = "targetLifeValue";
                }
                else
                {
                    targetLifeValue = lifeTypeMatch[lifeTypeValue]?.ToString() ?? "";
                }
            }
            targetDataList.Add([
                targetId,
                targetName,
                targetPushTimeString,
                targetPushTimeLong.ToString(),
                targetPushEndTimeString,
                targetPushEndTimeLong.ToString(CultureInfo.InvariantCulture),
                targetPreHeatTimeString,
                targetPreHeatTimeLong.ToString(),
                targetOpenTimeString,
                targetOpenTimeLong.ToString(),
                targetEndTimeString,
                targetEndTimeLong.ToString(CultureInfo.InvariantCulture),
                targetCloseTimeString,
                targetCloseTimeLong.ToString(CultureInfo.InvariantCulture),
                targetActGroup,
                targetOpenCondition,
                targetLifeValue,
            ]);
        }

        if (duplicateGroupPrefixWarning.Length > 0)
            errorLog.Append(duplicateGroupPrefixWarning);

        if (errorLog.Length > 0)
        {
            ErrorLogCtp.DisposeCtp();
            ErrorLogCtp.CreateCtp(errorLog.ToString());
            MessageBox.Show(@"有活动找不到，查看错误日志");
            sourceSheet.Select();
        }
        else
        {
            targetSheet.Select();
        }
        var targetStartCol = 2;
        var targetStartRow = 5;
        var targetRangeOld = targetSheet.Range[
            targetSheet.Cells[targetStartRow, targetStartCol],
            targetSheet.Cells[targetSheet.UsedRange.Rows.Count, targetSheet.UsedRange.Columns.Count]
        ];
        targetRangeOld.Value = null;

        var rows = targetDataList.Count;
        var columns = targetDataList[0].Count;
        var targetDataArr = new string[rows, columns];
        for (var i = 0; i < rows; i++)
        {
            for (var j = 0; j < columns; j++)
            {
                targetDataArr[i, j] = targetDataList[i][j];
            }
        }

        var targetRange = targetSheet.Range[
            targetSheet.Cells[targetStartRow, targetStartCol],
            targetSheet.Cells[
                targetStartRow + targetDataArr.GetLength(0) - 1,
                targetStartCol + targetDataArr.GetLength(1) - 1
            ]
        ];
        targetRange.Value = targetDataArr;
    }

    public static void SourceN(bool isNames , bool isMGroup)
    {
        var groupId = isMGroup ? 26 : 18;

        var indexWk = AppServices.App.ActiveWorkbook;

        // 「#【A自动填表】创新活动【数值模板】.xlsm」跟这个表在同一个目录，查一下有没有被"大文件备份"
        // 功能标记成"已删除"——数据（Type/Icon/Item）都被删了还生成新的排期，容易生成出引用不到资源的活动。
        var deletedActivityStatus = ActivityDataBackupTool.LoadActivityStatusById(indexWk.Path);

        // 加载续开链路数据：target→predecessors 和 predecessor→targets
        var followUpTargetMap = BuildFollowUpTargetMap(indexWk.Path);
        var followUpPredMap = BuildFollowUpPredecessorMap(indexWk.Path);

        var sourceSheet = indexWk.Worksheets["运营排期"];
        var targetSheet = indexWk.Worksheets["Sheet1"];
        var fixSheet = indexWk.Worksheets["礼包模版"];

        var fixData = PubMetToExcel.ExcelDataToList(fixSheet);
        var fixTitle = fixData.Item1;
        List<List<object>> fixDataList = fixData.Item2;
        //删除活动名或者活动id列为空的数据
        fixDataList = fixDataList.Where(row => row[0] != null && row[1] != null).ToList();

        var fixNames = fixTitle.IndexOf("礼包名称");
        var fixIds = fixTitle.IndexOf("礼包id");
        var fixPush = fixTitle.IndexOf("前端可获取礼包时间");
        //var fixPushEnds = fixTitle.IndexOf("停止向前端发送活动时间");
        //var fixPreHeats = fixTitle.IndexOf("预热期开始时间");
        //var fixOpens = fixTitle.IndexOf("活动开启时间");
        //var fixEnds = fixTitle.IndexOf("活动结束时间");
        var fixCloses = fixTitle.IndexOf("礼包关闭时间");
        //var isActGroup = fixTitle.IndexOf("是否活动组");
        var openCondition = fixTitle.IndexOf("礼包开启条件");
        var lifeType = fixTitle.IndexOf("生命周期类型");

        //var lifeTypeData = PubMetToExcel.ExcelDataToList(lifeTypeSheet);
        //var lifeTypeTitle = lifeTypeData.Item1;
        //List<List<object>> lifeTypeDataList = lifeTypeData.Item2;
        //var lifeTypeIndex = lifeTypeTitle.IndexOf("类型");
        //var lifeTypeValue = lifeTypeTitle.IndexOf("内容");

        var sourceMaxCol = sourceSheet.UsedRange.Columns.Count;
        var sourceMaxRow = sourceSheet.UsedRange.Rows.Count;
        var sourceRange = sourceSheet.Range[
            sourceSheet.Cells[3, 5],
            sourceSheet.Cells[sourceMaxRow, sourceMaxCol]
        ];
        var sourceDateRange = sourceSheet.Range[
            sourceSheet.Cells[3, 3],
            sourceSheet.Cells[sourceMaxRow, 3]
        ];
        var sourceOutRange = sourceSheet.Range[
            sourceSheet.Cells[2, 5],
            sourceSheet.Cells[2, sourceMaxCol]
        ];

        int nameOrId = isNames ? fixNames : fixIds;
        string nameOrIdString = isNames ? "礼包名" : "礼包ID";

        Array sourceDataArr = sourceDateRange.Value2;
        var sourceData = new List<(string, double, double, int, int, int, string)>();
        var errorLog = new StringBuilder();

        for (int col = 1; col <= sourceMaxCol - 3 + 1; col++)
        {
            for (int row = 1; row <= sourceMaxRow - 3 + 1; row++)
            {
                var cell = sourceRange[row, col];

                // 过滤已删除活动。单元格内文字删除线格式不统一时，Excel 返回 Null（非 true/false），
                // 此时不当作已删除处理，但记录该单元格地址供用户排查
                object strikethroughRaw = cell.Font.Strikethrough;
                if (strikethroughRaw is not bool hasStrikethrough)
                {
                    errorLog.Append(
                        $"运营排期-单元格【{cell.Address}】文字删除线格式不统一（部分文字划线部分未划线），已按未删除处理，请检查\r\n"
                    );
                    hasStrikethrough = false;
                }
                if (hasStrikethrough)
                    continue;

                var cellOutValue = sourceOutRange[1, col].Value2?.ToString() ?? "";
                if (cellOutValue != "#导出")
                    continue;

                if (cell.MergeCells)
                {
                    var mergeRange = cell.MergeArea;
                    if (cell.Address == mergeRange.Cells[1, 1].Address)
                    {
                        var mergeValue = mergeRange.Cells[1, 1].Value2;
                        if (mergeValue == null)
                            continue;
                        var activityName = mergeValue.ToString();
                        var activityCondition = "";
                        if (activityName.Contains("："))
                        {
                            var parts = activityName.Split("：");
                            activityCondition = parts[0];
                            activityName = parts.Length > 1 ? parts[1] : string.Empty;
                        }

                        sourceData.Add(
                            (
                                activityName,
                                (double)sourceDataArr.GetValue(mergeRange.Row - 2, 1),
                                (double)
                                    sourceDataArr.GetValue(
                                        mergeRange.Row + mergeRange.Rows.Count - 3,
                                        1
                                    ),
                                mergeRange.Column,
                                mergeRange.Row,
                                mergeRange.Row + mergeRange.Rows.Count - 1,
                                activityCondition
                            )
                        );
                    }
                }
                else if (cell.Value != null)
                {
                    var activityName = cell.Value.ToString();
                    var activityCondition = "";
                    if (activityName.Contains("："))
                    {
                        var parts = activityName.Split("：");
                        activityCondition = parts[0];
                        activityName = parts.Length > 1 ? parts[1] : string.Empty;
                    }
                    sourceData.Add(
                        (
                            activityName,
                            (double)sourceDataArr.GetValue(cell.Row - 2, 1),
                            (double)sourceDataArr.GetValue(cell.Row + cell.Rows.Count - 3, 1),
                            cell.Column,
                            cell.Row,
                            cell.Row + cell.Rows.Count - 1,
                            activityCondition
                        )
                    );
                }
            }
        }

        if (sourceData.Count == 0)
        {
            MessageBox.Show(
                "运营排期表中未找到需要导出的礼包，请检查：\n"
                    + "1. 目标礼包所在列第2行是否精确填写「#导出」标记\n"
                    + "2. 该礼包是否被打上了删除线（视为已删除）",
                "生成礼包"
            );
            return;
        }

        var duplicateGroupPrefixWarning = "";
        if (isNames)
        {
            duplicateGroupPrefixWarning =
                ActivityServerGenerationHelper.BuildNumericCombinationDuplicateWarning(
                    sourceData
                        .Select(activity => new ActivityNameParts(activity.Item1, activity.Item7))
                        .ToList()
                );
        }

        // 构建本次批量处理的活动ID集合（用于续开链路检测）
        var batchIds = new HashSet<string>();
        foreach (var a in sourceData)
        {
            var match = fixDataList.FirstOrDefault(b => b[nameOrId].ToString() == a.Item1);
            if (match != null)
                batchIds.Add(match[fixIds].ToString() ?? "");
        }

        var targetDataList = new List<List<string>>();
        var unixEpoch = new DateTime(1970, 1, 1, 0, 0, 0, DateTimeKind.Utc);

        foreach (var a in sourceData)
        {
            var fixDataMatch = fixDataList.FirstOrDefault(b => b[nameOrId].ToString() == a.Item1);
            if (fixDataMatch == null)
            {
                var activeName = a.Item1;
                if (a.Item7 != "")
                {
                    activeName = $"{a.Item7}：{a.Item1}";
                }
                errorLog.Append($"运营排期-未找到-礼包模版【{nameOrIdString}】：{activeName}\r\n");
                targetDataList.Add([
                    "targetId",
                    a.Item1,
                    "targetPushTimeString",
                    "targetPushTimeLong",
                    "targetOpenTimeString",
                    "targetOpenTimeLong",
                    "targetCloseTimeString",
                    "targetCloseTimeLong",
                    "targetOpenCondition",
                    "targetLifeType",
                ]);
                continue;
            }

            var sourceStartTimeLong = (long)
                (DateTime.FromOADate(a.Item2).ToUniversalTime() - unixEpoch).TotalSeconds;
            var sourceEndTimeLong = (long)
                (
                    DateTime
                        .FromOADate(a.Item2 + a.Item6 - a.Item5 + 1 - OneMinuteInDays)
                        .ToUniversalTime() - unixEpoch
                ).TotalSeconds;

            string ConvertToDateString(double oaDate, object hoursOffset)
            {
                double hoursOffsetDou = Convert.ToDouble(hoursOffset);
                return DateTime
                    .FromOADate(oaDate)
                    .AddHours(hoursOffsetDou * 24)
                    .ToString(CultureInfo.InvariantCulture);
            }

            long ConvertToUnixTime(long baseTime, object hoursOffset)
            {
                double hoursOffsetDou = Convert.ToDouble(hoursOffset);
                return baseTime + (long)(hoursOffsetDou * 24 * 3600);
            }

            var targetId = fixDataMatch[fixIds].ToString();
            var targetName = a.Item1;
            if (a.Item7 != "")
            {
                targetName = $"{a.Item7}：{a.Item1}";
            }
            // targetId 是从 fixDataMatch 动态索引取出来的，静态类型是 dynamic；GetValueOrDefault
            // 是扩展方法，动态绑定解析不了，用 TryGetValue（Dictionary 自己的实例方法）绕开这个限制。
            if (
                deletedActivityStatus.TryGetValue((string)targetId, out var activityStatus)
                && activityStatus == "已删除"
            )
            {
                errorLog.Append(
                    $"运营排期-活动【{nameOrIdString}】：{targetName}（id={targetId}）在「大文件备份」里数据状态是「已删除」，Type/Icon/Item 数据可能还没还原，请检查\r\n"
                );
            }

            // 续开链路检测：前驱在同批但目标不在 → 警告
            if (
                followUpTargetMap.TryGetValue((string)targetId, out var predecessors)
                && predecessors.Count > 0
            )
            {
                var missingTargets = new List<string>();
                foreach (var pred in predecessors)
                {
                    if (followUpPredMap.TryGetValue(pred, out var predTargets))
                    {
                        foreach (var t in predTargets)
                        {
                            if (t != (string)targetId && !batchIds.Contains(t))
                                missingTargets.Add(t);
                        }
                    }
                }
                if (missingTargets.Count > 0)
                {
                    errorLog.Append(
                        $"运营排期-活动【{nameOrIdString}】：{targetName}（id={targetId}）是续开目标，其续开链中 {string.Join("、", missingTargets.Distinct())} 未同批处理，续开可能触发这些活动重新读取 Type/Icon/Item 配置，请确认数据完整\r\n"
                    );
                }
            }
            var targetPushTimeString = ConvertToDateString(a.Item2, fixDataMatch[fixPush]);
            var targetPushTimeLong = ConvertToUnixTime(sourceStartTimeLong, fixDataMatch[fixPush]);
            //var targetPushEndTimeString = ConvertToDateString(
            //    a.Item2 + a.Item6 - a.Item5 + 1 - OneMinuteInDays,
            //    0
            //fixDataMatch[fixPushEnds]
            //);
            //var targetPushEndTimeLong = ConvertToUnixTime(
            //    sourceEndTimeLong,
            //    0
            //fixDataMatch[fixPushEnds]
            //);
            //var targetPreHeatTimeString = ConvertToDateString(
            //    a.Item2,
            //    0 /*fixDataMatch[fixPreHeats]*/
            //);
            //var targetPreHeatTimeLong = ConvertToUnixTime(
            //    sourceStartTimeLong,
            //    0
            ////fixDataMatch[fixPreHeats]
            //);
            var targetOpenTimeString = ConvertToDateString(
                a.Item2,
                0 /*fixDataMatch[fixOpens]*/
            );
            var targetOpenTimeLong = ConvertToUnixTime(
                sourceStartTimeLong,
                0 /*fixDataMatch[fixOpens]*/
            );
            //var targetEndTimeString = ConvertToDateString(
            //    a.Item3 - OneMinuteInDays,
            //    0
            //        /*fixDataMatch[fixEnds] */+ 1
            //);
            //var targetEndTimeLong = ConvertToUnixTime(
            //    sourceEndTimeLong,
            //    0 /*fixDataMatch[fixEnds]*/
            //);
            var targetCloseTimeString = ConvertToDateString(
                a.Item3 - OneMinuteInDays,
                fixDataMatch[fixCloses] + 1
            );
            var targetCloseTimeLong = ConvertToUnixTime(sourceEndTimeLong, fixDataMatch[fixCloses]);
            //var targetActGroup = fixDataMatch[isActGroup].ToString();
            var targetOpenCondition = fixDataMatch[openCondition]?.ToString() ?? "[]";
            if (targetOpenCondition == "\"{}\"" || targetOpenCondition == "[]")
            {
                if (a.Item7 != "")
                {
                    targetOpenCondition = "{{"+ groupId + ",{" + a.Item7.Replace("、", ",") + "}}}";
                }
            }
            //var targetLifeType = fixDataMatch[lifeType];
            //if (targetLifeType == null)
            //{
            //}
            //else
            //{
                //var lifeTypeMatch = lifeTypeDataList.FirstOrDefault(l =>
                //    l[lifeTypeIndex].ToString() == targetLifeType.ToString()
                //);
                //if (lifeTypeMatch == null)
                //{
                //    var activeName = a.Item1;
                //    if (a.Item7 != "")
                //    {
                //        activeName = $"{a.Item7}：{a.Item1}";
                //    }
                //    errorLog.Append(
                //        $"运营排期-活动模版【{nameOrIdString}】：{activeName}**生命周期类型错误[{targetLifeType}]，搜索不到\r\n"
                //    );
                //    targetLifeValue = "targetLifeValue";
                //}
                //else
                //{
                //    targetLifeValue = lifeTypeMatch[lifeTypeValue]?.ToString() ?? "";
                //}
            //}
            targetDataList.Add([
                targetId,
                targetName,
                targetPushTimeString,
                targetPushTimeLong.ToString(),
                targetOpenTimeString,
                targetOpenTimeLong.ToString(),
                targetCloseTimeString,
                targetCloseTimeLong.ToString(CultureInfo.InvariantCulture),
                targetOpenCondition,
            ]);
        }

        if (duplicateGroupPrefixWarning.Length > 0)
            errorLog.Append(duplicateGroupPrefixWarning);

        if (errorLog.Length > 0)
        {
            ErrorLogCtp.DisposeCtp();
            ErrorLogCtp.CreateCtp(errorLog.ToString());
            MessageBox.Show(@"有活动找不到，查看错误日志");
            sourceSheet.Select();
        }
        else
        {
            targetSheet.Select();
        }
        var targetStartCol = 2;
        var targetStartRow = 5;
        var targetRangeOld = targetSheet.Range[
            targetSheet.Cells[targetStartRow, targetStartCol],
            targetSheet.Cells[targetSheet.UsedRange.Rows.Count, targetSheet.UsedRange.Columns.Count]
        ];
        targetRangeOld.Value = null;

        var rows = targetDataList.Count;
        var columns = targetDataList[0].Count;
        var targetDataArr = new string[rows, columns];
        for (var i = 0; i < rows; i++)
        {
            for (var j = 0; j < columns; j++)
            {
                targetDataArr[i, j] = targetDataList[i][j];
            }
        }

        var targetRange = targetSheet.Range[
            targetSheet.Cells[targetStartRow, targetStartCol],
            targetSheet.Cells[
                targetStartRow + targetDataArr.GetLength(0) - 1,
                targetStartCol + targetDataArr.GetLength(1) - 1
            ]
        ];
        targetRange.Value = targetDataArr;
    }

    public static void ModeDataUpdate()
    {
        var request = ActivityTemplateWriteback.BeginRequest();
        var wk = AppServices.App?.ActiveWorkbook;
        if (wk == null)
        {
            MessageBox.Show("没有可用的活动工作簿，已取消活动模板更新。");
            return;
        }
        var basePath = wk.Path;

        ListObject baseList;
        try
        {
            baseList = PubMetToExcel.GetExcelListObjects("活动枚举", "活动枚举");
        }
        catch (Exception ex)
        {
            MessageBox.Show($"查找活动枚举表失败，已取消更新：{ex.Message}");
            return;
        }
        if (baseList == null)
        {
            MessageBox.Show("活动枚举 中的名称表-【活动枚举】不存在");
            return;
        }
        if (baseList.DataBodyRange == null)
        {
            MessageBox.Show("活动枚举表无数据行");
            return;
        }
        Dictionary<string, List<object>> baseDic;
        try
        {
            object[,] baseHeaderArray = baseList.HeaderRowRange.Value2;
            object[,] baseArray = baseList.DataBodyRange.Value2;
            baseDic = ActivityDataUpdateHelper.BuildActivityEnumDefaults(baseHeaderArray, baseArray);
        }
        catch (Exception ex)
        {
            MessageBox.Show($"读取活动枚举失败，已取消更新：{ex.Message}");
            return;
        }

        var activityGroup = basePath + @"\ActivityClientHierarchyGroupData.xlsx";
        var activityGroupSheetName = "Sheet1";
        var activityGroupData = MiniExcel.Query(
            activityGroup,
            sheetName: activityGroupSheetName,
            startCell: "B2",
            useHeaderRow: true
        );
        var activityGroupRows = activityGroupData.Skip(3).ToList();
        var activityGroupSub = basePath + @"\ActivityClientHierarchyData.xlsx";
        var activityGroupSubSheetName = "Sheet1";
        var activityGroupSubData = MiniExcel.Query(
            activityGroupSub,
            sheetName: activityGroupSubSheetName,
            startCell: "B2",
            useHeaderRow: true
        );
        var activty = basePath + @"\ActivityClientData.xlsx";
        var activtySheetName = "Sheet1";
        var activtyData = MiniExcel.Query(
            activty,
            sheetName: activtySheetName,
            startCell: "B2",
            useHeaderRow: true
        );

        // 预先处理activityData，建立id到type的映射
        var activityDataMap = new Dictionary<string, List<string>>();
        var activityIdList = new List<string>();
        foreach (var activtyRow in activtyData.Skip(3))
        {
            if (activtyRow is IDictionary<string, object> activtyRowDict)
            {
                var missingColumns = new[] { "id", "type", "#备注" }
                    .Where(column => !activtyRowDict.ContainsKey(column)).ToArray();
                if (missingColumns.Length != 0)
                {
                    MessageBox.Show($"ActivityClientData 缺少字段：{string.Join(", ", missingColumns)}，已取消更新。");
                    return;
                }
                string id = activtyRowDict["id"]?.ToString();
                string type = activtyRowDict["type"]?.ToString();
                string comment = activtyRowDict["#备注"]?.ToString();

                if (!string.IsNullOrEmpty(id) && !string.IsNullOrEmpty(type))
                {
                    activityDataMap[id] = new List<string> { comment, type };
                }

                activityIdList.Add(id);
            }
        }
        var activityDataIds = new HashSet<string>(activityDataMap.Keys, StringComparer.Ordinal);

        // 预先处理activityGroupSubData，建立id到activityID的映射
        var subDataMap = new Dictionary<string, string>();
        foreach (var subRow in activityGroupSubData.Skip(3))
        {
            if (subRow is IDictionary<string, object> subRowDict)
            {
                var missingColumns = new[] { "id", "activityIds" }
                    .Where(column => !subRowDict.ContainsKey(column)).ToArray();
                if (missingColumns.Length != 0)
                {
                    MessageBox.Show($"ActivityClientHierarchyData 缺少字段：{string.Join(", ", missingColumns)}，已取消更新。");
                    return;
                }
                string id = subRowDict["id"]?.ToString();
                string activityId = subRowDict["activityIds"]?.ToString();

                if (!string.IsNullOrEmpty(id) && !string.IsNullOrEmpty(activityId))
                {
                    subDataMap[id] = activityId; // 假设id是唯一的，否则使用Add方法
                }
            }
        }

        // 在生成任何结果前汇总所有无法解析的引用，避免只显示第一条。
        var referenceErrors = new List<string>();
        foreach (var group in activityGroupRows)
        {
            if (group is not IDictionary<string, object> groupRow)
                continue;
            var missingColumns = new[] { "id", "hierarchyActivityIDs", "#备注" }
                .Where(column => !groupRow.ContainsKey(column)).ToArray();
            if (missingColumns.Length != 0)
            {
                MessageBox.Show($"ActivityClientHierarchyGroupData 缺少字段：{string.Join(", ", missingColumns)}，已取消更新。");
                return;
            }
            var groupId = groupRow["id"]?.ToString();
            if (string.IsNullOrWhiteSpace(groupId))
                continue;
            var references = groupRow["hierarchyActivityIDs"]?.ToString();
            var ids = (references ?? "").Trim('[', ']').Split(',')
                .Select(id => id.Trim()).Where(id => !string.IsNullOrEmpty(id)).ToList();
            if (ids.Count == 0)
            {
                referenceErrors.Add($"活动组 {groupId} 的层级引用为空");
                continue;
            }
            foreach (var hierarchyId in ids)
            {
                if (!subDataMap.TryGetValue(hierarchyId, out var clientId) || string.IsNullOrWhiteSpace(clientId))
                    referenceErrors.Add($"活动组 {groupId} 的层级引用 {hierarchyId} 不存在或未配置 activityIds");
                else if (!activityDataIds.Contains(clientId))
                    referenceErrors.Add($"活动组 {groupId} 的层级引用 {hierarchyId} 指向不存在或无类型的活动 {clientId}");
            }
        }
        if (referenceErrors.Count > 0)
        {
            MessageBox.Show("活动引用不完整，以下条目将跳过（其余有效数据继续更新）：\n" + string.Join("\n", referenceErrors));
        }

        var activityGroupIdList = new List<string>();
        foreach (var row in activityGroupRows)
        {
            if (row is IDictionary<string, object> groupRowDict)
            {
                var activityGroupId = groupRowDict["id"]?.ToString();
                if (!string.IsNullOrEmpty(activityGroupId))
                    activityGroupIdList.Add(activityGroupId);
            }
        }
        var activityGroupIds = new HashSet<string>(activityGroupIdList, StringComparer.Ordinal);
        var activityInfo = new Dictionary<string, List<object>>();
        var activityInfoIds = new HashSet<string>(StringComparer.Ordinal);
        // 处理activityGroupData
        foreach (var row in activityGroupRows)
        {
            if (row is IDictionary<string, object> rowDict)
            {
                string activityGroupId = rowDict["id"]?.ToString();
                string hierarchyActivityIDs = rowDict["hierarchyActivityIDs"]?.ToString();
                string activityGroupComment = rowDict["#备注"]?.ToString();
                if (!string.IsNullOrWhiteSpace(activityGroupId) && string.IsNullOrWhiteSpace(hierarchyActivityIDs))
                    continue;

                if (
                    !string.IsNullOrEmpty(activityGroupId)
                    && !string.IsNullOrEmpty(hierarchyActivityIDs)
                )
                {
                    // 处理hierarchyActivityIDs格式：[id1,id2,id3]
                    var hierarchyActivityIDsNums = hierarchyActivityIDs
                        .Trim('[', ']')
                        .Split(',')
                        .Select(s => s.Trim())
                        .Where(s => !string.IsNullOrEmpty(s))
                        .ToList();

                    if (hierarchyActivityIDsNums.Count == 0)
                        continue;

                    foreach (var hierarchyActivityIDsNum in hierarchyActivityIDsNums)
                    {
                        // 通过活动id查找具体信息
                        var activityId = ActivityDataUpdateHelper.ResolveConfiguredActivityId(
                            hierarchyActivityIDsNum,
                            subDataMap,
                            activityDataIds
                        );
                        if (activityId is null)
                            continue;

                        var activityComment = activityDataMap[activityId][0];
                        var activityType = activityDataMap[activityId][1];

                        List<object> activityBaseInfo;
                        if (baseDic.ContainsKey(activityType))
                        {
                            activityBaseInfo = baseDic[activityType];
                        }
                        else
                        {
                            activityBaseInfo = baseDic["通用"];
                        }
                        var activityAllInfo = new List<object>();
                        activityAllInfo.Add(activityId);
                        activityAllInfo.Add(activityComment);
                        activityAllInfo.AddRange(activityBaseInfo);
                        activityAllInfo.Add(activityType);
                        activityAllInfo.Add(activityGroupId); // 标记归属的活动组
                        if (activityAllInfo.Any())
                        {
                            activityInfo[activityId] =
                                ActivityDataUpdateHelper.InsertActivityGroupFlag(
                                    activityAllInfo,
                                    activityId,
                                    activityGroupIds
                                );
                            activityInfoIds.Add(activityId);
                        }
                    }
                    var firstActivityId = ActivityDataUpdateHelper.FindFirstMappedActivityId(
                        hierarchyActivityIDsNums,
                        subDataMap,
                        activityInfoIds
                    );
                    if (firstActivityId is not null)
                    {
                        var activityGroupAllInfo = new List<object>(
                            activityInfo[firstActivityId]
                        );
                        activityGroupAllInfo[ActivityDataUpdateHelper.ActivityGroupFlagIndex] =
                            ActivityDataUpdateHelper.GetActivityGroupFlag(
                                activityGroupId,
                                activityGroupIds
                            );
                        activityGroupAllInfo[0] = activityGroupId;
                        activityGroupAllInfo[1] = activityGroupComment;
                        activityGroupAllInfo[^1] = activityGroupId;
                        if (activityGroupAllInfo.Any())
                        {
                            activityInfo[activityGroupId] = activityGroupAllInfo;
                            activityInfoIds.Add(activityGroupId);
                        }
                    }
                }
            }
        }

        // 检查重复ID
        var repeatKeyList = activityIdList.Intersect(activityGroupIdList).ToList();
        if (repeatKeyList.Count > 0)
        {
            string repeatKeys = string.Join(", ", repeatKeyList);
            MessageBox.Show($"存在重复活动ID，无法继续写入：{repeatKeys}");
            return;
        }

        // 处理剩余activityData
        foreach (var activity in activityDataMap)
        {
            string activityId = activity.Key;
            string activityComment;
            string activityType;

            if (!activityInfo.ContainsKey(activityId))
            {
                activityComment = activityDataMap[activityId][0];
                activityType = activityDataMap[activityId][1];
                List<object> activityBaseInfo;
                if (baseDic.ContainsKey(activityType))
                {
                    activityBaseInfo = baseDic[activityType];
                }
                else
                {
                    activityBaseInfo = baseDic["通用"];
                }
                var activityAllInfo = new List<object>();
                activityAllInfo.Add(activityId);
                activityAllInfo.Add(activityComment);
                activityAllInfo.AddRange(activityBaseInfo);
                activityAllInfo.Add(activityType);
                activityAllInfo.Add("无活动组"); // 标记归属的活动组
                if (activityAllInfo.Any())
                {
                    activityInfo[activityId] = ActivityDataUpdateHelper.InsertActivityGroupFlag(
                        activityAllInfo,
                        activityId,
                        activityGroupIds
                    );
                    activityInfoIds.Add(activityId);
                }
            }
        }
        if (activityInfo.Count == 0)
        {
            MessageBox.Show("活动源数据为空，已取消更新并保留原活动模板。");
            return;
        }
        // 检查目标名称表；不会使用旧的不安全写入路径。

        ListObject activityList;
        try
        {
            activityList = PubMetToExcel.GetExcelListObjects("活动模板", "活动模板");
        }
        catch (Exception ex)
        {
            MessageBox.Show($"查找活动模板表失败，已取消更新：{ex.Message}");
            return;
        }
        if (activityList == null)
        {
            MessageBox.Show("活动模板 中的名称表-【活动模板】不存在");
            return;
        }

        ActivityTemplateWriteback.Schedule(
            request, AppServices.App, wk, activityList, activityInfo, message => MessageBox.Show(message)
        );
    }

    internal static Dictionary<string, List<string>> BuildFollowUpTargetMap(string templateDir)
    {
        var map = new Dictionary<string, List<string>>();
        var path = System.IO.Path.Combine(templateDir, "ActivityClientFollowUpData.xlsx");
        if (!System.IO.File.Exists(path))
            return map;
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        using var pkg = new ExcelPackage(new System.IO.FileInfo(path));
        var ws = pkg.Workbook.Worksheets[0];
        if (ws?.Dimension is null)
            return map;
        var idCol = FindColByText(ws, 2, "id");
        var activityIdsCol = FindColByText(ws, 2, "activityIds");
        if (idCol == -1 || activityIdsCol == -1)
            return map;
        for (var r = 5; r <= ws.Dimension.Rows; r++)
        {
            var predId = ws.Cells[r, idCol].Text.Trim();
            var idsStr = ws.Cells[r, activityIdsCol].Text.Trim();
            if (string.IsNullOrEmpty(predId) || string.IsNullOrEmpty(idsStr))
                continue;
            foreach (
                var target in idsStr
                    .Trim('[', ']')
                    .Split(',')
                    .Select(s => s.Trim())
                    .Where(s => !string.IsNullOrEmpty(s))
            )
            {
                if (!map.TryGetValue(target, out var preds))
                {
                    preds = new List<string>();
                    map[target] = preds;
                }
                preds.Add(predId);
            }
        }
        return map;
    }

    internal static Dictionary<string, List<string>> BuildFollowUpPredecessorMap(string templateDir)
    {
        var map = new Dictionary<string, List<string>>();
        var path = System.IO.Path.Combine(templateDir, "ActivityClientFollowUpData.xlsx");
        if (!System.IO.File.Exists(path))
            return map;
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        using var pkg = new ExcelPackage(new System.IO.FileInfo(path));
        var ws = pkg.Workbook.Worksheets[0];
        if (ws?.Dimension is null)
            return map;
        var idCol = FindColByText(ws, 2, "id");
        var activityIdsCol = FindColByText(ws, 2, "activityIds");
        if (idCol == -1 || activityIdsCol == -1)
            return map;
        for (var r = 5; r <= ws.Dimension.Rows; r++)
        {
            var predId = ws.Cells[r, idCol].Text.Trim();
            var idsStr = ws.Cells[r, activityIdsCol].Text.Trim();
            if (string.IsNullOrEmpty(predId) || string.IsNullOrEmpty(idsStr))
                continue;
            var targets = idsStr
                .Trim('[', ']')
                .Split(',')
                .Select(s => s.Trim())
                .Where(s => !string.IsNullOrEmpty(s))
                .Distinct();
            if (!map.TryGetValue(predId, out var list))
            {
                list = new List<string>();
                map[predId] = list;
            }
            list.AddRange(targets);
        }
        return map;
    }

    private static int FindColByText(ExcelWorksheet sheet, int row, string text)
    {
        if (sheet.Dimension is null)
            return -1;
        for (var c = 1; c <= sheet.Dimension.Columns; c++)
            if (
                string.Equals(
                    sheet.Cells[row, c].Text.Trim(),
                    text,
                    StringComparison.OrdinalIgnoreCase
                )
            )
                return c;
        return -1;
    }
}

internal readonly record struct ActivityNameParts(string LookupName, string ActivityCondition)
{
    internal string OutputName =>
        ActivityCondition == "" ? LookupName : $"{ActivityCondition}：{LookupName}";
}

internal static class ActivityServerGenerationHelper
{
    internal static ActivityNameParts ParseActivityName(string activityName)
    {
        var parts = activityName.Split("：");
        return parts.Length > 1
            ? new ActivityNameParts(parts[1], parts[0])
            : new ActivityNameParts(activityName, "");
    }

    internal static string BuildNumericCombinationDuplicateWarning(
        IReadOnlyList<ActivityNameParts> activities
    )
    {
        var fullTextCounts = new Dictionary<string, int>(StringComparer.Ordinal);
        var fullTextOrder = new List<string>();
        foreach (var activity in activities)
        {
            if (!IsNumericCombination(activity.ActivityCondition))
                continue;

            var fullText = activity.OutputName;
            if (!fullTextCounts.TryAdd(fullText, 1))
                fullTextCounts[fullText]++;
            else
                fullTextOrder.Add(fullText);
        }

        var warning = new StringBuilder();
        foreach (var fullText in fullTextOrder)
        {
            if (fullTextCounts[fullText] > 1)
            {
                warning.Append(
                    $"运营排期-活动名数字组重复：完整活动名【{fullText}】出现 {fullTextCounts[fullText]} 次，请检查\r\n"
                );
            }
        }
        return warning.ToString();
    }

    private static bool IsNumericCombination(string activityCondition)
    {
        if (string.IsNullOrEmpty(activityCondition))
            return false;

        var items = activityCondition.Split(['、', '，', ','], StringSplitOptions.None);
        return items.Length > 0
            && items.All(item =>
            {
                var trimmed = item.Trim();
                return trimmed.Length > 0 && trimmed.All(c => c is >= '0' and <= '9');
            });
    }
}
