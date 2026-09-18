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
    private static object[,] FindData(
        object[,] copyArray,
        object[,] dataTypeArray,
        object[,] fieldGroupArray,
        object[,] copyTitleArray,
        object[,] findRankDataArray,
        double activityId = 0
    )
    {
        var findDic = new Dictionary<string, List<string>>();

        var copyDic = PubMetToExcel.TwoDArrayToDictionaryFirstKey(copyArray);
        var dataTypeDic = PubMetToExcel.TwoDArrayToDictionaryFirstKey(dataTypeArray);
        var fieldGroupDic = PubMetToExcel.TwoDArrayToDictionaryFirstKey1(fieldGroupArray);
        var copyTitleDic = PubMetToExcel.TwoDArrayToDictionaryFirstKey(copyTitleArray);

        var findRankDic = PubMetToExcel.TwoDArrayToDictionaryFirstKey(findRankDataArray);

        var titleList = copyTitleDic["数据编号"];

        foreach (var key in copyDic.Keys)
        {
            var keyType = copyDic[key][titleList.IndexOf("类型")];
            if (!dataTypeDic.ContainsKey(keyType))
            {
                continue;
            }
            var dataType = dataTypeDic[keyType][4];
            if (dataType != "1")
            {
                continue;
            }

            // 消耗组，第1层寻找
            var inputGroup = copyDic[key][titleList.IndexOf("消耗ID组")];
            if (string.IsNullOrEmpty(inputGroup))
                continue;
            var inputArray = inputGroup.Split('#');

            for (int i = 0; i < inputArray.Length; i++)
            {
                //if (double.TryParse(key, out double intKey))
                //{
                //double findId = intKey + i * 100;
                var findTargetId = inputArray[i];

                var findId = findTargetId;

                if (findTargetId == string.Empty)
                {
                    continue;
                }

                if (!copyDic.ContainsKey(findTargetId))
                    continue;
                var findTargetType = copyDic[findTargetId][titleList.IndexOf("寻找类型")];
                var findTargetDetailType = copyDic[findTargetId][titleList.IndexOf("寻找细类")];

                if (findTargetType != String.Empty)
                {
                    var findLinksGroup = FindLinks(
                        findTargetDetailType,
                        findTargetType,
                        findTargetId,
                        copyDic,
                        out var findTips,
                        fieldGroupDic,
                        titleList,
                        findRankDic,
                        dataTypeDic
                    );
                    var findLinks = findLinksGroup.findLinks;
                    var findLinks31 = findLinksGroup.findLinks31;

                    if (findLinks != String.Empty)
                    {
                        var findIdStr = Convert.ToString(findId, CultureInfo.InvariantCulture);
                        var onlyName = copyDic[findIdStr][titleList.IndexOf("唯一代号")];
                        if (onlyName != String.Empty)
                        {
                            if (!findDic.ContainsKey(findIdStr))
                            {
                                findDic.Add(findIdStr, new List<string>());
                                findDic[findIdStr].Add(findIdStr);
                                findDic[findIdStr]
                                    .Add(copyDic[findIdStr][titleList.IndexOf("首次出现")]);
                                findDic[findIdStr]
                                    .Add(copyDic[findIdStr][titleList.IndexOf("唯一代号")]);
                                findDic[findIdStr]
                                    .Add(copyDic[findIdStr][titleList.IndexOf("代号")]);
                                findDic[findIdStr]
                                    .Add(copyDic[findIdStr][titleList.IndexOf("当前包装")]);
                                findDic[findIdStr]
                                    .Add("寻-" + copyDic[key][titleList.IndexOf("类型")]);
                                findDic[findIdStr]
                                    .Add(copyDic[findIdStr][titleList.IndexOf("备注名称")]);
                                findDic[findIdStr].Add(findTips);

                                // 追加地图节点：从目标物品"首次出现"取地图ID，与任务寻找逻辑一致
                                var mapName = copyDic[findIdStr][titleList.IndexOf("首次出现")];
                                var mapPrefix = MapPrefix(mapName);
                                var mapMatch = _digitsRegex.Match(mapPrefix);
                                var mapId = "0";
                                if (
                                    mapMatch.Success
                                    && double.TryParse(mapMatch.Value, out double mapIdDouble)
                                )
                                    mapId = (mapIdDouble + activityId).ToString(
                                        CultureInfo.InvariantCulture
                                    );

                                var mapEntrance =
                                    mapId != "0"
                                        ? FindLinkMapEntrance + mapId + FindLinkEndPortal
                                        : string.Empty;
                                findDic[findIdStr].Add(findLinks + findLinks31 + mapEntrance);
                            }
                        }
                    }
                }
                //}
            }

            ////反向查找
            //List<string> subMatchIDs = copyDic
            //    .Where(kv => kv.Value.Count > 30 && kv.Value[30].Contains(key))
            //    .Select(kv => kv.Key)
            //    .ToList();

            //var subFindLinks = string.Empty;
            //foreach (var findTargetId2 in subMatchIDs)
            //{
            //    if (findTargetId2 != string.Empty)
            //    {
            //        var subFindId = findTargetId2;
            //        var findTargetType2 = copyDic[findTargetId2][25];
            //        var findTargetDetailType2 = copyDic[findTargetId2][26];

            //        if (findTargetType2 != string.Empty)
            //        {
            //            if (findTargetDetailType2 == string.Empty)
            //            {
            //                findTargetDetailType2 = "未找到细类";
            //            }
            //            if (findTargetType2 == "19")
            //            {
            //                subFindLinks +=
            //                    "{"
            //                    + findTargetType2
            //                    + ","
            //                    + findTargetDetailType2
            //                    + ","
            //                    + findTargetId2
            //                    + "},";
            //            }
            //            else if (findTargetType2 == "1")
            //            {
            //                subFindLinks += "{" + findTargetType2 + "," + findTargetId2 + "},";
            //            }
            //            else
            //            {
            //                subFindLinks += "{" + findTargetType2 + "," + findTargetId2 + "},";
            //            }
            //        }
            //        if (subFindLinks != String.Empty)
            //        {
            //            if (!findDic.ContainsKey(subFindId))
            //            {
            //                findDic.Add(subFindId, new List<string>());
            //                findDic[subFindId].Add(subFindId);
            //                findDic[subFindId].Add(copyDic[subFindId][1]);
            //                findDic[subFindId].Add(copyDic[subFindId][2]);
            //                findDic[subFindId].Add(copyDic[subFindId][3]);
            //                findDic[subFindId].Add(copyDic[subFindId][4]);
            //                findDic[subFindId].Add("寻-" + copyDic[key][6]);
            //                findDic[subFindId].Add(copyDic[subFindId][7]);
            //                findDic[subFindId].Add("");

            //                var findLinksFix = subFindLinks.Substring(0, subFindLinks.Length - 1);
            //                findLinksFix += ",{8,9999}";

            //                findDic[subFindId].Add(findLinksFix);
            //            }
            //        }
            //    }
            //}
        }
        var findLinksArray = PubMetToExcel.DictionaryTo2DArray(
            findDic,
            findDic.Count,
            findDic[findDic.Keys.First()].Count
        );
        return findLinksArray;
    }

    private static (string findLinks, string findLinks31) FindLinks(
        string findTargetDetailType,
        string findTargetType,
        string findTargetId,
        Dictionary<string, List<string>> baseDic,
        out string findTips,
        Dictionary<string, List<string>> fieldGroupDic,
        List<string> titleList,
        Dictionary<string, List<string>> findRankDic,
        Dictionary<string, List<string>> dataTypeDic
    )
    {
        var findLinks = string.Empty;
        var findLinks31 = string.Empty;

        findTips = string.Empty;

        var findTargetDetailTypeIndex = titleList.IndexOf("寻找细类");
        var findTargetTypeIndex = titleList.IndexOf("寻找类型");

        if (!baseDic.ContainsKey(findTargetId))
        {
            findTips = string.Empty;
            return (string.Empty, string.Empty);
        }

        var findTargetNickName = SafeGet(baseDic, findTargetId, titleList.IndexOf("代号"));
        var findTargetOnlyNickName = SafeGet(baseDic, findTargetId, titleList.IndexOf("唯一代号"));
        var findTaregtfieldLinks = FieldGroupLinks(
            fieldGroupDic,
            findTargetNickName,
            findTargetOnlyNickName
        );
        var targetTypeIndex = titleList.IndexOf("类型");
        var targetType = SafeGet(baseDic, findTargetId, targetTypeIndex);

        if (findRankDic.TryGetValue(targetType, out var findTargetRankList))
        {
            (findLinks, findLinks31, findTips) = FindLinksWithRank(
                findTargetDetailType,
                findTargetId,
                baseDic,
                titleList,
                dataTypeDic,
                findRankDic,
                findTargetRankList,
                fieldGroupDic,
                targetTypeIndex,
                findTargetDetailTypeIndex,
                findTargetTypeIndex
            );
        }
        else
        {
            (findLinks, findLinks31, findTips) = FindLinksWithoutRank(
                findTargetDetailType,
                findTargetType,
                findTargetId,
                targetType,
                baseDic,
                titleList,
                fieldGroupDic,
                findTaregtfieldLinks
            );
        }
        // 去重
        findLinks = RemoveDuplicateBracketsLinqOrdered(findLinks);

        findLinks31 = RemoveDuplicateBracketsLinqOrdered(findLinks31);

        if (findLinks != string.Empty)
        {
            findLinks += ",";
        }
        if (findLinks31 != string.Empty)
        {
            findLinks31 += ",";
        }

        return (findLinks, findLinks31);
    }

    // 有优先级寻找：按 findRankDic 定义的层级递归展开，最多 2 层
    private static (string findLinks, string findLinks31, string findTips) FindLinksWithRank(
        string findTargetDetailType,
        string findTargetId,
        Dictionary<string, List<string>> baseDic,
        List<string> titleList,
        Dictionary<string, List<string>> dataTypeDic,
        Dictionary<string, List<string>> findRankDic,
        List<string> findTargetRankList,
        Dictionary<string, List<string>> fieldGroupDic,
        int targetTypeIndex,
        int findTargetDetailTypeIndex,
        int findTargetTypeIndex
    )
    {
        var findLinks = string.Empty;
        var findLinks31 = string.Empty;
        var findTips = string.Empty;

        // 1层寻找
        var findRankLinks1 = FindRankLinks(
            findTargetId,
            baseDic,
            titleList,
            dataTypeDic,
            findTargetRankList,
            targetTypeIndex,
            findTargetDetailTypeIndex,
            findTargetTypeIndex
        );

        var findItemGroup = findRankLinks1
            .Where(x => x.targetFindDetailType != "4")
            .Select(x => x.targetId)
            .ToList();

        if (findRankLinks1.Count > 0)
        {
            findLinks += LinksBuild(findRankLinks1, fieldGroupDic, baseDic, titleList).findLinks;
            findLinks31 += LinksBuild(findRankLinks1, null, null, null).findLinks31;
        }

        // 2层寻找
        var findRankLinks2 = new List<(string, string, string, string)>();
        foreach (var rankLinks1 in findRankLinks1)
        {
            if (rankLinks1.hasFind != "1")
            {
                var target2Id = rankLinks1.targetId;
                if (target2Id == findTargetId)
                    continue;
                if (!baseDic.ContainsKey(target2Id))
                    continue;
                var target2Type = SafeGet(baseDic, target2Id, targetTypeIndex);
                if (findRankDic.TryGetValue(target2Type, out var findTarget2RankList))
                {
                    var findRankLinksTemp = FindRankLinks(
                        target2Id,
                        baseDic,
                        titleList,
                        dataTypeDic,
                        findTarget2RankList,
                        targetTypeIndex,
                        findTargetDetailTypeIndex,
                        findTargetTypeIndex
                    );
                    var findItemGroupTemp = findRankLinksTemp
                        .Where(x => x.targetFindDetailType != "4")
                        .Select(x => x.targetId)
                        .ToList();
                    findRankLinks2.AddRange(findRankLinksTemp);
                    findItemGroup.AddRange(findItemGroupTemp);
                }
            }
        }

        if (findRankLinks2.Count > 0)
        {
            findLinks += LinksBuild(findRankLinks2, fieldGroupDic, baseDic, titleList).findLinks;
            findLinks31 += LinksBuild(findRankLinks2, null, null, null).findLinks31;
        }

        // 寻找界面提示使用最后的id，因为其他id可能没有图片资源
        var finalMatchId = findItemGroup.FirstOrDefault();
        if (findRankLinks1.Count == 0 || finalMatchId is null or "")
        {
            findTips = "{1,\"tip_obstacleItem\",2}";
        }
        else
        {
            if (findTargetDetailType == "4")
            {
                findTips =
                    "{3,"
                    + findTargetId.Substring(0, findTargetId.Length - 2)
                    + "00,"
                    + finalMatchId
                    + "}";
            }
            else
            {
                findTips = "{1,\"tip_obstacleItem\",1," + finalMatchId + "}";
            }
        }

        return (findLinks, findLinks31, findTips);
    }

    // 传统寻找（无优先级）：按产出ID组向上逐层查找，最多 3 层
    private static (string findLinks, string findLinks31, string findTips) FindLinksWithoutRank(
        string findTargetDetailType,
        string findTargetType,
        string findTargetId,
        string targetType,
        Dictionary<string, List<string>> baseDic,
        List<string> titleList,
        Dictionary<string, List<string>> fieldGroupDic,
        string findTaregtfieldLinks
    )
    {
        var findLinks = string.Empty;
        var findLinks31 = string.Empty;
        var findTips = string.Empty;

        PluginLog.Write($"[LteData][FindLinks] 【#寻找优先级】表中不存在：{targetType}");

        //1层查找
        if (findTargetDetailType == string.Empty)
            findTargetDetailType = "未找到细类";

        if (findTargetType == "19")
        {
            findLinks +=
                "{" + findTargetType + "," + findTargetDetailType + "," + findTargetId + "},";
        }
        else if (findTargetType == "1")
        {
            findLinks += "{" + findTargetType + "," + findTargetId + "},";
            findLinks31 += "{" + 31 + "," + findTargetId + "},";
        }
        else
        {
            findLinks += "{" + findTargetType + "," + findTargetId + "},";
        }

        if (findTaregtfieldLinks != string.Empty)
            findLinks += findTaregtfieldLinks;

        int outPutIdGroupIndex = titleList.IndexOf("产出ID组");
        // 2层查找
        List<string> matchedIDsOri = baseDic
            .Where(kv =>
                kv.Value.Count > outPutIdGroupIndex
                && kv.Value[outPutIdGroupIndex].Contains(findTargetId)
            )
            .Select(kv => kv.Key)
            .ToList();

        // 没有直接匹配的，需要继续查找（按照链的规则，要验证类型）
        List<string> matchedIDsEnd = new();
        if (targetType.Contains("链"))
        {
            var findTargetId01 = findTargetId.Substring(0, findTargetId.Length - 2) + "01";
            var findTargetId02 = findTargetId.Substring(0, findTargetId.Length - 2) + "02";
            var findTargetId03 = findTargetId.Substring(0, findTargetId.Length - 2) + "03";
            foreach (
                var variantId in new[]
                {
                    findTargetId,
                    findTargetId01,
                    findTargetId02,
                    findTargetId03,
                }
            )
            {
                matchedIDsEnd.AddRange(
                    baseDic
                        .Where(kv =>
                            kv.Value.Count > outPutIdGroupIndex
                            && kv.Value[outPutIdGroupIndex].Contains(variantId)
                        )
                        .Select(kv => kv.Key)
                );
            }
        }

        // 3层查找
        if (matchedIDsEnd.Count > 0)
        {
            var layer3 = new List<string>();
            foreach (var findTargetId2 in matchedIDsEnd)
            {
                layer3.AddRange(
                    baseDic
                        .Where(kv =>
                            kv.Value.Count > outPutIdGroupIndex
                            && kv.Value[outPutIdGroupIndex].Contains(findTargetId2)
                        )
                        .Select(kv => kv.Key)
                );
            }
            matchedIDsEnd.AddRange(layer3);
        }

        // 寻找字符串格式化（去重）
        List<string> matchedIDs = new HashSet<string>(matchedIDsEnd).ToList();
        string finalMatchedId = matchedIDs.LastOrDefault() ?? string.Empty;

        if (matchedIDs.Count == 0)
        {
            findTips = "{1,\"tip_obstacleItem\",2}";
        }
        else
        {
            int itemCount = 0;
            foreach (var findTargetId3 in matchedIDs)
            {
                if (findTargetId3 != string.Empty && baseDic.ContainsKey(findTargetId3))
                {
                    var findTargetType3 = SafeGet(
                        baseDic,
                        findTargetId3,
                        titleList.IndexOf("寻找类型")
                    );
                    var findTargetDetailType3 = SafeGet(
                        baseDic,
                        findTargetId3,
                        titleList.IndexOf("寻找细类")
                    );
                    var findTargetNickName3 = SafeGet(
                        baseDic,
                        findTargetId3,
                        titleList.IndexOf("代号")
                    );
                    var findTargetOnlyNickName3 = SafeGet(
                        baseDic,
                        findTargetId,
                        titleList.IndexOf("唯一代号")
                    );
                    var findTaregtfieldLinks3 = FieldGroupLinks(
                        fieldGroupDic,
                        findTargetNickName3,
                        findTargetOnlyNickName3
                    );

                    if (findTargetType3 != string.Empty)
                    {
                        if (findTargetDetailType3 == string.Empty)
                            findTargetDetailType3 = "未找到细类";

                        if (findTargetType3 == "19")
                        {
                            findLinks +=
                                "{"
                                + findTargetType3
                                + ","
                                + findTargetDetailType3
                                + ","
                                + findTargetId3
                                + "},";
                        }
                        else if (findTargetType3 == "1")
                        {
                            findLinks += "{" + findTargetType3 + "," + findTargetId3 + "},";
                            findLinks31 += "{" + 31 + "," + findTargetId3 + "},";
                        }
                        else
                        {
                            findLinks += "{" + findTargetType3 + "," + findTargetId3 + "},";
                        }

                        if (findTaregtfieldLinks3 != string.Empty)
                            findLinks += findTaregtfieldLinks3;

                        if (itemCount == 0)
                        {
                            findTips =
                                findTargetDetailType == "4"
                                    ? "{3,"
                                        + findTargetId.Substring(0, findTargetId.Length - 2)
                                        + "00,"
                                        + finalMatchedId
                                        + "}"
                                    : "{1,\"tip_obstacleItem\",1," + finalMatchedId + "}";
                        }
                    }
                }
                itemCount++;
            }
        }

        return (findLinks, findLinks31, findTips);
    }

    private static (string findLinks, string findLinks31) LinksBuild(
        List<(
            string targetId,
            string targetFindType,
            string targetFindDetailType,
            string hasFind
        )> findRankLinks,
        Dictionary<string, List<string>> fieldGroupDic,
        Dictionary<string, List<string>> baseDic,
        List<string> titleList
    )
    {
        var findLinks = string.Empty;
        var findLinks31 = string.Empty;

        foreach (var rankLinks in findRankLinks)
        {
            if (rankLinks.targetFindType == "1")
            {
                findLinks += "{" + rankLinks.targetFindType + "," + rankLinks.targetId + "},";
                findLinks31 += "{31," + rankLinks.targetId + "},";
            }
            else if (rankLinks.targetFindType == "19")
            {
                findLinks +=
                    "{"
                    + rankLinks.targetFindType
                    + ","
                    + rankLinks.targetFindDetailType
                    + ","
                    + rankLinks.targetId
                    + "},";
            }
            else if (rankLinks.targetFindType == "18")
            {
                findLinks += "{" + rankLinks.targetFindType + "," + rankLinks.targetId + "},";
            }
            if (fieldGroupDic != null && baseDic.ContainsKey(rankLinks.targetId))
            {
                var findTargetNickName = SafeGet(
                    baseDic,
                    rankLinks.targetId,
                    titleList.IndexOf("代号")
                );
                var findTargetOnlyNickName = SafeGet(
                    baseDic,
                    rankLinks.targetId,
                    titleList.IndexOf("唯一代号")
                );
                var findTaregtfieldLinks = FieldGroupLinks(
                    fieldGroupDic,
                    findTargetNickName,
                    findTargetOnlyNickName
                );

                if (findTaregtfieldLinks != string.Empty)
                    findLinks += findTaregtfieldLinks;
            }
        }

        return (findLinks, findLinks31);
    }

    private static List<(
        string targetId,
        string targetFindType,
        string targetFindDetailType,
        string hasFind
    )> FindRankLinks(
        string findTargetId,
        Dictionary<string, List<string>> baseDic,
        List<string> titleList,
        Dictionary<string, List<string>> dataTypeDic,
        List<string> findTargetRankList,
        int targetTypeIndex,
        int findTargetDetailTypeIndex,
        int findTargetTypeIndex
    )
    {
        var findItemListTuple = new List<(string, string, string, string)>();

        if (!baseDic.ContainsKey(findTargetId))
            return findItemListTuple;
        var targetType = SafeGet(baseDic, findTargetId, targetTypeIndex);

        // 优先级寻找
        foreach (var findTargetRank in findTargetRankList.Skip(1))
        {
            if (findTargetRank == null)
                continue;

            var rankParts = findTargetRank.Split('#');

            var findRankType = rankParts[0];
            var findRankParams1 = string.Empty;
            if (rankParts.Length >= 2)
            {
                findRankParams1 = rankParts[1];
            }

            int outPutIdGroupIndex = titleList.IndexOf("产出ID组");

            List<string> targetIdGroup;

            if (findRankType != "Any")
            {
                targetIdGroup = baseDic
                    .Where(kv =>
                        kv.Value.Count > outPutIdGroupIndex
                        && kv.Value[outPutIdGroupIndex].Contains(findTargetId)
                        && kv.Value[targetTypeIndex] == findRankType
                    )
                    .Select(kv => kv.Key)
                    .ToList();
            }
            else
            {
                targetIdGroup = baseDic
                    .Where(kv =>
                        kv.Value.Count > outPutIdGroupIndex
                        && kv.Value[outPutIdGroupIndex].Contains(findTargetId)
                    )
                    .Select(kv => kv.Key)
                    .ToList();
            }
            // 来源：非计算类型（查询）
            if (targetIdGroup.Count > 0)
            {
                foreach (var targetIdSource in targetIdGroup)
                {
                    var targetId = targetIdSource;
                    if (findRankParams1 != string.Empty)
                    {
                        if (findRankType.Contains("地标"))
                        {
                            var targetLevel = baseDic[targetIdSource][
                                titleList.IndexOf(findRankParams1)
                            ];
                            targetId = (
                                Convert.ToDouble(targetId) - Convert.ToDouble(targetLevel) + 1
                            ).ToString(CultureInfo.InvariantCulture);
                        }
                    }
                    var targetFindType = baseDic[targetId][findTargetTypeIndex];
                    var targetFindDetailType = baseDic[targetId][findTargetDetailTypeIndex];
                    var targetTypeNew = baseDic[targetId][targetTypeIndex];
                    if (!dataTypeDic.TryGetValue(targetTypeNew, out var targetTypeRow))
                    {
                        PluginLog.Write(
                            $"[LteData][FindItemListTuple] 类型 {targetTypeNew} 不在 dataTypeDic，跳过 id={targetId}"
                        );
                        continue;
                    }
                    var hasFind = targetTypeRow[4];

                    findItemListTuple.Add(
                        (targetId, targetFindType, targetFindDetailType, hasFind)
                    );
                }
            }
            // 来源：计算类型
            else
            {
                var targetId = string.Empty;

                // 来源：链-建类型需要计算ID
                if (findRankType == "链-建")
                {
                    targetId = (Convert.ToDouble(findTargetId) + 10).ToString(
                        CultureInfo.CurrentCulture
                    );
                    if (!baseDic.ContainsKey(targetId))
                        targetId = (Convert.ToDouble(findTargetId) + 70).ToString(
                            CultureInfo.CurrentCulture
                        );
                    if (!baseDic.ContainsKey(targetId))
                    {
                        targetId = string.Empty;
                    }
                    else
                    {
                        var targetTypeNew = baseDic[targetId][targetTypeIndex];
                        if (!targetTypeNew.Contains("链"))
                        {
                            targetId = string.Empty;
                        }
                    }
                }
                // 来源：链-网需要寻找上1个网Id或不变
                else if (findRankType == "链-网")
                {
                    targetId = (
                        Convert.ToDouble(findTargetId) + 30 + Convert.ToDouble(findRankParams1)
                    ).ToString(CultureInfo.CurrentCulture);

                    PluginLog.Write(
                        $"[LteData][FindRankLinks] 谁找1：{findTargetId},找谁：{targetId}"
                    );

                    if (!baseDic.ContainsKey(targetId))
                    {
                        targetId = (
                            Convert.ToDouble(findTargetId) + 60 + Convert.ToDouble(findRankParams1)
                        ).ToString(CultureInfo.CurrentCulture);

                        PluginLog.Write(
                            $"[LteData][FindRankLinks] 谁找2：{findTargetId},找谁：{targetId}"
                        );

                        if (!baseDic.ContainsKey(targetId))
                            targetId = (
                                Convert.ToDouble(findTargetId)
                                + 80
                                + Convert.ToDouble(findRankParams1)
                            ).ToString(CultureInfo.CurrentCulture);

                        PluginLog.Write(
                            $"[LteData][FindRankLinks] 谁找3：{findTargetId},找谁：{targetId}"
                        );

                        if (!baseDic.ContainsKey(targetId))
                        {
                            targetId = string.Empty;
                        }
                        else
                        {
                            var targetTypeNew = baseDic[targetId][targetTypeIndex];
                            if (!targetTypeNew.Contains("链"))
                            {
                                targetId = string.Empty;
                            }
                        }

                        PluginLog.Write(
                            $"[LteData][FindRankLinks] 谁找4：{findTargetId},找谁：{targetId}"
                        );
                    }
                }
                // 来源：Any-链-源 — 追溯链的最低级版本(01)的产出来源
                // 若当前链后两位已是01，跳过避免与 Any/类型匹配规则重复
                else if (findRankType == "Any-链-源")
                {
                    var id01 = findTargetId.Length >= 2 ? findTargetId[..^2] + "01" : string.Empty;

                    if (!string.IsNullOrEmpty(id01) && id01 != findTargetId)
                    {
                        var sourceIds = baseDic
                            .Where(kv =>
                                kv.Value.Count > outPutIdGroupIndex
                                && kv.Value[outPutIdGroupIndex].Contains(id01)
                            )
                            .Select(kv => kv.Key)
                            .ToList();

                        foreach (var sourceId in sourceIds)
                        {
                            var sourceFindType = SafeGet(baseDic, sourceId, findTargetTypeIndex);
                            var sourceFindDetailType = SafeGet(
                                baseDic,
                                sourceId,
                                findTargetDetailTypeIndex
                            );
                            var sourceType = SafeGet(baseDic, sourceId, targetTypeIndex);
                            if (!dataTypeDic.ContainsKey(sourceType))
                                continue;
                            var hasFind = dataTypeDic[sourceType][4];
                            findItemListTuple.Add(
                                (sourceId, sourceFindType, sourceFindDetailType, hasFind)
                            );
                        }
                    }
                    continue;
                }
                else if (findRankType == targetType)
                {
                    targetId = findTargetId;
                }

                if (targetId != string.Empty)
                {
                    var targetFindType = baseDic[targetId][findTargetTypeIndex];
                    var targetFindDetailType = baseDic[targetId][findTargetDetailTypeIndex];
                    var targetTypeNew = baseDic[targetId][targetTypeIndex];
                    if (!dataTypeDic.TryGetValue(targetTypeNew, out var targetTypeRow))
                    {
                        PluginLog.Write(
                            $"[LteData][FindItemListTuple] 类型 {targetTypeNew} 不在 dataTypeDic，跳过 id={targetId}"
                        );
                        continue;
                    }
                    var hasFind = targetTypeRow[4];

                    findItemListTuple.Add(
                        (targetId, targetFindType, targetFindDetailType, hasFind)
                    );
                }
            }
        }

        return findItemListTuple;
    }

    public static string RemoveDuplicateBracketsLinqOrdered(string input)
    {
        if (string.IsNullOrEmpty(input))
            return input;

        var matches = Regex.Matches(input, @"{[^}]+}");

        var uniqueItems = matches.Select(m => m.Value).Distinct().ToList();

        var returnValue = string.Join(",", uniqueItems);
        return returnValue;
    }

    private static string FieldGroupLinks(
        Dictionary<string, List<string>> fieldGroupDic,
        string findTargetNickName,
        string findTargetOnlyNickName
    )
    {
        string fieldLinks = String.Empty;
        var fieldList = new List<string>();

        if (fieldGroupDic.ContainsKey(findTargetNickName))
        {
            fieldList = fieldGroupDic[findTargetNickName];
        }
        else
        {
            if (fieldGroupDic.ContainsKey(findTargetOnlyNickName))
            {
                fieldList = fieldGroupDic[findTargetOnlyNickName];
            }
        }
        if (fieldList.Count > 2)
        {
            var fieldMap = fieldList[1];
            var fieldPrefix = OutputWildcardPubDic["活动地组"];
            double fieldIndex = 0;
            if (double.TryParse(fieldMap, out double fileMapDouble))
            {
                if (double.TryParse(fieldPrefix, out double fieldPrefixDouble))
                {
                    fieldIndex = fileMapDouble * 100 + fieldPrefixDouble;
                }
                else
                {
                    PluginLog.Write(
                        $"[LteData][FieldGroupLinks] 活动地组 \"{fieldPrefix}\" 解析失败，fieldIndex=0，field链接将全部跳过"
                    );
                }
            }

            fieldList = fieldList
                .Skip(2)
                .Where(str => !string.IsNullOrEmpty(str)) // 过滤空字符串和null
                .Where(str => str != "0") // 过滤空字符串和null
                .OrderBy(str => str) // 按字母顺序排序
                .ToList();

            if (fieldIndex > 0)
            {
                for (int i = 0; i < fieldList.Count; i++)
                {
                    var fieldValue = fieldList[i];
                    if (double.TryParse(fieldValue, out double fieldValueDouble))
                    {
                        fieldLinks +=
                            "{4,"
                            + (fieldIndex + fieldValueDouble + 1).ToString(
                                CultureInfo.InvariantCulture
                            )
                            + "},";
                    }
                }
            }
        }

        return fieldLinks;
    }
}
