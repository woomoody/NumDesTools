using System.Diagnostics;
using System.Text;
using System.Text.RegularExpressions;

namespace NumDesTools.Tests;

// Frozen production oracle from 2d1c53c, only the declaration accessibility changed.
internal static class LtePerformanceCollectRowLegacy
{
    internal static string CollectRow(
        Dictionary<string, string> exportWildcardDyData,
        string funDepends,
        string funDy1,
        string funDy2,
        string funDy3,
        string funDy4,
        string funDy5,
        Dictionary<string, List<string>> baseData,
        string id
    )
    {
        funDy1 = string.IsNullOrEmpty(funDy1) ? "1" : funDy1;

        funDy2 = string.IsNullOrEmpty(funDy2) ? "消耗ID组" : funDy2;

        funDy3 = string.IsNullOrEmpty(funDy3) ? "消耗量组" : funDy3;

        funDy4 = string.IsNullOrEmpty(funDy4) ? "20" : funDy4;

        funDy5 = string.IsNullOrEmpty(funDy5) ? "1" : funDy5;

        List<string> idList = baseData.ContainsKey(id) ? baseData[id] : new List<string>();

        List<string> funDy2List = baseData.ContainsKey(funDy2)
            ? baseData[funDy2]
            : new List<string>();

        List<string> funDy3List = baseData.ContainsKey(funDy3)
            ? baseData[funDy3]
            : new List<string>();

        var loopTimes = int.Parse(funDy4);

        if (!exportWildcardDyData.TryGetValue(funDepends, out var dependsVal))
            return string.Empty;

        if (!long.TryParse(dependsVal, out long collectRowId))
        {
            Debug.Print($"CollectRow: cannot parse dependsVal as long");
            return dependsVal;
        }

        string strCollect = string.Empty;

        string spawnCollect = string.Empty;

        // 首次登记
        var idCollect = collectRowId.ToString();

        int findIndexFirst = idList.FindIndex(f => f == collectRowId.ToString());

        if (findIndexFirst != -1)
        {
            var funDy2Str = funDy2List[findIndexFirst];

            var funDy3Str = funDy3List[findIndexFirst];

            if (!string.IsNullOrEmpty(funDy2Str))
            {
                var funDy2StrSplit = Regex.Split(funDy2Str, "#");

                var funDy3StrSplit = Regex.Split(funDy3Str, "#");

                if (funDy3StrSplit.Length == funDy2StrSplit.Length)
                {
                    var sb = new StringBuilder();

                    for (int j = 0; j < funDy3StrSplit.Length; j++)
                    {
                        var temp = $"[{funDy2StrSplit[j]},{funDy3StrSplit[j]},{funDy2StrSplit[j]}]";

                        sb.Append(temp).Append(',');
                    }

                    if (sb.Length > 0)
                        sb.Length--;

                    strCollect = sb.ToString();
                }
            }
        }

        if (string.IsNullOrEmpty(strCollect))
        {
            Debug.Print($"{idCollect} collect empty, skip");
            return string.Empty;
        }

        strCollect = $"[{strCollect}]";

        // 追加后续
        for (int i = 0; i < loopTimes; i++)
        {
            collectRowId += int.Parse(funDy1);

            int findIndex = idList.FindIndex(f => f == collectRowId.ToString());

            if (findIndex != -1)
            {
                var funDy2Str = funDy2List[findIndex];

                var funDy3Str = funDy3List[findIndex];

                if (!string.IsNullOrEmpty(funDy2Str))
                {
                    var funDy2StrSplit = Regex.Split(funDy2Str, "#");

                    var funDy3StrSplit = Regex.Split(funDy3Str, "#");

                    if (funDy3StrSplit.Length == funDy2StrSplit.Length)
                    {
                        var sb = new StringBuilder();

                        for (int j = 0; j < funDy3StrSplit.Length; j++)
                        {
                            var temp =
                                $"[{funDy2StrSplit[j]},{funDy3StrSplit[j]},{funDy2StrSplit[j]}]";

                            sb.Append(temp).Append(',');
                        }

                        if (sb.Length > 0)
                            sb.Length--;

                        var stringSubCollect = sb.ToString();

                        strCollect += $",[{stringSubCollect}]";

                        idCollect += "," + collectRowId;
                    }
                    else
                    {
                        spawnCollect = collectRowId.ToString();

                        break;
                    }
                }
                else
                {
                    spawnCollect = collectRowId.ToString();

                    break;
                }
            }
            else
            {
                spawnCollect = collectRowId.ToString();

                break;
            }
        }

        if (funDy5 == "1")
            return $"[{idCollect}]";

        if (funDy5 == "2")
            return $"[{strCollect}]";

        if (funDy5 == "3")
            return spawnCollect;

        return exportWildcardDyData.GetValueOrDefault(funDepends, string.Empty);
    }
}
