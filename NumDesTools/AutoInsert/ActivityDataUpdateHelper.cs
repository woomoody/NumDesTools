namespace NumDesTools.AutoInsert;

internal static class ActivityDataUpdateHelper
{
    internal const int ActivityGroupFlagIndex = 4;

    internal static Dictionary<string, List<string>> BuildActivityEnumDefaults(
        object[,] headers,
        object[,] values
    )
    {
        var enumTypeColumn = FindColumn(headers, "枚举类型", "活动枚举类型");
        var pushTimeColumn = FindColumn(
            headers,
            "前端可获取活动时间2",
            "前端可获取活动时间"
        );
        var closeTimeColumn = FindColumn(headers, "活动关闭时间");
        var openConditionColumn = FindColumn(headers, "活动开启条件");
        var lifeTypeColumn = FindColumn(headers, "生命周期类型");
        var result = new Dictionary<string, List<string>>(StringComparer.Ordinal);
        var firstRow = values.GetLowerBound(0);
        var firstColumn = values.GetLowerBound(1);

        for (var rowOffset = 0; rowOffset < values.GetLength(0); rowOffset++)
        {
            var row = firstRow + rowOffset;
            var activityType = ToInvariantString(
                values.GetValue(row, firstColumn + enumTypeColumn)
            );
            if (string.IsNullOrWhiteSpace(activityType))
                continue;

            result[activityType] =
            [
                ToInvariantString(values.GetValue(row, firstColumn + pushTimeColumn))!,
                ToInvariantString(values.GetValue(row, firstColumn + closeTimeColumn))!,
                ToInvariantString(values.GetValue(row, firstColumn + openConditionColumn))!,
                ToInvariantString(values.GetValue(row, firstColumn + lifeTypeColumn))!,
            ];
        }

        return result;
    }

    internal static string GetActivityGroupFlag(string activityId, IReadOnlySet<string> groupIds) =>
        groupIds.Contains(activityId) ? "1" : "2";

    internal static List<string> InsertActivityGroupFlag(
        IReadOnlyList<string> rowWithoutActivityGroupFlag,
        string activityId,
        IReadOnlySet<string> groupIds
    )
    {
        if (rowWithoutActivityGroupFlag.Count != 8)
        {
            throw new ArgumentException(
                "Activity enum defaults must produce the eight non-group columns in Activity Template.",
                nameof(rowWithoutActivityGroupFlag)
            );
        }

        var row = new List<string>(rowWithoutActivityGroupFlag.Count + 1);
        for (var index = 0; index < rowWithoutActivityGroupFlag.Count; index++)
        {
            if (index == ActivityGroupFlagIndex)
                row.Add(GetActivityGroupFlag(activityId, groupIds));
            row.Add(rowWithoutActivityGroupFlag[index]);
        }

        return row;
    }

    internal static string? ResolveConfiguredActivityId(
        string hierarchyId,
        IReadOnlyDictionary<string, string> hierarchyToActivityId,
        IReadOnlySet<string> activityClientIds
    )
    {
        if (
            !hierarchyToActivityId.TryGetValue(hierarchyId, out var activityId)
            || string.IsNullOrWhiteSpace(activityId)
            || !activityClientIds.Contains(activityId)
        )
        {
            return null;
        }

        return activityId;
    }

    internal static string? FindFirstMappedActivityId(
        IReadOnlyList<string> hierarchyIds,
        IReadOnlyDictionary<string, string> hierarchyToActivityId,
        IReadOnlySet<string> existingActivityIds
    )
    {
        foreach (var hierarchyId in hierarchyIds)
        {
            var activityId = ResolveConfiguredActivityId(
                hierarchyId,
                hierarchyToActivityId,
                existingActivityIds
            );
            if (activityId is not null)
                return activityId;
        }

        return null;
    }

    private static int FindColumn(object[,] headers, params string[] candidateNames)
    {
        var headerRow = headers.GetLowerBound(0);
        var firstColumn = headers.GetLowerBound(1);
        for (var columnOffset = 0; columnOffset < headers.GetLength(1); columnOffset++)
        {
            var header = ToInvariantString(headers.GetValue(headerRow, firstColumn + columnOffset))?.Trim();
            if (candidateNames.Contains(header, StringComparer.Ordinal))
                return columnOffset;
        }

        throw new InvalidOperationException(
            $"活动枚举表缺少字段：{string.Join("/", candidateNames)}"
        );
    }

    private static string? ToInvariantString(object? value) =>
        value is null ? null : Convert.ToString(value, System.Globalization.CultureInfo.InvariantCulture);
}
