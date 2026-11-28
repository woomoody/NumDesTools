using NumDesTools.AutoInsert;

namespace NumDesTools.Tests;

public sealed class ActivityDataUpdateTests
{
    [Fact]
    public void ActivityEnumDefaults_IgnoreWhetherActivityGroupColumn()
    {
        object[,] headers =
        {
            {
                "枚举类型",
                "前端可获取活动时间2",
                "活动关闭时间",
                "是否活动组",
                "活动开启条件",
                "生命周期类型",
            },
        };
        object[,] values = { { "34", "-1", "7", "1", "\"{}\"", "1" } };

        var result = ActivityDataUpdateHelper.BuildActivityEnumDefaults(headers, values);

        Assert.Equal(new[] { "-1", "7", "\"{}\"", "1" }, result["34"]);
    }

    [Fact]
    public void ActivityEnumDefaults_SupportExcelOneBasedRangeArraysAndPreserveNumericTypes()
    {
        var headers = (object[,])Array.CreateInstance(
            typeof(object),
            [1, 5],
            [1, 1]
        );
        var values = (object[,])Array.CreateInstance(
            typeof(object),
            [1, 5],
            [1, 1]
        );
        headers[1, 1] = "枚举类型";
        headers[1, 2] = "前端可获取活动时间2";
        headers[1, 3] = "活动关闭时间";
        headers[1, 4] = "活动开启条件";
        headers[1, 5] = "生命周期类型";
        values[1, 1] = 34;
        values[1, 2] = -1;
        values[1, 3] = 7;
        values[1, 4] = "\"{}\"";
        values[1, 5] = 1;

        var result = ActivityDataUpdateHelper.BuildActivityEnumDefaults(headers, values);

        Assert.Equal(new object[] { -1, 7, "\"{}\"", 1 }, result["34"]);
    }

    [Theory]
    [InlineData("group-1", "1")]
    [InlineData("activity-1", "2")]
    public void ActivityGroupFlag_IsDerivedFromHierarchyGroupIds(string activityId, string expected)
    {
        var groupIds = new HashSet<string>(StringComparer.Ordinal) { "group-1" };

        var result = ActivityDataUpdateHelper.GetActivityGroupFlag(activityId, groupIds);

        Assert.Equal(expected, result);
    }

    [Fact]
    public void ActivityTemplateRow_InsertsComputedFlagAfterCloseTime()
    {
        var rowWithoutFlag = new List<string>
        {
            "activity-1",
            "活动备注",
            "-1",
            "7",
            "\"{}\"",
            "1",
            "34",
            "group-1",
        };
        var groupIds = new HashSet<string>(StringComparer.Ordinal) { "group-1" };

        var result = ActivityDataUpdateHelper.InsertActivityGroupFlag(
            rowWithoutFlag,
            "activity-1",
            groupIds
        );

        Assert.Equal(
            new[]
            {
                "activity-1",
                "活动备注",
                "-1",
                "7",
                "2",
                "\"{}\"",
                "1",
                "34",
                "group-1",
            },
            result
        );
    }

    [Fact]
    public void GroupRepresentative_UsesHierarchyToActivityMapping()
    {
        var hierarchyIds = new[] { "hierarchy-1", "hierarchy-2" };
        var hierarchyToActivityId = new Dictionary<string, string>(StringComparer.Ordinal)
        {
            ["hierarchy-1"] = "activity-41",
            ["hierarchy-2"] = "activity-42",
        };
        var activityIds = new HashSet<string>(StringComparer.Ordinal)
        {
            "activity-41",
            "activity-42",
        };

        var result = ActivityDataUpdateHelper.FindFirstMappedActivityId(
            hierarchyIds,
            hierarchyToActivityId,
            activityIds
        );

        Assert.Equal("activity-41", result);
    }

    [Fact]
    public void ResolveConfiguredActivityId_RequiresActivityClientDataEntry()
    {
        var hierarchyToActivityId = new Dictionary<string, string>(StringComparer.Ordinal)
        {
            ["hierarchy-1"] = "activity-missing-from-client-data",
        };
        var activityClientIds = new HashSet<string>(StringComparer.Ordinal) { "activity-41" };

        var result = ActivityDataUpdateHelper.ResolveConfiguredActivityId(
            "hierarchy-1",
            hierarchyToActivityId,
            activityClientIds
        );

        Assert.Null(result);
    }

    [Fact]
    public void GroupRepresentative_SkipsUnmappedAndUnavailableComponents()
    {
        var hierarchyIds = new[] { "missing-hierarchy", "missing-activity", "hierarchy-3" };
        var hierarchyToActivityId = new Dictionary<string, string>(StringComparer.Ordinal)
        {
            ["missing-activity"] = "not-in-template",
            ["hierarchy-3"] = "activity-43",
        };
        var activityIds = new HashSet<string>(StringComparer.Ordinal) { "activity-43" };

        var result = ActivityDataUpdateHelper.FindFirstMappedActivityId(
            hierarchyIds,
            hierarchyToActivityId,
            activityIds
        );

        Assert.Equal("activity-43", result);
    }
}
