using NumDesTools.AutoInsert;
using Xunit;

namespace NumDesTools.Tests;

public class ActivityServerTemplateTests
{
    [Fact]
    public void ExportRepairsLegacyGroupPairWithoutChangingMemberOrManualClose()
    {
        var c = new ActivityServerTemplates.Catalog();
        c.Activities["10"] = ("成员", "8");
        c.Groups["900700"] = ("组", ["10"]);
        c.Groups["900800"] = ("另组", ["10"]);
        c.Legacy["900700"] = ["900700", "组", "-1", "0", "1", "条件", ""];
        var plan = c.Plan(new(), new() { ["8"] = ["-1", "7", "条件", ""] }, null);
        List<List<object>> rows =
        [
            ["900700", "组", "-3", 1d, 2d, "手改", "", "8", "900700"],
            ["900800", "另组", "-1", "5", "1", "", "", "8", "900800"],
            ["10", "成员", "-1", "1", "2", "", "", "8", "900700"],
        ];
        c.PrepareExport(rows, () => plan);
        Assert.Equal(new object[] { "-3", "0", "1", "手改" }, rows[0].GetRange(2, 4));
        Assert.Equal("5", rows[1][3]);
        Assert.Equal("1", rows[2][3]);
        Assert.Equal("2", rows[2][4]);
        Assert.Equal("7", plan.Rows["900800"][3]);
        Assert.Equal("1", plan.Rows["900800"][4]);
    }

    [Fact]
    public void UnresolvedGroupNeverExportsCorruptClose()
    {
        var c = new ActivityServerTemplates.Catalog();
        c.Groups["900700"] = ("组", ["missing"]);
        List<object> row = ["900700", "组", "-1", "1", "2", "", "", "8", "900700"];
        Assert.Throws<System.IO.InvalidDataException>(() =>
            c.PrepareExport([row], () => c.Plan(new(), new(), null))
        );
        Assert.Equal("2", row[4]);
    }

    [Fact]
    public void InvalidTimeDefaultsMustNotProduceAWrite()
    {
        var c = new ActivityServerTemplates.Catalog();
        c.Activities["123"] = ("新活动", "9");
        var result = c.Plan(new(), new() { ["9"] = ["-1", "待定", "条件", ""] }, null);
        Assert.Empty(result.Rows);
        Assert.Contains(result.Warnings, x => x.Contains("时间"));
    }

    [Fact]
    public void RemovedThenReappearedAndDeletedRowsStayManual()
    {
        string[] source =
        [
            "12",
            "活动",
            "-1",
            "0",
            "2",
            "条件",
            "",
            "9",
            "无活动组",
            "",
            "12月27日版本",
            "",
            "",
            "",
            "",
        ];
        var initial = ActivityServerTemplates.Compare(new(), new() { ["12"] = source }, new());
        var local = source.ToArray();
        local[10] = "";
        var gone = ActivityServerTemplates.Compare(new() { ["12"] = local }, new(), initial.States);
        Assert.Equal("来源移除", gone.Changes["12"].Status);
        var back = ActivityServerTemplates.Compare(
            new() { ["12"] = local },
            new() { ["12"] = source },
            gone.States
        );
        Assert.Equal("", back.Changes["12"].Values[10]);
        Assert.Contains("手动冲突", back.Changes["12"].Status);
        var deleted = ActivityServerTemplates.Compare(
            new(),
            new() { ["12"] = source },
            initial.States
        );
        Assert.Empty(deleted.Changes["12"].Values);
    }

    [Fact]
    public void GitFixCannotDeclareReleaseAndInvalidRangesFail()
    {
        const string header = "更新批次,活动号,更新描述,飞书任务,备注,来源,版本\n";
        var parsed = ActivityServerTemplates.ReadSnapshot(
            new StringReader(header + "12月27日版本,123,修复,,备注,Git 补录,660")
        );
        Assert.Equal("", parsed["123"][0]);
        Assert.Equal("", parsed["123"][1]);
        Assert.Throws<InvalidDataException>(() =>
            ActivityServerTemplates.ReadSnapshot(
                new StringReader(header + "待定,139024–21,说明,,,,")
            )
        );
    }

    [Fact]
    public void InconsistentTypesAndDuplicateOwnersNeverPickLastGroup()
    {
        var c = new ActivityServerTemplates.Catalog();
        c.Activities["1"] = ("活动", "7");
        c.Groups["4"] = ("组一", ["1"]);
        c.Groups["5"] = ("组二", ["1"]);
        var plan = c.Plan(new(), new() { ["7"] = ["-1", "0", "条件", ""] }, null);
        Assert.False(plan.Rows.ContainsKey("1"));
        Assert.Contains(plan.Warnings, x => x.Contains("多组冲突"));
    }

    [Fact]
    public void YearEndAndMidnightMatchVba()
    {
        var times = ActivityServerGenerationHelper.Times(
            new DateTime(2025, 12, 31).ToOADate(),
            1,
            -1,
            1
        );
        Assert.Equal("2025-12-31 23:59:00", times[8]);
        Assert.Equal("2026-01-01 23:59:00", times[10]);
        Assert.Equal("2025-12-30 00:00:00", times[0]);
        Assert.Throws<ArgumentOutOfRangeException>(() =>
            ActivityServerGenerationHelper.Times(45000, 0, 0, 0)
        );
    }

    [Fact]
    public void SeparateMergedRangesKeepTheirOwnScheduleBoundaries()
    {
        var result = ActivityServerGenerationHelper.Coalesce(
            [
                ("组合矿藏", 45000d, 45002d, 21, 105, 107, ""),
                ("组合矿藏", 45003d, 45005d, 21, 108, 110, ""),
                ("组合矿藏", 45006d, 45006d, 21, 111, 111, ""),
            ],
            new HashSet<string> { "组合矿藏" }
        );
        Assert.Equal(3, result.Count);
        Assert.Equal(107, result[0].Item6);
        Assert.Equal(108, result[1].Item5);
    }

    [Fact]
    public void OnlyLegacyTypeOneCoalescesAdjacentSameScheduleEntries()
    {
        var result = ActivityServerGenerationHelper.Coalesce(
            [
                ("BP", 45000d, 45000d, 5, 3, 3, ""),
                ("BP", 45001d, 45001d, 5, 4, 4, ""),
                ("BP", 45002d, 45002d, 5, 5, 5, "2"),
                ("普通", 45003d, 45003d, 5, 6, 6, ""),
                ("普通", 45004d, 45004d, 5, 7, 7, ""),
            ],
            new HashSet<string> { "BP" }
        );
        Assert.Equal(4, result.Count);
        Assert.Equal(4, result[0].Item6);
        Assert.Equal(45001d, result[0].Item3);
    }

    [Fact]
    public void SameFamilyUsesHistoryAndGroupsRequireAllMembers()
    {
        var c = new ActivityServerTemplates.Catalog();
        c.Activities["1"] = ("玩法-第1期-低", "99");
        c.Activities["2"] = ("玩法-第2期-低", "99");
        c.Groups["3"] = ("组", ["1", "2"]);
        c.Legacy["1"] = ["1", "玩法-第1期-低", "-2", "7", "2", "条件", ""];
        c.Legacy["3"] = ["3", "组", "-2", "7", "1", "条件", ""];
        var snapshot = new Dictionary<string, string[]>
        {
            ["2"] = ["", "12月27日版本", "说明", "", "", ""],
        };
        var plan = c.Plan(new(), new(), snapshot);
        Assert.Equal("7", plan.Rows["2"][3]);
        Assert.False(plan.Rows.ContainsKey("3"));
        snapshot["1"] = ["", "1月底整包", "说明", "", "", ""];
        Assert.False(c.Plan(new(), new(), snapshot).Rows.ContainsKey("3"));
        snapshot["1"] = snapshot["2"];
        Assert.Equal("12月27日版本", c.Plan(new(), new(), snapshot).Rows["3"][10]);
    }

    [Fact]
    public void MissingVersionFieldsPreserveBaselineAndAllowLaterIncrementalCsv()
    {
        string[] row =
        [
            "10",
            "活动",
            "-1",
            "7",
            "2",
            "",
            "",
            "8",
            "无活动组",
            "660",
            "旧",
            "说明",
            "任务",
            "备注",
            "来源",
        ];
        var prior = ActivityServerTemplates.Merge(null, row, null);
        var local = row.ToArray();
        Array.Fill(local, "", 9, 6);
        var offline = ActivityServerTemplates.Merge(row, local, prior.State);
        Assert.Equal(row, offline.Values);
        Assert.Equal(row, offline.State.Input);
        Assert.Equal(row, offline.State.Written);
        var manual = row.ToArray();
        manual[11] = "";
        manual[12] = "人工";
        local[10] = "新";
        local[11] = "新说明";
        local[12] = "新任务";
        var next = ActivityServerTemplates.Merge(manual, local, offline.State);
        Assert.Equal("新", next.Values[10]);
        Assert.Equal("", next.Values[11]);
        Assert.Equal("人工", next.Values[12]);
        Assert.Equal("660", next.Values[9]);
        Assert.Null(next.State.Written[12]);
        Assert.Null(next.State.Written[11]);
    }

    [Theory]
    [InlineData("offline")]
    [InlineData("partial")]
    [InlineData("removed")]
    [InlineData("csv")]
    public void ManualOwnershipSurvivesReturningToOldAutomaticValue(string mode)
    {
        string[] row =
        [
            "10",
            "活动",
            "-1",
            "7",
            "2",
            "",
            "",
            "8",
            "无活动组",
            "660",
            "原批次",
            "原说明",
            "",
            "",
            "",
        ];
        var first = ActivityServerTemplates.Compare(new(), new() { ["10"] = row }, new());
        var manual = row.ToArray();
        manual[10] = "";
        manual[11] = "人工";
        var source = row.ToArray();
        source[10] = mode == "offline" ? "" : "第二批";
        source[11] = "";
        var seen = ActivityServerTemplates.Compare(
            new() { ["10"] = manual },
            mode is "removed" or "partial" ? new() : new() { ["10"] = source },
            first.States,
            partialSnapshot: mode == "partial"
        );
        var prior = ActivityServerTemplates.Deserialize(seen.Serialize());
        Assert.Null(prior["2:10"].Written[10]);
        Assert.Null(prior["2:10"].Written[11]);
        Assert.Equal("原批次", first.States["2:10"].Written[10]);
        foreach (var batch in new[] { "第三批", "第四批" })
        {
            source[10] = batch;
            source[11] = "新说明";
            source[12] = batch;
            var next = ActivityServerTemplates.Compare(
                new() { ["10"] = row },
                new() { ["10"] = source },
                prior
            );
            row = next.Changes["10"].Values;
            Assert.Equal("原批次", row[10]);
            Assert.Equal("原说明", row[11]);
            Assert.Equal(batch, row[12]);
            prior = ActivityServerTemplates.Deserialize(next.Serialize());
        }
    }

    [Fact]
    public void EqualValueFormulaIsProtectedEvenAfterReplacementWithLiteral()
    {
        string[] row =
        [
            "10",
            "活动",
            "-1",
            "7",
            "2",
            "",
            "",
            "8",
            "无活动组",
            "660",
            "旧",
            "",
            "",
            "",
            "",
        ];
        var first = ActivityServerTemplates.Compare(new(), new() { ["10"] = row }, new());
        var seen = ActivityServerTemplates.Compare(
            new() { ["10"] = row },
            new(),
            first.States,
            partialSnapshot: true,
            formulaColumns: new() { ["10"] = [10, 11] }
        );
        var saved = ActivityServerTemplates.Deserialize(seen.Serialize())["2:10"];
        Assert.Null(saved.Written[10]);
        Assert.Null(saved.Written[11]);
        var source = row.ToArray();
        source[10] = "新";
        source[11] = "非空";
        Assert.Equal(row, ActivityServerTemplates.Merge(row, source, saved).Values);
        Assert.Equal(row, ActivityServerTemplates.Merge(row, source, null, [11]).Values);
    }

    [Fact]
    public void SavedBaselineRoundTripsAndFailedWriteDoesNotAdvanceIt()
    {
        string[] row =
        [
            "10",
            "活动",
            "-1",
            "7",
            "2",
            "条件",
            "",
            "10",
            "无活动组",
            "",
            "旧批次",
            "",
            "",
            "",
            "",
        ];
        var first = ActivityServerTemplates.Compare(new(), new() { ["10"] = row }, new());
        var saved = first.Serialize();
        var previous = ActivityServerTemplates.Deserialize(saved);
        var changed = row.ToArray();
        changed[10] = "新批次";
        var second = ActivityServerTemplates.Compare(
            new() { ["10"] = row },
            new() { ["10"] = changed },
            previous
        );
        Assert.Equal("改期", second.Changes["10"].Status);
        Assert.Throws<IOException>(() =>
            second.Apply(() => throw new IOException(), x => saved = x)
        );
        Assert.Equal("旧批次", ActivityServerTemplates.Deserialize(saved)["2:10"].Input[10]);
        second.Apply(() => { }, x => saved = x);
        Assert.Equal("新批次", ActivityServerTemplates.Deserialize(saved)["2:10"].Written[10]);
        var third = ActivityServerTemplates.Compare(
            new() { ["10"] = changed },
            new() { ["10"] = changed },
            ActivityServerTemplates.Deserialize(saved)
        );
        Assert.Equal("未变", third.Changes["10"].Status);
        Assert.Equal(saved, third.Serialize());
    }

    [Fact]
    [Trait("Category", "LocalData")]
    public void OfflineFullComparison()
    {
        var folder = Environment.GetEnvironmentVariable("ACTIVITY_SERVER_TABLES");
        var path = Environment.GetEnvironmentVariable("ACTIVITY_SERVER_CSV");
        if (folder == null || path == null)
            return;
        var catalog = ActivityServerTemplates.Catalog.Load(folder);
        var book = Path.Combine(folder, "#活动服务端表ActivityServerData.xlsm");
        IEnumerable<IDictionary<string, object>> Read(string sheet, string start) =>
            MiniExcelLibs
                .MiniExcel.Query(book, sheetName: sheet, startCell: start, useHeaderRow: true)
                .Cast<IDictionary<string, object>>();
        var existing = Read("活动模板", "A1")
            .Where(x => x["活动id"] != null)
            .Select(x =>
                ActivityServerTemplates
                    .Headers.Select(k => x.TryGetValue(k, out var v) ? v?.ToString() ?? "" : "")
                    .ToArray()
            )
            .ToDictionary(x => x[0]);
        var defaults = Read("活动枚举", "C1")
            .Where(x => x["枚举类型"] != null)
            .ToDictionary(
                x => x["枚举类型"].ToString()!,
                x =>
                    new[] { "前端可获取活动时间2", "活动关闭时间", "活动开启条件", "生命周期类型" }
                        .Select(k => x[k]?.ToString() ?? "")
                        .ToList()
            );
        using var csv = File.OpenText(path);
        var snapshot = ActivityServerTemplates.ReadSnapshot(csv);
        var all = catalog.Plan(existing, defaults, null);
        var current = catalog.Plan(existing, defaults, snapshot);
        var old = catalog.Legacy;
        var common = old.Keys.Intersect(existing.Keys).ToArray();
        var diff = Enumerable
            .Range(0, 7)
            .Select(i => common.Count(id => old[id][i] != existing[id][i]))
            .ToArray();
        var generated = all.Rows.Keys.Intersect(old.Keys).ToArray();
        var delta = Enumerable
            .Range(0, 7)
            .Select(i => generated.Count(id => old[id][i] != all.Rows[id][i]))
            .ToArray();
        var audit = new
        {
            differences = common
                .Where(id => !old[id].SequenceEqual(existing[id].Take(7)))
                .Select(id => new
                {
                    id,
                    legacy = old[id],
                    current = existing[id],
                }),
            combined = all.Rows,
            continuous = catalog.ContinuousIds,
            old = old.Count,
            existing = existing.Count,
            common = common.Length,
            diff,
            generated = generated.Length,
            delta,
            all = all.Rows.Count,
            appended = all.Rows.Keys.Except(existing.Keys).Count(),
            all.Warnings,
            snapshot = snapshot.Count,
            current = current.Rows,
            issues = current.Warnings,
            missing = old.Keys.Except(all.Rows.Keys),
            extra = all.Rows.Keys.Except(old.Keys),
        };
        File.WriteAllText(
            Path.Combine(Path.GetTempPath(), "activity-server-diff.json"),
            Newtonsoft.Json.JsonConvert.SerializeObject(audit)
        );
        var firstBatch = ActivityServerTemplates.Compare(existing, current.Rows, new());
        File.WriteAllLines(
            Path.Combine(Path.GetTempPath(), "activity-server-baseline.jsonl"),
            firstBatch.Serialize()
        );
        var merged = new Dictionary<string, string[]>(existing);
        foreach (var (id, change) in firstBatch.Changes)
            merged[id] = change.Values;
        var nextBatch = ActivityServerTemplates.Compare(
            merged,
            catalog.Plan(merged, defaults, snapshot).Rows,
            ActivityServerTemplates.Deserialize(firstBatch.Serialize())
        );
        Assert.Equal(firstBatch.Serialize(), nextBatch.Serialize());
        foreach (var (id, change) in nextBatch.Changes)
            Assert.Equal(merged[id], change.Values);
        Assert.NotEmpty(common);
        Assert.NotEmpty(current.Rows);
        foreach (var id in generated)
            Assert.Equal(old[id].Skip(2), all.Rows[id].Skip(2).Take(5));
        foreach (var (id, row) in existing)
            if (all.Rows.TryGetValue(id, out var proposed))
                Assert.Equal(row, ActivityServerTemplates.Merge(row, proposed, null).Values);
        foreach (var row in current.Rows.Values)
        {
            var first = ActivityServerTemplates.Merge(null, row, null);
            var next = ActivityServerTemplates.Merge(first.Values, row, first.State);
            Assert.Equal("未变", next.Status);
            Assert.Equal(first.Values, next.Values);
        }
    }

    [Fact]
    public void UnknownTypeAndMixedGroupRequireEvidence()
    {
        var catalog = new ActivityServerTemplates.Catalog();
        catalog.Activities.Add("1", ("活动-第1期", "901"));
        catalog.Activities.Add("2", ("活动-第2期", "902"));
        catalog.Groups.Add("3", ("组", ["1", "2"]));
        var plan = catalog.Plan([], new() { ["通用"] = ["-1", "0", "条件", ""] }, null);
        Assert.Empty(plan.Rows);
        Assert.Contains(plan.Warnings, x => x.Contains("组冲突"));
        Assert.Contains(plan.Warnings, x => x.Contains("未知"));
    }

    [Fact]
    public void ThreeWayPreservesManualClearsAndRemoval()
    {
        string[] source =
        [
            "123",
            "活动",
            "-1",
            "7",
            "2",
            "条件",
            "",
            "10",
            "无活动组",
            "",
            "12月27日版本",
            "说明",
            "",
            "原备注",
            "",
        ];
        var one = ActivityServerTemplates.Merge(null, source, null);
        var current = one.Values.ToArray();
        current[11] = "";
        current[13] = "手改";
        source[10] = "1月底整包";
        source[11] = "新说明";
        var two = ActivityServerTemplates.Merge(current, source, one.State);
        Assert.Equal("1月底整包", two.Values[10]);
        Assert.Equal("", two.Values[11]);
        Assert.Equal("手改", two.Values[13]);
        Assert.Contains("手动冲突", two.Status);
        var three = ActivityServerTemplates.Merge(two.Values, source, two.State);
        Assert.Equal(two.Values, three.Values);
        var removed = ActivityServerTemplates.Merge(three.Values, null, three.State);
        Assert.Equal("来源移除", removed.Status);
        Assert.Equal(two.Values, removed.Values);
    }

    [Fact]
    public void ReadsShortcutRangesWithoutInferringVersion()
    {
        var rows = ActivityServerTemplates.ReadSnapshot(
            new StringReader(
                "更新批次,活动号,更新描述,飞书任务,备注\n12月27日版本,139011–14 / 139021–24,说明,,备注"
            )
        );
        Assert.Equal(8, rows.Count);
        Assert.Equal("", rows["139024"][0]);
        Assert.Equal("12月27日版本", rows["139014"][1]);
    }

    [Fact]
    public void UsesRowSpanAndFixedChinaOffsetEvenWhenCloseIsText()
    {
        var times = ActivityServerGenerationHelper.Times(
            new DateTime(2024, 2, 28, 8, 0, 0).ToOADate(),
            2,
            "-1",
            "7"
        );
        Assert.Equal("2024-02-27 08:00:00", times[0]);
        Assert.Equal("2024-03-01 07:59:00", times[2]);
        Assert.Equal(times[2], times[8]);
        Assert.Equal("2024-03-08 07:59:00", times[10]);
        Assert.Equal(
            new DateTimeOffset(2024, 3, 7, 23, 59, 0, TimeSpan.Zero).ToUnixTimeSeconds().ToString(),
            times[11]
        );
    }
}
