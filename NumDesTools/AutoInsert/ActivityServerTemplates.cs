using System.Text.RegularExpressions;
using Microsoft.VisualBasic.FileIO;
using MiniExcelLibs;
using Newtonsoft.Json;

namespace NumDesTools.AutoInsert;

internal static class ActivityServerTemplates
{
    internal static readonly string[] Headers =
    [
        "活动id",
        "活动名称",
        "前端可获取活动时间",
        "活动关闭时间",
        "是否活动组",
        "活动开启条件",
        "生命周期类型",
        "活动枚举类型",
        "活动组id",
        "版本",
        "更新批次",
        "更新描述",
        "飞书任务",
        "备注",
        "版本/热更备注",
    ];

    internal sealed record Baseline(string[] Input, string?[] Written, bool Removed = false);

    internal sealed record Change(string[] Values, Baseline State, string Status);

    // Ownership is one-way. Never mutate the caller's checkpoint before write verification.
    private static Baseline Observe(Baseline prior, string[] current, HashSet<int>? formulas)
    {
        string?[]? copy = null;
        for (int i = 0; i < prior.Written.Length; i++)
            if (
                prior.Written[i] is { } last
                && (current[i] != last || formulas?.Contains(i) == true)
            )
                (copy ??= prior.Written.ToArray())[i] = null;
        return copy == null ? prior : prior with { Written = copy };
    }

    internal static Change Merge(
        string[]? current,
        string[]? source,
        Baseline? previous,
        HashSet<int>? formulas = null
    )
    {
        var original = previous;
        if (previous != null && current != null)
            previous = Observe(previous, current, formulas);
        if (source == null)
            return new(
                current!,
                previous! with
                {
                    Removed = true,
                },
                previous!.Removed ? "未变" : "来源移除"
            );
        var values = current?.ToArray() ?? new string[source.Length];
        var owned = previous?.Written.ToArray() ?? new string?[source.Length];
        var input = source.ToArray();
        bool conflict = !ReferenceEquals(original, previous);
        for (int i = 0; i < source.Length; i++)
        {
            // Missing metadata (offline or partial CSV) is not a request to erase it.
            if (i >= 9 && previous != null && string.IsNullOrWhiteSpace(source[i]))
            {
                input[i] = previous.Input[i];
                continue;
            }
            // Existing template business columns are manual, including intentional blanks.
            if (
                previous == null
                && current != null
                && (i < 9 || current[i] != "" || formulas?.Contains(i) == true)
            )
            {
                if (i >= 9 && current[i] != source[i])
                    conflict = true;
                continue;
            }
            if (previous != null && owned[i] == null)
            {
                conflict |= current![i] != source[i] && (i >= 9 || previous.Input[i] != source[i]);
                continue;
            }
            values[i] = source[i];
            owned[i] = source[i];
        }
        string status =
            previous == null || previous.Removed ? "新增"
            : previous.Input[10] != input[10] ? "改期"
            : previous.Input.SequenceEqual(input) ? "未变"
            : "更新";
        return new(values, new(input, owned), conflict ? status + "·手动冲突" : status);
    }

    internal static Dictionary<string, string[]> ReadSnapshot(TextReader reader)
    {
        using var csv = new TextFieldParser(reader);
        csv.SetDelimiters(",");
        var header = csv.ReadFields() ?? throw new InvalidDataException("速览为空");
        foreach (var column in new[] { "更新批次", "活动号", "更新描述", "飞书任务", "备注" })
            if (!header.Contains(column))
                throw new InvalidDataException("速览缺列：" + column);
        if (header.Distinct().Count() != header.Length)
            throw new InvalidDataException("速览列名重复");
        var items = new Dictionary<string, List<string[]>>();
        while (!csv.EndOfData)
        {
            var fields = csv.ReadFields()!;
            if (fields.Length != header.Length)
                throw new InvalidDataException("速览列数不符");
            string Get(string key) =>
                Array.IndexOf(header, key) is int i && i >= 0 ? fields[i] : "";
            foreach (var id in Expand(Get("活动号")))
            {
                if (!items.TryGetValue(id, out var rows))
                    items[id] = rows = [];
                var git = Get("来源").StartsWith("Git", StringComparison.OrdinalIgnoreCase);
                rows.Add([
                    git ? "" : Get("版本"),
                    git ? "" : Get("更新批次"),
                    Get("更新描述"),
                    Get("飞书任务"),
                    Get("备注"),
                    Get("来源"),
                ]);
            }
        }
        return items.ToDictionary(
            p => p.Key,
            p =>
            {
                string Join(int index) =>
                    string.Join("；", p.Value.Select(x => x[index]).Where(x => x != "").Distinct());
                string Unique(int index)
                {
                    var values = p
                        .Value.Select(x => x[index])
                        .Where(x => x != "")
                        .Distinct()
                        .ToArray();
                    if (values.Length > 1)
                        throw new InvalidDataException($"{p.Key} 版本或批次冲突：{Join(index)}");
                    return values.SingleOrDefault() ?? "";
                }
                return new[]
                {
                    Unique(0),
                    Unique(1),
                    Join(2),
                    Join(3),
                    Join(4),
                    string.Join(
                        " · ",
                        new[] { Unique(0), Unique(1), Join(2), Join(4), Join(5) }.Where(x =>
                            x != ""
                        )
                    ),
                };
            }
        );
    }

    private static IEnumerable<string> Expand(string text)
    {
        foreach (string part in Regex.Split(text.Trim(), @"\s*[/、,，;；\r\n]+\s*"))
        {
            var match = Regex.Match(
                part,
                @"^([1-9][0-9]{0,14})(?:\s*[-–—~～至]\s*([0-9]{1,15}))?$"
            );
            if (!match.Success)
                throw new InvalidDataException("活动号格式错误：" + part);
            var start = match.Groups[1].Value;
            var suffix = match.Groups[2].Value;
            if (suffix.Length > start.Length)
                throw new InvalidDataException(part);
            long first = long.Parse(start),
                last = long.Parse(start[..(start.Length - suffix.Length)] + suffix);
            if (last < first || last - first > 999)
                throw new InvalidDataException(part);
            for (long i = first; i <= last; i++)
                yield return i.ToString(CultureInfo.InvariantCulture);
        }
    }

    internal sealed record Batch(
        Dictionary<string, Change> Changes,
        Dictionary<string, Baseline> States
    )
    {
        internal string[] Serialize() =>
            States
                .OrderBy(x => x.Key, StringComparer.Ordinal)
                .Select(x => JsonConvert.SerializeObject(x.Value))
                .ToArray();

        internal void Apply(System.Action writeAndVerify, Action<string[]> stage)
        {
            var payload = Serialize();
            if (payload.Any(line => line.Length > 32767))
                throw new InvalidDataException("同步记录超过 Excel 单元格上限");
            writeAndVerify();
            stage(payload);
        }
    }

    internal static Dictionary<string, Baseline> Deserialize(IEnumerable<string> lines)
    {
        var result = new Dictionary<string, Baseline>();
        foreach (var line in lines)
        {
            var state = JsonConvert.DeserializeObject<Baseline>(line);
            if (
                state?.Input?.Length != Headers.Length
                || state.Written?.Length != Headers.Length
                || state.Input[4] is not ("1" or "2")
            )
                throw new InvalidDataException("同步基线损坏");
            result.Add(state.Input[4] + ":" + state.Input[0], state);
        }
        return result;
    }

    internal static Batch Compare(
        Dictionary<string, string[]> existing,
        Dictionary<string, string[]> proposed,
        Dictionary<string, Baseline> previous,
        bool partialSnapshot = false,
        Dictionary<string, HashSet<int>>? formulaColumns = null
    )
    {
        var states = new Dictionary<string, Baseline>(previous);
        // Also observe IDs outside the current CSV and rows blocked by a kind conflict.
        foreach (var (key, state) in previous)
        {
            var id = state.Input[0];
            if (
                existing.TryGetValue(id, out var row)
                && (
                    (partialSnapshot && !proposed.ContainsKey(id))
                    || row[4] != state.Input[4]
                    || (
                        proposed.TryGetValue(id, out var candidate)
                        && candidate[4] != state.Input[4]
                    )
                )
            )
                states[key] = Observe(state, row, formulaColumns?.GetValueOrDefault(id));
        }
        var changes = new Dictionary<string, Change>();
        foreach (var id in proposed.Keys.Union(previous.Values.Select(x => x.Input[0])))
        {
            if (partialSnapshot && !proposed.ContainsKey(id))
                continue;
            var source = proposed.GetValueOrDefault(id);
            var current = existing.GetValueOrDefault(id);
            var key = (source ?? current)?[4] + ":" + id;
            var prior = states.GetValueOrDefault(key);
            if (
                (prior != null && current == null)
                || (current != null && current[4] != (source ?? current)[4])
                || (
                    prior == null
                    && (previous.ContainsKey("1:" + id) || previous.ContainsKey("2:" + id))
                )
            )
            {
                // Do not resurrect deleted rows or transfer ownership across kinds.
                var saved =
                    prior
                    ?? states.GetValueOrDefault("1:" + id)
                    ?? states.GetValueOrDefault("2:" + id);
                changes[id] = new(
                    current ?? [],
                    saved ?? new(source!, new string?[Headers.Length]),
                    "手动冲突"
                );
                continue;
            }
            var change = Merge(current, source, prior, formulaColumns?.GetValueOrDefault(id));
            changes.Add(id, change);
            states[key] = change.State;
        }
        return new(changes, states);
    }

    internal sealed record Proposal(Dictionary<string, string[]> Rows, List<string> Warnings);

    internal sealed class Catalog
    {
        internal Dictionary<string, (string Name, string Type)> Activities { get; } = new();
        internal Dictionary<string, (string Name, string[] Members)> Groups { get; } = new();
        internal HashSet<string> ContinuousIds { get; } = new();
        internal Dictionary<string, string[]> Legacy { get; } = new();

        internal static Catalog Load(string folder)
        {
            var c = new Catalog();
            IEnumerable<IDictionary<string, object>> Read(
                string file,
                string sheet = "Sheet1",
                string start = "B2",
                int skip = 2
            ) =>
                MiniExcel
                    .Query(
                        Path.Combine(folder, file),
                        sheetName: sheet,
                        startCell: start,
                        useHeaderRow: true
                    )
                    .Skip(skip)
                    .Cast<IDictionary<string, object>>();
            static string Cell(IDictionary<string, object> row, string key) =>
                Convert.ToString(row[key], CultureInfo.InvariantCulture) ?? "";
            foreach (var row in Read("ActivityClientData.xlsx"))
                if (Cell(row, "id") is { Length: > 0 } id)
                    c.Activities.Add(id, (Cell(row, "#备注"), Cell(row, "type")));
            var map = Read("ActivityClientHierarchyData.xlsx")
                .Where(x => Cell(x, "id") != "")
                .ToDictionary(x => Cell(x, "id"), x => Cell(x, "activityIds"));
            foreach (var row in Read("ActivityClientHierarchyGroupData.xlsx"))
            {
                var id = Cell(row, "id");
                if (id == "")
                    continue;
                var links =
                    JsonConvert.DeserializeObject<string[]>(Cell(row, "hierarchyActivityIDs"))
                    ?? [];
                c.Groups.Add(
                    id,
                    (Cell(row, "#备注"), links.Select(k => map.GetValueOrDefault(k, "")).ToArray())
                );
            }
            const string old = "#活动服务端表ActivityServerData-旧.xlsm";
            if (File.Exists(Path.Combine(folder, old)))
                foreach (var row in Read(old, "活动模板", "A1", 0))
                    if (Cell(row, "活动id") is { Length: > 0 } id)
                    {
                        c.Legacy.Add(id, Headers.Take(7).Select(k => Cell(row, k)).ToArray());
                        if (Cell(row, "活动类型") == "1")
                            c.ContinuousIds.Add(id);
                    }
            return c;
        }

        // Only repair the 4c5f8f4 signature in the in-memory export, never the workbook.
        internal void PrepareExport(IEnumerable<List<object>> rows, Func<Proposal> propose)
        {
            const int flag = ActivityDataUpdateHelper.ActivityGroupFlagIndex;
            int close = Array.IndexOf(Headers, "活动关闭时间");
            int owner = Array.IndexOf(Headers, "活动组id");
            foreach (var row in rows)
            {
                var id = row[0].ToString()!;
                if (!Groups.ContainsKey(id) || row[flag]?.ToString() == "1")
                    continue;
                if (
                    row[flag]?.ToString() != "2"
                    || row[close]?.ToString() != "1"
                    || row.ElementAtOrDefault(owner)?.ToString() != id
                    || !propose().Rows.TryGetValue(id, out var resolved)
                    || resolved[flag] != "1"
                )
                    throw new InvalidDataException(
                        $"{id} 活动组标记冲突，请核对活动关闭时间和是否活动组"
                    );
                row[close] = resolved[close];
                row[flag] = resolved[flag];
            }
        }

        internal Proposal Plan(
            Dictionary<string, string[]> existing,
            Dictionary<string, List<string>> defaults,
            Dictionary<string, string[]>? snapshot
        )
        {
            var rows = new Dictionary<string, string[]>();
            var warnings = new List<string>();
            var owners = Groups
                .SelectMany(g => g.Value.Members.Select(id => (id, g.Key)))
                .ToLookup(x => x.id, x => x.Key);
            var candidates =
                new Dictionary<string, (string Name, string Type, string Owner, bool IsGroup)>();
            foreach (var (id, a) in Activities)
            {
                var links = owners[id].Distinct().ToArray();
                if (Groups.ContainsKey(id) || links.Length > 1)
                {
                    warnings.Add($"{id} 同号或多组冲突");
                    continue;
                }
                candidates[id] = (a.Name, a.Type, links.SingleOrDefault() ?? "无活动组", false);
            }
            foreach (var (id, g) in Groups)
            {
                var types = g
                    .Members.Select(k => Activities.GetValueOrDefault(k).Type)
                    .Distinct()
                    .ToArray();
                if (
                    Activities.ContainsKey(id)
                    || types.Length != 1
                    || string.IsNullOrEmpty(types[0])
                )
                {
                    warnings.Add($"{id} 组冲突：同号、成员缺失或类型不一致");
                    continue;
                }
                candidates[id] = (g.Name, types[0], id, true);
            }
            if (snapshot != null)
                foreach (var id in snapshot.Keys.Except(candidates.Keys))
                    warnings.Add($"{id} 速览无唯一映射");
            static string Family(string name) => Regex.Replace(name, @"第[0-9]+期", "第#期");
            var groupIds = Groups.Keys.ToHashSet(StringComparer.Ordinal);
            var history = Legacy
                .Concat(existing.Where(x => !Legacy.ContainsKey(x.Key)))
                .Where(x =>
                    candidates.ContainsKey(x.Key)
                    && x.Value[2] != ""
                    && x.Value[3] != ""
                    && x.Value[4] == (candidates[x.Key].IsGroup ? "1" : "2")
                )
                .ToLookup(
                    x =>
                        (
                            candidates[x.Key].Type,
                            candidates[x.Key].IsGroup,
                            candidates[x.Key].Owner == "无活动组",
                            Family(x.Value[1])
                        ),
                    x => x.Value
                );
            foreach (var (id, c) in candidates)
            {
                var note = snapshot?.GetValueOrDefault(id);
                if (snapshot != null && note == null)
                {
                    if (!c.IsGroup)
                        continue;
                    var members = Groups[id].Members;
                    if (!members.Any(snapshot.ContainsKey))
                        continue;
                    if (
                        members.Any(k => !snapshot.ContainsKey(k) || !candidates.ContainsKey(k))
                        || members.Select(k => (snapshot[k][0], snapshot[k][1])).Distinct().Count()
                            != 1
                    )
                    {
                        warnings.Add($"{id} 组成员批次不完整或不一致");
                        continue;
                    }
                    note = Enumerable
                        .Range(0, 6)
                        .Select(i =>
                            members.Select(k => snapshot[k][i]).Distinct().Count() == 1
                                ? snapshot[members[0]][i]
                                : ""
                        )
                        .ToArray();
                    if (note[0] == "" && note[1] is "" or "待定")
                        continue;
                }
                if (string.IsNullOrWhiteSpace(c.Name) || string.IsNullOrWhiteSpace(c.Type))
                {
                    warnings.Add($"{id} 缺名称或类型");
                    continue;
                }
                var flag = ActivityDataUpdateHelper.GetActivityGroupFlag(id, groupIds);
                var exact = Legacy.GetValueOrDefault(id);
                if (exact != null && exact[4] != flag)
                {
                    warnings.Add($"{id} 历史组标记冲突");
                    continue;
                }
                var similar = history[(c.Type, c.IsGroup, c.Owner == "无活动组", Family(c.Name))]
                    .DistinctBy(x => (x[2], x[3], x[5], x[6]))
                    .ToArray();
                if (exact == null && similar.Length > 1)
                {
                    warnings.Add($"{id} 历史模板冲突");
                    continue;
                }
                var template = exact ?? similar.SingleOrDefault();
                if (template != null && (template[2] == "" || template[3] == ""))
                {
                    warnings.Add($"{id} 历史时间为空");
                    continue;
                }
                if (template == null && !defaults.ContainsKey(c.Type))
                {
                    warnings.Add($"{id} 未知类型 {c.Type}");
                    continue;
                }
                var settings =
                    template == null
                        ? defaults[c.Type]
                        : new List<string> { template[2], template[3], template[5], template[6] };
                if (
                    settings.Count != 4
                    || !int.TryParse(settings[0], out _)
                    || !int.TryParse(settings[1], out _)
                )
                {
                    warnings.Add($"{id} 模板时间不是整数天");
                    continue;
                }
                var core = ActivityDataUpdateHelper.InsertActivityGroupFlag(
                    [
                        id,
                        c.Name,
                        settings[0],
                        settings[1],
                        settings[2] ?? "",
                        settings[3] ?? "",
                        c.Type,
                        c.Owner,
                    ],
                    id,
                    groupIds
                );
                rows[id] = [.. core, .. note ?? ["", "", "", "", "", ""]];
            }
            return new(rows, warnings);
        }
    }
}
