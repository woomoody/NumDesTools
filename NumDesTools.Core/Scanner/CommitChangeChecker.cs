using System.Text.RegularExpressions;
using NumDesTools.AI;
using OfficeOpenXml;

namespace NumDesTools.Scanner;

/// <summary>
/// 提交↔diff 一致性检测：对指定区间的每个非 merge 提交，
/// 解析提交信息（活动 id / 别名 / 关键词），diff 出 xlsx 变更行，
/// 按"活动族"归类每条 change，找与提交声明不符的改动。
/// 规则先判；模糊带丢给 AI（TypeSafe 结构化判定，引擎走 LiteLLM）仲裁。
/// </summary>
public static partial class CommitChangeChecker
{
    // ── 提交信息解析 ────────────────────────────────────────────────

    public sealed record CommitIntent(
        string Sha,
        string Subject,
        string Author,
        List<string> Ids,        // 提交里的 5-10 位数字 id（活动 id 或其前缀）
        List<string> Keywords);  // 去掉 id/标点/通用词后的实词（≥2 字）

    // 注意不能用 \b：数字紧邻中文时（"764101寻找"）中文属 \w，无词边界会漏匹配
    [GeneratedRegex(@"(?<!\d)(\d{5,10})(?!\d)")]
    private static partial Regex RxId();

    private static readonly string[] StopWords =
    [
        "配置", "修改", "调整", "增加", "添加", "删除", "更新", "优化", "修复",
        "debug", "test", "初版", "提交", "表", "增加", "导出", "翻译", "多语言",
        "merge", "revert", "fix", "feat", "chore", "docs", "style", "perf", "test",
    ];

    public static CommitIntent ParseIntent(string sha, string subject, string author)
    {
        var ids = RxId().Matches(subject)
            .Select(m => m.Groups[1].Value)
            .Where(v => v.Length >= 5)
            .Distinct()
            .ToList();

        var words = subject
            .Replace('【', ' ').Replace('】', ' ')
            .Replace('/', ' ').Replace('（', ' ').Replace('）', ' ')
            .Replace('(', ' ').Replace(')', ' ')
            .Replace('+', ' ').Replace('-', ' ').Replace('_', ' ')
            .Split(' ', StringSplitOptions.RemoveEmptyEntries)
            .Select(w => w.Trim())
            .Where(w => w.Length >= 2)
            .Where(w => !StopWords.Contains(w, StringComparer.OrdinalIgnoreCase))
            .Where(w => !RxId().IsMatch(w))
            .Distinct()
            .ToList();

        return new CommitIntent(sha, subject, author, ids, words);
    }

    // ── 活动族索引 ─────────────────────────────────────────────────

    public sealed record ActivityFamily(
        string BaseName,             // 去尾主干备注（迷你宾果玩法-第一期-无尽的舞会）
        List<string> Ids,            // 族内全部活动 id（764201/764251/764271）
        string SourceFile);          // 出处表

    /// <summary>
    /// 从活动表构建 id→活动族 索引：
    /// 同一表内"备注去尾相同"或"id 共享≥4位前缀"的行聚成一族。
    /// </summary>
    public static List<ActivityFamily> BuildFamilyIndex(string activityClientDataPath)
    {
        var families = new List<ActivityFamily>();
        if (!File.Exists(activityClientDataPath))
            return families;

        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        using var pkg = new ExcelPackage(new FileInfo(activityClientDataPath));
        var ws = pkg.Workbook.Worksheets.FirstOrDefault();
        if (ws == null) return families;

        // 读 (id, 备注) 对：id 在第2列，备注在第3列（第4数据行起）
        var pairs = new List<(string Id, string Remark)>();
        for (var row = 5; row <= ws.Dimension.End.Row; row++)
        {
            var id = ws.Cells[row, 2].Text?.Trim();
            if (string.IsNullOrEmpty(id)) continue;
            var remark = ws.Cells[row, 3].Text?.Trim() ?? "";
            pairs.Add((id, remark));
        }

        // 备注主干：去掉尾部变体标记（A/B/C/1/2、-B、_B、"B"等）与期数词
        static string Stem(string remark)
        {
            if (string.IsNullOrEmpty(remark)) return "";
            // 去掉结尾的 -A/-B/-C/_A 等或孤字变体
            var s = Regex.Replace(remark, @"[-_\s]*[ABCD]{1,2}$", "");
            s = Regex.Replace(s, @"[-_]*\d+$", "");
            return s.TrimEnd('-', '_', ' ');
        }

        var byStem = pairs
            .GroupBy(p => Stem(p.Remark), StringComparer.Ordinal)
            .Where(g => !string.IsNullOrEmpty(g.Key))
            .ToList();

        foreach (var g in byStem)
        {
            var ids = g.Select(p => p.Id).ToList();
            // 按共享前缀把大组拆成前缀族（≥4 位共享）
            var clusters = ClusterByPrefix(ids, minPrefix: 4);
            foreach (var cluster in clusters)
            {
                if (cluster.Count == 0) continue;
                families.Add(new ActivityFamily(g.Key, cluster, Path.GetFileName(activityClientDataPath)));
            }
        }

        // 无备注/没聚上族的 id 单独成单例族（兜底查得到）
        var clustered = families.SelectMany(f => f.Ids).ToHashSet();
        foreach (var p in pairs)
        {
            if (!clustered.Contains(p.Id))
                families.Add(new ActivityFamily(p.Remark, [p.Id], Path.GetFileName(activityClientDataPath)));
        }

        return families;
    }

    private static List<List<string>> ClusterByPrefix(List<string> ids, int minPrefix)
    {
        var result = new List<List<string>>();
        var used = new HashSet<string>();
        var sorted = ids.OrderBy(x => x, StringComparer.Ordinal).ToList();
        foreach (var id in sorted)
        {
            if (used.Contains(id)) continue;
            var group = new List<string> { id };
            used.Add(id);
            foreach (var other in sorted)
            {
                if (used.Contains(other)) continue;
                var shared = CommonPrefixLen(id, other);
                if (shared >= minPrefix)
                {
                    group.Add(other);
                    used.Add(other);
                }
            }
            result.Add(group);
        }
        return result;
    }

    private static int CommonPrefixLen(string a, string b)
    {
        var i = 0;
        var max = Math.Min(a.Length, b.Length);
        while (i < max && a[i] == b[i]) i++;
        return i;
    }

    // ── 变更行提取 ─────────────────────────────────────────────────

    public sealed record CellChange(string Sheet, int Row, string Column, string OldValue, string NewValue);

    public sealed record RowChange(
        string File, string Sheet, int RowNumber,
        string RowId, string Remark,
        List<CellChange> Cells);

    /// <summary>用 EPPlus 对比两个 xlsx 流，输出行级变更（含 id 列与备注列定位）。</summary>
    /// <remarks>按第 2 列 id 对齐行、按第 2 行字段名对齐列：中间插行/插列不会把后续整表判为变更。</remarks>
    public static List<RowChange> DiffXlsxStreams(Stream oldStream, Stream newStream, string fileLabel)
    {
        var result = new List<RowChange>();
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");

        using var oldPkg = new ExcelPackage(oldStream);
        using var newPkg = new ExcelPackage(newStream);

        foreach (var newWs in newPkg.Workbook.Worksheets)
        {
            var oldWs = oldPkg.Workbook.Worksheets[newWs.Name];
            if (oldWs?.Dimension == null || newWs.Dimension == null) continue;

            var oldCols = ColumnsByName(oldWs);
            var oldRows = RowsById(oldWs);
            var newMaxCol = Math.Min(newWs.Dimension.End.Column, 200);
            var newMaxRow = Math.Min(newWs.Dimension.End.Row, 500000);

            for (var row = 5; row <= newMaxRow; row++)
            {
                var newId = newWs.Cells[row, 2].Text?.Trim() ?? "";
                if (string.IsNullOrEmpty(newId)) continue;
                var remark = newWs.Cells[row, 3].Text?.Trim() ?? "";

                if (!oldRows.TryGetValue(newId, out var oldRow))
                {
                    result.Add(new RowChange(fileLabel, newWs.Name, row, newId, remark,
                        [new CellChange(newWs.Name, row, "id", "", newId)]));
                    continue;
                }

                var cells = new List<CellChange>();
                for (var col = 3; col <= newMaxCol; col++)
                {
                    var name = newWs.Cells[2, col].Text?.Trim() ?? "";
                    var nv = newWs.Cells[row, col].Text ?? "";
                    var ov = oldCols.TryGetValue(name, out var oldCol)
                        ? oldWs.Cells[oldRow, oldCol].Text ?? ""
                        : "";
                    if (ov != nv)
                        cells.Add(new CellChange(newWs.Name, row, name.Length > 0 ? name : $"col{col}", ov, nv));
                }

                if (cells.Count > 0)
                    result.Add(new RowChange(fileLabel, newWs.Name, row, newId, remark, cells));
            }
        }
        return result;
    }

    private static Dictionary<string, int> ColumnsByName(ExcelWorksheet ws)
    {
        var map = new Dictionary<string, int>(StringComparer.Ordinal);
        for (var col = 3; col <= Math.Min(ws.Dimension.End.Column, 200); col++)
        {
            var name = ws.Cells[2, col].Text?.Trim();
            if (!string.IsNullOrEmpty(name)) map.TryAdd(name, col);
        }
        return map;
    }

    private static Dictionary<string, int> RowsById(ExcelWorksheet ws)
    {
        var map = new Dictionary<string, int>(StringComparer.Ordinal);
        for (var row = 5; row <= Math.Min(ws.Dimension.End.Row, 500000); row++)
        {
            var id = ws.Cells[row, 2].Text?.Trim();
            if (!string.IsNullOrEmpty(id)) map.TryAdd(id, row);
        }
        return map;
    }
}
