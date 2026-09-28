using LibGit2Sharp;
using OfficeOpenXml;

namespace NumDesTools.Scanner;

/// <summary>
/// --check-merge &lt;merge-sha&gt;：合并事后审计。
/// 对 merge 提交的每个 xlsx 变更文件做三方行级对比（base / ours / theirs / 合并结果），
/// 抓两类"静默吞没"形态：
///   ① 回退吞没——某侧改了值，另一侧"改回 base 原值"（净变化=0 被当成没改），
///      单边采纳后对侧意图丢失。反查该侧分支历史确认"确实改过"才报告。
///   ② 同值异分支——两侧独立改成相同的值（同一底稿多分支流转的指纹），提示确认非巧合。
/// 报告打控制台；关键列（consumeData/reward 等）同时落 plugin.log。
/// </summary>
public static class MergeAuditRunner
{
    // 数值敏感列名（命中则额外落 plugin.log 留档）
    private static readonly string[] AuditColumns =
    [
        "consumeData", "reward", "dropId", "cost", "price",
    ];

    public static int Run(string[] args)
    {
        int idx = Array.IndexOf(args, "--check-merge");
        var repoPath = SvnGitTools.FindGitRoot(Environment.CurrentDirectory)
            ?? throw new InvalidOperationException("当前目录不在 Git 仓库内。");

        if (idx + 1 >= args.Length || string.IsNullOrWhiteSpace(args[idx + 1]))
            throw new ArgumentException("用法: Scanner --check-merge <merge-sha> [--max-history N]");

        var mergeRev = args[idx + 1];
        int maxHistoryCommits = 30;
        var mhIdx = Array.IndexOf(args, "--max-history");
        if (mhIdx >= 0 && mhIdx + 1 < args.Length && int.TryParse(args[mhIdx + 1], out var mh))
            maxHistoryCommits = mh;

        using var repo = new Repository(repoPath);
        var mergeCommit = repo.Lookup<Commit>(mergeRev)
            ?? throw new InvalidOperationException($"找不到提交: {mergeRev}");
        if (mergeCommit.Parents.Count() < 2)
            throw new InvalidOperationException(
                $"{mergeCommit.Sha[..9]} 不是 merge 提交（parents={mergeCommit.Parents.Count()}）");

        var parentList = mergeCommit.Parents.ToList();
        var ours = parentList[0];
        var theirs = parentList[1];
        var baseCommit = repo.ObjectDatabase.FindMergeBase(ours, theirs)
            ?? throw new InvalidOperationException("找不到 merge-base");

        Console.WriteLine($"[check-merge] merge={mergeCommit.Sha[..9]} {mergeCommit.MessageShort.Trim()}");
        Console.WriteLine($"[check-merge] ours={ours.Sha[..9]}  theirs={theirs.Sha[..9]}  base={baseCommit.Sha[..9]}");
        Console.WriteLine();

        var changes = repo.Diff.Compare<TreeChanges>(baseCommit.Tree, mergeCommit.Tree);
        var xlsxFiles = changes
            .Where(e => e.Path.StartsWith("Excels/Tables/", StringComparison.OrdinalIgnoreCase)
                        && e.Path.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase)
                        && !Path.GetFileName(e.Path).StartsWith("~$"))
            .Select(e => e.Path)
            .ToList();

        // 可选 --file <名称子串>: 只审计指定表（大区间全量扫描耗时，日常按表查）
        var fIdx = Array.IndexOf(args, "--file");
        if (fIdx >= 0 && fIdx + 1 < args.Length)
        {
            var filter = args[fIdx + 1];
            xlsxFiles = xlsxFiles.Where(p => p.Contains(filter, StringComparison.OrdinalIgnoreCase)).ToList();
            Console.WriteLine($"[check-merge] --file 过滤: {filter} → {xlsxFiles.Count} 个");
        }
        Console.WriteLine($"[check-merge] 区间内变更 xlsx: {xlsxFiles.Count} 个");
        Console.WriteLine();

        // LibGit2Sharp Repository 非线程安全：对侧 first-parent 链先在主线程物化成纯数据
        var theirsChain = new List<HistoryCommit>();
        for (var cur = theirs; cur != null && cur.Sha != baseCommit.Sha && theirsChain.Count < maxHistoryCommits;
             cur = cur.Parents.FirstOrDefault())
            theirsChain.Add(new HistoryCommit(cur.Sha, cur.Author.Name, cur.Author.When));

        int totalRevert = 0;
        int totalSameValue = 0;

        var auditResults = new System.Collections.Concurrent.ConcurrentDictionary<string, (List<string> Revert, List<string> SameValue)>(
            StringComparer.Ordinal);
        var auditErrors = new System.Collections.Concurrent.ConcurrentBag<string>();

        Parallel.ForEach(
            xlsxFiles.Select((p, i) => (p, i)),
            new ParallelOptions { MaxDegreeOfParallelism = Math.Max(1, Environment.ProcessorCount - 2) },
            item =>
        {
            var path = item.p;
            try
            {
                var baseData = ReadRows(ExportBlob(repoPath, $"{baseCommit.Sha}:{path}"), out var headers);
                var oursData = ReadRows(ExportBlob(repoPath, $"{ours.Sha}:{path}"), out _);
                var theirsData = ReadRows(ExportBlob(repoPath, $"{theirs.Sha}:{path}"), out _);
                var mergedData = ReadRows(ExportBlob(repoPath, $"{mergeCommit.Sha}:{path}"), out _);
                if (baseData == null || oursData == null || theirsData == null || mergedData == null)
                    return;

                var (revert, sameValue) = AuditRows(
                    repoPath, theirsChain, path, headers, baseData, oursData, theirsData, mergedData);

                auditResults[path] = (revert, sameValue);
            }
            catch (Exception ex)
            {
                auditErrors.Add($"{path}: {ex.Message}");
            }
        });

        // 结果按文件顺序输出（保持稳定阅读顺序）
        foreach (var path in xlsxFiles)
        {
            if (!auditResults.TryGetValue(path, out var r)) continue;
            if (r.Revert.Count == 0 && r.SameValue.Count == 0) continue;

            Console.WriteLine($"══ {Path.GetFileName(path)} ══");
            foreach (var x in r.Revert)
            {
                totalRevert++;
                Console.WriteLine($"  ⚠ 回退吞没: {x}");
            }
            foreach (var s in r.SameValue)
            {
                totalSameValue++;
                Console.WriteLine($"  ◇ 同值异分支: {s}");
            }
            Console.WriteLine();
        }
        foreach (var e in auditErrors)
            Console.WriteLine($"   [WARN] 跳过 {e}");

        Console.WriteLine("══════════════════════════════════");
        Console.WriteLine($"汇总: 回退吞没 {totalRevert} / 同值异分支 {totalSameValue}");
        return 0;
    }

    // ── 行级读取 ────────────────────────────────────────────────
    // 返回: sheet → (rowKey → fullRow 文本数组)；headers: sheet → 第 2 行字段名；读完删除临时文件
    private static Dictionary<string, Dictionary<string, string[]>>? ReadRows(
            string? path, out Dictionary<string, string[]> headers)
    {
        headers = new Dictionary<string, string[]>(StringComparer.Ordinal);
        if (path == null) return null;
        try
        {
            ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
            using var pkg = new ExcelPackage(new FileInfo(path));
            var result = new Dictionary<string, Dictionary<string, string[]>>(StringComparer.Ordinal);

            foreach (var ws in pkg.Workbook.Worksheets)
            {
                if (ws.Dimension == null) continue;
                var hdr = new string[ws.Dimension.End.Column + 1];
                for (var c = 1; c <= ws.Dimension.End.Column; c++)
                    hdr[c] = ws.Cells[2, c].Text?.Trim() ?? $"col{c}";
                headers[ws.Name] = hdr;
                var rows = new Dictionary<string, string[]>(StringComparer.Ordinal);
                for (var row = 5; row <= ws.Dimension.End.Row; row++)
                {
                    var key = ws.Cells[row, 2].Text?.Trim();
                    if (string.IsNullOrEmpty(key)) continue;
                    var vals = new string[ws.Dimension.End.Column + 1];
                    for (var c = 1; c <= ws.Dimension.End.Column; c++)
                        vals[c] = ws.Cells[row, c].Text ?? "";
                    rows[key] = vals;
                }
                result[ws.Name] = rows;
            }
            return result;
        }
        finally
        {
            try { File.Delete(path!); } catch { }
        }
    }

    // ── 行级审计 ────────────────────────────────────────────────
    private static (List<string> Revert, List<string> SameValue) AuditRows(
        string repoPath, List<HistoryCommit> chain, string relPath,
        Dictionary<string, string[]> headers,
        Dictionary<string, Dictionary<string, string[]>> baseData,
        Dictionary<string, Dictionary<string, string[]>> oursData,
        Dictionary<string, Dictionary<string, string[]>> theirsData,
        Dictionary<string, Dictionary<string, string[]>> mergedData)
    {
        var revert = new List<string>();
        var sameValue = new List<string>();
        var pendingProbes = new List<(string Sheet, string RowKey, int ColIdx, string ColName, string BaseValue, string OursDisplay, string TheirsDisplay)>();

        foreach (var (sheet, mergedSheet) in mergedData)
        {
            if (!baseData.TryGetValue(sheet, out var bSheet)
                || !oursData.TryGetValue(sheet, out var oSheet)
                || !theirsData.TryGetValue(sheet, out var tSheet)
                || !headers.TryGetValue(sheet, out var header))
                continue;

            foreach (var (rowKey, mRow) in mergedSheet)
            {
                if (rowKey.StartsWith("#")) continue; // 备注列头行, 非数据行
                if (!bSheet.TryGetValue(rowKey, out var bRow)
                    || !oSheet.TryGetValue(rowKey, out var oRow)
                    || !tSheet.TryGetValue(rowKey, out var tRow))
                    continue;

                for (var c = 3; c < mRow.Length && c < header.Length; c++)
                {
                    var colName = header[c];
                    var mVal = mRow[c] ?? "";
                    var oVal = c < oRow.Length ? oRow[c] ?? "" : "";
                    var tVal = c < tRow.Length ? tRow[c] ?? "" : "";
                    var bVal = c < bRow.Length ? bRow[c] ?? "" : "";

                    if (mVal == oVal && mVal == tVal) continue; // 与两侧一致，无信息

                    // 形态① 回退吞没: theirs 回原值(base)，ours 改了且被采纳
                    if (mVal == oVal && oVal != bVal && tVal == bVal)
                    {
                        pendingProbes.Add((sheet, rowKey, colIdx: c, colName, baseValue: bVal,
                            oursDisplay: Trunc(oVal, 20), theirsDisplay: Trunc(tVal, 20)));
                    }
                    // 形态② 同值异分支: 两侧都改了且值相同
                    else if (oVal != bVal && tVal != bVal && oVal == tVal && mVal == oVal)
                    {
                        var entry = $"{sheet}#{rowKey} {colName}: 两侧独立改为 {Trunc(oVal, 20)}（base={Trunc(bVal, 20)}）";
                        sameValue.Add(entry);
                        if (IsAuditColumn(colName))
                            PluginLog.Write($"[check-merge][audit] 同值异分支 {Path.GetFileName(relPath)} {entry}");
                    }
                }
            }
        }
        // ── 批量历史核查: 每提交解一次全表, 查全部可疑位置 ──
        if (pendingProbes.Count > 0)
        {
            // 逐提交解析, 记录每个 probe 首次出现 ≠base 值的提交
            var probeVerdicts = new (string? Hist, bool Verified)[pendingProbes.Count];
            var resolved = new bool[pendingProbes.Count];
            foreach (var commit in chain)
            {
                var tmp = ExportBlob(repoPath, $"{commit.Sha}:{relPath}");
                if (tmp == null) continue;
                try
                {
                    var tables = ReadSheets(tmp, pendingProbes.Select(p => p.Sheet).ToHashSet());
                    for (var i = 0; i < pendingProbes.Count; i++)
                    {
                        if (resolved[i]) continue;
                        var probe = pendingProbes[i];
                        if (!tables.TryGetValue(probe.Sheet, out var tbl)
                            || !tbl.TryGetValue(probe.RowKey, out var vals)) continue;
                        var v = probe.ColIdx < vals.Length ? vals[probe.ColIdx] ?? "" : "";
                        if (v != probe.BaseValue)
                        {
                            probeVerdicts[i] = (
                                $"{Trunc(v, 20)} @ {commit.Sha[..9]} {commit.Author} {commit.When.LocalDateTime:MM-dd HH:mm}",
                                true);
                            resolved[i] = true;
                        }
                    }
                }
                finally
                {
                    try { File.Delete(tmp); } catch { }
                }
            }

            for (var i = 0; i < pendingProbes.Count; i++)
            {
                var probe = pendingProbes[i];
                if (!probeVerdicts[i].Verified)
                    continue; // 对侧从未改过 → 无意图丢失，不报告
                if (string.IsNullOrWhiteSpace(probeVerdicts[i].Hist))
                    continue; // 历史值是空（空值不算"曾改过"）
                var entry =
                    $"{probe.Sheet}#{probe.RowKey} {probe.ColName}: " +
                    $"ours={probe.OursDisplay}（已采纳） theirs={probe.TheirsDisplay}=base原值 " +
                    $"| 对侧历史: {probeVerdicts[i].Hist}";
                revert.Add(entry);
                if (IsAuditColumn(probe.ColName))
                    PluginLog.Write($"[check-merge][audit] 回退吞没 {Path.GetFileName(relPath)} {entry}");
            }
        }

        return (revert, sameValue);
    }

    /// <summary>读指定 sheet 全表: sheet → (rowKey → 行文本数组)，列下标与 ReadRows 对齐。</summary>
    private static Dictionary<string, Dictionary<string, string[]>> ReadSheets(string path, HashSet<string> sheets)
    {
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        using var pkg = new ExcelPackage(new FileInfo(path));
        var result = new Dictionary<string, Dictionary<string, string[]>>(StringComparer.Ordinal);
        foreach (var ws in pkg.Workbook.Worksheets)
        {
            if (!sheets.Contains(ws.Name) || ws.Dimension == null) continue;
            var rows = new Dictionary<string, string[]>(StringComparer.Ordinal);
            for (var row = 5; row <= ws.Dimension.End.Row; row++)
            {
                var key = ws.Cells[row, 2].Text?.Trim();
                if (string.IsNullOrEmpty(key)) continue;
                var vals = new string[ws.Dimension.End.Column + 1];
                for (var c = 1; c <= ws.Dimension.End.Column; c++)
                    vals[c] = ws.Cells[row, c].Text ?? "";
                rows[key] = vals;
            }
            result[ws.Name] = rows;
        }
        return result;
    }

    private sealed record HistoryCommit(string Sha, string Author, DateTimeOffset When);

    private static bool IsAuditColumn(string colName) =>
        AuditColumns.Any(a => colName.Contains(a, StringComparison.OrdinalIgnoreCase));

    private static string Trunc(string s, int n) =>
        string.IsNullOrEmpty(s) ? "" : s.Length <= n ? s : s[..n] + "…";

    private static string? ExportBlob(string repoPath, string revAndPath)
    {
        try
        {
            var psi = new System.Diagnostics.ProcessStartInfo
            {
                FileName = "git",
                Arguments = $"cat-file blob \"{revAndPath}\"",
                WorkingDirectory = repoPath,
                RedirectStandardOutput = true,
                RedirectStandardError = true,
                UseShellExecute = false,
            };
            using var proc = System.Diagnostics.Process.Start(psi);
            if (proc == null) return null;
            var tmp = Path.Combine(Path.GetTempPath(), $"checkmerge_{Guid.NewGuid():N}.xlsx");
            using (var fs = File.Create(tmp))
                proc.StandardOutput.BaseStream.CopyTo(fs);
            proc.WaitForExit();
            return proc.ExitCode == 0 ? tmp : null;
        }
        catch
        {
            return null;
        }
    }
}
