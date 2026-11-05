using System.Text.RegularExpressions;
using LibGit2Sharp;
using NumDesTools.AI;
using OfficeOpenXml;

namespace NumDesTools.Scanner;

/// <summary>
/// --check-commit 主流程：枚举区间内非 merge 提交 → 解析意图 →
/// blob 级 xlsx 对比 → 活动族归类 → 规则判定 + AI 仲裁 → 报告。
/// </summary>
public static partial class CommitCheckRunner
{
    public sealed record Verdict(string Level, string Reason);
    // Level: ok | family(同族弱警告) | suspicious(跨族/不匹配) | unstructured(提交无信息)

    public static int Run(string[] args, string? aiApiKey = null, string? aiEndpoint = null)
    {
        int idx = Array.IndexOf(args, "--check-commit");
        var repoPath = SvnGitTools.FindGitRoot(Environment.CurrentDirectory)
            ?? throw new InvalidOperationException("当前目录不在 Git 仓库内。");

        // 参数：--check-commit <since> [until]   默认 until=HEAD
        string since, until = "HEAD";
        if (idx + 1 < args.Length && !args[idx + 1].StartsWith("--", StringComparison.Ordinal))
        {
            since = args[idx + 1];
            if (idx + 2 < args.Length && !args[idx + 2].StartsWith("--", StringComparison.Ordinal))
                until = args[idx + 2];
        }
        else
        {
            since = "HEAD~10";
        }

        var useAi = !args.Contains("--no-ai");
        int maxCommits = 200;
        var mcIdx = Array.IndexOf(args, "--max");
        if (mcIdx >= 0 && mcIdx + 1 < args.Length && int.TryParse(args[mcIdx + 1], out var mc))
            maxCommits = mc;

        // 可选 --file <名称子串>: 只检查改动了指定表的提交
        string? fileFilter = null;
        var fIdx = Array.IndexOf(args, "--file");
        if (fIdx >= 0 && fIdx + 1 < args.Length)
            fileFilter = args[fIdx + 1];

        Console.WriteLine($"[check-commit] 仓库: {repoPath}");
        Console.WriteLine($"[check-commit] 区间: {since}..{until} (最多 {maxCommits} 条)");

        var families = LoadFamilyIndex(repoPath);
        Console.WriteLine($"[check-commit] 活动族索引: {families.Count} 族 (来自 ActivityClientData)");

        using var repo = new Repository(repoPath);

        // 支持 rev 表达式（HEAD / HEAD~8 / sha 前缀 / 分支名）→ 先 rev-parse
        static Commit? ResolveRev(Repository repo, string rev)
        {
            try
            {
                return repo.Lookup<Commit>(rev);
            }
            catch
            {
                return null;
            }
        }

        // 解析区间端点为 Commit（since 不含，until 含）
        var untilCommit = ResolveRev(repo, until)
            ?? throw new InvalidOperationException($"找不到区间终点提交: {until}");
        var sinceCommit = ResolveRev(repo, since);

        // since..until（git 区间语义，since 不含），只留非 merge（parents<=1）。
        var filter = new CommitFilter
        {
            IncludeReachableFrom = untilCommit,
            ExcludeReachableFrom = sinceCommit,
            SortBy = CommitSortStrategies.Topological | CommitSortStrategies.Time,
        };
        var commits = repo.Commits.QueryBy(filter)
            .Where(c => c.Parents.Count() <= 1)
            .Take(maxCommits)
            .ToList();
        Console.WriteLine($"[check-commit] 待检提交（非 merge）: {commits.Count}");
        Console.WriteLine();

        var totalSuspicious = 0;
        var totalFamilyWarn = 0;
        var totalUnstructured = 0;

        for (var ci = 0; ci < commits.Count; ci++)
        {
            var commit = commits[ci];
            Console.WriteLine($"[check-commit] ({ci + 1}/{commits.Count}) {commit.Sha[..9]} {commit.MessageShort.Trim()}");
            var intent = CommitChangeChecker.ParseIntent(commit.Sha[..9], commit.MessageShort, commit.Author.Name);
            var rowChanges = CollectRowChanges(repo, repoPath, commit, fileFilter);

            // 分类判定
            var (suspicious, familyWarn, hasUnstructured) = JudgeCommit(intent, rowChanges, families, useAi, aiApiKey, aiEndpoint);

            if (!suspicious.Any() && !familyWarn.Any() && !intent.Ids.Any() && !intent.Keywords.Any())
            {
                totalUnstructured++;
                Console.WriteLine($"⚠ {intent.Sha} [{intent.Author}] {intent.Subject}");
                Console.WriteLine("   └ 提交信息无活动id/可识别关键词，无法核验（历史不规范提交）");
                Console.WriteLine();
                continue;
            }

            if (!suspicious.Any() && !familyWarn.Any())
            {
                Console.WriteLine($"✓ {intent.Sha} [{intent.Author}] {intent.Subject}");
                Console.WriteLine($"   └ {rowChanges.Count} 行变更全部与提交声明匹配");
                Console.WriteLine();
                continue;
            }

            Console.WriteLine($"◈ {intent.Sha} [{intent.Author}] {intent.Subject}");
            foreach (var s in suspicious)
            {
                totalSuspicious++;
                Console.WriteLine($"   ✗ 可疑: {s}");
            }
            foreach (var w in familyWarn)
            {
                totalFamilyWarn++;
                Console.WriteLine($"   △ 同族变体: {w}");
            }
            Console.WriteLine();
        }

        Console.WriteLine("══════════════════════════════════");
        Console.WriteLine($"汇总: 可疑 {totalSuspicious} / 同族变体 {totalFamilyWarn} / 无结构化信息 {totalUnstructured}");
        return 0;
    }

    // ── 活动族索引（带缓存）─────────────────────────────────────
    private static List<CommitChangeChecker.ActivityFamily>? _families;

    private static List<CommitChangeChecker.ActivityFamily> LoadFamilyIndex(string repoPath)
    {
        if (_families != null) return _families;
        var activityTable = Path.Combine(repoPath, "Excels", "Tables", "ActivityClientData.xlsx");
        _families = CommitChangeChecker.BuildFamilyIndex(activityTable);
        return _families;
    }

    // ── 收集一个提交的全部 xlsx 行变更 ──────────────────────────
    private static List<CommitChangeChecker.RowChange> CollectRowChanges(
        Repository repo, string repoPath, Commit commit, string? fileFilter)
    {
        var parentList = commit.Parents.ToList();
        if (parentList.Count == 0) return [];
        var parent = parentList[0];
        var result = new List<CommitChangeChecker.RowChange>();

        // 用 Diff 拿变更文件清单（只看 Tables 下的 xlsx）
        var changes = repo.Diff.Compare<TreeChanges>(parent.Tree, commit.Tree);
        foreach (var entry in changes)
        {
            var path = entry.Path;
            if (!path.StartsWith("Excels/Tables/", StringComparison.OrdinalIgnoreCase)) continue;
            if (!path.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase)) continue;
            if (fileFilter != null && !path.Contains(fileFilter, StringComparison.OrdinalIgnoreCase)) continue;
            if (Path.GetFileName(path).StartsWith("~$")) continue;

            // 大 xlsx 用 LibGit2Sharp GetContentStream 偶发 OOM → 改 git CLI 导出临时文件（实测稳）
            var oldTmp = ExportBlobToTemp(repoPath, $"{parent.Sha}:{path}");
            var newTmp = ExportBlobToTemp(repoPath, $"{commit.Sha}:{path}");
            if (oldTmp == null || newTmp == null) continue;
            try
            {
                using var oldStream = File.OpenRead(oldTmp);
                using var newStream = File.OpenRead(newTmp);
                var rows = CommitChangeChecker.DiffXlsxStreams(
                    oldStream, newStream, Path.GetFileName(path));
                result.AddRange(rows);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"   [WARN] 无法对比 {path}: {ex.Message}");
            }
            finally
            {
                try { File.Delete(oldTmp); } catch { }
                try { File.Delete(newTmp); } catch { }
            }
        }
        return result;
    }

    /// <summary>git CLI 导出 blob 到临时文件（绕开 LibGit2Sharp 大 blob OOM）。</summary>
    private static string? ExportBlobToTemp(string repoPath, string revAndPath)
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
            var tmp = Path.Combine(Path.GetTempPath(), $"checkcommit_{Guid.NewGuid():N}.xlsx");
            using (var fs = File.Create(tmp))
                proc.StandardOutput.BaseStream.CopyTo(fs);
            proc.WaitForExit();
            if (proc.ExitCode != 0)
            {
                try { File.Delete(tmp); } catch { }
                return null;
            }
            return tmp;
        }
        catch
        {
            return null;
        }
    }

    // ── 判定 ────────────────────────────────────────────────────
    private static (List<string> Suspicious, List<string> FamilyWarn, bool Unstructured) JudgeCommit(
        CommitChangeChecker.CommitIntent intent,
        List<CommitChangeChecker.RowChange> changes,
        List<CommitChangeChecker.ActivityFamily> families,
        bool useAi,
        string? aiApiKey,
        string? aiEndpoint)
    {
        var suspicious = new List<string>();
        var familyWarn = new List<string>();

        if (changes.Count == 0)
            return (suspicious, familyWarn, intent.Ids.Count == 0 && intent.Keywords.Count == 0);

        // 提交声明的 id → 所属族
        var declaredFamilies = new List<CommitChangeChecker.ActivityFamily>();
        foreach (var id in intent.Ids)
        {
            var fam = FindFamily(families, id);
            if (fam != null && !declaredFamilies.Contains(fam))
                declaredFamilies.Add(fam);
        }

        // AI 仲裁缓存：同提交内相同判定不重复调用
        var aiCache = new Dictionary<string, Verdict>();

        foreach (var change in changes)
        {
            var rowFam = string.IsNullOrEmpty(change.RowId)
                ? null
                : FindFamily(families, change.RowId);

            // 1) 提交完全没提 id/关键词 → 预警（不进 AI）
            if (intent.Ids.Count == 0 && intent.Keywords.Count == 0)
            {
                suspicious.Add($"{change.File}#{change.Sheet} 行{change.RowNumber} " +
                               $"id={change.RowId} 备注={Trunc(change.Remark, 20)} " +
                               $"(提交无任何声明)");
                continue;
            }

            // 2) 变更行 id 无法定位活动族（公共表/新 id）→ 跳过
            if (rowFam == null)
                continue;

            // 3) 提交里的 id 与行 id 同族 → 匹配
            if (intent.Ids.Any(i => rowFam.Ids.Contains(i) || i == change.RowId))
                continue;

            // 4) 提交 id 与行 id 属于已声明族 → 同族变体弱警告
            if (declaredFamilies.Any(df => df.BaseName == rowFam.BaseName))
            {
                familyWarn.Add($"{change.File}#{change.Sheet} 行{change.RowNumber} " +
                               $"id={change.RowId}（族:{Trunc(rowFam.BaseName, 16)}）" +
                               $"提交写的是 {string.Join('/', intent.Ids)}");
                continue;
            }

            // 5) 文字匹配：提交关键词 vs 族主干
            var textScore = intent.Keywords.Count == 0
                ? 0.0
                : intent.Keywords.Max(k => Similarity(k, rowFam.BaseName));

            if (textScore >= 0.6)
                continue; // 文字高度相似 → 认可

            // 6) 模糊带 → AI 仲裁；暂停期间保留纯规则判定，不发送模型请求。
            if (useAi && AiFeatureAvailability.IsEnabled)
            {
                var verdict = AiJudge(intent, change, rowFam, aiCache, aiApiKey, aiEndpoint);
                if (verdict.Level == "ok")
                    continue;
                suspicious.Add($"{change.File}#{change.Sheet} 行{change.RowNumber} " +
                               $"id={change.RowId} 备注={Trunc(change.Remark, 20)} " +
                               $"归属族={Trunc(rowFam.BaseName, 16)} → {verdict.Reason}");
            }
            else
            {
                suspicious.Add($"{change.File}#{change.Sheet} 行{change.RowNumber} " +
                               $"id={change.RowId} 备注={Trunc(change.Remark, 20)} " +
                               $"归属族={Trunc(rowFam.BaseName, 16)} " +
                               $"(提交声明: {Trunc(string.Join('/', intent.Ids.Concat(intent.Keywords)), 30)})");
            }
        }

        return (suspicious, familyWarn, false);
    }

    private static Verdict AiJudge(
        CommitChangeChecker.CommitIntent intent,
        CommitChangeChecker.RowChange change,
        CommitChangeChecker.ActivityFamily rowFam,
        Dictionary<string, Verdict> cache,
        string? aiApiKey,
        string? aiEndpoint)
    {
        var apiKey = aiApiKey;
        var endpoint = aiEndpoint;
        if (string.IsNullOrWhiteSpace(apiKey) || string.IsNullOrWhiteSpace(endpoint))
            return new Verdict("unknown", "未配置判定引擎");

        var cacheKey = $"{intent.Sha}|{change.File}|{change.Sheet}|{change.RowNumber}";
        if (cache.TryGetValue(cacheKey, out var cached)) return cached;

        try
        {
            var cellDesc = string.Join("; ", change.Cells
                .Take(3)
                .Select(c => $"{c.Column}: {Trunc(c.OldValue, 20)} → {Trunc(c.NewValue, 30)}"));

            var request = new TypeSafeClient.TypeSafeRequest
            {
                State = new
                {
                    提交信息 = intent.Subject,
                    提交声明的id = intent.Ids,
                    提交关键词 = intent.Keywords,
                    变更 = new
                    {
                        文件 = change.File,
                        表 = change.Sheet,
                        行id = change.RowId,
                        行备注 = change.Remark,
                        该行所属活动族 = new { 名称 = rowFam.BaseName, 族内id = rowFam.Ids },
                        改动单元格 = cellDesc,
                    },
                },
                Questions =
                {
                    ["match"] = new TypeSafeClient.TypeSafeQuestion
                    {
                        Type = "choice",
                        Options = ["匹配", "可疑", "不匹配"],
                        Instructions = new
                        {
                            说明 = "判断这次表格变更是否与提交信息声明的内容一致。" +
                                  "变更行 id 与提交 id 属于同一活动族（多套资源变体）算匹配。" +
                                  "提交关键词与活动族备注高度相似算匹配。" +
                                  "变更内容明显属于提交未声明的其他活动算不匹配。无法确定选可疑。",
                        },
                    },
                },
            };

            var resp = TypeSafeClient.EvaluateAsync(request, apiKey, endpoint).GetAwaiter().GetResult();
            var a = resp.Answers["match"];
            var level = a.Choice switch
            {
                "匹配" => "ok",
                "不匹配" => "suspicious",
                _ => "suspicious",
            };
            var conf = a.Confidence ?? 0;
            var verdict = new Verdict(level, $"AI={a.Choice}(置信{conf:P0})");
            cache[cacheKey] = verdict;
            return verdict;
        }
        catch (Exception ex)
        {
            // AI 失败（偶发空回包等）→ 降级为文字相似度规则判定，不阻塞流程
            var sim = intent.Keywords.Count == 0
                ? 0.0
                : intent.Keywords.Max(k => Similarity(k, rowFam.BaseName));
            var verdict = sim >= 0.45
                ? new Verdict("ok", $"AI不可用，按词相似({sim:P0})判定匹配")
                : new Verdict("suspicious", $"AI判定失败({Trunc(ex.Message, 30)})，词相似仅{sim:P0}");
            cache[cacheKey] = verdict;
            return verdict;
        }
    }

    // ── 工具 ────────────────────────────────────────────────────

    private static CommitChangeChecker.ActivityFamily? FindFamily(
        List<CommitChangeChecker.ActivityFamily> families, string id)
    {
        // 精确 id 命中
        var exact = families.FirstOrDefault(f => f.Ids.Contains(id));
        if (exact != null) return exact;
        // 前缀命中（变更行 id 是活动 id 的子资源 id，如 7642018658 → 764201）
        foreach (var f in families)
        {
            foreach (var famId in f.Ids)
            {
                if (id.Length > famId.Length && id.StartsWith(famId, StringComparison.Ordinal))
                    return f;
            }
        }
        return null;
    }

    private static double Similarity(string a, string b)
    {
        if (string.IsNullOrEmpty(a) || string.IsNullOrEmpty(b)) return 0;
        if (b.Contains(a, StringComparison.OrdinalIgnoreCase)) return 1.0;
        // 字符 bigram Jaccard
        var sa = Bigrams(a).ToHashSet();
        var sb = Bigrams(b).ToHashSet();
        if (sa.Count == 0 || sb.Count == 0) return 0;
        var inter = sa.Count(sb.Contains);
        return (double)inter / (sa.Count + sb.Count - inter);
    }

    private static IEnumerable<string> Bigrams(string s)
    {
        for (var i = 0; i + 1 < s.Length; i++)
            yield return s.Substring(i, 2);
    }

    private static string Trunc(string s, int n) =>
        string.IsNullOrEmpty(s) ? "" : s.Length <= n ? s : s[..n] + "…";
}
