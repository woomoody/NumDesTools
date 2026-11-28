using OfficeOpenXml;
using LibGit2Sharp;
using NumDesTools.ConflictResolver;
using NumDesTools.Scanner;

namespace NumDesTools.Scanner;

/// <summary>
/// xlsx 三方合并（git merge driver 核心）——与 Excel 插件「一键自动解决」同一套引擎。
///
/// git 调用协议（.gitattributes: *.xlsx merge=xlsx）：
///   Scanner --merge-driver %O %A %B %P
///     %O = ancestor（共同祖先版本）临时文件
///     %A = current（ours，合并结果要写回的文件）
///     %B = other（theirs）临时文件
///     %P = 仓库内相对路径
///   退出码 0   = 自动解决成功，%A 已被写为合并结果
///   退出码非 0 = 本文件放弃，git 保留 UU 冲突（WPF 冲突窗口人工解决）
///
/// 解决语义（ExcelConflictDiffer + ConflictApplier，与插件完全同源）：
///   三方逐格预选：单边改 → 预置该边；双改格 → 整文件放弃（exit 1 交人工）。
///   注意读取层必须用 ExcelConflictDiffer（MiniExcel，不过滤 # 列）——
///   不能用 ExcelReader（跳过 # 列），否则 #备注 等注释列会在合并结果中丢失（实测踩坑）。
/// </summary>
public static class XlsxMergeDriver
{
    public sealed class MergeResult
    {
        public bool Success;
        public int AutoMergedRows;
        public int ManualRows;
        public readonly List<string> Conflicts = new();
        public readonly List<string> Warnings = new();
    }

    public static int Run(string[] args)
    {
        // --merge-driver %O %A %B %P
        int idx = Array.IndexOf(args, "--merge-driver");
        var rest = args[(idx + 1)..];
        var positional = rest.Where(a => !a.StartsWith("--")).ToList();
        if (positional.Count < 3)
        {
            Console.Error.WriteLine("[merge-driver] 用法: --merge-driver %O %A %B %P");
            return 2;
        }
        var ancestorPath = positional[0];
        var oursPath = positional[1];
        var theirsPath = positional[2];
        var repoPath = positional.Count > 3 ? positional[3] : "(unknown)";

        foreach (var p in new[] { ancestorPath, oursPath, theirsPath })
        {
            if (!File.Exists(p))
            {
                Console.Error.WriteLine($"[merge-driver] 文件不存在: {p}");
                return 2;
            }
        }

        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");

        var gitRoot = Repository.Discover(Environment.CurrentDirectory);
        var result = Resolve(ancestorPath, oursPath, theirsPath, repoPath, gitRoot);

        foreach (var w in result.Warnings)
            Console.WriteLine($"[merge-driver] warn: {w}");

        if (!result.Success)
        {
            // 对齐 git merge 日志风格：CONFLICT 行让人一眼看出"这个文件没自动合掉"
            Console.Error.WriteLine(
                $"CONFLICT (xlsx content): Merge conflict in {repoPath}"
            );
            Console.Error.WriteLine(
                $"[merge-driver] {repoPath}: {result.ManualRows} 行存在双方改动，保留冲突交 WPF 人工解决"
            );
            foreach (var c in result.Conflicts.Take(20))
                Console.Error.WriteLine($"  conflict: {c}");
            PluginLog.Write(
                $"[MergeDriver] {repoPath}: 保留冲突交人工（{result.ManualRows} 行双改）"
            );
            return 1;
        }

        // 对齐 git merge 日志风格：明确标识"git 视为二进制必冲突的文件被按内容自动解决"
        Console.WriteLine($"Auto-merging {repoPath}");
        Console.WriteLine(
            $"[merge-driver] {repoPath}: 二进制冲突已自动解决"
                + $"（{result.AutoMergedRows} 行单边改动自动采纳，0 行需人工）"
        );
        PluginLog.Write(
            $"[MergeDriver] {repoPath}: 二进制冲突自动解决（{result.AutoMergedRows} 行单边采纳）"
        );
        return 0;
    }

    /// <summary>
    /// 三方自动解决：全文件可解 → 写回 oursPath 并 Success=true；
    /// 存在双改格 → 不动任何文件，Conflicts 带明细，Success=false（git 保留 UU）。
    /// </summary>
    public static MergeResult Resolve(string ancestorPath, string oursPath, string theirsPath,
        string? logicalPath = null, string? gitRoot = null,
        string? theirsRevision = null, string? ancestorRevision = null)
    {
        var result = new MergeResult();

        // %A 是 Git 的无语义临时名；结构判断必须使用 %P 里的原始配置表名。
        using var history = gitRoot == null || logicalPath == null ? null
            : TheirsRevertHistory.TryCreate(gitRoot, logicalPath, theirsRevision, ancestorRevision);
        var diff = ExcelConflictDiffer.Diff(oursPath, theirsPath, ancestorPath,
            logicalFileName: logicalPath == null ? null : Path.GetFileName(logicalPath));
        history?.FlagReverts(diff);

        foreach (var sheet in diff.Sheets)
        {
            foreach (var row in sheet.Rows)
            {
                if (row.DiffType != RowDiffType.Modified)
                {
                    if (row.DiffType != RowDiffType.Same && !row.IsResolved)
                    {
                        result.ManualRows++;
                        result.Conflicts.Add($"行 {row.RowKey}: 删除与修改冲突，需要人工选边");
                    }
                    continue;
                }
                if (row.IsResolved)
                {
                    result.AutoMergedRows++;
                }
                else
                {
                    result.ManualRows++;
                    var cells = row.Cells.Where(c => !c.IsExplicit).ToList();
                    foreach (var c in cells)
                        result.Conflicts.Add(
                            $"行 {row.RowKey} 列 {c.ColName}: ours=\"{Trunc(c.OursValue?.ToString() ?? "")}\" theirs=\"{Trunc(c.TheirsValue?.ToString() ?? "")}\""
                        );
                }
            }
        }

        foreach (var sheetChange in diff.SheetChanges.Where(s => !s.IsResolved))
        {
            result.ManualRows++;
            result.Conflicts.Add($"sheet {sheetChange.SheetName}: {sheetChange.Reason}");
        }

        if (diff.HasUnsafeKeyConflicts)
        {
            result.ManualRows++;
            result.Conflicts.AddRange(diff.StructuralConflicts);
            result.Conflicts.AddRange(diff.Sheets.Where(s => s.HasUnsafeKeyConflicts)
                .Select(s => $"{s.SheetName}: 重复 key {string.Join(", ", s.DuplicateKeys)}"));
        }

        if (diff.HasUnresolved)
        {
            result.Success = false;
            return result; // fail-fast：不写 ours，交回 git 走 WPF 人工流程
        }

        // 全文件可解 → 应用（预选已写入 diff 模型），写回 %A
        try
        {
            ConflictApplier.Apply(diff, Path.GetFullPath(oursPath), gitAdd: false);
            result.Success = true;
        }
        catch (Exception ex) when (ex is InvalidOperationException or IOException)
        {
            result.ManualRows++;
            result.Conflicts.Add(ex.Message);
            result.Success = false;
        }
        return result;
    }

    private static string Trunc(string s) => s.Length <= 40 ? s : s[..40] + "…";
}
