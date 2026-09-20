using LibGit2Sharp;
using NumDesTools;
using NumDesTools.ConflictResolver;

namespace NumDesTools.Scanner;

/// <summary>
/// 冲突自动解决器（"检测到冲突 → 自动用 Scanner 的一键解决"）。
///
/// 触发：git pull/merge 产生 UU 冲突后 —— post-merge hook 或用户手动执行
///   Scanner.exe --auto-resolve [--quiet]
///
/// 行为（与插件「一键自动解决」BatchAutoResolve 完全同源）：
///   1. 扫描当前仓库所有 UU 状态的 .xlsx
///   2. 逐文件三方 Differ 预选（单边改预置该边；双改格留待人工）：
///      - 全部可解 → Apply 写回 + git add + AppendMergeMsg（message 带文件名）
///      - 有真冲突 → 进 manual 清单，--quiet 缺席时逐个弹 ExcelConflictWindow 人工解决
///   3. 汇总输出：自动解决 N / 人工 M
///
/// 退出码：0=无冲突或全部自动解决；1=仍有未解决；2=参数/环境错误。
/// </summary>
internal static class AutoResolve
{
    public static int Run(string[] args)
    {
        int idx = Array.IndexOf(args, "--auto-resolve");
        var quiet = args.Contains("--quiet");

        // 只在仓库内有效
        var repoRoot = FindRepoRoot();
        if (repoRoot == null)
        {
            if (!quiet) Console.Error.WriteLine("[auto-resolve] 当前目录不在 git 仓库内");
            return 2;
        }

        var (conflictFiles, error) = ListConflictedXlsx(repoRoot);
        if (error != null)
        {
            Console.Error.WriteLine($"[auto-resolve] {error}");
            return 2;
        }
        if (conflictFiles.Count == 0)
        {
            if (!quiet) Console.WriteLine("[auto-resolve] 无 xlsx 冲突");
            return 0;
        }

        if (!quiet)
            Console.WriteLine($"[auto-resolve] 发现 {conflictFiles.Count} 个 xlsx 冲突，开始一键自动解决…");
        PluginLog.Write($"[AutoResolve] {conflictFiles.Count} 个 xlsx 冲突待处理");

        var (manual, errors) = ExcelConflictEntry.BatchAutoResolve(
            repoRoot,
            conflictFiles,
            progress: quiet ? null : new Progress<(int done, int total, string file)>(p =>
                Console.WriteLine($"[auto-resolve] {p.done}/{p.total} {p.file}"))
        );

        var autoCount = conflictFiles.Count - manual.Count - errors.Count;
        Console.WriteLine(
            $"[auto-resolve] 自动解决 {autoCount}，人工待处理 {manual.Count}，失败 {errors.Count}"
        );
        foreach (var e in errors)
            Console.Error.WriteLine($"  error: {e}");

        // 真冲突 → 逐个弹 WPF 冲突窗口人工解决（插件同款 ExcelConflictWindow）
        if (manual.Count > 0)
        {
            if (quiet)
            {
                // hook 场景（pull 进行中）：不弹窗，留给 GUI/用户手动处理
                foreach (var m in manual)
                    Console.WriteLine($"  manual: {m}");
                Console.WriteLine("[auto-resolve] 存在真冲突，请用冲突解决工具人工处理");
                return 1;
            }

            Console.WriteLine($"[auto-resolve] 打开冲突窗口处理 {manual.Count} 个真冲突文件…");
            var tmpDir = Path.Combine(Path.GetTempPath(), "NumDesAutoResolve");
            Directory.CreateDirectory(tmpDir);
            foreach (var rel in manual)
            {
                var code = RunConflictGuiFor(repoRoot, rel, tmpDir);
                if (code != 0)
                    Console.Error.WriteLine($"  unresolved: {rel}");
            }
        }

        return manual.Count == 0 ? 0 : 1;
    }

    /// <summary>提取 index 三方 blob → 调 --conflict-gui（写回工作区文件并 git add）。</summary>
    private static int RunConflictGuiFor(string repoRoot, string relPath, string tmpDir)
    {
        var norm = relPath.Replace('\\', '/');
        var fileName = Path.GetFileName(norm);
        var idx = Math.Abs(norm.GetHashCode());
        var oursPath = Path.Combine(tmpDir, $"ar_{idx}_ours_{fileName}");
        var theirsPath = Path.Combine(tmpDir, $"ar_{idx}_theirs_{fileName}");
        var basePath = Path.Combine(tmpDir, $"ar_{idx}_base_{fileName}");

        try
        {
            using var repo = new Repository(repoRoot);
            var conflict = repo.Index.Conflicts[norm];
            if (conflict == null)
            {
                Console.Error.WriteLine($"  [auto-resolve] {fileName}: 冲突已不存在，跳过");
                return 0;
            }
            WriteBlob(repo, conflict.Ours, oursPath);
            WriteBlob(repo, conflict.Theirs, theirsPath);
            if (conflict.Ancestor != null)
                WriteBlob(repo, conflict.Ancestor, basePath);

            var guiArgs = basePath != null && File.Exists(basePath)
                ? new[] { "--conflict-gui", oursPath, theirsPath, basePath, "--merged",
                          Path.Combine(repoRoot, norm.Replace('/', Path.DirectorySeparatorChar)) }
                : new[] { "--conflict-gui", oursPath, theirsPath, "--merged",
                          Path.Combine(repoRoot, norm.Replace('/', Path.DirectorySeparatorChar)) };
            return ConflictGui.Run(guiArgs);
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"  [auto-resolve] {fileName}: {ex.Message}");
            return 1;
        }
        finally
        {
            foreach (var p in new[] { oursPath, theirsPath, basePath })
            {
                try { if (File.Exists(p)) File.Delete(p); } catch { }
            }
        }
    }

    private static void WriteBlob(Repository repo, IndexEntry? entry, string outFile)
    {
        if (entry == null) return;
        var blob = repo.Lookup<Blob>(entry.Id);
        using var src = blob.GetContentStream();
        using var dst = new FileStream(outFile, FileMode.Create, FileAccess.Write);
        src.CopyTo(dst);
    }

    private static string? FindRepoRoot()
    {
        var dir = new DirectoryInfo(Directory.GetCurrentDirectory());
        while (dir != null)
        {
            if (Directory.Exists(Path.Combine(dir.FullName, ".git")))
                return dir.FullName;
            dir = dir.Parent;
        }
        return null;
    }

    /// <summary>列出 index 中 UU 状态的 .xlsx 相对路径。</summary>
    private static (List<string>, string?) ListConflictedXlsx(string repoRoot)
    {
        try
        {
            GlobalSettings.SetOwnerValidation(false);
            using var repo = new Repository(repoRoot);
            var files = new List<string>();
            foreach (var entry in repo.Index.Conflicts)
            {
                var path = entry.Theirs?.Path ?? entry.Ours?.Path ?? entry.Ancestor?.Path;
                if (path == null) continue;
                if (path.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase)
                    || path.EndsWith(".xls", StringComparison.OrdinalIgnoreCase))
                {
                    if (!files.Contains(path))
                        files.Add(path);
                }
            }
            files.Sort(StringComparer.Ordinal);
            return (files, null);
        }
        catch (Exception ex)
        {
            return (new List<string>(), $"读取冲突列表失败: {ex.Message}");
        }
    }
}
