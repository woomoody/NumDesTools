using System.IO;
using System.Diagnostics;

namespace NumDesTools.ExcelToLua;

/// <summary>
/// 全表导出辅助：扫描 Excels 根下 3 个子目录（Localizations/Tables/UIs）所有 Excel，
/// 清空 Tables 输出目录（保留 NonOutputTable 子文件夹），git add 导出产物。
/// 纯 IO + 进程调用，不依赖 Excel COM，可单测。
/// </summary>
public static class FullExportScanner
{
    private static readonly string[] _subDirs = { "Localizations", "Tables", "UIs" };

    /// <summary>扫描 excelsRoot 下 Localizations/Tables/UIs 三目录的所有 .xls/.xlsx 文件，跳过 # / ~ 前缀的隐藏/WIP 表。</summary>
    public static List<string> ScanAllExcels(string excelsRoot)
    {
        var result = new List<string>();
        if (string.IsNullOrWhiteSpace(excelsRoot) || !Directory.Exists(excelsRoot))
            return result;

        foreach (var sub in _subDirs)
        {
            var dir = Path.Combine(excelsRoot, sub);
            if (!Directory.Exists(dir))
                continue;
            foreach (var f in Directory.EnumerateFiles(dir, "*.xls", SearchOption.AllDirectories))
            {
                if (IsExportable(f))
                    result.Add(f);
            }
            foreach (var f in Directory.EnumerateFiles(dir, "*.xlsx", SearchOption.AllDirectories))
            {
                if (IsExportable(f) && !result.Contains(f))
                    result.Add(f);
            }
        }
        return result;
    }

    /// <summary>对齐 GitExportSelectWindow.IsExportable：跳过文件名或路径段含 # 或 ~ 的隐藏/WIP 表。</summary>
    static bool IsExportable(string file)
    {
        var name = Path.GetFileNameWithoutExtension(file);
        if (name.Contains('#') || name.Contains('~'))
            return false;
        // 路径段含 # / ~（如 #Hidden 目录）也跳过
        var rel = file.Replace('\\', '/');
        return !rel.Contains("/#") && !rel.Contains("/~");
    }

    /// <summary>
    /// 仅在全部 Excel 成功导出之后，按本次实际写出的 Tables 顶层 txt 路径清理旧产物。
    /// 不猜测 Excel 文件名（多 Sheet、拆表和 UI 表的文件名可能不同），不触及 NonOutputTable。
    /// </summary>
    public static void PruneObsoleteOutputs(string tablesOutputDir, IEnumerable<string> exportedPaths)
    {
        ArgumentNullException.ThrowIfNull(exportedPaths);
        if (string.IsNullOrWhiteSpace(tablesOutputDir) || !Directory.Exists(tablesOutputDir))
            throw new DirectoryNotFoundException($"Tables 输出目录不存在: {tablesOutputDir}");

        var root = Path.GetFullPath(tablesOutputDir);
        var active = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var path in exportedPaths)
        {
            var fullPath = Path.GetFullPath(path);
            if (!string.Equals(Path.GetDirectoryName(fullPath), root, StringComparison.OrdinalIgnoreCase)
                || !fullPath.EndsWith(".lua.txt", StringComparison.OrdinalIgnoreCase))
                throw new ArgumentException($"不是 Tables 顶层 txt 导出产物: {path}", nameof(exportedPaths));
            active.Add(fullPath);
        }
        if (active.Count == 0)
            throw new ArgumentException("本次没有记录到 Tables 顶层 txt 导出产物，拒绝清理。", nameof(exportedPaths));

        foreach (var txt in Directory.EnumerateFiles(root, "*.lua.txt", SearchOption.TopDirectoryOnly))
        {
            if (active.Contains(Path.GetFullPath(txt)))
                continue;
            File.Delete(txt);
            var meta = txt + ".meta";
            if (File.Exists(meta))
                File.Delete(meta);
        }

        // 已消失的旧表可能只剩 meta；活跃导出产物的 GUID 始终保留。
        foreach (var meta in Directory.EnumerateFiles(root, "*.lua.txt.meta", SearchOption.TopDirectoryOnly))
        {
            var txt = meta[..^".meta".Length];
            if (!active.Contains(Path.GetFullPath(txt)))
                File.Delete(meta);
        }
    }

    /// <summary>
    /// 剪孤儿 meta：枚举 Tables 顶层 *.meta，若同名 txt（去 .meta 后缀）不存在=该表已死（Excel 没了）→ 删 meta。
    /// 活跃表 txt 已在导出阶段写回，其 meta 全程不动（GUID 保留）。
    /// </summary>
    public static void PruneOrphanMetas(string tablesOutputDir)
    {
        if (string.IsNullOrWhiteSpace(tablesOutputDir) || !Directory.Exists(tablesOutputDir))
            return;

        foreach (var meta in Directory.EnumerateFiles(tablesOutputDir, "*.meta", SearchOption.TopDirectoryOnly))
        {
            // xxx.lua.txt.meta → 对应 txt = xxx.lua.txt（去末尾 .meta）
            var txt = meta.Substring(0, meta.Length - ".meta".Length);
            if (!File.Exists(txt))
            {
                try { File.Delete(meta); }
                catch { /* 单文件删失败不阻塞 */ }
            }
        }
    }

    /// <summary>
    /// git -C unityRoot add -A Assets/LuaScripts/Tables Assets/LuaScripts/Localizations
    /// 标记 Tables（删除+新增）和 Localizations（导出产物）给 git。返回是否成功。
    /// </summary>
    public static bool GitAddTablesAndLocalizations(string unityRoot)
    {
        if (string.IsNullOrWhiteSpace(unityRoot) || !Directory.Exists(unityRoot))
            return false;

        try
        {
            RunGit(unityRoot, "add -A Assets/LuaScripts/Tables Assets/LuaScripts/Localizations");
            return true;
        }
        catch (Exception ex)
        {
            PluginLog.Write($"[FullExportScanner] git add 失败: {ex.Message}");
            return false;
        }
    }

    static void RunGit(string workDir, string args)
    {
        var psi = new ProcessStartInfo("git", args)
        {
            WorkingDirectory = workDir,
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            UseShellExecute = false,
            CreateNoWindow = true,
        };
        using var p = Process.Start(psi)
            ?? throw new InvalidOperationException("无法启动 git add 进程。");
        if (!p.WaitForExit(30_000))
        {
            p.Kill();
            throw new TimeoutException("git add 超时。");
        }
        if (p.ExitCode != 0)
            throw new InvalidOperationException($"git add 退出码 {p.ExitCode}: {p.StandardError.ReadToEnd()}");
    }
}
