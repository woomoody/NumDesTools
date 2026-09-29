using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Windows.Forms;
using Newtonsoft.Json;
using NumDesTools;

namespace NumDesTools.ExcelToLua;

/// <summary>
/// 推断并缓存“Excel 表目录(BasePath) → Unity 项目根”的映射。
/// 替代插件端原硬编码 "Code/Assets/..."：别人项目目录不叫 Code 时不再写飞。
/// 首次(或 BasePath 变/路径失效)弹 FolderBrowserDialog 让用户确认一次，结果按 BasePath 缓存到本地 JSON，
/// 同 BasePath 以后直接命中。对齐 Unity 端 Application.dataPath 的“自动指向本项目”语义。
/// </summary>
static class UnityProjectResolver
{
    // 缓存存进 NumDesGlobalKey.json 的 "UnityProjectMap" 字段（复用现有配置，不新开文件）
    // 用 Newtonsoft 序列化：默认不转义中文。曾用 System.Text.Json + JavaScriptEncoder，
    // Excel 进程里该程序集版本对不上，类型初始化直接失败，缓存永远存不下、每次导表都弹窗

    public static string Normalize(string path)
    {
        if (string.IsNullOrWhiteSpace(path))
        {
            return "";
        }
        return Path.GetFullPath(path.TrimEnd('/', '\\'))
            .Replace("\\", "/")
            .TrimEnd('/')
            .ToLowerInvariant();
    }

    public static bool IsUnityProject(string dir) =>
        !string.IsNullOrWhiteSpace(dir)
        && Directory.Exists(dir)
        && Directory.Exists(Path.Combine(dir, "Assets"))
        && Directory.Exists(Path.Combine(dir, "ProjectSettings"));

    /// <summary>
    /// 只读缓存解析：命中已缓存的 Unity 根则返回，miss 返回 null。
    /// 绝不弹窗——供后台功能（如"谁的锅"lua 反推）安全调用；miss 时由调用方走降级。
    /// </summary>
    public static string TryResolveCached(string basePath = null)
    {
        basePath ??= NumDesAddIn.BasePath;
        if (string.IsNullOrWhiteSpace(basePath))
            return null;
        if (File.Exists(basePath))
            basePath = Path.GetDirectoryName(basePath);

        var map = LoadMap();
        if (Lookup(map, Normalize(basePath)) is { } hit)
            return hit;

        // 没缓存过时，表目录的兄弟项目里只有一个 Unity 工程就直接用（与导表弹窗的默认候选一致）
        var candidates = FindUnityProjectCandidates(basePath);
        return candidates.Count == 1 ? candidates[0] : null;
    }

    // key 可能是 Unity 根，也可能是表所在的 Excels 根：路径等于 key 或在 key 之下都算命中
    static string Lookup(Dictionary<string, string> map, string normalized)
    {
        if (map.TryGetValue(normalized, out var exact) && IsUnityProject(exact))
            return exact;
        foreach (var kv in map)
        {
            if (
                normalized.StartsWith(kv.Key + "/", StringComparison.Ordinal)
                && IsUnityProject(kv.Value)
            )
                return kv.Value;
        }
        return null;
    }

    public static string Resolve(string basePath = null)
    {
        basePath ??= NumDesAddIn.BasePath;
        if (string.IsNullOrWhiteSpace(basePath))
        {
            return null;
        }

        // 如果传的是文件路径，取其所在目录（验证活动传 workbookPath 是文件全路径）
        if (File.Exists(basePath))
            basePath = Path.GetDirectoryName(basePath);

        var normalized = Normalize(basePath);
        var map = LoadMap();

        // 清理旧版坏 key（文件路径做 key 的：含 . 的大概率是扩展名）
        var dirty = map.Keys.Where(k => k.Contains('.')).ToList();
        foreach (var k in dirty)
            map.Remove(k);

        if (Lookup(map, normalized) is { } cached)
            return cached;

        // miss → 推断候选 + 弹窗
        var candidates = FindUnityProjectCandidates(basePath);
        var chosen = PromptForUnityRoot(candidates, basePath);
        if (chosen is null || !IsUnityProject(chosen))
            return null;

        // 存两个 key：Unity 根（它的子目录都命中），以及表所在的 Excels 根——表目录与 Unity 工程
        // 通常是兄弟目录（M1Work\Public vs M1Work\Code），只存 Unity 根的话表路径永远匹配不上，
        // 导表每次都弹窗、"谁的锅"只读缓存也永远 miss
        map[Normalize(chosen)] = chosen;
        map[Normalize(ExcelsRoot(basePath))] = chosen;
        SaveMap(map);
        return chosen;
    }

    // 向上找名为 Excels 的目录作为表根；找不到就用表所在目录本身
    internal static string ExcelsRoot(string basePath)
    {
        for (
            var dir = Path.GetFullPath(basePath);
            dir is not null;
            dir = Path.GetDirectoryName(dir)
        )
        {
            if (Path.GetFileName(dir).Equals("Excels", StringComparison.OrdinalIgnoreCase))
                return dir;
        }
        return basePath;
    }

    internal static List<string> FindUnityProjectCandidates(string basePath)
    {
        var candidates = new List<string>();
        var dir = Path.GetFullPath(basePath);
        for (int i = 0; i < 5 && dir is not null; i++)
        {
            var parent = Path.GetDirectoryName(dir);
            if (parent is null)
            {
                break;
            }
            try
            {
                foreach (var sibling in Directory.GetDirectories(parent))
                {
                    if (IsUnityProject(sibling) && !candidates.Contains(sibling))
                    {
                        candidates.Add(sibling);
                    }
                }
            }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
            dir = parent;
        }
        return candidates;
    }

    static string PromptForUnityRoot(List<string> candidates, string basePath)
    {
        using var dlg = new FolderBrowserDialog();
        dlg.Description = candidates.Count switch
        {
            0 => "未找到 Unity 项目根，请选择 Unity 项目根目录（须含 Assets 和 ProjectSettings）",
            1 => "已推断 Unity 项目根，请确认：",
            _ => $"找到 {candidates.Count} 个 Unity 项目，请确认目标项目根：",
        };

        var initial =
            candidates.Count > 0
                ? candidates[0]
                : Path.GetDirectoryName(Path.GetFullPath(basePath));
        if (initial is not null && Directory.Exists(initial))
        {
            dlg.SelectedPath = initial;
        }

        var ownerHandle = System.Diagnostics.Process.GetCurrentProcess().MainWindowHandle;
        var result =
            ownerHandle != IntPtr.Zero
                ? dlg.ShowDialog(new WindowWrapper(ownerHandle))
                : dlg.ShowDialog();

        return result == DialogResult.OK ? dlg.SelectedPath : null;
    }

    static Dictionary<string, string> LoadMap()
    {
        try
        {
            var json = NumDesAddIn.GlobalValue?.Value.GetValueOrDefault("UnityProjectMap", "");
            return string.IsNullOrEmpty(json)
                ? new Dictionary<string, string>()
                : JsonConvert.DeserializeObject<Dictionary<string, string>>(json)
                    ?? new Dictionary<string, string>();
        }
        catch
        {
            return new Dictionary<string, string>();
        }
    }

    static void SaveMap(Dictionary<string, string> map)
    {
        try
        {
            NumDesAddIn.GlobalValue.Value["UnityProjectMap"] = JsonConvert.SerializeObject(map);
            NumDesAddIn.GlobalValue.SaveConfig();
        }
        catch (Exception ex)
        {
            // 缓存写失败不影响本次导出，但下次会重新弹窗，留痕便于排查
            PluginLog.Write($"[UnityProjectResolver] 映射缓存保存失败: {ex.Message}");
        }
    }

    sealed class WindowWrapper(IntPtr handle) : IWin32Window
    {
        public IntPtr Handle => handle;
    }
}
