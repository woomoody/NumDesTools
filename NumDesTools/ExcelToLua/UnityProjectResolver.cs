using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.Encodings.Web;
using System.Text.Json;
using System.Windows.Forms;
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

    // 默认 Encoder 会把中文路径转成 \uXXXX，配置文件里不可读
    static readonly JsonSerializerOptions _jsonOptions = new()
    {
        Encoder = JavaScriptEncoder.UnsafeRelaxedJsonEscaping,
    };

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

        var normalized = Normalize(basePath);
        var map = LoadMap();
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

        // 1. 精确命中：key 直接对应已缓存的 Unity 根
        if (map.TryGetValue(normalized, out var cachedExact) && IsUnityProject(cachedExact))
            return cachedExact;

        // 2. 路径前缀命中：basePath 是某个已缓存 Unity 根的子目录
        foreach (var kv in map)
        {
            if (
                normalized.StartsWith(kv.Key + "/", StringComparison.Ordinal)
                && IsUnityProject(kv.Value)
            )
                return kv.Value;
        }

        // 3. miss → 推断候选 + 弹窗
        var candidates = FindUnityProjectCandidates(basePath);
        var chosen = PromptForUnityRoot(candidates, basePath);
        if (chosen is null || !IsUnityProject(chosen))
            return null;

        // 存缓存：key 用 Unity 项目根（这样该项目的所有子目录都命中）
        var unityKey = Normalize(chosen);
        map[unityKey] = chosen;
        SaveMap(map);
        return chosen;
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
                : JsonSerializer.Deserialize<Dictionary<string, string>>(json)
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
            NumDesAddIn.GlobalValue.Value["UnityProjectMap"] = JsonSerializer.Serialize(
                map,
                _jsonOptions
            );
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
