using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text.Json;
using System.Text.Json.Serialization;
using System.Threading;

namespace NumDesTools.ExcelIndex;

/// <summary>命中记录，用 int ID 代替字符串，压缩内存占用</summary>
public readonly record struct CellHit(int FileId, int SheetId, int Row, int Col);

/// <summary>文件级失败；HasPreviousVersion 表示仍提供上次完整扫描的过期结果。</summary>
public sealed record IndexFileFailure(
    bool HasPreviousVersion,
    string ErrorType,
    string Message,
    DateTime AttemptedAtUtc
);

/// <summary>搜索索引：cell值 → 命中列表，含字符串池和文件MD5快照</summary>
public class ExcelSearchIndex
{
    // Older caches cannot reconstruct empty/filtered sheets or workbook sheet order.
    private const int CurrentFormatVersion = 3;

    public ExcelSearchIndex()
        : this(CurrentFormatVersion) { }

    // 缺少版本的旧缓存反序列化为 0，不能信任其可能已提交的半份文件索引。
    [JsonConstructor]
    public ExcelSearchIndex(int formatVersion) => FormatVersion = formatVersion;

    public int FormatVersion { get; }

    /// <summary>正向索引：精确值 → 命中列表</summary>
    public Dictionary<string, List<CellHit>> Exact { get; set; } = new(StringComparer.Ordinal);

    /// <summary>文件路径字符串池（相对路径，相对于 Excels 根目录）</summary>
    public List<string> Files { get; set; } = new();

    /// <summary>Sheet 名字符串池</summary>
    public List<string> Sheets { get; set; } = new();

    /// <summary>所有 (fileId, sheetId) 组合，用于 sheet 名搜索</summary>
    [JsonRequired]
    public List<(int FileId, int SheetId)> AllSheets { get; set; } = new();

    /// <summary>文件相对路径 → MD5，用于增量判断</summary>
    public Dictionary<string, string> FileMd5 { get; set; } = new();

    /// <summary>失败文件相对路径 → 诊断。持久化以避免重启后把失败误报为无匹配。</summary>
    public Dictionary<string, IndexFileFailure> FailedFiles { get; set; } =
        new(StringComparer.OrdinalIgnoreCase);

    /// <summary>仅完整扫描时，空命中才可解释为确实无匹配。</summary>
    public bool IsComplete => FailedFiles.Count == 0;

    /// <summary>索引构建时间</summary>
    public DateTime BuiltAt { get; set; }

    /// <summary>构建索引时的 Excels 根目录绝对路径，SearchTui 用来拼绝对路径打开文件</summary>
    public string ExcelsRoot { get; set; } = string.Empty;

    // ── 仅运行时使用，不序列化 ────────────────────────────────────────────────

    [JsonIgnore]
    public Dictionary<string, int> FileIds { get; } = new(StringComparer.OrdinalIgnoreCase);

    [JsonIgnore]
    public Dictionary<string, int> SheetIds { get; } = new(StringComparer.Ordinal);

    /// <summary>前缀查询用有序 key 数组（RebuildLookups 或 BuildSortedKeys 后可用）</summary>
    [JsonIgnore]
    public string[]? SortedKeys { get; private set; }

    /// <summary>构建前缀查询用的有序数组（索引 ready 后调用一次即可）</summary>
    public void BuildSortedKeys()
    {
        // Exact 仍是兼容的可变字典：必须验证 key 集合，不能仅按 Count 猜测未变。
        if (SortedKeys != null && HasSameKeys(SortedKeys))
            return;
        var sorted = Exact.Keys.ToArray();
        Array.Sort(sorted, StringComparer.Ordinal);
        SortedKeys = sorted;
    }

    internal void ReuseSortedKeys(ExcelSearchIndex previous)
    {
        if (previous.SortedKeys is not { } sorted || !previous.HasSameKeys(sorted))
            return;
        if (HasSameKeys(sorted))
        {
            SortedKeys = sorted;
            return;
        }

        // 只排序新增 key，再与旧的有序 key 做归并；移除的 key 不写入新数组。
        // 不构造第二份全局 HashSet，也不为百万旧 key 分配 OrderBy 索引/缓冲。
        var added = new List<string>();
        foreach (var key in Exact.Keys)
            if (!previous.Exact.ContainsKey(key))
                added.Add(key);
        added.Sort(StringComparer.Ordinal);
        var merged = new string[Exact.Count];
        var next = 0;
        var written = 0;
        foreach (var key in sorted)
        {
            if (!Exact.ContainsKey(key))
                continue;
            while (next < added.Count && string.CompareOrdinal(added[next], key) < 0)
                merged[written++] = added[next++];
            merged[written++] = key;
        }
        while (next < added.Count)
            merged[written++] = added[next++];
        SortedKeys = merged;
    }

    private bool HasSameKeys(string[] sorted)
    {
        if (sorted.Length != Exact.Count)
            return false;
        foreach (var key in sorted)
            if (!Exact.ContainsKey(key))
                return false;
        return true;
    }

    /// <summary>
    /// 前缀搜索：二分定位第一个 ≥ prefix 的 key，线性扫描直到不再以 prefix 开头。
    /// 必须先调用 BuildSortedKeys()，否则返回空。
    /// </summary>
    public List<CellHit> SearchByPrefix(string prefix)
    {
        var sorted = SortedKeys;
        if (sorted == null || sorted.Length == 0)
            return new List<CellHit>();

        // 二分查找第一个 >= prefix 的位置
        int lo = 0,
            hi = sorted.Length;
        while (lo < hi)
        {
            int mid = (lo + hi) / 2;
            if (string.Compare(sorted[mid], prefix, StringComparison.Ordinal) < 0)
                lo = mid + 1;
            else
                hi = mid;
        }

        var result = new List<CellHit>();
        for (int i = lo; i < sorted.Length; i++)
        {
            if (!sorted[i].StartsWith(prefix, StringComparison.Ordinal))
                break;
            if (Exact.TryGetValue(sorted[i], out var hits))
                result.AddRange(hits);
        }
        return result;
    }

    /// <summary>
    /// 包含搜索：优先走 SortedKeys 连续数组（CPU 缓存友好），
    /// 用 Span.IndexOf 触发 .NET 9 内置 SIMD 路径，比 Dictionary 散列遍历快 2-4x。
    /// 先按列过滤命中，再用 maxCap 防止海量结果撑大调用方 Excel 单元格。
    /// </summary>
    public List<CellHit> SearchByContains(
        string keyword,
        StringComparison comparison,
        int maxCap = 500,
        int colFilter = 0
    )
    {
        var result = new List<CellHit>();
        if (maxCap <= 0)
            return result;

        var kwSpan = keyword.AsSpan();

        var sorted = SortedKeys;
        if (sorted != null)
        {
            // 走连续数组：顺序访问对 CPU 预取友好，Span.IndexOf 走 SIMD
            foreach (var key in sorted)
            {
                if (key.AsSpan().IndexOf(kwSpan, comparison) < 0)
                    continue;
                if (!Exact.TryGetValue(key, out var hits))
                    continue;
                foreach (var hit in hits)
                {
                    if (colFilter > 0 && hit.Col != colFilter)
                        continue;
                    result.Add(hit);
                    if (result.Count == maxCap)
                        return result;
                }
            }
        }
        else
        {
            // SortedKeys 未就绪时降级到 Dictionary 遍历（构建期兜底）
            foreach (var (key, hits) in Exact)
            {
                if (key.AsSpan().IndexOf(kwSpan, comparison) < 0)
                    continue;
                foreach (var hit in hits)
                {
                    if (colFilter > 0 && hit.Col != colFilter)
                        continue;
                    result.Add(hit);
                    if (result.Count == maxCap)
                        return result;
                }
            }
        }

        return result;
    }

    /// <summary>构建完成后同步反向池（从磁盘加载时调用）</summary>
    public void RebuildLookups()
    {
        FileIds.Clear();
        SheetIds.Clear();
        for (int i = 0; i < Files.Count; i++)
            FileIds[Files[i]] = i;
        for (int i = 0; i < Sheets.Count; i++)
            SheetIds[Sheets[i]] = i;
    }

    // ── 序列化 / 反序列化 ────────────────────────────────────────────────────

    private static readonly JsonSerializerOptions _opts = new()
    {
        WriteIndented = false,
        DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull,
        Converters = { new SheetPairConverter() },
    };

    // Keep format 2's transactional scan contract and public tuple API. Do not enable
    // IncludeFields globally: default STJ wrote these tuples as {}, and those caches
    // must be rejected, not silently turned into legitimate-looking (0, 0) pairs.
    private sealed class SheetPairConverter : JsonConverter<(int FileId, int SheetId)>
    {
        public override (int FileId, int SheetId) Read(
            ref Utf8JsonReader reader,
            Type typeToConvert,
            JsonSerializerOptions options
        )
        {
            using var document = JsonDocument.ParseValue(ref reader);
            var pair = document.RootElement;
            if (
                pair.ValueKind != JsonValueKind.Object
                || !pair.TryGetProperty("FileId", out var file)
                || !pair.TryGetProperty("SheetId", out var sheet)
                || !file.TryGetInt32(out var fileId)
                || !sheet.TryGetInt32(out var sheetId)
            )
                throw new JsonException("AllSheets requires explicit integer FileId and SheetId.");
            return (fileId, sheetId);
        }

        public override void Write(
            Utf8JsonWriter writer,
            (int FileId, int SheetId) value,
            JsonSerializerOptions options
        )
        {
            writer.WriteStartObject();
            writer.WriteNumber("FileId", value.FileId);
            writer.WriteNumber("SheetId", value.SheetId);
            writer.WriteEndObject();
        }
    }

    /// <summary>
    /// 先写临时文件再替换正式文件，防止写入中断导致 JSON 损坏。
    /// </summary>
    public void SaveToDisk(string jsonPath) => SaveToDisk(jsonPath, null);

    internal bool SaveToDisk(string jsonPath, Func<string, string, bool>? publish)
    {
        var ok = TryAtomicWriteWithRetry(
            jsonPath,
            tmpPath =>
            {
                using var fs = new FileStream(
                    tmpPath,
                    FileMode.Create,
                    FileAccess.Write,
                    FileShare.None,
                    65536
                );
                using var gz = new GZipStream(fs, CompressionLevel.Fastest);
                JsonSerializer.Serialize(gz, this, _opts);
                gz.Flush();
                fs.Flush();
            },
            publish
        );
        if (!ok)
            PluginLog.Write($"[ExcelIndex] SaveToDisk write failed after retries");
        return ok;
    }

    private static bool TryAtomicWriteWithRetry(string jsonPath, Action<string> writeAction, Func<string, string, bool>? publish)
    {
        const int maxRetries = 3;
        const int retryDelayMs = 200;

        var tmpPath = jsonPath + ".tmp";

        for (var attempt = 1; attempt <= maxRetries; attempt++)
        {
            try
            {
                Directory.CreateDirectory(Path.GetDirectoryName(jsonPath)!);
                writeAction(tmpPath);
                if (publish != null)
                {
                    if (!publish(tmpPath, jsonPath))
                    {
                        File.Delete(tmpPath);
                        return true; // Retired publication is not an IO failure.
                    }
                }
                else
                    File.Move(tmpPath, jsonPath, overwrite: true);
                return true;
            }
            catch (IOException) when (attempt < maxRetries)
            {
                Thread.Sleep(retryDelayMs);
            }
            catch (IOException)
            {
                try
                {
                    File.Delete(tmpPath);
                }
                catch { }
                return false;
            }
        }

        return false;
    }

    public static ExcelSearchIndex? LoadFromDisk(string jsonPath)
    {
        if (!File.Exists(jsonPath))
            return null;
        try
        {
            using var fs = new FileStream(
                jsonPath,
                FileMode.Open,
                FileAccess.Read,
                FileShare.Read,
                65536
            );
            using var gz = new GZipStream(fs, CompressionMode.Decompress);
            var idx = JsonSerializer.Deserialize<ExcelSearchIndex>(gz, _opts);
            if (idx?.FormatVersion != CurrentFormatVersion)
                return null;
            if (
                idx.AllSheets is null
                || idx.AllSheets.Any(pair =>
                    (uint)pair.FileId >= (uint)idx.Files.Count
                    || (uint)pair.SheetId >= (uint)idx.Sheets.Count
                )
            )
                throw new JsonException("AllSheets references missing file/sheet pool entries.");
            idx.RebuildLookups();
            return idx;
        }
        catch (Exception ex) when (ex is UnauthorizedAccessException or IOException)
        {
            PluginLog.Write($"[ExcelIndex] LoadFromDisk access failure: {ex.GetType().Name}: {ex.Message}");
            throw;
        }
        catch (Exception ex)
        {
            PluginLog.Write($"[ExcelIndex] LoadFromDisk failed: {ex.GetType().Name}: {ex.Message}");
            // 损坏文件直接删除，下次构建会重建
            try
            {
                File.Delete(jsonPath);
            }
            catch { }
            return null;
        }
    }

    /// <summary>Compare full project roots, independent of Windows casing and trailing separators.</summary>
    internal bool MatchesRoot(string root)
    {
        if (string.IsNullOrWhiteSpace(ExcelsRoot) || string.IsNullOrWhiteSpace(root)
            || !Path.IsPathFullyQualified(ExcelsRoot))
            return false;
        try
        {
            return string.Equals(
                Path.TrimEndingDirectorySeparator(Path.GetFullPath(ExcelsRoot)),
                Path.TrimEndingDirectorySeparator(Path.GetFullPath(root)),
                StringComparison.OrdinalIgnoreCase
            );
        }
        catch (Exception ex) when (ex is ArgumentException or NotSupportedException or PathTooLongException)
        {
            return false;
        }
    }

    /// <summary>根据 Excels 根目录路径生成 JSON 文件名（可读且唯一）</summary>
    public static string GetIndexPath(string excelsRoot)
    {
        // Hash the entire canonical path rather than only its final directory names.
        // Pre-hash cache files are deliberately not auto-loaded: rebuild them from
        // the requested project instead of trusting a potentially collided cache.
        var normalized = Path.TrimEndingDirectorySeparator(Path.GetFullPath(excelsRoot))
            .ToUpperInvariant();
        var hash = Convert.ToHexString(
            System.Security.Cryptography.SHA256.HashData(System.Text.Encoding.UTF8.GetBytes(normalized))
        );
        return Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments),
            "NumDesTools",
            $"excel_index_{hash}.json"
        );
    }
}
