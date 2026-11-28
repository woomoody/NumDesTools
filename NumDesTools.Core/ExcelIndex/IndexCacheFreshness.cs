using System.Security.Cryptography;

namespace NumDesTools.ExcelIndex;

/// <summary>Refuse a disk snapshot when the current project no longer matches its fingerprints.
/// This validates file bytes without rebuilding worksheets or mutating the cached snapshot.</summary>
internal static class IndexCacheFreshness
{
    internal static Action<string>? FileHashing;
    internal static void EnsureCurrent(ExcelSearchIndex index)
    {
        var root = index.ExcelsRoot;
        if (string.IsNullOrWhiteSpace(root) || !Path.IsPathFullyQualified(root)
            || !new DirectoryInfo(root).Name.Equals("Excels", StringComparison.OrdinalIgnoreCase))
            throw new IOException("索引项目根目录无效，无法验证缓存的新鲜度。");
        // Enumerate explicitly so inaccessible or missing directories cannot silently mean empty.
        _ = Directory.EnumerateFileSystemEntries(root).Take(1).Count();
        // The collector's ancestor-name comparison is case-sensitive even on Windows.
        // Construct its conventional final segment while retaining the same directory.
        var collectorRoot = Path.Combine(Path.GetDirectoryName(Path.TrimEndingDirectorySeparator(root))!, "Excels");
        var files = new SelfExcelFileCollector(collectorRoot).GetAllExcelFilesPath();
        var expected = new Dictionary<string, string>(index.FileMd5, StringComparer.OrdinalIgnoreCase);
        if (files.Length != expected.Count)
            throw new IOException("索引已过期：文件列表发生变化，请重建索引。");
        foreach (var file in files)
        {
            var relative = Path.GetRelativePath(root, file).Replace('\\', '/');
            if (!expected.Remove(relative, out var oldHash))
                throw new IOException("索引已过期：发现未索引文件 " + relative);
            var before = new FileInfo(file);
            var beforeLength = before.Length;
            var beforeTime = before.LastWriteTimeUtc;
            using var stream = new FileStream(file, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
            FileHashing?.Invoke(file);
            var hash = Convert.ToHexString(MD5.HashData(stream));
            var after = new FileInfo(file);
            if (beforeLength != after.Length || beforeTime != after.LastWriteTimeUtc
                || !string.Equals(hash, oldHash, StringComparison.OrdinalIgnoreCase))
                throw new IOException("索引已过期：文件已变化或无法稳定读取 " + relative);
        }
        if (expected.Count != 0)
            throw new IOException("索引已过期：有索引文件不存在，请重建索引。");
    }
}
