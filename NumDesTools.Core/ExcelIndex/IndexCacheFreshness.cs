using System.Security.Cryptography;

namespace NumDesTools.ExcelIndex;

/// <summary>Refuse a disk snapshot when the current project no longer matches its fingerprints.
/// This validates file bytes without rebuilding worksheets or mutating the cached snapshot.</summary>
internal static class IndexCacheFreshness
{
    internal static Action<string>? FileHashing;
    internal static void EnsureCurrent(ExcelSearchIndex index, CancellationToken? boundedToken = null)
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
        var originalFiles = boundedToken.HasValue ? null : new SelfExcelFileCollector(collectorRoot).GetAllExcelFilesPath();
        IEnumerable<string> files = originalFiles ?? EnumerateBounded(collectorRoot, boundedToken!.Value);
        var expected = new Dictionary<string, string>(index.FileMd5, StringComparer.OrdinalIgnoreCase);
        if (originalFiles != null && originalFiles.Length != expected.Count)
            throw new IOException("索引已过期：文件列表发生变化，请重建索引。");
        foreach (var file in files)
        {
            boundedToken?.ThrowIfCancellationRequested();
            var relative = Path.GetRelativePath(root, file).Replace('\\', '/');
            if (!expected.Remove(relative, out var oldHash))
                throw new IOException("索引已过期：发现未索引文件 " + relative);
            var before = new FileInfo(file);
            var beforeLength = before.Length;
            var beforeTime = before.LastWriteTimeUtc;
            using var stream = new FileStream(file, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
            FileHashing?.Invoke(file);
            var hash = boundedToken.HasValue
                ? HashBounded(stream, boundedToken.Value)
                : Convert.ToHexString(MD5.HashData(stream));
            var after = new FileInfo(file);
            if (beforeLength != after.Length || beforeTime != after.LastWriteTimeUtc
                || !string.Equals(hash, oldHash, StringComparison.OrdinalIgnoreCase))
                throw new IOException("索引已过期：文件已变化或无法稳定读取 " + relative);
        }
        if (expected.Count != 0)
            throw new IOException("索引已过期：有索引文件不存在，请重建索引。");
    }

    // Match SelfExcelFileCollector's filters, but enumerate lazily so cancellation
    // and yielding also apply while discovering a large project.
    private static IEnumerable<string> EnumerateBounded(string root, CancellationToken ct)
    {
        var count = 0;
        var directories = new Stack<string>();
        directories.Push(root);
        while (directories.Count != 0)
        {
            ct.ThrowIfCancellationRequested();
            var directory = directories.Pop();
            // Enumerate one directory at a time: recursive EnumerateFiles can
            // traverse an unbounded empty tree before returning to a cancellation check.
            foreach (var child in Directory.EnumerateDirectories(directory))
            {
                ct.ThrowIfCancellationRequested();
                if (++count % 64 == 0 && ct.WaitHandle.WaitOne(8)) ct.ThrowIfCancellationRequested();
                var name = Path.GetFileName(child);
                if (name.Equals("TablesTools", StringComparison.OrdinalIgnoreCase) ||
                    name.Equals("Networks", StringComparison.OrdinalIgnoreCase)) continue;
                directories.Push(child);
            }
            foreach (var file in Directory.EnumerateFiles(directory, "*.xlsx"))
            {
                ct.ThrowIfCancellationRequested();
                if (++count % 64 == 0 && ct.WaitHandle.WaitOne(8)) ct.ThrowIfCancellationRequested();
                var name = Path.GetFileName(file);
                if (name.Contains('#') || name.Contains('~')) continue;
                if (file.Split(Path.DirectorySeparatorChar).Any(seg =>
                    seg.Equals("TablesTools", StringComparison.OrdinalIgnoreCase) ||
                    seg.Equals("Networks", StringComparison.OrdinalIgnoreCase))) continue;
                yield return file;
            }
        }
    }

    // One bounded worker, at most 128 KiB per 8 ms, yields between reads.
    private static string HashBounded(Stream stream, CancellationToken ct)
    {
        using var hash = IncrementalHash.CreateHash(HashAlgorithmName.MD5);
        var buffer = new byte[128 * 1024];
        while (true)
        {
            ct.ThrowIfCancellationRequested();
            var read = stream.Read(buffer, 0, buffer.Length);
            if (read == 0) break;
            hash.AppendData(buffer, 0, read);
            if (ct.WaitHandle.WaitOne(8)) ct.ThrowIfCancellationRequested();
        }
        return Convert.ToHexString(hash.GetHashAndReset());
    }
}
