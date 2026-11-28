namespace NumDesTools.ExcelIndex;

/// <summary>Per-attempt durable pending records. Absence is not proof that a failed
/// writer was able to create one; readers must still validate source fingerprints.</summary>
internal static class IndexCachePending
{
    private static readonly byte[] Record = System.Text.Encoding.UTF8.GetBytes("Index transaction pending\n");
    internal static Action? ReaderProbeFlushed;
    private static (string Directory, string Pattern) Location(string cache)
    {
        var full = Path.GetFullPath(cache);
        return (Path.GetDirectoryName(full)!, Path.GetFileName(full) + ".pending.*");
    }

    internal static FileStream AcquireBuildLock(string cache)
    {
        var full = Path.GetFullPath(cache);
        Directory.CreateDirectory(Path.GetDirectoryName(full)!);
        // The OS releases this exact cache's exclusive lock when the process exits.
        return new FileStream(full + ".buildlock", FileMode.OpenOrCreate,
            FileAccess.ReadWrite, FileShare.None);
    }

    internal static string Begin(string cache, string root)
    {
        var path = Path.GetFullPath(cache) + ".pending." + Guid.NewGuid().ToString("N");
        using var stream = new FileStream(path, FileMode.CreateNew, FileAccess.Write, FileShare.Read);
        var contents = System.Text.Encoding.UTF8.GetBytes("NDT-PENDING-1\n" + Path.GetFullPath(root) + "\n");
        stream.Write(contents);
        stream.Flush(flushToDisk: true);
        return path;
    }

    // Caller must hold the exclusive build lock continuously until publication and deletion.
    internal static string[] CaptureForRecovery(string cache, string root)
    {
        var (directory, pattern) = Location(cache);
        var paths = Directory.GetFiles(directory, pattern, SearchOption.TopDirectoryOnly);
        var expected = Path.TrimEndingDirectorySeparator(Path.GetFullPath(root));
        foreach (var path in paths)
        {
            var lines = File.ReadAllLines(path);
            if (lines.Length != 2 || lines[0] != "NDT-PENDING-1" ||
                !string.Equals(Path.TrimEndingDirectorySeparator(lines[1]), expected, StringComparison.OrdinalIgnoreCase))
                throw new IOException("索引待恢复标记无效或属于其他项目，拒绝接管：" + path);
        }
        return paths;
    }

    internal static void EnsureClean(string cache)
    {
        var (directory, pattern) = Location(cache);
        // Enumerate, don't use File.Exists: inaccessible state must not mean clean.
        if (Directory.EnumerateFiles(directory, pattern, SearchOption.TopDirectoryOnly).Any())
            throw new IOException("索引存在未完成事务，已停止读取；请等待恢复或重建。 " + cache);
        // Refuse when this reader cannot create and flush an equivalent record.
        // This cannot prove that a *different* writer identity can do so.
        var probe = Path.GetFullPath(cache) + ".probe." + Guid.NewGuid().ToString("N");
        var created = false;
        try
        {
            using var stream = new FileStream(probe, FileMode.CreateNew, FileAccess.Write, FileShare.Read);
            created = true;
            stream.Write(Record);
            stream.Flush(flushToDisk: true);
            ReaderProbeFlushed?.Invoke();
        }
        finally
        {
            if (created)
                File.Delete(probe);
        }
        if (Directory.EnumerateFiles(directory, pattern, SearchOption.TopDirectoryOnly).Any())
            throw new IOException("索引存在未完成事务，已停止读取；请等待恢复或重建。 " + cache);
    }

    // A builder has already written and removed its own durable record. Before
    // claiming success, reject records that arrived after its recovery snapshot.
    internal static void EnsureNoPendingAfterPublish(string cache)
    {
        var (directory, pattern) = Location(cache);
        if (Directory.EnumerateFiles(directory, pattern, SearchOption.TopDirectoryOnly).Any())
            throw new IOException("索引发布期间收到新变更，仍有待处理事务，请重试。 " + cache);
    }
}
