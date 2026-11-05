using System.Security.Cryptography;

namespace NumDesTools.ConflictResolver;

/// <summary>比对/预览开始时捕获的磁盘内容版本；来源与输出目标分别持有，不能在保存时补采现有目标。</summary>
public sealed record FileVersionSnapshot
{
    public string FullPath { get; }
    public bool Exists { get; }
    private string? ContentHash { get; }

    private FileVersionSnapshot(string path, bool exists, string? hash)
    {
        FullPath = Path.GetFullPath(path);
        Exists = exists;
        ContentHash = hash;
    }

    public static FileVersionSnapshot Capture(string path)
    {
        var fullPath = Path.GetFullPath(path);
        try
        {
            using var stream = new FileStream(
                fullPath,
                FileMode.Open,
                FileAccess.Read,
                FileShare.Read
            );
            return new FileVersionSnapshot(
                fullPath,
                true,
                Convert.ToHexString(SHA256.HashData(stream))
            );
        }
        catch (FileNotFoundException)
        {
            return ExpectAbsent(fullPath);
        }
        catch (DirectoryNotFoundException)
        {
            return ExpectAbsent(fullPath);
        }
    }

    public static FileVersionSnapshot ExpectAbsent(string path) => new(path, false, null);

    public bool IsFor(string path) =>
        string.Equals(
            FullPath,
            Path.GetFullPath(path),
            OperatingSystem.IsWindows()
                ? StringComparison.OrdinalIgnoreCase
                : StringComparison.Ordinal
        );

    public void EnsureUnchanged(string role)
    {
        if (Capture(FullPath) != this)
            throw new InvalidOperationException(
                $"{role}文件已改变：{FullPath}。请重新比对/预览，已阻止写回和 git add。"
            );
    }
}
