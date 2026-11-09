using System.Security.Cryptography;

namespace NumDesTools.ConflictResolver;

/// <summary>比对/预览开始时捕获的磁盘内容版本；来源与输出目标分别持有，不能在保存时补采现有目标。</summary>
public sealed record FileVersionSnapshot
{
    public string FullPath { get; }
    public bool Exists { get; }
    private string? ContentHash { get; }
    private FileShare ReadSharing { get; }

    private FileVersionSnapshot(
        string path,
        bool exists,
        string? hash,
        FileShare readSharing = FileShare.Read
    )
    {
        FullPath = Path.GetFullPath(path);
        Exists = exists;
        ContentHash = hash;
        ReadSharing = readSharing;
    }

    public static FileVersionSnapshot Capture(string path) => Capture(path, FileShare.Read);

    /// <summary>
    /// 仅用于独立的只读来源：读取已保存的磁盘内容，兼容 Excel 已有的读写句柄。
    /// 不允许删除共享；后续仍按相同共享策略重读完整内容指纹。输出目标必须继续用 Capture。
    /// </summary>
    public static FileVersionSnapshot CaptureReadOnlySource(string path) =>
        Capture(path, FileShare.ReadWrite);

    private static FileVersionSnapshot Capture(string path, FileShare readSharing)
    {
        var fullPath = Path.GetFullPath(path);
        try
        {
            using var stream = new FileStream(
                fullPath,
                FileMode.Open,
                FileAccess.Read,
                readSharing
            );
            return new FileVersionSnapshot(
                fullPath,
                true,
                Convert.ToHexString(SHA256.HashData(stream)),
                readSharing
            );
        }
        catch (FileNotFoundException)
        {
            return new FileVersionSnapshot(fullPath, false, null, readSharing);
        }
        catch (DirectoryNotFoundException)
        {
            return new FileVersionSnapshot(fullPath, false, null, readSharing);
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
        if (Capture(FullPath, ReadSharing) != this)
            throw new InvalidOperationException(
                $"{role}文件已改变：{FullPath}。请重新比对/预览，已阻止写回和 git add。"
            );
    }
}
