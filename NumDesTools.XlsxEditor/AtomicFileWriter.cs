using System.IO;
using NumDesTools.ConflictResolver;

namespace NumDesTools.XlsxEditor;

/// <summary>
/// 原子写结果：成功与否、生成的备份路径（若有）、失败时的异常、残留的 tmp 路径（若有，供排查）。
/// </summary>
public readonly record struct AtomicWriteResult(
    bool Succeeded,
    string? BackupPath,
    string? LeftoverTempPath,
    Exception? Error
);

/// <summary>
/// 纯 BCL 原子文件写：不依赖 WPF/DataGrid/UI，可单测。
/// 语义：先让 <paramref name="writeToTemp"/> 委托把内容写到同目录的 .tmp 文件，
/// 成功后用 <see cref="File.Replace(string, string, string?)"/> 把 tmp 原子替换到目标路径。
/// 不生成 .bak 备份——目标文件均由 git 管理，回滚走 git，不需要应用层备份。
/// 任何环节失败（委托抛异常/替换失败）时，原文件保持不变——绝不会处于半写状态。
/// tmp 文件在失败时保留在磁盘（不删），以便人工排查半成品；成功后 tmp 已被 File.Replace 消费。
/// </summary>
public static class AtomicFileWriter
{
    /// <summary>
    /// 原子写入 <paramref name="finalPath"/>。
    /// </summary>
    /// <param name="finalPath">最终目标文件路径。</param>
    /// <param name="writeToTemp">
    /// 写入委托：接收 tmp 文件路径，负责把完整内容写到该路径。
    /// 抛异常即视为写入失败，原文件不受影响。
    /// </param>
    public static AtomicWriteResult Write(string finalPath, Action<string> writeToTemp,
        FileVersionSnapshot? expectedVersion = null)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(finalPath);
        ArgumentNullException.ThrowIfNull(writeToTemp);

        // Preview callers pass their earlier snapshot; never recapture their target at save time.
        var tempPath = finalPath + "." + Guid.NewGuid().ToString("N") + ".tmp";

        // 清掉可能残留的上次失败的 tmp，避免委托误以为是已有内容
        TryDelete(tempPath);

        try
        {
            expectedVersion ??= FileVersionSnapshot.Capture(finalPath);
            if (!expectedVersion.IsFor(finalPath))
                throw new InvalidOperationException("目标版本与写入路径不一致。");
            expectedVersion.EnsureUnchanged("目标");
            writeToTemp(tempPath);
        }
        catch (Exception ex)
        {
            // 委托失败：原文件从未被触碰，保持完好。保留 tmp 供排查。
            return new AtomicWriteResult(
                Succeeded: false,
                BackupPath: null,
                LeftoverTempPath: File.Exists(tempPath) ? tempPath : null,
                Error: ex
            );
        }

        try
        {
            expectedVersion!.EnsureUnchanged("目标");
            if (expectedVersion.Exists)
            {
                // 原文件存在：原子替换，不生成 .bak（git 管备份）
                File.Replace(tempPath, finalPath, destinationBackupFileName: null);
                return new AtomicWriteResult(
                    Succeeded: true,
                    BackupPath: null,
                    LeftoverTempPath: null,
                    Error: null
                );
            }

            // 原文件不存在：无可备份，直接原子改名到位（Move 同盘为原子操作）
            File.Move(tempPath, finalPath);
            return new AtomicWriteResult(
                Succeeded: true,
                BackupPath: null,
                LeftoverTempPath: null,
                Error: null
            );
        }
        catch (Exception ex)
        {
            // 替换阶段失败：原文件仍是替换前的旧内容（File.Replace 失败不会破坏 destination）。
            return new AtomicWriteResult(
                Succeeded: false,
                BackupPath: null,
                LeftoverTempPath: File.Exists(tempPath) ? tempPath : null,
                Error: ex
            );
        }
    }

    private static void TryDelete(string path)
    {
        try
        {
            if (File.Exists(path))
                File.Delete(path);
        }
        catch (IOException)
        {
            // 删不掉旧 tmp 不致命：写入委托会覆写它
        }
        catch (UnauthorizedAccessException)
        {
            // 同上
        }
    }
}
