using System.Threading;

namespace NumDesTools;

/// <summary>带重试的 EPPlus 保存工具，应对文件短暂被占用（如上一次 Save+Dispose 的 handle 还没释放）。</summary>
public static class FileLockHelper
{
    /// <summary>
    /// 带重试的 EPPlus 保存。文件被占用时重试最多 3 次（间隔 200ms），重试耗尽则把原始异常抛给调用方，
    /// 由调用方决定后续处理（如另存备份）。EPPlus 遇到文件占用时不会直接抛 IOException，
    /// 而是包一层 InvalidOperationException/Exception，真正的 IOException 在 InnerException 深处，
    /// 所以判断要沿 InnerException 链找，不能只 catch (IOException)。
    /// </summary>
    public static void SaveWithRetry(OfficeOpenXml.ExcelPackage package)
    {
        const int maxRetries = 3;
        const int retryDelayMs = 200;

        for (int attempt = 1; attempt <= maxRetries; attempt++)
        {
            try
            {
                package.Save();
                if (package.File is { } file)
                    NumDesTools.Xlsx.EpplusStyleRepair.FixDanglingNamedStyles(file.FullName);
                return;
            }
            catch (Exception ex) when (attempt < maxRetries && IsFileLockException(ex))
            {
                Thread.Sleep(retryDelayMs);
            }
            // 第3次(最后一次)重试条件不满足，异常直接抛出循环，调用方决定后续处理（如另存备份）
        }
    }

    /// <summary>沿 InnerException 链判断是否为"文件被占用"类的 IOException。</summary>
    private static bool IsFileLockException(Exception ex)
    {
        for (var cur = ex; cur != null; cur = cur.InnerException)
        {
            if (cur is IOException)
                return true;
        }
        return false;
    }
}
