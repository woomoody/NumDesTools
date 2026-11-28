using System.ComponentModel;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using Microsoft.Win32.SafeHandles;
using OfficeOpenXml;

namespace NumDesTools.Scanner;

internal sealed class ActivityWriterTransactionUncertainException(string message, Exception? inner = null)
    : IOException(message, inner);

/// <summary>
/// Windows-only single-file publication. TxF is a deliberate compatibility dependency:
/// Microsoft recommends alternatives and may remove it. Any unsupported/failure path refuses
/// the write; it must never fall back to the old check-then-replace publication.
/// </summary>
internal static class ActivityWriterTransactionalFile
{
    private sealed class TransactionHandle : SafeHandleZeroOrMinusOneIsInvalid
    {
        private TransactionHandle() : base(true) { }
        protected override bool ReleaseHandle() => CloseHandle(handle);
    }

    [DllImport("ktmw32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern TransactionHandle CreateTransaction(IntPtr a, IntPtr b, uint c, uint d, uint e, uint f, string? description);
    [DllImport("ktmw32.dll", SetLastError = true)]
    private static extern bool CommitTransaction(TransactionHandle transaction);
    [DllImport("ktmw32.dll", SetLastError = true)]
    private static extern bool RollbackTransaction(TransactionHandle transaction);
    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern bool CloseHandle(IntPtr handle);
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern SafeFileHandle CreateFileTransactedW(
        string path, uint access, uint share, IntPtr security, uint creation, uint flags,
        IntPtr template, TransactionHandle transaction, IntPtr mini, IntPtr extra);

    private static void InjectFailure(string point)
    {
        if (ActivityWriterPerformancePersistence.TestTxFailure == point)
            throw new IOException("simulated TxF failure: " + point);
    }

    internal static void Publish(
        ExcelPackage package, string target, string expectedHash,
        (uint Volume, uint High, uint Low) expectedIdentity, SafeFileHandle baselinePin,
        Action ensureUnchanged, Action afterStage, Action afterCheck, Action<string> output)
    {
        if (!OperatingSystem.IsWindows())
            throw new PlatformNotSupportedException("此写入需要 Windows 本地 NTFS 事务；已拒绝保存，不使用不安全回退");

        string fullTarget = Path.GetFullPath(target);
        ensureUnchanged();
        using var staged = new MemoryStream();
        Action? notice = ActivityWriterPerformancePersistence.WriteStage(package, staged);
        byte[] bytes = staged.ToArray();
        afterStage();
        InjectFailure("unsupported");
        if (ActivityWriterPerformancePersistence.TestTxFailure == "create")
            throw new IOException("模拟 CreateTransaction 失败，已拒绝保存（无回退）");

        TransactionHandle transaction;
        try { transaction = CreateTransaction(IntPtr.Zero, IntPtr.Zero, 0, 0, 0, 0, null); }
        catch (Exception ex) when (ex is DllNotFoundException or EntryPointNotFoundException)
        {
            throw new IOException("系统不支持所需的 Windows 文件事务，已拒绝保存（无回退）", ex);
        }
        using (transaction)
        {
            if (transaction.IsInvalid)
            {
                int error = Marshal.GetLastWin32Error();
                throw new IOException($"无法创建事务（CreateTransaction，Win32 {error}）：{new Win32Exception(error).Message}；已拒绝保存", new Win32Exception(error));
            }
            bool committed = false;
            try
            {
                InjectFailure("open");
                using var handle = CreateFileTransactedW(fullTarget, 0xC0000000, 3, IntPtr.Zero, 3, 0x80, IntPtr.Zero, transaction, IntPtr.Zero, IntPtr.Zero);
                if (handle.IsInvalid)
                {
                    int error = Marshal.GetLastWin32Error();
                    throw new IOException($"无法打开事务文件（CreateFileTransactedW，Win32 {error}）：{new Win32Exception(error).Message}；已拒绝保存", new Win32Exception(error));
                }
                using (var stream = new FileStream(handle, FileAccess.ReadWrite, 4096, false))
                {
                    ActivityWriterFileIdentity.VerifyUnique(fullTarget);
                    if (ActivityWriterPerformancePersistence.TestTransactionIdentityUnavailable)
                        throw new IOException("模拟事务文件身份不可用，已拒绝写入");
                    if (ActivityWriterFileIdentity.ReadIdentity(baselinePin) != expectedIdentity ||
                        !ActivityWriterFileIdentity.SameFile(baselinePin, stream.SafeFileHandle))
                        throw new IOException($"文件身份在写入期间发生变化，已阻止保存：{fullTarget}");
                    string actual = Convert.ToHexString(SHA256.HashData(stream));
                    if (!string.Equals(actual, expectedHash, StringComparison.Ordinal))
                        throw new IOException($"文件在写入期间发生变化，已阻止保存：{fullTarget}");
                    afterCheck();

                    if (ActivityWriter.TestBoundary is null)
                    {
                        stream.Position = 0;
                        stream.Write(bytes);
                    }
                    else
                    {
                        // The controlled child-process test stops only after a real changed
                        // partial write was flushed through this same transaction handle.
                        int first = bytes.Length / 2;
                        stream.Position = first;
                        stream.Write(bytes, first, bytes.Length - first);
                        stream.Flush(flushToDisk: true);
                        stream.Position = 0;
                        ActivityWriterPerformancePersistence.TestPartialWriteDiffers =
                            !string.Equals(Convert.ToHexString(SHA256.HashData(stream)), expectedHash, StringComparison.Ordinal);
                        ActivityWriter.TestBoundary.Invoke("TxAfterPartialWrite", fullTarget);
                        stream.Position = 0;
                        stream.Write(bytes, 0, first);
                    }
                    InjectFailure("write");
                    stream.SetLength(bytes.Length);
                    stream.Flush(flushToDisk: true);
                }
                ActivityWriter.TestBoundary?.Invoke("TxBeforeCommit", fullTarget);
                InjectFailure("commit");
                if (ActivityWriterPerformancePersistence.TestTxFailure == "rollback-result-uncertain")
                    throw new IOException("simulated pre-commit failure for rollback-result test");
                if (ActivityWriterPerformancePersistence.TestTxFailure == "test-real-rollback-result-lost")
                    throw new IOException("controlled failure to invoke real rollback");
                if (ActivityWriterPerformancePersistence.TestTxFailure == "commit-result-uncertain")
                    throw new ActivityWriterTransactionUncertainException("模拟事务提交结果不确定");
                bool commitSucceeded;
                try { commitSucceeded = CommitTransaction(transaction); }
                catch (Exception ex) { throw new ActivityWriterTransactionUncertainException("事务提交调用异常，结果不确定", ex); }
                if (!commitSucceeded)
                {
                    int error = Marshal.GetLastWin32Error();
                    throw new ActivityWriterTransactionUncertainException($"事务提交失败（CommitTransaction，Win32 {error}）；结果不确定", new Win32Exception(error));
                }
                committed = true;
                if (ActivityWriterPerformancePersistence.TestTxFailure == "test-real-commit-result-lost")
                    throw new ActivityWriterTransactionUncertainException("模拟真实提交后响应丢失");
            }
            catch (Exception primary)
            {
                if (!committed)
                {
                    bool rollbackSucceeded;
                    try { rollbackSucceeded = RollbackTransaction(transaction); }
                    catch (Exception rollback) { throw new ActivityWriterTransactionUncertainException("事务回滚调用异常，结果不确定", new AggregateException(primary, rollback)); }
                    if (rollbackSucceeded && ActivityWriterPerformancePersistence.TestTxFailure == "test-real-rollback-result-lost")
                        throw new ActivityWriterTransactionUncertainException("模拟真实回滚后响应丢失", primary);
                    if (ActivityWriterPerformancePersistence.TestTxFailure == "rollback-result-uncertain")
                        throw new ActivityWriterTransactionUncertainException("模拟事务回滚结果不确定", primary);
                    if (!rollbackSucceeded)
                        throw new ActivityWriterTransactionUncertainException("事务回滚失败，结果不确定", new AggregateException(primary, new Win32Exception(Marshal.GetLastWin32Error())));
                }
                throw;
            }
        }

        // Notification is after a successful commit. Failure to display it must never be
        // reported as a failed write that a user could blindly retry.
        try { notice?.Invoke(); }
        catch (Exception)
        {
            const string warning = "  [WARN] 文件已成功提交，但通知输出失败；请勿重试该写入。";
            try { output(warning); }
            catch (Exception) { try { Console.Error.WriteLine(warning); } catch (Exception) { } }
        }
    }
}
