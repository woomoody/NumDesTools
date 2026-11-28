// Frozen pre-TxF uncommitted scratch snapshot; TEST ONLY, never used for production publishing.
// Metrics source SHA-256: 03eaf01089b21418eee7a8fb93b1ec0be2909786362a160774b7690fea31688b
// Identity source SHA-256: 816c1d62a89077d15e05f1e007abe3fe184f40088f93f5705f206345f3b8b4da
// Scanner save-policy source SHA-256: c5a889dedab7473700e4b61e5a7812bbc69f2fdda5a7ab0e63c8815d8f3e5235
#pragma warning disable CS0649 // The frozen legacy fault seam is intentionally not driven here.
using OfficeOpenXml;
using System.ComponentModel;
using System.Runtime.InteropServices;
using Microsoft.Win32.SafeHandles;

namespace NumDesTools.Tests;

/// <summary>Fail closed if replacing a pathname could split hard-linked workbook names.</summary>
internal static class FrozenLegacyFileIdentity
{
    internal static bool TestMetadataUnavailable;
    [StructLayout(LayoutKind.Sequential)]
    private struct FileTime { public uint Low, High; }

    [StructLayout(LayoutKind.Sequential)]
    private struct HandleInfo
    {
        public uint Attributes;
        public FileTime Creation, Access, Write;
        public uint Volume, SizeHigh, SizeLow, Links, IndexHigh, IndexLow;
    }

    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern SafeFileHandle CreateFileW(string path, uint access, uint share,
        IntPtr security, uint creation, uint flags, IntPtr template);

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern bool GetFileInformationByHandle(SafeFileHandle handle, out HandleInfo info);

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern bool SetFileInformationByHandle(SafeFileHandle handle, int infoClass,
        ref byte info, uint size);

    private static (uint Volume, uint High, uint Low) Identity(SafeFileHandle handle)
    {
        if (!GetFileInformationByHandle(handle, out var info))
            throw new IOException("无法确认暂存文件身份", new Win32Exception(Marshal.GetLastWin32Error()));
        if (info.Volume == 0 || (info.IndexHigh == 0 && info.IndexLow == 0))
            throw new IOException("文件系统未提供暂存文件身份");
        return (info.Volume, info.IndexHigh, info.IndexLow);
    }

    internal static SafeFileHandle PinStage(string path, SafeFileHandle owned)
    {
        var pin = CreateFileW(path, 0, 7, IntPtr.Zero, 3, 0x80, IntPtr.Zero);
        if (pin.IsInvalid)
        {
            var error = Marshal.GetLastWin32Error();
            pin.Dispose();
            throw new IOException($"无法固定暂存文件身份：{path}", new Win32Exception(error));
        }
        try
        {
            if (Identity(pin) != Identity(owned)) throw new IOException($"暂存文件身份不匹配：{path}");
            return pin;
        }
        catch { pin.Dispose(); throw; }
    }

    // Never delete through a previously checked pathname: reopen exclusively, compare while
    // the original object is pinned, and mark that very handle for deletion.
    internal static bool TryDeleteOwnedStage(string path, SafeFileHandle? pin)
    {
        if (pin is null || pin.IsInvalid || pin.IsClosed) return false;
        using var candidate = CreateFileW(path, 0x10080, 0, IntPtr.Zero, 3, 0x80, IntPtr.Zero);
        if (candidate.IsInvalid) return false;
        if (Identity(candidate) != Identity(pin)) return false;
        byte delete = 1;
        return SetFileInformationByHandle(candidate, 4, ref delete, 1);
    }

    internal static void VerifyStage(string path, SafeFileHandle pin)
    {
        using var candidate = CreateFileW(path, 0x80, 3, IntPtr.Zero, 3, 0x80, IntPtr.Zero);
        if (candidate.IsInvalid || Identity(candidate) != Identity(pin))
            throw new IOException($"暂存文件被替换或无法确认，已拒绝发布：{path}");
    }

    internal static void VerifyUnique(string path)
    {
        if (!OperatingSystem.IsWindows())
            throw new IOException($"无法确认文件身份及硬链接数量，已拒绝写入：{path}");
        using var handle = CreateFileW(path, 0x80, 3, IntPtr.Zero, 3, 0x80, IntPtr.Zero);
        if (handle.IsInvalid)
            throw new IOException($"无法读取文件身份及硬链接数量，已拒绝写入：{path}",
                new Win32Exception(Marshal.GetLastWin32Error()));
        if (!GetFileInformationByHandle(handle, out var info))
            throw new IOException($"无法读取文件身份及硬链接数量，已拒绝写入：{path}",
                new Win32Exception(Marshal.GetLastWin32Error()));
        if (TestMetadataUnavailable) info.IndexHigh = info.IndexLow = info.Links = 0;
        if (info.Volume == 0 || (info.IndexHigh == 0 && info.IndexLow == 0) || info.Links == 0)
            throw new IOException($"文件系统未提供可确认的文件身份或硬链接数量，已拒绝写入：{path}");
        if (info.Links != 1)
            throw new IOException($"文件存在 {info.Links} 个硬链接，原子替换会使路径分叉，已拒绝写入：{path}");
    }
}

internal static class FrozenLegacyStagePublisher
{
    private static Action? WriteStage(ExcelPackage package, Stream stage)
    {
        var originalName = package.File.Name;
        // The isolated test project references the host through the Scanner. Invoke the
        // same host policy reflectively without adding a production project dependency.
        var largeTableSave = System.Reflection.Assembly.Load("NumDesTools").GetType("NumDesTools.LargeTableSave", throwOnError: true)!;
        const System.Reflection.BindingFlags flags = System.Reflection.BindingFlags.Static | System.Reflection.BindingFlags.NonPublic;
        var removed = (int)largeTableSave.GetMethod("StripConditionalFormats", flags)!.Invoke(null, [package, null])!;
        package.SaveAs(stage);
        NumDesTools.Xlsx.EpplusStyleRepair.FixDanglingNamedStyles(stage);
        var notice = (string?)largeTableSave.GetMethod("Notice", flags)!.Invoke(null, [new Dictionary<string, int> { [originalName] = removed }]);
        return notice == null ? null : () => Console.WriteLine(notice);
    }
    internal static void Publish(ExcelPackage package, string target, Action ensureUnchanged,
        Action afterStage, Action afterCheck, Action<string> output)
    {
        // This historical path is race-prone: it may only touch owned test scratch.
        string temp = Path.TrimEndingDirectorySeparator(Path.GetFullPath(Path.GetTempPath())) + Path.DirectorySeparatorChar;
        if (!Path.GetFullPath(target).StartsWith(temp, StringComparison.OrdinalIgnoreCase))
            throw new InvalidOperationException("Frozen legacy publisher is restricted to test scratch");
        PublishFrozen(package, target, ensureUnchanged, afterStage, afterCheck, output);
    }

    private static void PublishFrozen(ExcelPackage package, string target, Action ensureUnchanged,
        Action afterStage, Action afterCheck, Action<string> output)
    {
        var fullTarget = Path.GetFullPath(target);
        var stage = fullTarget + "." + Guid.NewGuid().ToString("N") + Path.GetExtension(fullTarget);
        Microsoft.Win32.SafeHandles.SafeFileHandle? pin = null;
        bool created = false, published = false;
        try
        {
            ensureUnchanged();
            Action? notify;
            using (var owned = new FileStream(stage, FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None))
            {
                created = true;
                pin = FrozenLegacyFileIdentity.PinStage(stage, owned.SafeFileHandle);
                notify = WriteStage(package, owned);
                owned.Flush(flushToDisk: true);
            }
            afterStage();
            ensureUnchanged();
            FrozenLegacyFileIdentity.VerifyStage(stage, pin);
            // File.Replace is not CAS: a writer may change target or stage after this check.
            afterCheck();
            File.Replace(stage, fullTarget, null);
            published = true;
            notify?.Invoke();
        }
        finally
        {
            if (created && !published)
            {
                bool deleted = false;
                try { deleted = FrozenLegacyFileIdentity.TryDeleteOwnedStage(stage, pin); }
                catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { }
                if (!deleted) output($"  [WARN] 暂存文件所有权或清理无法确认，已保留：{stage}");
            }
            pin?.Dispose();
        }
    }
}
