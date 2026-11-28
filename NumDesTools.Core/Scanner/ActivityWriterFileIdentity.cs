using System.ComponentModel;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using Microsoft.Win32.SafeHandles;

namespace NumDesTools.Scanner;

/// <summary>Fail closed if replacing a pathname could split hard-linked workbook names.</summary>
internal static class ActivityWriterFileIdentity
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
        if (TestMetadataUnavailable) throw new IOException("无法确认文件身份，已拒绝写入");
        if (!GetFileInformationByHandle(handle, out var info))
            throw new IOException("无法确认暂存文件身份", new Win32Exception(Marshal.GetLastWin32Error()));
        if (info.Volume == 0 || (info.IndexHigh == 0 && info.IndexLow == 0))
            throw new IOException("文件系统未提供暂存文件身份");
        return (info.Volume, info.IndexHigh, info.IndexLow);
    }

    internal static (uint Volume, uint High, uint Low) ReadIdentity(SafeFileHandle handle) => Identity(handle);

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

    internal static SafeFileHandle PinTarget(string path)
    {
        var pin = CreateFileW(path, 0, 7, IntPtr.Zero, 3, 0x80, IntPtr.Zero);
        if (pin.IsInvalid)
        {
            var error = Marshal.GetLastWin32Error();
            pin.Dispose();
            throw new IOException($"无法固定目标文件身份：{path}", new Win32Exception(error));
        }
        try { _ = Identity(pin); return pin; }
        catch { pin.Dispose(); throw; }
    }

    internal static bool SameFile(SafeFileHandle first, SafeFileHandle second) => Identity(first) == Identity(second);

    // Reopen exclusively, compare both pinned identity and content while held, then delete
    // through that same handle. Unknown or externally modified stage data is preserved.
    internal static bool TryDeleteOwnedStage(string path, SafeFileHandle? pin, byte[]? expectedHash)
    {
        if (pin is null || pin.IsInvalid || pin.IsClosed || expectedHash is null) return false;
        var candidate = CreateFileW(path, 0x80010080, 0, IntPtr.Zero, 3, 0x80, IntPtr.Zero);
        if (candidate.IsInvalid) { candidate.Dispose(); return false; }
        using var stream = new FileStream(candidate, FileAccess.Read);
        if (Identity(candidate) != Identity(pin)) return false;
        if (!CryptographicOperations.FixedTimeEquals(SHA256.HashData(stream), expectedHash)) return false;
        byte delete = 1;
        return SetFileInformationByHandle(candidate, 4, ref delete, 1);
    }

    internal static void VerifyStage(string path, SafeFileHandle pin, byte[] expectedHash)
    {
        var candidate = CreateFileW(path, 0x80000080, 3, IntPtr.Zero, 3, 0x80, IntPtr.Zero);
        if (candidate.IsInvalid) { candidate.Dispose(); throw new IOException($"暂存文件无法确认，已拒绝发布：{path}"); }
        using var stream = new FileStream(candidate, FileAccess.Read);
        if (Identity(candidate) != Identity(pin) || !CryptographicOperations.FixedTimeEquals(SHA256.HashData(stream), expectedHash))
            throw new IOException($"暂存文件被替换或修改，已拒绝发布：{path}");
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
