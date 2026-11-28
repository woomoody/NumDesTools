using System.ComponentModel;
using System.Runtime.InteropServices;
using System.Text;
using Microsoft.Win32.SafeHandles;

namespace NumDesTools.Scanner;

/// <summary>Windows no-overwrite publication and identity-checked owned-file removal.</summary>
internal static class ScannerOwnedFile
{
    [StructLayout(LayoutKind.Sequential)]
    private struct FileTime { public uint Low, High; }
    [StructLayout(LayoutKind.Sequential)]
    private struct HandleInfo
    {
        public uint Attributes;
        public FileTime Creation, Access, Write;
        public uint Volume, SizeHigh, SizeLow, Links, IndexHigh, IndexLow;
    }
    internal sealed class Identity
    {
        public uint Volume { get; set; }
        public uint High { get; set; }
        public uint Low { get; set; }
    }

    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern SafeFileHandle CreateFileW(string path, uint access, uint share, IntPtr security, uint mode, uint flags, IntPtr template);
    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern bool GetFileInformationByHandle(SafeFileHandle handle, out HandleInfo info);
    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern bool SetFileInformationByHandle(SafeFileHandle handle, int infoClass, IntPtr info, uint length);
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern bool CreateHardLinkW(string newName, string existingName, IntPtr security);

    internal static void CreateAnchor(string anchor, string stage)
    {
        if (!CreateHardLinkW(anchor, stage, IntPtr.Zero))
            throw new IOException($"Cannot create Scanner state hard-link anchor '{anchor}'; target was not published.", new Win32Exception(Marshal.GetLastWin32Error()));
    }

    // A zero-access metadata handle may coexist with the exclusive file handle and
    // pins the object even if its alternate pathname is removed or replaced.
    internal static SafeFileHandle OpenMetadata(string path)
    {
        var handle = CreateFileW(path, 0, 7, IntPtr.Zero, 3, 0x80, IntPtr.Zero);
        if (handle.IsInvalid) { int error = Marshal.GetLastWin32Error(); handle.Dispose(); throw new IOException($"Cannot open Scanner anchor '{path}'.", new Win32Exception(error)); }
        return handle;
    }

    internal static FileStream Open(string path, bool create)
    {
        if (!OperatingSystem.IsWindows()) throw new PlatformNotSupportedException("Scanner state identity protection requires Windows.");
        var handle = CreateFileW(path, 0xc0010000, 0, IntPtr.Zero, create ? 1u : 3u, 0x80, IntPtr.Zero);
        if (handle.IsInvalid) { int error = Marshal.GetLastWin32Error(); handle.Dispose(); throw new IOException($"Cannot open Scanner state file '{path}'.", new Win32Exception(error)); }
        return new FileStream(handle, FileAccess.ReadWrite);
    }

    internal static Identity GetIdentity(FileStream stream) => GetIdentity(stream.SafeFileHandle);

    internal static Identity GetIdentity(SafeFileHandle handle)
    {
        if (!GetFileInformationByHandle(handle, out var info)) throw new Win32Exception(Marshal.GetLastWin32Error());
        if (info.IndexHigh == 0 && info.IndexLow == 0) throw new IOException("File system does not supply a stable file ID.");
        return new Identity { Volume = info.Volume, High = info.IndexHigh, Low = info.IndexLow };
    }

    internal static bool Same(Identity a, Identity b) => a.Volume == b.Volume && a.High == b.High && a.Low == b.Low;

    internal static void RenameNoOverwrite(FileStream stream, string destination)
    {
        var bytes = Encoding.Unicode.GetBytes(Path.GetFullPath(destination));
        // FILE_RENAME_INFO: BOOLEAN, aligned HANDLE, DWORD byte length, UTF-16 name.
        int nameOffset = IntPtr.Size == 8 ? 20 : 12;
        int rootOffset = IntPtr.Size == 8 ? 8 : 4;
        int lengthOffset = IntPtr.Size == 8 ? 16 : 8;
        int length = nameOffset + bytes.Length + 2;
        var buffer = Marshal.AllocHGlobal(length);
        try
        {
            for (int i = 0; i < length; i++) Marshal.WriteByte(buffer, i, 0);
            Marshal.WriteIntPtr(buffer, rootOffset, IntPtr.Zero);
            Marshal.WriteInt32(buffer, lengthOffset, bytes.Length);
            Marshal.Copy(bytes, 0, IntPtr.Add(buffer, nameOffset), bytes.Length);
            if (!SetFileInformationByHandle(stream.SafeFileHandle, 3, buffer, (uint)length))
                throw new IOException($"Cannot publish Scanner state without overwrite: {destination}", new Win32Exception(Marshal.GetLastWin32Error()));
        }
        finally { Marshal.FreeHGlobal(buffer); }
    }

    internal static void DeleteByHandle(FileStream stream)
    {
        var buffer = Marshal.AllocHGlobal(1);
        try
        {
            Marshal.WriteByte(buffer, 1);
            if (!SetFileInformationByHandle(stream.SafeFileHandle, 4, buffer, 1))
                throw new IOException("Cannot delete transaction-owned Scanner state file.", new Win32Exception(Marshal.GetLastWin32Error()));
        }
        finally { Marshal.FreeHGlobal(buffer); }
    }
}
