using System.ComponentModel;
using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using System.Text;

namespace NumDesTools.Core.Tests;

public sealed class ScannerWindowsFactAttribute : FactAttribute
{
    public ScannerWindowsFactAttribute()
    {
        if (!OperatingSystem.IsWindows()) Skip = "Windows file-sharing semantics required.";
    }
}

/// <summary>Windows sharing primitives only; these do not exercise or prove Scanner recovery.</summary>
[SupportedOSPlatform("windows")]
public sealed class ScannerExclusiveFileBoundaryTests : IDisposable
{
    private readonly string _root = Path.Combine(Path.GetTempPath(), "scanner-exclusive-" + Guid.NewGuid().ToString("N"));
    public ScannerExclusiveFileBoundaryTests() => Directory.CreateDirectory(_root);

    [ScannerWindowsFact]
    public void LockedFile_RejectsPathReplacementAndAllowsOwnedHandleWrite()
    {
        var target = Path.Combine(_root, "target.json");
        var replacement = Path.Combine(_root, "replacement.json");
        File.WriteAllText(target, "original");
        File.WriteAllText(replacement, "external");
        using (var locked = new FileStream(target, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
        {
            Assert.NotNull(Record.Exception(() => File.Replace(replacement, target, null)));
            Assert.NotNull(Record.Exception(() => File.Move(replacement, target, true)));
            Assert.True(File.Exists(replacement));
            using var memory = new MemoryStream();
            locked.CopyTo(memory);
            Assert.Equal("original", Encoding.UTF8.GetString(memory.ToArray()));
            locked.Position = 0;
            locked.Write(Encoding.UTF8.GetBytes("new"));
            locked.SetLength(3);
            locked.Flush(flushToDisk: true);
        }
        Assert.Equal("new", File.ReadAllText(target));
        Assert.Equal("external", File.ReadAllText(replacement));
    }

    [ScannerWindowsFact]
    public void SecondLockFailureDoesNotAlterFirstFile()
    {
        var first = Path.Combine(_root, "first.json");
        var second = Path.Combine(_root, "second.json");
        File.WriteAllText(first, "first");
        File.WriteAllText(second, "second");
        var beforeFirst = File.ReadAllBytes(first);
        var beforeSecond = File.ReadAllBytes(second);
        using (new FileStream(second, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
        using (new FileStream(first, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
        {
            Assert.NotNull(Record.Exception(() => new FileStream(second, FileMode.Open, FileAccess.ReadWrite, FileShare.None).Dispose()));
        }
        Assert.Equal(beforeFirst, File.ReadAllBytes(first));
        Assert.Equal(beforeSecond, File.ReadAllBytes(second));
    }

    [ScannerWindowsFact]
    public void ReadOnlySecondTargetRefusesWriteAccessWithoutTouchingEitherFile()
    {
        var first = Path.Combine(_root, "first.json");
        var second = Path.Combine(_root, "second.json");
        File.WriteAllText(first, "first");
        File.WriteAllText(second, "second");
        var beforeFirst = File.ReadAllBytes(first);
        var beforeSecond = File.ReadAllBytes(second);
        File.SetAttributes(second, File.GetAttributes(second) | FileAttributes.ReadOnly);
        try
        {
            using var held = new FileStream(first, FileMode.Open, FileAccess.ReadWrite, FileShare.None);
            Assert.NotNull(Record.Exception(() => new FileStream(second, FileMode.Open, FileAccess.ReadWrite, FileShare.None).Dispose()));
        }
        finally { File.SetAttributes(second, File.GetAttributes(second) & ~FileAttributes.ReadOnly); }
        Assert.Equal(beforeFirst, File.ReadAllBytes(first));
        Assert.Equal(beforeSecond, File.ReadAllBytes(second));
    }

    [ScannerWindowsFact]
    public void CreateNewFailsIfAnotherFileAlreadyExists()
    {
        var target = Path.Combine(_root, "new.json");
        File.WriteAllText(target, "other");
        Assert.NotNull(Record.Exception(() => new FileStream(target, FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None).Dispose()));
        Assert.Equal("other", File.ReadAllText(target));
    }

    [ScannerWindowsFact]
    public void CreateNewLockedHandleBlocksCompetingCreateAndReplacement()
    {
        var target = Path.Combine(_root, "fresh.json");
        var replacement = Path.Combine(_root, "other.json");
        File.WriteAllText(replacement, "external");
        using (var created = new FileStream(target, FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None))
        {
            created.Write(Encoding.UTF8.GetBytes("owned"));
            created.Flush(flushToDisk: true);
            Assert.NotNull(Record.Exception(() => new FileStream(target, FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None).Dispose()));
            Assert.NotNull(Record.Exception(() => File.Move(replacement, target, true)));
        }
        Assert.Equal("owned", File.ReadAllText(target));
        Assert.Equal("external", File.ReadAllText(replacement));
    }

    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern bool CreateHardLinkW(string newName, string existingName, IntPtr security);

    [ScannerWindowsFact]
    public void ExclusiveTargetHandle_DoesNotProtectItsOtherHardLinkName()
    {
        var target = Path.Combine(_root, "owned.json");
        var anchor = Path.Combine(_root, "anchor.json");
        var original = Encoding.UTF8.GetBytes("original\0bytes");
        var external = Encoding.UTF8.GetBytes("external\0bytes");
        File.WriteAllBytes(target, original);
        if (!CreateHardLinkW(anchor, target, IntPtr.Zero))
            throw new Win32Exception(Marshal.GetLastWin32Error(), "The scratch volume must support NTFS hard links for this boundary test.");

        using (var locked = new FileStream(target, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
        {
            Assert.NotNull(Record.Exception(() => new FileStream(anchor, FileMode.Open, FileAccess.ReadWrite, FileShare.None).Dispose()));
            // NTFS allows the alternate directory entry to be removed despite the lock on target.
            File.Delete(anchor);
            File.WriteAllBytes(anchor, external);
            using var bytes = new MemoryStream();
            locked.CopyTo(bytes);
            Assert.Equal(original, bytes.ToArray());
        }
        Assert.Equal(original, File.ReadAllBytes(target));
        Assert.Equal(external, File.ReadAllBytes(anchor));
    }

    public void Dispose() => Directory.Delete(_root, true);
}
