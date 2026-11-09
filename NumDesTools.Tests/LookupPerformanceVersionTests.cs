using System.IO.Compression;
using System.Text;

namespace NumDesTools.Tests;

public sealed class LookupPerformanceVersionTests
{
    [Fact]
    public void WarmCache_FileLockedAfterSuccessfulRead_DoesNotBypassReadFailure()
    {
        LookupQueryCache.Clear();
        var path = LookupPerformanceTests.Fixture();
        var root = Path.GetDirectoryName(path)!;
        Assert.Equal(
            "value-0",
            LookupQueryCache.FindKeyRowToCol(root, path, 0, 1, "key-0", "First")
        );
        using var locked = new FileStream(
            path,
            FileMode.Open,
            FileAccess.ReadWrite,
            FileShare.None
        );
        Assert.Throws<IOException>(() =>
            LookupQueryCache.FindKeyRowToCol(root, path, 0, 1, "key-0", "First")
        );
    }

    [Fact]
    public void WarmCache_EqualLengthAndRestoredTimestamps_StillObservesChangedContent()
    {
        LookupQueryCache.Clear();
        var path = LookupPerformanceTests.Fixture();
        var canonical = StoredWorkbook(File.ReadAllBytes(path), null);
        File.WriteAllBytes(path, canonical);
        var modified = File.GetLastWriteTimeUtc(path);
        var created = File.GetCreationTimeUtc(path);
        Assert.Equal("value-0", LookupPerformanceTests.Lookup(path, "key-0"));
        var changed = StoredWorkbook(canonical, ("value-0", "other-0"));
        Assert.Equal(canonical.Length, changed.Length);
        File.WriteAllBytes(path, changed);
        File.SetLastWriteTimeUtc(path, modified);
        Assert.Equal(created, File.GetCreationTimeUtc(path));
        Assert.Equal("other-0", LookupPerformanceTests.Lookup(path, "key-0"));
    }

    private static byte[] StoredWorkbook(byte[] input, (string Old, string New)? replacement)
    {
        using var sourceBytes = new MemoryStream(input);
        using var source = new ZipArchive(sourceBytes, ZipArchiveMode.Read);
        using var targetBytes = new MemoryStream();
        var replaced = false;
        using (var target = new ZipArchive(targetBytes, ZipArchiveMode.Create, leaveOpen: true))
        {
            foreach (var entry in source.Entries)
            {
                var next = target.CreateEntry(entry.FullName, CompressionLevel.NoCompression);
                next.LastWriteTime = entry.LastWriteTime;
                using var read = entry.Open();
                using var write = next.Open();
                if (replacement is { } value && entry.FullName == "xl/sharedStrings.xml")
                {
                    using var original = new MemoryStream();
                    read.CopyTo(original);
                    // Preserve an existing UTF-8 BOM as a literal code point/three bytes.
                    var text = Encoding.UTF8.GetString(original.ToArray());
                    Assert.Contains(value.Old, text);
                    var bytes = Encoding.UTF8.GetBytes(
                        text.Replace(value.Old, value.New, StringComparison.Ordinal)
                    );
                    write.Write(bytes);
                    replaced = true;
                }
                else
                    read.CopyTo(write);
            }
        }
        Assert.True(replacement == null || replaced);
        return targetBytes.ToArray();
    }
}
