using System.IO;
using System.Text;
using ICSharpCode.SharpZipLib.Zip;

namespace NumDesTools.XlsxEditor;

/// <summary>
/// Assemble ZIPs from compressed payloads, not GetInputStream (which inflates).
/// SharpZipLib 1.4.2 PutNextPassthroughEntry writes pre-deflated bytes; Stored entries
/// are copied without a codec via PutNextEntry. Only changed XML is compressed by BCL once.
/// </summary>
internal static class EditorRawZipCopy
{
    internal static void Write(
        string templatePath,
        string patchesPath,
        string outputPath,
        ISet<string> changed
    )
    {
        using var originalFile = File.OpenRead(templatePath);
        using var patchFile = File.OpenRead(patchesPath);
        using var original = new ZipFile(originalFile) { IsStreamOwner = false };
        using var patches = new ZipFile(patchFile) { IsStreamOwner = false };
        using var outputFile = new FileStream(outputPath, FileMode.CreateNew, FileAccess.Write);
        using var output = new ZipOutputStream(outputFile) { IsStreamOwner = false };
        output.SetComment(original.ZipFileComment);
        var buffer = new byte[65536];
        foreach (ZipEntry entry in original)
        {
            var replacement = changed.Contains(entry.Name) ? patches.GetEntry(entry.Name) : null;
            if (changed.Contains(entry.Name) && replacement is null)
                throw new InvalidDataException("Missing patched ZIP entry.");
            var source = replacement is null ? originalFile : patchFile;
            var sourceEntry = replacement ?? entry;
            if (
                sourceEntry.IsCrypted
                || sourceEntry.CompressionMethod
                    is not (CompressionMethod.Deflated or CompressionMethod.Stored)
            )
                throw new NotSupportedException("Encrypted or non-OOXML ZIP compression.");
            var clone = (ZipEntry)sourceEntry.Clone();
            // Local offsets and sizes come from the library's ZIP64-aware central directory.
            source.Position = sourceEntry.Offset;
            using var header = new BinaryReader(source, Encoding.UTF8, leaveOpen: true);
            if (header.ReadUInt32() != 0x04034b50)
                throw new InvalidDataException("Invalid ZIP local header.");
            source.Position = sourceEntry.Offset + 26;
            var nameLength = header.ReadUInt16();
            var extraLength = header.ReadUInt16();
            source.Position += nameLength + extraLength;
            var remaining = sourceEntry.CompressedSize;
            if (remaining < 0 || remaining > source.Length - source.Position)
                throw new InvalidDataException("Truncated ZIP payload.");
            if (clone.CompressionMethod == CompressionMethod.Deflated)
                output.PutNextPassthroughEntry(clone);
            else
                output.PutNextEntry(clone);
            while (remaining != 0)
            {
                var count = source.Read(buffer, 0, (int)Math.Min(buffer.Length, remaining));
                if (count == 0)
                    throw new EndOfStreamException();
                output.Write(buffer, 0, count);
                remaining -= count;
            }
            output.CloseEntry();
        }
        output.Finish();
    }
}
