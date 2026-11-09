using System.IO;
using System.IO.Compression;
using System.Xml;
using BclZipFile = System.IO.Compression.ZipFile;

namespace NumDesTools.XlsxEditor;

/// <summary>
/// 流式改写脏 sheet，未改 entry 保留压缩 payload（SharpZipLib 1.4.2 update）。
/// 所有准备均在独立临时文件完成，只有完整成功才调用共享 AtomicFileWriter 发布。
/// 结构/稀疏格/公式/绘图等不能与 EPPlus 等价处理时返回 false，交原有全量路径。
/// </summary>
public static class IncrementalOoxmlWriteBack
{
    public static bool TryWrite(
        string templatePath,
        string outputPath,
        IReadOnlyList<SheetWritePlan> plans
    )
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(templatePath);
        ArgumentException.ThrowIfNullOrWhiteSpace(outputPath);
        ArgumentNullException.ThrowIfNull(plans);
        if (plans.Any(p => p.Full))
            return false;
        var stage = outputPath + "." + Guid.NewGuid().ToString("N") + ".ziptmp";
        var patchZipPath = stage + ".sheets";
        var changed = new HashSet<string>(StringComparer.Ordinal);
        try
        {
            using (var template = BclZipFile.OpenRead(templatePath))
            using (
                var patchFile = new FileStream(patchZipPath, FileMode.CreateNew, FileAccess.Write)
            )
            using (var patchZip = new ZipArchive(patchFile, ZipArchiveMode.Create))
            {
                var paths = ResolveSheetEntryPaths(template);
                if (paths is null)
                    return false;
                var seen = new HashSet<string>(StringComparer.Ordinal);
                foreach (var plan in plans)
                {
                    if (
                        !seen.Add(plan.SheetName)
                        || !paths.TryGetValue(plan.SheetName, out var entryPath)
                    )
                        return false;
                    var entry = template.GetEntry(entryPath);
                    if (entry is null)
                        return false;
                    using var source = entry.Open();
                    if (plan.DirtyCells.Count == 0)
                    {
                        if (!EditorSheetStreamPatch.TryPatch(source, Stream.Null, plan.DirtyCells))
                            return false;
                    }
                    else
                    {
                        changed.Add(entryPath);
                        var patched = patchZip.CreateEntry(
                            entryPath,
                            System.IO.Compression.CompressionLevel.Optimal
                        );
                        patched.LastWriteTime = entry.LastWriteTime;
                        using var destination = patched.Open();
                        if (!EditorSheetStreamPatch.TryPatch(source, destination, plan.DirtyCells))
                            return false;
                    }
                }
            }
            if (changed.Count == 0)
                File.Copy(templatePath, stage);
            else
                EditorRawZipCopy.Write(templatePath, patchZipPath, stage, changed);
            return AtomicFileWriter.Write(outputPath, temp => File.Move(stage, temp)).Succeeded;
        }
        catch
        {
            return false;
        }
        finally
        {
            DeleteTemp(patchZipPath);
            DeleteTemp(stage);
        }
    }

    private static void DeleteTemp(string path)
    {
        try
        {
            File.Delete(path);
        }
        catch (IOException) { }
        catch (UnauthorizedAccessException) { }
    }

    private static Dictionary<string, string>? ResolveSheetEntryPaths(ZipArchive template)
    {
        var workbook = template.GetEntry("xl/workbook.xml");
        var rels = template.GetEntry("xl/_rels/workbook.xml.rels");
        if (workbook is null || rels is null)
            return null;
        var ids = new Dictionary<string, string>(StringComparer.Ordinal);
        var targets = new Dictionary<string, string>(StringComparer.Ordinal);
        using (var stream = workbook.Open())
        using (var reader = XmlReader.Create(stream, EditorSheetStreamPatch.ReaderSettings()))
        {
            while (reader.Read())
                if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "sheet")
                {
                    var name = reader.GetAttribute("name");
                    var id = reader.GetAttribute(
                        "id",
                        "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
                    );
                    if (name is not null && id is not null)
                        ids.Add(name, id);
                }
        }
        using (var stream = rels.Open())
        using (var reader = XmlReader.Create(stream, EditorSheetStreamPatch.ReaderSettings()))
        {
            while (reader.Read())
                if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "Relationship")
                {
                    var id = reader.GetAttribute("Id");
                    var target = reader.GetAttribute("Target");
                    if (
                        id is null
                        || target is null
                        || reader.GetAttribute("TargetMode") == "External"
                    )
                        continue;
                    var uri = new Uri(new Uri("http://ooxml/xl/workbook.xml"), target);
                    targets.Add(id, Uri.UnescapeDataString(uri.AbsolutePath.TrimStart('/')));
                }
        }
        var result = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (var pair in ids)
            if (targets.TryGetValue(pair.Value, out var target))
                result.Add(pair.Key, target);
        return result;
    }
}
