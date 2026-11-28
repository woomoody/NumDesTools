using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;

namespace NumDesTools.Xlsx;

/// <summary>
/// EPPlus 8.2 保存时会丢掉没被任何单元格引用的 cellStyleXfs，却留下指向它的命名样式，
/// 写成 <c>&lt;cellStyle xfId="-2147483648"/&gt;</c>，Excel 打开就要修复、样式错乱
/// （FindTargetTemplateData 的"常规 3"）。保存后把这种悬空命名样式删掉。
/// </summary>
public static class EpplusStyleRepair
{
    private static readonly Regex DanglingCellStyle = new(
        @"<cellStyle\b[^>]*\bxfId=""-\d+""[^>]*?(?:/>|>\s*</cellStyle>)",
        RegexOptions.Compiled
    );

    /// <returns>删掉的悬空命名样式条数</returns>
    public static int FixDanglingNamedStyles(string xlsxPath)
    {
        using var zip = ZipFile.Open(xlsxPath, ZipArchiveMode.Update);
        return FixDanglingNamedStyles(zip);
    }

    /// <summary>Repair an owned seekable ZIP stream without reopening its pathname.</summary>
    public static int FixDanglingNamedStyles(Stream stream)
    {
        stream.Position = 0;
        using var zip = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true);
        return FixDanglingNamedStyles(zip);
    }

    private static int FixDanglingNamedStyles(ZipArchive zip)
    {
        var entry = zip.GetEntry("xl/styles.xml");
        if (entry is null)
            return 0;
        string xml;
        using (var r = new StreamReader(entry.Open(), Encoding.UTF8, true))
            xml = r.ReadToEnd();
        var removed = DanglingCellStyle.Matches(xml).Count;
        if (removed == 0)
            return 0;

        xml = DanglingCellStyle.Replace(xml, "");
        xml = Regex.Replace(
            xml,
            @"<cellStyles\b([^>]*)\bcount=""\d+""",
            m =>
                $@"<cellStyles{m.Groups[1].Value}count=""{Regex.Matches(xml, @"<cellStyle\b").Count}"""
        );
        entry.Delete();
        using var w = new StreamWriter(
            zip.CreateEntry("xl/styles.xml", CompressionLevel.Optimal).Open(),
            new UTF8Encoding(false)
        );
        w.Write(xml);
        return removed;
    }
}
