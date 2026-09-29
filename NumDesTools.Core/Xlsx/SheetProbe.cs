using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;

namespace NumDesTools.Xlsx;

/// <summary>
/// LTE 导出这类"只往表尾追加"的写入，打开阶段只需要：表的行列边界、少数几行表头、某一列的全部值。
/// EPPlus 为此要把整本工作簿建成对象图（Item.xlsx 约 5s），这里用 XmlReader 单遍扫 sheet XML（约 1s）。
/// <para>
/// 取值对齐 EPPlus <c>Cells[r,c].Value?.ToString()</c>：共享字符串/inlineStr/str 原文，数字按 double 再
/// 当前区域 ToString，布尔 True/False。日期格式、错误值这些在 id/表头里不会出现的情况不复刻，
/// 遇到就抛 <see cref="SurgicalWriteUnsupportedException"/>，调用方回退 EPPlus。
/// </para>
/// </summary>
internal sealed class SheetProbe
{
    private static readonly Regex UtfEscape = new("_x([0-9A-Fa-f]{4})_", RegexOptions.Compiled);

    public required string SheetName { get; init; }

    /// 对齐 EPPlus Dimension.End：出现过的格子（含只有样式的空格）里最大行列，1-based；空表为 0
    public int EndRow { get; init; }
    public int EndCol { get; init; }

    /// headerRows 与 extraRows 里每行的 列→值（两者共用一张表，按行号取）；allRows 时是整张表
    public required Dictionary<int, Dictionary<int, string>> Header { get; init; }

    /// keyCol 列在 keyFromRow 及之后每行的非空值
    public required List<(int Row, string Value)> Keys { get; init; }

    public string HeaderValue(int row, int col) =>
        Header.TryGetValue(row, out var cols) && cols.TryGetValue(col, out var v) ? v : "";

    public static SheetProbe Read(
        string xlsxPath,
        string sheetName,
        IReadOnlyCollection<int> headerRows,
        int keyCol,
        int keyFromRow,
        IReadOnlyCollection<int>? extraRows = null,
        bool allRows = false
    )
    {
        // 与 EPPlus 一样允许文件被别的进程以读写方式打开着
        using var fs = new FileStream(
            xlsxPath,
            FileMode.Open,
            FileAccess.Read,
            FileShare.ReadWrite
        );
        using var zip = new ZipArchive(fs, ZipArchiveMode.Read);
        var sheetPath = SurgicalXlsxWriter.ResolveSheetPath(zip, sheetName);
        var dateStyles = DateStyles(zip);
        List<string>? shared = null;

        var header = headerRows
            .Concat(extraRows ?? [])
            .Distinct()
            .ToDictionary(r => r, _ => new Dictionary<int, string>());
        var keys = new List<(int, string)>();
        int endRow = 0,
            endCol = 0,
            row = 0;

        using var reader = XmlReader.Create(
            zip.GetEntry(sheetPath)!.Open(),
            new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, IgnoreComments = true }
        );
        while (reader.Read())
        {
            if (reader.NodeType != XmlNodeType.Element)
                continue;
            if (reader.LocalName == "row")
            {
                row = int.Parse(
                    reader.GetAttribute("r")
                        ?? throw new SurgicalWriteUnsupportedException("行缺少 r"),
                    CultureInfo.InvariantCulture
                );
                continue;
            }
            if (reader.LocalName != "c")
                continue;

            var r =
                reader.GetAttribute("r") ?? throw new SurgicalWriteUnsupportedException("格缺少 r");
            var col = SurgicalXlsxWriter.ColIndex(
                r[..r.TakeWhile(char.IsAsciiLetterUpper).Count()]
            );
            var type = reader.GetAttribute("t");
            var style = reader.GetAttribute("s");
            var (v, inline) = ReadCellParts(reader);

            endRow = Math.Max(endRow, row);
            endCol = Math.Max(endCol, col);

            if (allRows && !header.ContainsKey(row))
                header[row] = new Dictionary<int, string>();
            var wantHeader = header.TryGetValue(row, out var h);
            var wantKey = col == keyCol && row >= keyFromRow;
            if (!wantHeader && !wantKey)
                continue;

            string? value;
            switch (type)
            {
                case "s":
                    if (v is null)
                        continue;
                    shared ??= LoadSharedStrings(zip);
                    var idx = int.Parse(v, CultureInfo.InvariantCulture);
                    value =
                        idx >= 0 && idx < shared.Count
                            ? shared[idx]
                            : throw new SurgicalWriteUnsupportedException($"共享字符串越界 {idx}");
                    break;
                case "inlineStr":
                    value = inline ?? v;
                    break;
                case "str":
                    value = v;
                    break;
                case "b":
                    value =
                        v is null ? null
                        : v == "1" ? "True"
                        : "False";
                    break;
                case null or "n":
                    if (v is null)
                        continue;
                    if (style is not null && dateStyles.Contains(style))
                        throw new SurgicalWriteUnsupportedException($"日期格式单元格 {r}");
                    value = double.Parse(v, NumberStyles.Float, CultureInfo.InvariantCulture)
                        .ToString(CultureInfo.CurrentCulture);
                    break;
                default:
                    throw new SurgicalWriteUnsupportedException($"单元格类型 t={type} {r}");
            }
            if (value is null)
                continue;
            if (wantHeader)
                h![col] = value;
            if (wantKey && value.Length > 0)
                keys.Add((row, value));
        }

        return new SheetProbe
        {
            SheetName = sheetName,
            EndRow = endRow,
            EndCol = endCol,
            Header = header,
            Keys = keys,
        };
    }

    // <v> 原文 与 <is> 富文本；读完 reader 停在 </c>
    private static (string? V, string? Inline) ReadCellParts(XmlReader reader)
    {
        if (reader.IsEmptyElement)
            return (null, null);
        string? v = null,
            inline = null;
        var depth = reader.Depth;
        while (reader.Read() && reader.Depth > depth)
        {
            if (reader.NodeType != XmlNodeType.Element || reader.Depth != depth + 1)
                continue;
            if (reader.LocalName == "v")
                v = InnerText(reader);
            else if (reader.LocalName == "is")
                inline = RichText(reader);
        }
        return (v, inline);
    }

    // 元素全部文本；读完停在该元素的 EndElement，不越过兄弟节点
    private static string InnerText(XmlReader reader)
    {
        if (reader.IsEmptyElement)
            return "";
        var depth = reader.Depth;
        var sb = new StringBuilder();
        while (reader.Read() && reader.Depth > depth)
            if (
                reader.NodeType
                is XmlNodeType.Text
                    or XmlNodeType.CDATA
                    or XmlNodeType.SignificantWhitespace
                    or XmlNodeType.Whitespace
            )
                sb.Append(reader.Value);
        return sb.ToString();
    }

    // <si>/<is>：所有 <t> 拼接，跳过 <rPh> 注音
    private static string RichText(XmlReader reader)
    {
        if (reader.IsEmptyElement)
            return "";
        var depth = reader.Depth;
        var sb = new StringBuilder();
        var phoneticDepth = -1;
        while (reader.Read() && reader.Depth > depth)
        {
            if (phoneticDepth >= 0)
            {
                if (reader.NodeType == XmlNodeType.EndElement && reader.Depth == phoneticDepth)
                    phoneticDepth = -1;
                continue;
            }
            if (reader.NodeType != XmlNodeType.Element)
                continue;
            if (reader.LocalName == "rPh" && !reader.IsEmptyElement)
                phoneticDepth = reader.Depth;
            else if (reader.LocalName == "t")
                sb.Append(InnerText(reader));
        }
        var s = sb.ToString();
        return s.Contains("_x", StringComparison.Ordinal)
            ? UtfEscape.Replace(s, m => ((char)Convert.ToInt32(m.Groups[1].Value, 16)).ToString())
            : s;
    }

    private static List<string> LoadSharedStrings(ZipArchive zip)
    {
        var list = new List<string>();
        var entry = zip.GetEntry("xl/sharedStrings.xml");
        if (entry is null)
            return list;
        using var reader = XmlReader.Create(entry.Open());
        while (reader.Read())
            if (reader is { NodeType: XmlNodeType.Element, LocalName: "si" })
                list.Add(RichText(reader));
        return list;
    }

    // 带日期数字格式的 cellXfs 下标：EPPlus 会把这类数字读成 DateTime，这里不复刻
    private static HashSet<string> DateStyles(ZipArchive zip)
    {
        var result = new HashSet<string>();
        if (zip.GetEntry("xl/styles.xml") is null)
            return result;
        var xml = SurgicalXlsxWriter.ReadEntry(zip, "xl/styles.xml");
        // 只认 <numFmts> 块（dxfs 里也有 numFmt），重复 id 保留第一个
        var custom = new Dictionary<int, string>();
        var numFmts = Regex.Match(xml, @"<numFmts\b[^>]*>(.*?)</numFmts>", RegexOptions.Singleline);
        foreach (
            Match m in Regex.Matches(
                numFmts.Groups[1].Value,
                @"<numFmt\b[^>]*\bnumFmtId=""(\d+)""[^>]*\bformatCode=""([^""]*)"""
            )
        )
            custom.TryAdd(
                int.Parse(m.Groups[1].Value, CultureInfo.InvariantCulture),
                m.Groups[2].Value
            );
        var cellXfs = Regex.Match(xml, @"<cellXfs\b[^>]*>(.*?)</cellXfs>", RegexOptions.Singleline);
        var i = 0;
        foreach (Match xf in Regex.Matches(cellXfs.Groups[1].Value, @"<xf\b[^>]*"))
        {
            var id = Regex.Match(xf.Value, @"\bnumFmtId=""(\d+)""") is { Success: true } m
                ? int.Parse(m.Groups[1].Value, CultureInfo.InvariantCulture)
                : 0;
            if (IsDateFormat(id, custom.GetValueOrDefault(id)))
                result.Add(i.ToString(CultureInfo.InvariantCulture));
            i++;
        }
        return result;
    }

    private static bool IsDateFormat(int id, string? code)
    {
        if (id is >= 14 and <= 22 or >= 45 and <= 47)
            return true;
        if (code is null)
            return false;
        // 去掉引号文本和 [..] 段后还含 y/m/d/h/s 就当日期（与 EPPlus/Excel 的判定方向一致，宁宽勿漏）
        var stripped = Regex.Replace(code, @"""[^""]*""|\[[^\]]*\]|\\.", "");
        return Regex.IsMatch(stripped, "[ymdhsYMDHS]");
    }
}
