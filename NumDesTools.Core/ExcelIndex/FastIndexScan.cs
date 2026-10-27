using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using MiniExcelLibs.Utils;
using NumDesTools.Xlsx;

namespace NumDesTools.ExcelIndex;

/// <summary>
/// 索引扫描的快速版：XmlReader 单遍读 sheet，产出与 <c>MiniExcel.Query(...)</c> 逐格
/// <c>Value?.ToString()</c> 相同的 (行, 列, 值)。MiniExcel 每行建一个全列字典，
/// Item.xlsx 要 3.6s，这里约 0.6s。
/// <para>
/// 复刻 MiniExcel 1.42 的取值：共享字符串/inlineStr/str 经 <c>XmlEncoder.DecodeString</c>；数字按 double；
/// b→True/False；d 尝试 yyyy-MM-dd；e 原文；再按单元格样式把日期/时间格式的数字转成 DateTime/TimeSpan。
/// 行号列号取 r 属性（MiniExcel 用维度补齐空行空列，结果的行列号与之相同）。
/// 复刻没把握的情况（格缺 r、格超出 dimension、行号不递增、无 dimension）抛
/// <see cref="NotSupportedException"/>，调用方整文件回退 MiniExcel。
/// </para>
/// </summary>
internal static class FastIndexScan
{
    // XmlEncoder.DecodeString 的实现：大写 _XHHHH_ 先保护起来，再 XmlConvert.DecodeName
    private static readonly Regex UpperXEscape = new("_(X[\\dA-Fa-f]{4})_", RegexOptions.Compiled);

    private enum Conv
    {
        None,
        Date,
        Time,
    }

    /// <summary>emit(sheetName, value, row, col)，row/col 均 1-based。</summary>
    public static void Scan(
        string absPath,
        Func<string, bool> includeSheet,
        Action<string, string, int, int> emit
    )
    {
        using var fs = new FileStream(absPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        using var zip = new ZipArchive(fs, ZipArchiveMode.Read);
        List<string>? shared = null;
        Conv[]? styles = null;
        foreach (var sheetName in SheetNames(zip))
        {
            if (!includeSheet(sheetName))
                continue;
            ScanSheet(
                zip,
                sheetName,
                () => shared ??= LoadSharedStrings(zip),
                () => styles ??= LoadStyles(zip),
                emit
            );
        }
    }

    private static void ScanSheet(
        ZipArchive zip,
        string sheetName,
        Func<List<string>> shared,
        Func<Conv[]> styles,
        Action<string, string, int, int> emit
    )
    {
        var entry = zip.GetEntry(SurgicalXlsxWriter.ResolveSheetPath(zip, sheetName))!;
        using var reader = XmlReader.Create(
            entry.Open(),
            new XmlReaderSettings
            {
                DtdProcessing = DtdProcessing.Prohibit,
                IgnoreComments = true,
                IgnoreWhitespace = true,
            }
        );
        int maxRow = -1,
            maxCol = -1,
            row = 0,
            lastRow = 0;
        while (reader.Read())
        {
            if (reader.NodeType != XmlNodeType.Element)
                continue;
            switch (reader.LocalName)
            {
                case "dimension":
                    var dim =
                        reader.GetAttribute("ref")
                        ?? throw new NotSupportedException("dimension 无 ref");
                    var end = dim.Split(':')[^1];
                    (maxCol, maxRow) = ParseRef(end);
                    continue;
                case "row":
                    if (maxCol < 0)
                        throw new NotSupportedException("无 dimension");
                    row = int.Parse(
                        reader.GetAttribute("r") ?? throw new NotSupportedException("行缺 r"),
                        CultureInfo.InvariantCulture
                    );
                    if (row <= lastRow)
                        throw new NotSupportedException("行号不递增");
                    lastRow = row;
                    continue;
                case "c":
                    // 空的带样式格 <c r=".." s=".."/> 占大表 XML 的绝大部分，不产值，直接跳过
                    if (reader.IsEmptyElement)
                        continue;
                    break;
                default:
                    continue;
            }

            var r = reader.GetAttribute("r") ?? throw new NotSupportedException("格缺 r");
            var (col, _) = ParseRef(r);
            if (col > maxCol)
                throw new NotSupportedException("格超出 dimension");
            var type = reader.GetAttribute("t");
            var s = reader.GetAttribute("s");
            var raw = ReadCellRaw(reader);
            if (string.IsNullOrEmpty(raw))
                continue;

            var value = Convert(raw, type, shared);
            if (value is null)
                continue;
            if (!string.IsNullOrEmpty(s))
            {
                var xf = int.TryParse(s, NumberStyles.Any, CultureInfo.InvariantCulture, out var i)
                    ? i
                    : -1;
                var st = styles();
                if (xf >= 0 && xf < st.Length && st[xf] != Conv.None)
                    value = ApplyStyle(value, st[xf]);
            }
            if (value.Length > 0)
                emit(sheetName, value, row, col);
        }
    }

    // <v> 或 <is> 的原文（与 MiniExcel ReadCellAndSetColumnIndex 一致：后出现的非空值覆盖前面的）。
    // 调用时 reader 停在非空 <c> 上，返回时停在 </c>，外层 Read() 继续即可；不用 ReadSubtree，大表每格分配一个子 reader 太贵
    private static string? ReadCellRaw(XmlReader reader)
    {
        string? raw = null;
        var root = reader.Depth;
        reader.Read();
        while (!reader.EOF && !(reader.NodeType == XmlNodeType.EndElement && reader.Depth == root))
        {
            if (reader.NodeType != XmlNodeType.Element || reader.Depth != root + 1)
            {
                reader.Read();
                continue;
            }
            var t =
                reader.LocalName == "v" ? reader.ReadElementContentAsString()
                : reader.LocalName == "is" ? ReadStringItem(reader)
                : null;
            if (t is null)
                reader.Skip();
            else if (t.Length > 0)
                raw = t;
        }
        return raw;
    }

    private static string? Convert(string raw, string? type, Func<List<string>> shared)
    {
        var inv = CultureInfo.InvariantCulture;
        switch (type)
        {
            case "s":
                var list = shared();
                return
                    int.TryParse(raw, NumberStyles.Any, inv, out var idx)
                    && idx >= 0
                    && idx < list.Count
                    ? list[idx]
                    : null;
            case "inlineStr":
            case "str":
                var text = Decode(raw);
                return text.StartsWith("@@@fileid@@@,", StringComparison.Ordinal)
                    ? typeof(byte[]).ToString()
                    : text;
            case "b":
                return (raw == "1").ToString();
            case "d":
                return DateTime.TryParseExact(
                    raw,
                    "yyyy-MM-dd",
                    inv,
                    DateTimeStyles.AllowLeadingWhite | DateTimeStyles.AllowTrailingWhite,
                    out var d
                )
                    ? d.ToString()
                    : raw;
            case "e":
                return raw;
            default:
                return IsPlainInteger(raw) ? raw
                    : double.TryParse(raw, NumberStyles.Any, inv, out var n) ? n.ToString()
                    : raw;
        }
    }

    // 15 位以内无前导零的整数经 double 往返原样不变，省掉解析+格式化（大表绝大多数格是这种）
    private static bool IsPlainInteger(string raw)
    {
        var start = raw[0] == '-' ? 1 : 0;
        var len = raw.Length - start;
        if (len is < 1 or > 15 || (raw[start] == '0' && len > 1) || raw == "-0")
            return false;
        for (var i = start; i < raw.Length; i++)
            if (!char.IsAsciiDigit(raw[i]))
                return false;
        return true;
    }

    // ExcelOpenXmlStyles.ConvertValueByStyleFormat：对 value.ToString() 按当前区域 double.TryParse
    private static string ApplyStyle(string value, Conv conv)
    {
        if (!double.TryParse(value, out var d))
            return value;
        if (conv == Conv.Time)
            return TimeSpan.FromDays(d).ToString();
        return d > -657435.0 && d < 2958466.0 ? DateTime.FromOADate(d).ToString() : value;
    }

    private static string Decode(string s) =>
        string.IsNullOrEmpty(s)
            ? string.Empty
            : XmlConvert.DecodeName(UpperXEscape.Replace(s, "_x005F_$1_"));

    // StringHelper.ReadStringItem：直接子 <t>，以及直接子 <r> 下的 <t>；其它（rPh 注音等）跳过。
    // 调用时 reader 停在 <si>/<is> 上，返回时已越过整个元素
    private static string ReadStringItem(XmlReader reader)
    {
        var sb = new StringBuilder();
        using (var sub = reader.ReadSubtree())
        {
            sub.Read();
            var root = sub.Depth;
            var inRun = false;
            while (!sub.EOF)
            {
                if (sub.NodeType == XmlNodeType.EndElement && sub.Depth == root + 1)
                    inRun = false;
                if (sub.NodeType != XmlNodeType.Element)
                {
                    sub.Read();
                    continue;
                }
                var level = sub.Depth - root;
                if (sub.LocalName == "t" && (level == 1 || (level == 2 && inRun)))
                {
                    // ReadElementContentAsString 会越过 </t>，空元素 <t/> 也能前进
                    sb.Append(sub.ReadElementContentAsString());
                    continue;
                }
                if (level == 1 && sub.LocalName == "r" && !sub.IsEmptyElement)
                {
                    inRun = true;
                    sub.Read();
                    continue;
                }
                if (level >= 1)
                {
                    sub.Skip();
                    continue;
                }
                sub.Read();
            }
        }
        reader.Skip();
        return sb.ToString();
    }

    private static List<string> LoadSharedStrings(ZipArchive zip)
    {
        var list = new List<string>();
        var entry = zip.GetEntry("xl/sharedStrings.xml");
        if (entry is null)
            return list;
        using var reader = XmlReader.Create(entry.Open());
        while (!reader.EOF)
        {
            if (reader is { NodeType: XmlNodeType.Element, LocalName: "si" })
            {
                // 解码一次存起来：大表同一字符串被成千上万格引用，逐格跑正则是热点
                list.Add(Decode(ReadStringItem(reader)));
                continue;
            }
            reader.Read();
        }
        return list;
    }

    // cellXfs 下标 → 要不要把数字转成日期/时间；判定表照抄 MiniExcel（内置 17 号是 TimeSpan 非可空，实际不转换）
    private static Conv[] LoadStyles(ZipArchive zip)
    {
        var entry = zip.GetEntry("xl/styles.xml");
        if (entry is null)
            return [];
        var xfIds = new List<int>();
        var custom = new Dictionary<int, Conv>();
        using (var reader = XmlReader.Create(entry.Open()))
        {
            var section = "";
            while (reader.Read())
            {
                if (reader.NodeType != XmlNodeType.Element)
                    continue;
                if (reader.LocalName is "cellXfs" or "cellStyleXfs" or "numFmts" or "dxfs")
                {
                    section = reader.LocalName;
                    continue;
                }
                if (section == "cellXfs" && reader.LocalName == "xf" && reader.Depth == 2)
                {
                    int.TryParse(reader.GetAttribute("numFmtId"), out var id);
                    xfIds.Add(id);
                }
                else if (section == "numFmts" && reader.LocalName == "numFmt")
                {
                    int.TryParse(reader.GetAttribute("numFmtId"), out var id);
                    var code = reader.GetAttribute("formatCode");
                    custom.TryAdd(
                        id,
                        DateTimeHelper.IsDateTimeFormat(code) ? Conv.Date : Conv.None
                    );
                }
            }
        }
        return xfIds
            .Select(id =>
                id switch
                {
                    14 or 15 or 16 or 22 or 58 => Conv.Date,
                    18 or 19 or 20 or 21 or 45 or 46 or 47 => Conv.Time,
                    _ when BuiltInIds.Contains(id) => Conv.None,
                    _ => custom.GetValueOrDefault(id, Conv.None),
                }
            )
            .ToArray();
    }

    private static readonly HashSet<int> BuiltInIds =
    [
        0,
        1,
        2,
        3,
        4,
        5,
        6,
        7,
        8,
        9,
        10,
        11,
        12,
        13,
        17,
        37,
        38,
        39,
        40,
        41,
        42,
        43,
        44,
        48,
        49,
    ];

    // workbook.xml 里 <sheet name=...> 的顺序，与 MiniExcel.GetSheetNames 一致
    private static List<string> SheetNames(ZipArchive zip)
    {
        var names = new List<string>();
        var entry =
            zip.GetEntry("xl/workbook.xml") ?? throw new NotSupportedException("无 workbook.xml");
        using var reader = XmlReader.Create(entry.Open());
        while (reader.Read())
            if (reader is { NodeType: XmlNodeType.Element, LocalName: "sheet" })
                names.Add(reader.GetAttribute("name") ?? "");
        return names;
    }

    private static (int Col, int Row) ParseRef(string cellRef)
    {
        var i = 0;
        var col = 0;
        for (; i < cellRef.Length && char.IsAsciiLetter(cellRef[i]); i++)
            col = col * 26 + (char.ToUpperInvariant(cellRef[i]) - 'A' + 1);
        if (i == 0 || i == cellRef.Length)
            throw new NotSupportedException($"无法解析引用 {cellRef}");
        return (col, int.Parse(cellRef.AsSpan(i), CultureInfo.InvariantCulture));
    }
}
