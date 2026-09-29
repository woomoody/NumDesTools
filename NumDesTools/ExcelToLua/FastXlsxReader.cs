using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using NPOI.SS.Formula.Eval;
using NPOI.SS.UserModel;
using NPOI.SS.Util;

namespace NumDesTools.ExcelToLua;

/// 流式路径碰到没把握复刻 NPOI 行为的结构时抛出，调用方整表回退到 NPOI。
internal sealed class FastXlsxUnsupportedException(string reason) : Exception(reason);

/// <summary>
/// 导表专用的流式 xlsx 读取器：NPOI 把整张 sheet 建成 XmlDocument，Item.xlsx 单表打开要 20s+；
/// 这里用 XmlReader 单遍扫描，单元格取值规则逐条对齐 NPOI 2.7.4 的 XSSFCell.ToString /
/// NumericCellValue / StringCellValue（反编译核对过），保证导出结果逐字节一致。
/// 规则对不齐的结构一律抛 <see cref="FastXlsxUnsupportedException"/> 回退，宁慢勿错。
/// </summary>
internal sealed class FastXlsxWorkbook : IDisposable
{
    private const string MainNs = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private const string RelNs =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    private static readonly Regex UtfEscape = new("_x([0-9A-Fa-f]{4})_", RegexOptions.Compiled);

    private readonly ZipArchive _zip;
    private readonly Dictionary<short, string> _numberFormats = [];
    private readonly List<short> _cellXfNumFmt = [];
    private string? _sharedStringsPath;
    private List<string>? _sharedStrings;

    internal bool Date1904 { get; private set; }
    public List<FastSheet> Sheets { get; } = [];

    private FastXlsxWorkbook(string path)
    {
        var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        try
        {
            _zip = new ZipArchive(stream, ZipArchiveMode.Read);
        }
        catch (InvalidDataException)
        {
            stream.Dispose();
            throw new FastXlsxUnsupportedException("不是 zip 格式");
        }
    }

    public static FastXlsxWorkbook Open(string path)
    {
        var wb = new FastXlsxWorkbook(path);
        try
        {
            wb.Load();
            return wb;
        }
        catch
        {
            wb.Dispose();
            throw;
        }
    }

    public void Dispose() => _zip.Dispose();

    private void Load()
    {
        var rels = ReadRelationships("xl/workbook.xml");
        foreach (var (_, (type, target)) in rels)
        {
            if (type.EndsWith("/styles", StringComparison.Ordinal))
                LoadStyles(target);
            else if (type.EndsWith("/sharedStrings", StringComparison.Ordinal))
                _sharedStringsPath = target;
        }

        using var reader = OpenXml("xl/workbook.xml");
        while (reader.Read())
        {
            if (reader.NodeType != XmlNodeType.Element || reader.NamespaceURI != MainNs)
                continue;
            if (reader.LocalName == "workbookPr")
            {
                var v = reader.GetAttribute("date1904");
                Date1904 = v is "1" || string.Equals(v, "true", StringComparison.OrdinalIgnoreCase);
            }
            else if (reader.LocalName == "sheet")
            {
                var name = reader.GetAttribute("name") ?? "";
                var id = reader.GetAttribute("id", RelNs);
                if (id is null || !rels.TryGetValue(id, out var rel))
                    throw new FastXlsxUnsupportedException($"sheet {name} 找不到关系");
                if (!rel.Target.Contains("/worksheets/", StringComparison.Ordinal))
                    throw new FastXlsxUnsupportedException($"sheet {name} 不是普通工作表");
                Sheets.Add(new FastSheet(this, name, rel.Target));
            }
        }
    }

    private void LoadStyles(string path)
    {
        using var reader = OpenXml(path);
        // dxfs 里也有 numFmt/xf，NPOI 只认 numFmts 和 cellXfs 下的
        string? section = null;
        while (reader.Read())
        {
            if (reader.NamespaceURI != MainNs)
                continue;
            if (reader.NodeType == XmlNodeType.EndElement && reader.LocalName == section)
            {
                section = null;
                continue;
            }
            if (reader.NodeType != XmlNodeType.Element)
                continue;
            switch (reader.LocalName)
            {
                case "numFmts" or "cellXfs" when !reader.IsEmptyElement:
                    section = reader.LocalName;
                    break;
                case "numFmt" when section == "numFmts":
                    // NPOI 对重复 numFmtId 保留第一个
                    _numberFormats.TryAdd(
                        (short)ReadUInt(reader, "numFmtId"),
                        reader.GetAttribute("formatCode") ?? ""
                    );
                    break;
                case "xf" when section == "cellXfs":
                    _cellXfNumFmt.Add((short)ReadUInt(reader, "numFmtId"));
                    break;
            }
        }
    }

    internal string SharedString(string? v)
    {
        if (v is null)
            return "";
        _sharedStrings ??= LoadSharedStrings();
        if (!int.TryParse(v, out var idx) || idx < 0 || idx >= _sharedStrings.Count)
            throw new FastXlsxUnsupportedException($"共享字符串索引越界: {v}");
        return _sharedStrings[idx];
    }

    private List<string> LoadSharedStrings()
    {
        var list = new List<string>();
        if (_sharedStringsPath is null)
            return list;
        using var reader = OpenXml(_sharedStringsPath);
        while (reader.Read())
        {
            if (reader is { NodeType: XmlNodeType.Element, LocalName: "si" })
                list.Add(ReadRichText(reader));
        }
        return list;
    }

    /// 对齐 NPOI GetStyleAt(idx).DataFormat / GetDataFormatString；样式不存在返回 null。
    internal (short Idx, string? Format)? NumberFormat(int styleIdx)
    {
        if (styleIdx < 0 || styleIdx >= _cellXfNumFmt.Count)
            return null;
        var id = _cellXfNumFmt[styleIdx];
        return (
            id,
            _numberFormats.TryGetValue(id, out var fmt) ? fmt : BuiltinFormats.GetBuiltinFormat(id)
        );
    }

    internal XmlReader OpenXml(string path)
    {
        var entry =
            _zip.GetEntry(path) ?? throw new FastXlsxUnsupportedException($"缺少部件 {path}");
        return XmlReader.Create(
            entry.Open(),
            new XmlReaderSettings
            {
                DtdProcessing = DtdProcessing.Prohibit,
                IgnoreComments = true,
                XmlResolver = null,
            }
        );
    }

    private Dictionary<string, (string Type, string Target)> ReadRelationships(string partPath)
    {
        var dir = partPath[..(partPath.LastIndexOf('/') + 1)];
        var relsPath = $"{dir}_rels/{partPath[dir.Length..]}.rels";
        var result = new Dictionary<string, (string, string)>();
        using var reader = OpenXml(relsPath);
        while (reader.Read())
        {
            if (reader is not { NodeType: XmlNodeType.Element, LocalName: "Relationship" })
                continue;
            var id = reader.GetAttribute("Id");
            var target = reader.GetAttribute("Target");
            if (id is null || target is null)
                continue;
            var resolved = target.StartsWith('/')
                ? target.TrimStart('/')
                : Uri.UnescapeDataString(new Uri(new Uri($"http://p/{dir}"), target).AbsolutePath)
                    .TrimStart('/');
            result[id] = (reader.GetAttribute("Type") ?? "", resolved);
        }
        return result;
    }

    internal static uint ReadUInt(XmlReader reader, string attr)
    {
        var v = reader.GetAttribute(attr);
        if (v is null)
            return 0;
        return uint.TryParse(v, NumberStyles.None, CultureInfo.InvariantCulture, out var n)
            ? n
            : throw new FastXlsxUnsupportedException($"{attr}={v} 不是整数");
    }

    /// 元素全部后代文本，对齐 XmlDocument(PreserveWhitespace=false).InnerText：丢弃不重要空白节点。
    /// 调用后 reader 停在该元素的 EndElement（空元素则原地不动）。
    internal static string ReadInnerText(XmlReader reader)
    {
        if (reader.IsEmptyElement)
            return "";
        var depth = reader.Depth;
        string? single = null;
        StringBuilder? sb = null;
        while (reader.Read() && reader.Depth > depth)
        {
            if (
                reader.NodeType
                is XmlNodeType.Text
                    or XmlNodeType.CDATA
                    or XmlNodeType.SignificantWhitespace
            )
            {
                if (single is null && sb is null)
                    single = reader.Value;
                else
                {
                    sb ??= new StringBuilder(single);
                    sb.Append(reader.Value);
                }
            }
        }
        return sb?.ToString() ?? single ?? "";
    }

    /// 对齐 NPOI CT_Rst.Parse + XSSFRichTextString.String：有 &lt;r&gt; 就拼各 run 的首个 &lt;t&gt;，
    /// 否则取直属 &lt;t&gt;（多个时最后一个生效）；rPh 注音里的 &lt;t&gt; 层级更深，天然被跳过。
    internal static string ReadRichText(XmlReader reader)
    {
        if (reader.IsEmptyElement)
            return "";
        var depth = reader.Depth;
        string? plain = null;
        StringBuilder? runs = null;
        while (reader.Read() && reader.Depth > depth)
        {
            if (reader.NodeType != XmlNodeType.Element || reader.Depth != depth + 1)
                continue;
            if (reader.LocalName == "t")
            {
                plain = ReadInnerText(reader).Replace("\r", "");
            }
            else if (reader.LocalName == "r")
            {
                runs ??= new StringBuilder();
                if (reader.IsEmptyElement)
                    continue;
                var runDepth = reader.Depth;
                var gotText = false;
                while (reader.Read() && reader.Depth > runDepth)
                {
                    if (
                        !gotText
                        && reader is { NodeType: XmlNodeType.Element, LocalName: "t" }
                        && reader.Depth == runDepth + 1
                    )
                    {
                        runs.Append(ReadInnerText(reader).Replace("\r", ""));
                        gotText = true;
                    }
                }
            }
        }
        return UtfDecode(runs?.ToString() ?? plain ?? "");
    }

    internal static string UtfDecode(string value) =>
        value.Contains("_x", StringComparison.Ordinal)
            ? UtfEscape.Replace(
                value,
                m => ((char)int.Parse(m.Groups[1].Value, NumberStyles.AllowHexSpecifier)).ToString()
            )
            : value;
}

internal enum FastCellType : byte
{
    B,
    N,
    E,
    S,
    Str,
    InlineStr,
}

internal struct FastCell
{
    public int Col;
    public FastCellType Type;
    public bool IsFormula;
    public bool SharedFormula;
    public int Style;
    public string? V;
    public string? Formula;
    public string? Inline;
}

internal sealed class FastSheet(FastXlsxWorkbook wb, string name, string partPath) : ISheetView
{
    // 表头只在前几行：先单独扫到这行就停，拿来判定 sheet/字段，不必为此解析整张表
    private const int HeaderRowLimit = 8;

    private SortedList<int, FastRow>? _header;
    private SortedList<int, FastRow>? _rows;
    private HashSet<int>? _dataCols;
    private int _dataFromRow = int.MaxValue;

    public string SheetName => name;

    public int LastRowNum
    {
        get
        {
            var rows = Rows;
            return rows.Count == 0 ? 0 : rows.Keys[^1];
        }
    }

    public IRowView? GetRow(int rowNum)
    {
        var source = _rows ?? (rowNum < HeaderRowLimit ? _header ??= Parse(HeaderRowLimit) : Rows);
        return source.TryGetValue(rowNum, out var row) ? row : null;
    }

    /// 数据行只保留导出列（Item.xlsx 85 列只导一部分，其余解析了也白费）。
    /// 须在首次访问数据行前调用；行本身照常保留，LastRowNum / 空行判定不受影响。
    public void RestrictColumns(IEnumerable<int> cols, int fromRow)
    {
        if (_rows is not null)
            return;
        _dataCols = [.. cols];
        _dataFromRow = fromRow;
    }

    private SortedList<int, FastRow> Rows => _rows ??= Parse(int.MaxValue);

    private SortedList<int, FastRow> Parse(int rowLimit)
    {
        var list = new List<(int, FastRow)>();
        using var reader = wb.OpenXml(partPath);
        var lastRow = -1;
        while (reader.Read())
        {
            if (reader is not { NodeType: XmlNodeType.Element, LocalName: "row" })
                continue;

            if (reader.GetAttribute("r") is null)
                throw new FastXlsxUnsupportedException("行缺少 r");
            var rowNum = (int)FastXlsxWorkbook.ReadUInt(reader, "r") - 1;
            if (rowNum <= lastRow)
                throw new FastXlsxUnsupportedException($"行号乱序或重复: {rowNum + 1}");
            if (rowNum >= rowLimit)
                break;
            lastRow = rowNum;
            list.Add((rowNum, ReadRow(reader, rowNum >= _dataFromRow ? _dataCols : null)));
        }
        // 行号已严格递增，SortedList 按序追加是 O(1)
        var rows = new SortedList<int, FastRow>(list.Count);
        foreach (var (num, row) in list)
            rows.Add(num, row);
        return rows;
    }

    private FastRow ReadRow(XmlReader reader, HashSet<int>? keep)
    {
        var cells = new List<FastCell>();
        if (reader.IsEmptyElement)
            return new FastRow(wb, cells);
        var depth = reader.Depth;
        var lastCol = -1;
        while (reader.Read() && reader.Depth > depth)
        {
            if (reader.NodeType != XmlNodeType.Element || reader.LocalName != "c")
                continue;
            var r =
                reader.GetAttribute("r") ?? throw new FastXlsxUnsupportedException("单元格缺少 r");
            var col = ColumnIndex(r);
            if (col <= lastCol)
                throw new FastXlsxUnsupportedException("列乱序或重复");
            lastCol = col;
            if (keep is not null && !keep.Contains(col))
            {
                // 跳过的格也要查公式类型：数组公式会改变区域内其它格的类型判定
                if (!reader.IsEmptyElement)
                    SkipCell(reader);
                continue;
            }
            cells.Add(ReadCell(reader, col));
        }
        return new FastRow(wb, cells);
    }

    private static void SkipCell(XmlReader reader)
    {
        var depth = reader.Depth;
        while (reader.Read() && reader.Depth > depth)
        {
            if (
                reader is { NodeType: XmlNodeType.Element, LocalName: "f" }
                && reader.GetAttribute("t") is not (null or "normal" or "shared" or "dataTable")
            )
                throw new FastXlsxUnsupportedException("数组公式");
        }
    }

    private static FastCell ReadCell(XmlReader reader, int col)
    {
        var cell = new FastCell
        {
            Col = col,
            Style = (int)FastXlsxWorkbook.ReadUInt(reader, "s"),
            Type = reader.GetAttribute("t") switch
            {
                null or "n" => FastCellType.N,
                "b" => FastCellType.B,
                "e" => FastCellType.E,
                "s" => FastCellType.S,
                "str" => FastCellType.Str,
                "inlineStr" => FastCellType.InlineStr,
                var t => throw new FastXlsxUnsupportedException($"未知单元格类型 t={t}"),
            },
        };
        if (reader.IsEmptyElement)
            return cell;

        var depth = reader.Depth;
        while (reader.Read() && reader.Depth > depth)
        {
            if (reader.NodeType != XmlNodeType.Element || reader.Depth != depth + 1)
                continue;
            switch (reader.LocalName)
            {
                case "f":
                    var ft = reader.GetAttribute("t");
                    switch (ft)
                    {
                        case null or "normal":
                            cell.IsFormula = true;
                            break;
                        case "shared":
                            cell.IsFormula = true;
                            cell.SharedFormula = true;
                            break;
                        case "dataTable":
                            break;
                        default:
                            // 数组公式会影响区域内其它单元格的类型判定，不复刻
                            throw new FastXlsxUnsupportedException($"公式类型 t={ft}");
                    }
                    cell.Formula = FastXlsxWorkbook.ReadInnerText(reader).Replace("\r", "");
                    break;
                case "v":
                    cell.V = FastXlsxWorkbook.ReadInnerText(reader);
                    break;
                case "is":
                    cell.Inline = FastXlsxWorkbook.ReadRichText(reader);
                    break;
                default:
                    if (!reader.IsEmptyElement)
                        throw new FastXlsxUnsupportedException($"单元格子元素 {reader.LocalName}");
                    break;
            }
        }
        return cell;
    }

    private static int ColumnIndex(string reference)
    {
        var col = 0;
        var i = 0;
        for (; i < reference.Length && char.IsAsciiLetter(reference[i]); i++)
            col = col * 26 + (char.ToUpperInvariant(reference[i]) - 'A' + 1);
        if (i == 0)
            throw new FastXlsxUnsupportedException($"单元格引用 {reference}");
        return col - 1;
    }
}

internal sealed class FastRow(FastXlsxWorkbook wb, List<FastCell> cells) : IRowView
{
    public int LastCellNum => cells.Count == 0 ? -1 : cells[^1].Col + 1;

    public int CellCount => cells.Count;

    /// 对齐 NPOI XSSFCell.ToString()
    public string GetString(int col)
    {
        if (!TryGet(col, out var c))
            return "";
        if (c.IsFormula)
        {
            // 共享公式的文本要按相对偏移重写引用，不复刻
            if (c.SharedFormula)
                throw new FastXlsxUnsupportedException("表头出现共享公式");
            return c.Formula ?? "";
        }
        return c.Type switch
        {
            FastCellType.B => c.V == "1" ? "TRUE" : "FALSE",
            FastCellType.N => c.V is null ? "" : NumericToString(c),
            FastCellType.E => ErrorText(c.V),
            _ => StringValue(c),
        };
    }

    /// 对齐 ExcelReader.GetCellValue(IRow, int)：公式取缓存值，数值按 InvariantCulture。
    public string GetExportValue(int col)
    {
        if (!TryGet(col, out var c))
            return "";
        if (!c.IsFormula)
            return GetString(col);
        return c.Type switch
        {
            FastCellType.N => ParseNumber(c.V).ToString(CultureInfo.InvariantCulture),
            FastCellType.S or FastCellType.Str or FastCellType.InlineStr =>
                FastXlsxWorkbook.UtfDecode(c.V ?? ""),
            // NPOI 这里会抛类型不匹配并弹日志窗，交给回退路径原样重现
            _ => throw new FastXlsxUnsupportedException("公式缓存值为布尔/错误"),
        };
    }

    private string StringValue(FastCell c) =>
        c.Type switch
        {
            FastCellType.S => c.V is null ? "" : wb.SharedString(c.V),
            FastCellType.InlineStr => c.Inline ?? FastXlsxWorkbook.UtfDecode(c.V ?? ""),
            _ => FastXlsxWorkbook.UtfDecode(c.V ?? ""),
        };

    private string NumericToString(FastCell c)
    {
        var d = ParseNumber(c.V);
        if (
            DateUtil.IsValidExcelDate(d)
            && wb.NumberFormat(c.Style) is { } fmt
            && DateUtil.IsADateFormat(fmt.Idx, fmt.Format)
        )
        {
            DateTime date = DateUtil.GetJavaDate(d, wb.Date1904);
            return new SimpleDateFormat("dd-MMM-yyyy").Format(date, CultureInfo.CurrentCulture);
        }
        // NPOI 用 NumericCellValue.ToString()，即当前线程区域格式
        return d.ToString();
    }

    private static double ParseNumber(string? v)
    {
        if (string.IsNullOrEmpty(v))
            return 0.0;
        return double.TryParse(v, NumberStyles.Float, CultureInfo.InvariantCulture, out var d)
            ? d
            : throw new FastXlsxUnsupportedException($"数值解析失败: {v}");
    }

    private static string ErrorText(string? v)
    {
        try
        {
            return ErrorEval.GetText(v is null ? 0 : FormulaError.ForString(v).Code);
        }
        catch (ArgumentException)
        {
            throw new FastXlsxUnsupportedException($"未知错误值 {v}");
        }
    }

    private bool TryGet(int col, out FastCell cell)
    {
        int lo = 0,
            hi = cells.Count - 1;
        while (lo <= hi)
        {
            var mid = (lo + hi) >> 1;
            var mc = cells[mid].Col;
            if (mc == col)
            {
                cell = cells[mid];
                return true;
            }
            if (mc < col)
                lo = mid + 1;
            else
                hi = mid - 1;
        }
        cell = default;
        return false;
    }
}
