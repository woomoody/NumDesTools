using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;

namespace NumDesTools.Xlsx;

/// 手术式写回不支持的结构，调用方应回退到 EPPlus 全量保存。
internal sealed class SurgicalWriteUnsupportedException(string reason) : Exception(reason);

/// 单元格新值：数字写成数值格并套上对应数字格式，其它按字符串写（inlineStr，不动 sharedStrings）。
internal readonly record struct CellWrite(int Row, int Col, string? Value);

/// <summary>
/// 大表少量改动的写回：只重写被改的 sheet XML，其余 zip entry 解压后原样再压回。
/// EPPlus 保存要把整本工作簿建成对象图再全量生成（Item.xlsx 打开+保存约 15s），这里只做字节级拼接。
/// <para>
/// 第一阶段只支持两类改动：覆盖已有行里的格子、在表尾追加新行。中间插行/删行会让后续行号、
/// 公式引用、合并区域全部平移，EPPlus 做得对、这里不复刻——调用方检测到这类操作就别走这条路。
/// </para>
/// </summary>
internal static class SurgicalXlsxWriter
{
    private const string MainNs = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    // 与 CellValueNormalizer 一致：整数用 "0"，小数用 "0.##############"
    private const string IntFormat = "0";
    private const string DoubleFormat = "0.##############";

    private static readonly Regex RowStart = new(
        @"<row\b[^>]*?\br=""(\d+)""[^>]*?(/>|>)",
        RegexOptions.Compiled
    );
    private static readonly Regex CellElement = new(
        @"<c\b[^>]*?\br=""([A-Z]+)(\d+)""[^>]*?(?:/>|>.*?</c>)",
        RegexOptions.Compiled | RegexOptions.Singleline
    );
    private static readonly Regex StyleAttr = new(@"\bs=""(\d+)""", RegexOptions.Compiled);

    // 行样式只在 customFormat="1" 时生效（EPPlus/Excel 都这么解释）
    private static readonly Regex RowStyleAttr = new(
        @"^(?=[^>]*\bcustomFormat=""(?:1|true)"")[^>]*\bs=""(\d+)""",
        RegexOptions.Compiled
    );
    private static readonly Regex ColElement = new(@"<col\b[^>]*/?>", RegexOptions.Compiled);
    private static readonly Regex CondFormat = new(
        @"<conditionalFormatting\b.*?</conditionalFormatting>",
        RegexOptions.Compiled | RegexOptions.Singleline
    );

    /// <param name="writes">每个 sheet 的格子写入（1-based 行列）。行已存在就改格子，不存在就按行号新建，
    /// 不移动任何已有行——所以只能表达"覆盖 + 在空位新增"，插行/删行必须走 EPPlus。</param>
    /// <param name="removeConditionalFormats">顺带删掉被写 sheet 的全部条件格式（大表手改卡顿的主因）</param>
    /// <returns>删掉的条件格式块数</returns>
    public static int Write(
        string xlsxPath,
        IReadOnlyDictionary<string, IReadOnlyList<CellWrite>> writes,
        bool removeConditionalFormats = false
    )
    {
        var tmp = xlsxPath + ".surgical.tmp";
        var removedCf = 0;
        try
        {
            using (var src = ZipFile.OpenRead(xlsxPath))
            {
                var stylesEntry = src.GetEntry(StylesPatch.Path)
                    ?? throw new SurgicalWriteUnsupportedException("缺少 styles.xml");
                using (var validationStream = stylesEntry.Open())
                    ValidatePartForSurgicalWrite(validationStream);
                var styles = StylesPatch.Load(src);
                var sheetParts = writes.ToDictionary(
                    kv => ResolveWritableSheetPath(src, kv.Key),
                    kv => kv.Value
                );
                var patchedParts = new HashSet<string>(StringComparer.Ordinal);

                // sheet 边读边改边写，不整体进内存（Item.xlsx sheet 解压 245MB，整串拼接在 Excel 进程里 OOM）。
                // 新数字格式会往 styles 追加 xf，所以 styles.xml 排到最后写
                using var fs = new FileStream(tmp, FileMode.Create, FileAccess.Write);
                using var dst = new ZipArchive(fs, ZipArchiveMode.Create);
                foreach (var e in src.Entries.OrderBy(e => e.FullName == StylesPatch.Path))
                {
                    var ne = dst.CreateEntry(e.FullName, CompressionLevel.Optimal);
                    ne.LastWriteTime = e.LastWriteTime;
                    using var o = ne.Open();
                    using var i = e.Open();
                    if (sheetParts.TryGetValue(e.FullName, out var sheetWrites))
                    {
                        if (!patchedParts.Add(e.FullName))
                            throw new SurgicalWriteUnsupportedException($"重复工作表部件 {e.FullName}");
                        using (var validationStream = e.Open())
                            ValidatePartForSurgicalWrite(validationStream);
                        removedCf += StreamPatchSheet(
                            i,
                            o,
                            sheetWrites,
                            styles,
                            removeConditionalFormats
                        );
                    }
                    else if (e.FullName == StylesPatch.Path && styles.Dirty)
                        WriteUtf8(o, styles.Render());
                    else
                        i.CopyTo(o);
                }
                if (patchedParts.Count != sheetParts.Count)
                    throw new SurgicalWriteUnsupportedException("部分工作表部件未写入");
            }
            File.Move(tmp, xlsxPath, overwrite: true);
            return removedCf;
        }
        finally
        {
            if (File.Exists(tmp))
                File.Delete(tmp);
        }
    }

    // The patcher matches literal unprefixed tags and double-quoted attributes. XML that
    // the reader understands is not automatically safe for that string-based patcher.
    private static void ValidatePartForSurgicalWrite(Stream input)
    {
        using var reader = XmlReader.Create(input, new XmlReaderSettings
        {
            DtdProcessing = DtdProcessing.Prohibit,
            XmlResolver = null,
            IgnoreComments = true,
            IgnoreWhitespace = true,
            CloseInput = false,
        });
        while (reader.Read())
        {
            if (reader.NodeType != XmlNodeType.Element)
                continue;
            if (reader.Prefix.Length != 0 || reader.NamespaceURI != MainNs)
                throw new SurgicalWriteUnsupportedException($"工作表含不支持的 XML 元素 {reader.Name}");
            if (!reader.HasAttributes)
                continue;
            while (reader.MoveToNextAttribute())
            {
                if (reader.QuoteChar != '"')
                    throw new SurgicalWriteUnsupportedException($"工作表含不支持的单引号属性 {reader.Name}");
            }
            reader.MoveToElement();
        }
    }

    /// <summary>
    /// 流式版 <see cref="PatchSheet"/>，输出逐字节相同：头部（sheetData 之前）与尾部（之后，条件格式等）
    /// 都只有几十 KB，整体读；中间行区按块扫，只把当前行留在内存，不改的行原样透传。
    /// </summary>
    internal static int StreamPatchSheet(
        Stream input,
        Stream output,
        IReadOnlyList<CellWrite> writes,
        StylesPatch styles,
        bool removeConditionalFormats
    )
    {
        var byRow = writes
            .GroupBy(w => w.Row)
            .ToDictionary(
                g => g.Key,
                g => g.GroupBy(w => w.Col).Select(c => c.Last()).OrderBy(w => w.Col).ToList()
            );
        var pending = new SortedSet<int>(byRow.Keys);
        var maxRow = byRow.Count == 0 ? 0 : byRow.Keys.Max();
        var maxCol = writes.Count == 0 ? 0 : writes.Max(w => w.Col);

        // 流归调用方所有，这里不关
        using var reader = new StreamReader(input, Encoding.UTF8, true, 1 << 16, leaveOpen: true);
        using var writer = new StreamWriter(
            output,
            new UTF8Encoding(false),
            1 << 16,
            leaveOpen: true
        );
        var scan = new ChunkScanner(reader);

        var head =
            scan.ReadThrough("<sheetData")
            ?? throw new SurgicalWriteUnsupportedException("sheetData 缺失");
        head +=
            scan.ReadThrough(">")
            ?? throw new SurgicalWriteUnsupportedException("sheetData 未闭合");
        if (head.EndsWith("/>", StringComparison.Ordinal))
            throw new SurgicalWriteUnsupportedException("sheetData 为空元素");
        var colStyles = ColumnStyles(head);
        writer.Write(UpdateDimension(head, maxRow, maxCol));

        var lastRowNum = 0;
        var fresh = new StringBuilder();
        while (true)
        {
            // 下一个 <row 或 </sheetData>，其前的内容原样写出
            var (before, token) = scan.ReadUntilAny("<row", "</sheetData>");
            if (token is null)
                throw new SurgicalWriteUnsupportedException("sheetData 未闭合");
            writer.Write(before);
            if (token == "</sheetData>")
                break;

            var openTag =
                "<row"
                + (
                    scan.ReadThrough(">")
                    ?? throw new SurgicalWriteUnsupportedException("行标签未闭合")
                );
            var open = RowStart.Match(openTag);
            if (!open.Success || open.Index != 0)
            {
                // A real row with an unfamiliar address must never be mistaken for an
                // absent row: doing so can append a duplicate and silently corrupt data.
                if (Regex.IsMatch(openTag, @"^<row(?=[\s/>])"))
                    throw new SurgicalWriteUnsupportedException("行标签或行号格式不受支持");
                // "<rowBreaks" 之类不是行，原样透传
                writer.Write(openTag);
                continue;
            }
            var rowXml =
                open.Groups[2].Value == "/>"
                    ? openTag
                    : openTag
                        + (
                            scan.ReadThrough("</row>")
                            ?? throw new SurgicalWriteUnsupportedException("行未闭合")
                        );

            var rowNum = int.Parse(open.Groups[1].Value, CultureInfo.InvariantCulture);
            if (rowNum <= lastRowNum)
                throw new SurgicalWriteUnsupportedException($"行号乱序 {rowNum}");
            lastRowNum = rowNum;

            fresh.Clear();
            while (pending.Count > 0 && pending.Min < rowNum)
                EmitNewRow(fresh, pending.Min, byRow[pending.Min], colStyles, styles, pending);
            writer.Write(fresh);

            if (pending.Remove(rowNum))
                rowXml = PatchRow(rowXml, rowNum, byRow[rowNum], styles, colStyles);
            writer.Write(rowXml);
        }

        fresh.Clear();
        while (pending.Count > 0)
            EmitNewRow(fresh, pending.Min, byRow[pending.Min], colStyles, styles, pending);
        writer.Write(fresh);

        var tail = "</sheetData>" + scan.ReadToEnd();
        var removedCf = 0;
        if (removeConditionalFormats)
        {
            if (tail.Contains("<x14:conditionalFormatting", StringComparison.Ordinal))
                throw new SurgicalWriteUnsupportedException("含扩展条件格式(x14)，交给 EPPlus");
            removedCf = CondFormat.Matches(tail).Count;
            tail = CondFormat.Replace(tail, "");
        }
        writer.Write(tail);
        return removedCf;
    }

    /// 在字符流上找 token 的小工具：内部只保留未消费的一段缓冲（通常一行那么长）
    private sealed class ChunkScanner(TextReader reader)
    {
        private readonly char[] _chunk = new char[1 << 16];
        private string _buf = "";
        private int _pos;
        private bool _eof;

        private bool Fill()
        {
            if (_eof)
                return false;
            var n = reader.Read(_chunk, 0, _chunk.Length);
            if (n <= 0)
            {
                _eof = true;
                return false;
            }
            // 只保留未消费部分再拼新块，缓冲始终只有一两块大
            _buf = string.Concat(_buf.AsSpan(_pos), _chunk.AsSpan(0, n));
            _pos = 0;
            return true;
        }

        /// 读到 token 为止（含 token）并返回；流结束仍没找到返回 null
        public string? ReadThrough(string token)
        {
            while (true)
            {
                var idx = _buf.IndexOf(token, _pos, StringComparison.Ordinal);
                if (idx >= 0)
                {
                    var result = _buf[_pos..(idx + token.Length)];
                    _pos = idx + token.Length;
                    return result;
                }
                if (!Fill())
                    return null;
            }
        }

        /// 读到任一 token 出现之前（不含 token，并消费掉 token）；返回 (之前的文本, 命中的 token)
        public (string Before, string? Token) ReadUntilAny(string a, string b)
        {
            var sb = new StringBuilder();
            while (true)
            {
                var ia = _buf.IndexOf(a, _pos, StringComparison.Ordinal);
                var ib = _buf.IndexOf(b, _pos, StringComparison.Ordinal);
                var hit =
                    ia < 0 ? ib
                    : ib < 0 ? ia
                    : Math.Min(ia, ib);
                if (hit >= 0)
                {
                    var token = hit == ia && (ib < 0 || ia <= ib) ? a : b;
                    sb.Append(_buf, _pos, hit - _pos);
                    _pos = hit + token.Length;
                    return (sb.ToString(), token);
                }
                // 保留尾部可能被切开的半个 token
                var keep = Math.Max(a.Length, b.Length) - 1;
                var flush = Math.Max(_pos, _buf.Length - keep);
                sb.Append(_buf, _pos, flush - _pos);
                _pos = flush;
                if (!Fill())
                {
                    sb.Append(_buf, _pos, _buf.Length - _pos);
                    _pos = _buf.Length;
                    return (sb.ToString(), null);
                }
            }
        }

        public string ReadToEnd()
        {
            var rest = _buf[_pos..] + reader.ReadToEnd();
            _buf = "";
            _pos = 0;
            _eof = true;
            return rest;
        }
    }

    internal static string PatchSheet(
        string xml,
        IReadOnlyList<CellWrite> writes,
        StylesPatch styles,
        bool removeConditionalFormats,
        out int removedCf
    )
    {
        var dataStart = xml.IndexOf("<sheetData", StringComparison.Ordinal);
        var dataEnd = xml.LastIndexOf("</sheetData>", StringComparison.Ordinal);
        if (dataStart < 0 || dataEnd < 0)
            throw new SurgicalWriteUnsupportedException("sheetData 缺失或为空元素");
        var bodyStart = xml.IndexOf('>', dataStart) + 1;

        var head = xml[..bodyStart];
        var body = xml[bodyStart..dataEnd];
        var tail = xml[dataEnd..];

        // 同一格多次写入以最后一次为准（LTE 导出里多个模版条目可能写同一格）
        var byRow = writes
            .GroupBy(w => w.Row)
            .ToDictionary(
                g => g.Key,
                g => g.GroupBy(w => w.Col).Select(c => c.Last()).OrderBy(w => w.Col).ToList()
            );
        var pending = new SortedSet<int>(byRow.Keys);
        var colStyles = ColumnStyles(head);
        var lastRowNum = 0;

        // 按行切：要改的行做格子级替换，不存在的行按行号插到正确位置，其余行原样拼回
        var sb = new StringBuilder(body.Length + writes.Count * 64);
        var pos = 0;
        foreach (Match m in RowStart.Matches(body))
        {
            var rowNum = int.Parse(m.Groups[1].Value, CultureInfo.InvariantCulture);
            if (rowNum <= lastRowNum)
                throw new SurgicalWriteUnsupportedException($"行号乱序 {rowNum}");
            lastRowNum = rowNum;

            var rowEnd =
                m.Groups[2].Value == "/>"
                    ? m.Index + m.Length
                    : body.IndexOf("</row>", m.Index, StringComparison.Ordinal) + "</row>".Length;
            if (rowEnd < m.Index)
                throw new SurgicalWriteUnsupportedException($"行 {rowNum} 未闭合");

            sb.Append(body, pos, m.Index - pos);
            while (pending.Count > 0 && pending.Min < rowNum)
                EmitNewRow(sb, pending.Min, byRow[pending.Min], colStyles, styles, pending);

            var rowXml = body[m.Index..rowEnd];
            if (pending.Remove(rowNum))
                rowXml = PatchRow(rowXml, rowNum, byRow[rowNum], styles, colStyles);
            sb.Append(rowXml);
            pos = rowEnd;
        }
        sb.Append(body, pos, body.Length - pos);
        while (pending.Count > 0)
            EmitNewRow(sb, pending.Min, byRow[pending.Min], colStyles, styles, pending);

        var maxRow = byRow.Count == 0 ? 0 : byRow.Keys.Max();
        var maxCol = writes.Count == 0 ? 0 : writes.Max(w => w.Col);
        head = UpdateDimension(head, maxRow, maxCol);

        removedCf = 0;
        if (removeConditionalFormats)
        {
            if (tail.Contains("<x14:conditionalFormatting", StringComparison.Ordinal))
                throw new SurgicalWriteUnsupportedException("含扩展条件格式(x14)，交给 EPPlus");
            removedCf = CondFormat.Matches(tail).Count;
            tail = CondFormat.Replace(tail, "");
        }
        return string.Concat(head, sb.ToString(), tail);
    }

    // 新行没有行样式，格子的底样式取列样式（与 EPPlus GetStyleId 的回退顺序一致）
    private static void EmitNewRow(
        StringBuilder sb,
        int rowNum,
        List<CellWrite> cells,
        IReadOnlyDictionary<int, string> colStyles,
        StylesPatch styles,
        SortedSet<int> pending
    )
    {
        pending.Remove(rowNum);
        sb.Append("<row r=\"").Append(rowNum).Append("\">");
        foreach (var w in cells)
        {
            if (string.IsNullOrEmpty(w.Value))
                continue;
            colStyles.TryGetValue(w.Col, out var baseStyle);
            sb.Append(BuildCell(ColName(w.Col) + rowNum, w.Value, baseStyle, styles));
        }
        sb.Append("</row>");
    }

    private static string PatchRow(
        string rowXml,
        int rowNum,
        List<CellWrite> writes,
        StylesPatch styles,
        IReadOnlyDictionary<int, string> colStyles
    )
    {
        var want = writes.ToDictionary(w => w.Col, w => w.Value);
        var done = new HashSet<int>();
        var patched = CellElement.Replace(
            rowXml,
            m =>
            {
                var col = ColIndex(m.Groups[1].Value);
                if (!want.TryGetValue(col, out var value))
                    return m.Value;
                done.Add(col);
                var style = StyleAttr.Match(m.Value) is { Success: true } s
                    ? s.Groups[1].Value
                    : null;
                return BuildCell(m.Groups[1].Value + rowNum, value, style, styles);
            }
        );

        var absent = want.Keys.Where(c => !done.Contains(c)).OrderBy(c => c).ToList();
        if (absent.Count == 0)
            return patched;

        // 行里本来没有的格子：整行按列序重排（行内只有 <c>，其余子元素如 extLst 不支持）
        var open = RowStart.Match(patched);
        var inner =
            open.Groups[2].Value == "/>"
                ? ""
                : patched[open.Length..patched.LastIndexOf("</row>", StringComparison.Ordinal)];
        var cells = CellElement
            .Matches(inner)
            .Select(m => (Col: ColIndex(m.Groups[1].Value), m.Value))
            .ToList();
        if (cells.Sum(c => c.Value.Length) != inner.Length)
            throw new SurgicalWriteUnsupportedException($"行 {rowNum} 含非单元格子元素");
        var rowStyle = RowStyleAttr.Match(open.Value) is { Success: true } rs
            ? rs.Groups[1].Value
            : null;
        foreach (var col in absent)
        {
            var baseStyle = rowStyle ?? (colStyles.TryGetValue(col, out var cs) ? cs : null);
            cells.Add((col, BuildCell(ColName(col) + rowNum, want[col], baseStyle, styles)));
        }
        cells.Sort((a, b) => a.Col.CompareTo(b.Col));
        var openTag = open.Groups[2].Value == "/>" ? open.Value[..^2].TrimEnd() + ">" : open.Value;
        return openTag + string.Concat(cells.Select(c => c.Value)) + "</row>";
    }

    private static string BuildCell(
        string cellRef,
        string? value,
        string? baseStyle,
        StylesPatch styles
    )
    {
        if (string.IsNullOrEmpty(value))
            return baseStyle is null
                ? $"<c r=\"{cellRef}\"/>"
                : $"<c r=\"{cellRef}\" s=\"{baseStyle}\"/>";

        switch (CellValueNormalizer.Normalize(value))
        {
            case long l:
                return NumberCell(
                    cellRef,
                    l.ToString(CultureInfo.InvariantCulture),
                    styles.WithFormat(baseStyle, IntFormat)
                );
            case double d:
                return NumberCell(
                    cellRef,
                    d.ToString("R", CultureInfo.InvariantCulture),
                    styles.WithFormat(baseStyle, DoubleFormat)
                );
            default:
                // XML 1.0 不允许的控制字符 EPPlus 会转成 _xHHHH_，这里不复刻，交给 EPPlus
                if (value.Any(ch => ch < 0x20 && ch is not ('\t' or '\n' or '\r')))
                    throw new SurgicalWriteUnsupportedException("值含控制字符");
                var s = baseStyle is null ? "" : $" s=\"{baseStyle}\"";
                return $"<c r=\"{cellRef}\"{s} t=\"inlineStr\"><is><t xml:space=\"preserve\">{Escape(value)}</t></is></c>";
        }
    }

    private static string NumberCell(string cellRef, string v, int style) =>
        $"<c r=\"{cellRef}\" s=\"{style}\"><v>{v}</v></c>";

    private static Dictionary<int, string> ColumnStyles(string head)
    {
        var result = new Dictionary<int, string>();
        foreach (Match m in ColElement.Matches(head))
        {
            var min = Regex.Match(m.Value, @"\bmin=""(\d+)""");
            var max = Regex.Match(m.Value, @"\bmax=""(\d+)""");
            var style = Regex.Match(m.Value, @"\bstyle=""(\d+)""");
            if (!min.Success || !max.Success || !style.Success)
                continue;
            var hi = Math.Min(int.Parse(max.Groups[1].Value, CultureInfo.InvariantCulture), 16384);
            for (var c = int.Parse(min.Groups[1].Value, CultureInfo.InvariantCulture); c <= hi; c++)
                result[c] = style.Groups[1].Value;
        }
        return result;
    }

    private static string UpdateDimension(string head, int lastRow, int maxCol)
    {
        var m = Regex.Match(head, @"<dimension ref=""([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?""");
        if (!m.Success)
            return head;
        var endCol = m.Groups[3].Success
            ? ColIndex(m.Groups[3].Value)
            : ColIndex(m.Groups[1].Value);
        var endRow = m.Groups[4].Success
            ? int.Parse(m.Groups[4].Value, CultureInfo.InvariantCulture)
            : int.Parse(m.Groups[2].Value, CultureInfo.InvariantCulture);
        endCol = Math.Max(endCol, maxCol);
        endRow = Math.Max(endRow, lastRow);
        var repl =
            $"<dimension ref=\"{m.Groups[1].Value}{m.Groups[2].Value}:{ColName(endCol)}{endRow}\"";
        return head[..m.Index] + repl + head[(m.Index + m.Length)..];
    }

    // The XML patcher still requires the old workbook tag spelling. Do not expand the
    // write fast path merely because the read-side locator accepts more XML variants.
    private static string ResolveWritableSheetPath(ZipArchive zip, string sheetName)
    {
        var workbook = ReadEntry(zip, "xl/workbook.xml");
        var sheet = Regex.Match(workbook,
            $@"<sheet\b[^>]*\bname=""{Regex.Escape(EscapeAttr(sheetName))}""[^>]*>");
        var rid = Regex.Match(sheet.Value, @"\br:id=""([^""]+)""").Groups[1].Value;
        var rels = ReadEntry(zip, "xl/_rels/workbook.xml.rels");
        var rel = Regex.Match(rels, $@"<Relationship\b[^>]*\bId=""{Regex.Escape(rid)}""[^>]*>");
        var target = Regex.Match(rel.Value, @"\bTarget=""([^""]+)""").Groups[1].Value;
        if (!sheet.Success || rid.Length == 0 || target.Length == 0)
            throw new SurgicalWriteUnsupportedException($"sheet {sheetName} 使用手术式写入不支持的格式");
        var legacyPath = target.StartsWith('/') ? target.TrimStart('/') : "xl/" + target;
        var path = ResolveSheetPath(zip, sheetName);
        if (!string.Equals(path, legacyPath, StringComparison.Ordinal))
            throw new SurgicalWriteUnsupportedException($"sheet {sheetName} 关系不适用于手术式写入");
        return path;
    }

    internal static string ResolveSheetPath(ZipArchive zip, string sheetName)
    {
        const string officeRelationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        const string packageRelationships = "http://schemas.openxmlformats.org/package/2006/relationships";
        XNamespace main = MainNs;
        XNamespace office = officeRelationships;
        XNamespace package = packageRelationships;

        var workbook = XDocument.Parse(ReadEntry(zip, "xl/workbook.xml"));
        var matches = workbook.Root?.Element(main + "sheets")?.Elements(main + "sheet")
            .Where(s => (string?)s.Attribute("name") == sheetName).ToList() ?? [];
        if (matches.Count != 1)
            throw new SurgicalWriteUnsupportedException($"找不到或无法唯一确定 sheet {sheetName}");

        var rid = (string?)matches[0].Attribute(office + "id");
        var rels = XDocument.Parse(ReadEntry(zip, "xl/_rels/workbook.xml.rels"));
        var relationships = rels.Root?.Elements(package + "Relationship")
            .Where(r => (string?)r.Attribute("Id") == rid).ToList() ?? [];
        if (string.IsNullOrEmpty(rid) || relationships.Count != 1)
            throw new SurgicalWriteUnsupportedException($"sheet {sheetName} 关系缺失或不唯一");

        var rel = relationships[0];
        var target = (string?)rel.Attribute("Target");
        if (string.IsNullOrEmpty(target)
            || (string?)rel.Attribute("Type") != officeRelationships + "/worksheet"
            || string.Equals((string?)rel.Attribute("TargetMode"), "External", StringComparison.OrdinalIgnoreCase)
            || !Uri.TryCreate(new Uri("http://xlsx.invalid/xl/workbook.xml"), target, out var uri)
            || uri.Host != "xlsx.invalid" || uri.Scheme != "http"
            || !string.IsNullOrEmpty(uri.Query) || !string.IsNullOrEmpty(uri.Fragment))
            throw new SurgicalWriteUnsupportedException($"sheet {sheetName} 关系目标不受支持");

        var path = uri.GetComponents(UriComponents.Path, UriFormat.UriEscaped);
        if (zip.Entries.Count(e => e.FullName == path) != 1)
            throw new SurgicalWriteUnsupportedException($"sheet {sheetName} 部件缺失或不唯一: {path}");
        return path;
    }

    internal static string ReadEntry(ZipArchive zip, string path)
    {
        var e =
            zip.GetEntry(path) ?? throw new SurgicalWriteUnsupportedException($"缺少部件 {path}");
        using var r = new StreamReader(
            e.Open(),
            Encoding.UTF8,
            detectEncodingFromByteOrderMarks: true
        );
        return r.ReadToEnd();
    }

    private static void WriteUtf8(Stream s, string text)
    {
        using var w = new StreamWriter(s, new UTF8Encoding(false));
        w.Write(text);
    }

    internal static int ColIndex(string letters)
    {
        var n = 0;
        foreach (var ch in letters)
            n = n * 26 + (ch - 'A' + 1);
        return n;
    }

    internal static string ColName(int col)
    {
        var sb = new StringBuilder();
        for (; col > 0; col = (col - 1) / 26)
            sb.Insert(0, (char)('A' + (col - 1) % 26));
        return sb.ToString();
    }

    private static string Escape(string v) =>
        v.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;");

    private static string EscapeAttr(string v) => Escape(v).Replace("\"", "&quot;");

    /// styles.xml 里给"原样式 + 指定数字格式"找/建 cellXfs 条目，只在需要新建时才重写 styles.xml。
    internal sealed class StylesPatch
    {
        public const string Path = "xl/styles.xml";
        private readonly string _xml;
        private readonly List<string> _xfs;
        private readonly Dictionary<string, int> _numFmtIds = new(StringComparer.Ordinal);
        private readonly List<(int Id, string Code)> _newNumFmts = [];
        private readonly Dictionary<(string?, string), int> _cache = [];
        private int _nextNumFmtId = 164;

        public bool Dirty { get; private set; }

        private StylesPatch(string xml, List<string> xfs)
        {
            _xml = xml;
            _xfs = xfs;
            foreach (
                Match m in Regex.Matches(
                    xml,
                    @"<numFmt\b[^>]*\bnumFmtId=""(\d+)""[^>]*\bformatCode=""([^""]*)"""
                )
            )
            {
                var id = int.Parse(m.Groups[1].Value, CultureInfo.InvariantCulture);
                _numFmtIds.TryAdd(System.Net.WebUtility.HtmlDecode(m.Groups[2].Value), id);
                _nextNumFmtId = Math.Max(_nextNumFmtId, id + 1);
            }
            _numFmtIds.TryAdd("0", 1);
        }

        public static StylesPatch Load(ZipArchive zip)
        {
            var xml = ReadEntry(zip, Path);
            var cellXfs = Regex.Match(
                xml,
                @"<cellXfs\b[^>]*>(.*?)</cellXfs>",
                RegexOptions.Singleline
            );
            if (!cellXfs.Success)
                throw new SurgicalWriteUnsupportedException("styles 缺少 cellXfs");
            var xfs = Regex
                .Matches(
                    cellXfs.Groups[1].Value,
                    @"<xf\b[^>]*?(?:/>|>.*?</xf>)",
                    RegexOptions.Singleline
                )
                .Select(m => m.Value)
                .ToList();
            return new StylesPatch(xml, xfs);
        }

        public int WithFormat(string? baseStyle, string format)
        {
            if (_cache.TryGetValue((baseStyle, format), out var hit))
                return hit;
            var fmtId = NumFmtId(format);
            var baseIdx = baseStyle is null
                ? 0
                : int.Parse(baseStyle, CultureInfo.InvariantCulture);
            if (baseIdx >= _xfs.Count)
                throw new SurgicalWriteUnsupportedException($"样式索引越界 {baseIdx}");
            var baseXf = _xfs[baseIdx];

            var wanted = SetNumFmt(baseXf, fmtId);
            var idx = _xfs.IndexOf(wanted);
            if (idx < 0)
            {
                _xfs.Add(wanted);
                idx = _xfs.Count - 1;
                Dirty = true;
            }
            _cache[(baseStyle, format)] = idx;
            return idx;
        }

        private int NumFmtId(string format)
        {
            if (_numFmtIds.TryGetValue(format, out var id))
                return id;
            id = _nextNumFmtId++;
            _numFmtIds[format] = id;
            _newNumFmts.Add((id, format));
            Dirty = true;
            return id;
        }

        private static string SetNumFmt(string xf, int fmtId)
        {
            var s = Regex.Replace(xf, @"\bnumFmtId=""\d+""", $"numFmtId=\"{fmtId}\"");
            if (!Regex.IsMatch(s, @"\bapplyNumberFormat="""))
                s = Regex.Replace(s, @"^<xf\b", "<xf applyNumberFormat=\"1\"");
            else
                s = Regex.Replace(s, @"\bapplyNumberFormat=""\w+""", "applyNumberFormat=\"1\"");
            return s;
        }

        public string Render()
        {
            var xml = Regex.Replace(
                _xml,
                @"<cellXfs\b[^>]*>.*?</cellXfs>",
                _ => $"<cellXfs count=\"{_xfs.Count}\">{string.Concat(_xfs)}</cellXfs>",
                RegexOptions.Singleline
            );
            if (_newNumFmts.Count == 0)
                return xml;
            var add = string.Concat(
                _newNumFmts.Select(f =>
                    $"<numFmt numFmtId=\"{f.Id}\" formatCode=\"{EscapeAttr(f.Code)}\"/>"
                )
            );
            var existing = Regex.Match(
                xml,
                @"<numFmts\b[^>]*>(.*?)</numFmts>",
                RegexOptions.Singleline
            );
            if (existing.Success)
            {
                var count =
                    Regex.Matches(existing.Groups[1].Value, @"<numFmt\b").Count + _newNumFmts.Count;
                return xml[..existing.Index]
                    + $"<numFmts count=\"{count}\">{existing.Groups[1].Value}{add}</numFmts>"
                    + xml[(existing.Index + existing.Length)..];
            }
            // numFmts 必须是 styleSheet 的第一个子元素
            var open = Regex.Match(xml, @"<styleSheet\b[^>]*>");
            var at = open.Index + open.Length;
            return xml[..at]
                + $"<numFmts count=\"{_newNumFmts.Count}\">{add}</numFmts>"
                + xml[at..];
        }
    }
}
