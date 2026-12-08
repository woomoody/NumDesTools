using System.Globalization;
using System.IO;
using System.Text;
using System.Xml;

namespace NumDesTools.XlsxEditor;

/// <summary>Bounded-buffer XML rewrite; only dirty-cell indexes are retained, never a whole sheet string.</summary>
internal static class EditorSheetStreamPatch
{
    private const string MainNs = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    internal static XmlReaderSettings ReaderSettings() =>
        new()
        {
            DtdProcessing = DtdProcessing.Prohibit,
            XmlResolver = null,
            CloseInput = false,
        };

    internal static bool TryPatch(
        Stream input,
        Stream output,
        IReadOnlyList<(int Row, int Col, string? Value)> dirtyCells
    )
    {
        if (dirtyCells.Count == 0)
        {
            // Validate formula/drawing fallback without serializing or materializing unchanged cells.
            using var scan = XmlReader.Create(input, ReaderSettings());
            while (scan.Read())
                if (scan.NodeType == XmlNodeType.Element && IsUnsupported(scan))
                    return false;
            return true;
        }
        var targets = new Dictionary<string, string?>(dirtyCells.Count, StringComparer.Ordinal);
        foreach (var cell in dirtyCells)
        {
            if (cell.Row < 0 || cell.Row >= 1048576 || cell.Col < 0 || cell.Col >= 16384)
                return false;
            targets[Reference(cell.Row, cell.Col)] = cell.Value;
        }
        using var reader = XmlReader.Create(input, ReaderSettings());
        using var writer = XmlWriter.Create(
            output,
            new XmlWriterSettings
            {
                Encoding = new UTF8Encoding(false),
                CloseOutput = false,
                NewLineHandling = NewLineHandling.Entitize,
            }
        );
        var buffer = new char[4096];
        while (reader.Read())
        {
            if (reader.NodeType == XmlNodeType.Element)
            {
                if (IsUnsupported(reader))
                    return false; // Existing EPPlus fallback owns formula caches/shared formula groups/drawing relationships.
                var cellRef =
                    reader.NamespaceURI == MainNs && reader.LocalName == "c"
                        ? reader.GetAttribute("r")
                        : null;
                var replace = cellRef is not null && targets.TryGetValue(cellRef, out _);
                var isEmpty = reader.IsEmptyElement;
                writer.WriteStartElement(reader.Prefix, reader.LocalName, reader.NamespaceURI);
                if (reader.MoveToFirstAttribute())
                {
                    do
                    {
                        if (!replace || reader.LocalName != "t" || reader.NamespaceURI.Length != 0)
                            writer.WriteAttributeString(
                                reader.Prefix,
                                reader.LocalName,
                                reader.NamespaceURI,
                                reader.Value
                            );
                    } while (reader.MoveToNextAttribute());
                    reader.MoveToElement();
                }
                if (replace)
                {
                    var value = targets[cellRef!];
                    targets.Remove(cellRef!);
                    // EPPlus WriteDirtyOnly assigns string? exactly: do not coerce "0012" into a number.
                    if (value is not null)
                    {
                        writer.WriteAttributeString("t", "inlineStr");
                        writer.WriteStartElement("is", MainNs);
                        writer.WriteStartElement("t", MainNs);
                        writer.WriteAttributeString(
                            "xml",
                            "space",
                            "http://www.w3.org/XML/1998/namespace",
                            "preserve"
                        );
                        writer.WriteString(EncodeSpreadsheetText(value));
                        writer.WriteEndElement();
                        writer.WriteEndElement();
                    }
                    writer.WriteEndElement();
                    if (!isEmpty)
                    {
                        using var subtree = reader.ReadSubtree();
                        while (subtree.Read())
                            if (
                                subtree.NodeType == XmlNodeType.Element
                                && subtree.NamespaceURI == MainNs
                                && subtree.LocalName == "f"
                            )
                                return false;
                    }
                }
                else if (isEmpty)
                    writer.WriteEndElement();
                continue;
            }
            switch (reader.NodeType)
            {
                case XmlNodeType.EndElement:
                    writer.WriteFullEndElement();
                    break;
                case XmlNodeType.Text:
                case XmlNodeType.CDATA:
                    int count;
                    while ((count = reader.ReadValueChunk(buffer, 0, buffer.Length)) != 0)
                        writer.WriteChars(buffer, 0, count);
                    break;
                case XmlNodeType.Whitespace:
                case XmlNodeType.SignificantWhitespace:
                    int whitespace;
                    while ((whitespace = reader.ReadValueChunk(buffer, 0, buffer.Length)) != 0)
                        writer.WriteWhitespace(new string(buffer, 0, whitespace));
                    break;
                case XmlNodeType.Comment:
                    writer.WriteComment(reader.Value);
                    break;
                case XmlNodeType.ProcessingInstruction:
                    writer.WriteProcessingInstruction(reader.Name, reader.Value);
                    break;
            }
        }
        return targets.Count == 0;
    }

    private static bool IsUnsupported(XmlReader reader) =>
        reader.NamespaceURI == MainNs
        && reader.LocalName is "f" or "drawing" or "legacyDrawing" or "legacyDrawingHF";

    private static string EncodeSpreadsheetText(string value)
    {
        var result = new StringBuilder(value.Length);
        for (var i = 0; i < value.Length; i++)
        {
            var ch = value[i];
            if (
                ch == '_'
                && i + 6 < value.Length
                && value[i + 1] == 'x'
                && value[i + 6] == '_'
                && ushort.TryParse(
                    value.AsSpan(i + 2, 4),
                    NumberStyles.HexNumber,
                    CultureInfo.InvariantCulture,
                    out _
                )
            )
                result.Append("_x005F_"); // Escape the literal underscore; Excel must not decode the user's text.
            else if (
                (ch < 32 && ch is not '\t' and not '\n' and not '\r') || ch is '\uFFFE' or '\uFFFF'
            )
                result
                    .Append("_x")
                    .Append(((int)ch).ToString("X4", CultureInfo.InvariantCulture))
                    .Append('_');
            else
                result.Append(ch);
        }
        return result.ToString();
    }

    private static string Reference(int row, int col)
    {
        var name = string.Empty;
        do
        {
            name = (char)('A' + col % 26) + name;
            col = col / 26 - 1;
        } while (col >= 0);
        return name + (row + 1).ToString(CultureInfo.InvariantCulture);
    }
}
