using OfficeOpenXml;

namespace NumDesTools.ConflictResolver;

/// <summary>
/// Resolves the row key for the standard B-key layout and helper sheets whose B column is marked as a comment.
/// </summary>
internal static class ConflictKeyColumn
{
    internal static int FindIndex(IReadOnlyList<(string letter, string name)> columns)
    {
        var keyIndex = -1;
        var idIndex = -1;

        for (var index = 0; index < columns.Count; index++)
        {
            var (letter, name) = columns[index];
            if (string.Equals(letter, "B", StringComparison.OrdinalIgnoreCase))
                keyIndex = index;
            if (IsId(name))
                idIndex = index;
        }

        if (keyIndex >= 0 && string.IsNullOrWhiteSpace(columns[keyIndex].name))
            keyIndex = -1;

        return idIndex >= 0 && (keyIndex < 0 || IsComment(columns[keyIndex].name))
            ? idIndex
            : keyIndex;
    }

    internal static int FindWorksheetColumnIndex(ExcelWorksheet sheet)
    {
        if (sheet.Dimension is not { } dimension)
            return 1;

        var idColumn = -1;
        for (var column = 1; column <= dimension.End.Column; column++)
        {
            if (IsId(sheet.Cells[2, column].Value?.ToString()))
            {
                idColumn = column;
                break;
            }
        }

        var keyHeader = dimension.End.Column >= 2 ? sheet.Cells[2, 2].Value?.ToString() : null;
        if (idColumn > 0 && (dimension.End.Column < 2 || IsComment(keyHeader)))
            return idColumn;

        return dimension.End.Column >= 2 ? 2 : 1;
    }

    private static bool IsId(string? name) =>
        string.Equals(name?.Trim(), "id", StringComparison.OrdinalIgnoreCase);

    private static bool IsComment(string? name) =>
        string.IsNullOrWhiteSpace(name)
        || name.TrimStart().StartsWith("#", StringComparison.Ordinal);
}
