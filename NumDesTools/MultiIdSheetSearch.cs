namespace NumDesTools;

/// <summary>Icon lookup's managed I/O seam; the caller owns the reader/configuration.</summary>
internal static class MultiIdSheetSearch
{
    internal static Dictionary<string, List<string>> Search(
        IEnumerable<string> sheetNames,
        IReadOnlyList<string> findValues,
        IReadOnlyList<string> returnColumns,
        string searchColumn,
        Func<string, IEnumerable<IDictionary<string, object>>> readRows
    )
    {
        // Retain only requested hits, never a workbook-sized index. Duplicate requests do
        // not reopen readers, and a later sheet replaces the first hit of an earlier one.
        var requested = new HashSet<string>(findValues, StringComparer.Ordinal);
        var hits = new Dictionary<string, List<string>>(StringComparer.Ordinal);
        if (requested.Count == 0)
            return hits;
        foreach (string sheet in sheetNames)
        {
            if (sheet.Contains('#') || sheet.Contains("Sheet") && sheet != "Sheet1")
                continue;
            var remaining = new HashSet<string>(requested, StringComparer.Ordinal);
            foreach (var row in readRows(sheet))
            {
                if (!row.TryGetValue(searchColumn, out var cell))
                    continue;
                string id = cell?.ToString();
                if (!remaining.Remove(id))
                    continue;
                var values = new List<string>();
                foreach (string column in returnColumns)
                    values.Add(row[column]?.ToString() ?? string.Empty);
                hits[id] = values;
                if (remaining.Count == 0)
                    break;
            }
        }

        // Insertion order is the request order, not the row/sheet scan order.
        var result = new Dictionary<string, List<string>>(StringComparer.Ordinal);
        foreach (string id in findValues)
            if (hits.TryGetValue(id, out var values))
                result[id] = values;
        return result;
    }
}
