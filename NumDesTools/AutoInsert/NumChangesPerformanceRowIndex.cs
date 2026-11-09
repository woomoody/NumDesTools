using OfficeOpenXml;

namespace NumDesTools.AutoInsert;

/// <summary>
/// Task-local FindFromRow equivalent: ordinal Value.ToString(), row 2 onward, first match.
/// Key writes invalidate lazily so subsequent lookups observe the same sequential mutations.
/// </summary>
internal sealed class NumChangesPerformanceRowIndex(
    ExcelWorksheet sheet,
    int column,
    NumChangesPerformanceMetrics metrics
)
{
    private Dictionary<string, int>? _rows;

    internal int Find(string key)
    {
        if (_rows is null)
        {
            var rows = new Dictionary<string, int>(StringComparer.Ordinal);
            metrics.RowScans++;
            for (int row = 2; row <= sheet.Dimension.End.Row; row++)
            {
                metrics.KeyCellsVisited++;
                var value = sheet.Cells[row, column].Value;
                if (value is not null && value.ToString() is { } text)
                    rows.TryAdd(text, row);
            }
            _rows = rows;
        }
        return _rows.TryGetValue(key, out var match) ? match : -1;
    }

    internal void Invalidate() => _rows = null;
}
