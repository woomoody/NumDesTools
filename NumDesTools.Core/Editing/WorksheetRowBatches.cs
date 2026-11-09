using OfficeOpenXml;

namespace NumDesTools.Editing;

// Original physical rows are stable identities. A compact Fenwick tree records shifts
// after each anchor, including deletions, without rewriting every key after each insert.
internal sealed class PhysicalRowMap(int lastRow)
{
    private readonly int[] _shifts = new int[lastRow + 2];

    internal int Current(int originalRow)
    {
        var row = originalRow;
        for (var i = originalRow; i > 0; i -= i & -i)
            row += _shifts[i];
        return row;
    }

    internal void AddAfter(int originalRow, int delta)
    {
        for (var i = originalRow + 1; i < _shifts.Length; i += i & -i)
            _shifts[i] += delta;
    }
}

internal static class WorksheetRowBatches
{
    // The optional operation seam observes real EPPlus calls in the fixture tests.
    internal static int InsertAfter(
        ExcelWorksheet sheet,
        PhysicalRowMap map,
        int originalRow,
        int count,
        bool inheritPreviousStyle,
        Action<int, int>? insert = null
    )
    {
        var at = map.Current(originalRow) + 1;
        if (insert is null)
            sheet.InsertRow(at, count);
        else
            insert(at, count);
        if (inheritPreviousStyle)
            for (var col = 1; col <= (sheet.Dimension?.End.Column ?? 1); col++)
                sheet.Cells[at, col, at + count - 1, col].StyleID = sheet
                    .Cells[at - 1, col]
                    .StyleID;
        map.AddAfter(originalRow, count);
        return at;
    }
}
