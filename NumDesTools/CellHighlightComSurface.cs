namespace NumDesTools;

// Called only on Excel's thread. Keep COM out of the managed session and release
// the worksheet with that session instead of retaining one Range RCW per match.
internal sealed class CellHighlightComSurface(Application app, Worksheet sheet)
{
    private readonly Workbook _owner = (Workbook)sheet.Parent;

    internal bool IsOwnerOpen()
    {
        try
        {
            foreach (Workbook workbook in app.Workbooks)
                if (ReferenceEquals(workbook, _owner))
                {
                    foreach (Worksheet current in workbook.Worksheets)
                        if (ReferenceEquals(current, sheet))
                            return true;
                    return false;
                }
            return false;
        }
        catch
        {
            return true; // A busy COM server is not proof of target destruction.
        }
    }

    internal HighlightFill Read(HighlightCell cell)
    {
        var interior = sheet.Cells[cell.Row, cell.Column].Interior;
        var none = Convert.ToInt32(interior.ColorIndex) == (int)XlColorIndex.xlColorIndexNone;
        return new(none, none ? 0 : Convert.ToInt32(interior.Color));
    }

    internal void Write(IReadOnlyList<HighlightSpan> spans, HighlightFill color) =>
        HighlightSpanBatchWriter.Write<Range>(
            spans,
            color,
            span =>
                sheet.Range[
                    sheet.Cells[span.Row, span.FirstColumn],
                    sheet.Cells[span.Row, span.LastColumn]
                ],
            (left, right) => app.Union(left, right),
            SetFill
        );

    private static void SetFill(Range range, HighlightFill color)
    {
        if (color.None)
            range.Interior.ColorIndex = XlColorIndex.xlColorIndexNone;
        else
            range.Interior.Color = color.Color;
    }
}
