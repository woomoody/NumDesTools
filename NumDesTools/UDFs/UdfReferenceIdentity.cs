using ExcelDna.Integration;
using Excel = Microsoft.Office.Interop.Excel;

namespace NumDesTools;

public partial class ExcelUdf
{
    // Called only from macro-type UDFs on Excel's calculation thread. Never infer
    // identity from ActiveSheet: REF.TEXT is fully qualified, and we verify the
    // resulting COM worksheet against the original Excel C API sheet id.
    private static string CallerWorkbookPath()
    {
        if (XlCall.Excel(XlCall.xlfCaller) is not ExcelReference caller)
            throw new InvalidOperationException("The formula caller is not a worksheet reference.");
        var sheet = (Excel.Worksheet)ResolveReferenceCell(caller).Worksheet;
        var workbook = (Excel.Workbook)sheet.Parent;
        var path = workbook.Path;
        if (string.IsNullOrWhiteSpace(path) || !Path.IsPathFullyQualified(path))
            throw new InvalidOperationException("The caller workbook has no identifiable saved local path.");
        return path;
    }

    private static Excel.Range ResolveReferenceCell(ExcelReference reference)
    {
        var first = new ExcelReference(
            reference.RowFirst, reference.RowFirst,
            reference.ColumnFirst, reference.ColumnFirst, reference.SheetId
        );
        return ResolveReferenceArea(first);
    }

    private static Excel.Range ResolveReferenceRange(ExcelReference reference)
    {
        Excel.Range? combined = null;
        foreach (var area in reference.InnerReferences)
        {
            var resolved = ResolveReferenceArea(area);
            combined = combined == null ? resolved : AppServices.App.Union(combined, resolved);
        }
        return combined ?? throw new InvalidOperationException("Excel reference has no areas.");
    }

    private static Excel.Range ResolveReferenceArea(ExcelReference reference)
    {
        if (reference.SheetId == IntPtr.Zero)
            throw new InvalidOperationException("Excel reference has no sheet identity.");

        var address = XlCall.Excel(XlCall.xlfReftext, reference, true) as string;
        if (string.IsNullOrWhiteSpace(address))
            throw new InvalidOperationException("Excel could not resolve the reference address.");

        var range = AppServices.App.Range[address];
        var sheet = (Excel.Worksheet)range.Worksheet;
        var workbook = (Excel.Workbook)sheet.Parent;
        var matchingBooks = 0;
        foreach (Excel.Workbook candidate in AppServices.App.Workbooks)
            if (string.Equals(candidate.Name, workbook.Name, StringComparison.OrdinalIgnoreCase))
                matchingBooks++;
        if (matchingBooks != 1)
            throw new InvalidOperationException("Workbook name is not unique in this Excel instance.");
        var sheetName = $"[{workbook.Name}]{sheet.Name}";
        if (XlCall.Excel(XlCall.xlSheetId, sheetName) is not ExcelReference resolved
            || resolved.SheetId != reference.SheetId)
            throw new InvalidOperationException("Excel reference identity could not be verified.");
        return range;
    }
}
