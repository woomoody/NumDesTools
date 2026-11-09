using NumDesTools.UI;
using MessageBox = System.Windows.MessageBox;

namespace NumDesTools;

/// <summary>Thin synchronous host bridge. No Task.Run, activation, selection or queued COM.</summary>
internal static class ExcelComEditCommands
{
    internal static void Text(object application, string pattern, bool replace)
    {
        dynamic app = application;
        dynamic workbook = app.ActiveWorkbook;
        dynamic sheet = workbook.Worksheets["Sheet1"];
        dynamic used = sheet.UsedRange;
        int maxRow,
            maxColumn;
        try
        {
            // Preserve the original Count-based G5:Cells[count,count] scope exactly,
            // including UsedRange offsets; this is not a selection/Ctrl+Alt+H edit.
            maxRow = (int)used.Rows.Count;
            maxColumn = (int)used.Columns.Count;
        }
        finally
        {
            if (System.Runtime.InteropServices.Marshal.IsComObject(used))
                System.Runtime.InteropServices.Marshal.ReleaseComObject(used);
        }
        var target = new ExcelComEditGrid(
            (object)app,
            (object)workbook,
            (object)sheet,
            PluginLog.Write
        );
        var hits = RibbonTextEdit.Execute(target, maxRow, maxColumn, pattern, replace);
        const string ctpName = "表格查询结果";
        NumDesCTP.DeleteCTP(true, ctpName);
        _ = (CellSeachResult)
            NumDesCTP.ShowCTP(
                550,
                ctpName,
                true,
                ctpName,
                new CellSeachResult(hits),
                ExcelDna.Integration.CustomUI.MsoCTPDockPosition.msoCTPDockPositionRight
            );
    }

    internal static void RepairLinks(object application)
    {
        dynamic app = application;
        dynamic workbook = app.ActiveWorkbook;
        // This must precede even path traversal/directory enumeration.
        Array links = workbook.LinkSources(Microsoft.Office.Interop.Excel.XlLink.xlExcelLinks);
        if (links == null || links.Length == 0)
        {
            MessageBox.Show("没有检测到有外链公式");
            return;
        }
        var prepared = ExternalFormulaRepair.Prepare(
            () => links.Cast<string>().ToArray(),
            () => EnumerateSourceFiles((string)workbook.Path)
        );
        if (prepared.Broken.Length == 0)
            return;
        var dialog = new InputFormularWindow(prepared.Broken.ToList());
        if (dialog.ShowDialog() != true || dialog.UserInputs == null)
            return;
        var rules = new ExternalFormulaRules(prepared.Broken, dialog.UserInputs, prepared.Paths);
        try
        {
            rules.Validate();
        }
        catch (ArgumentException ex)
        {
            MessageBox.Show(ex.Message);
            return;
        }
        using var state = new ExcelEditStateScope(
            new ExcelComGlobalState((object)app),
            PluginLog.Write
        );
        ExternalFormulaRepair.Execute(Sheets((object)app, (object)workbook), rules);
    }

    private static IEnumerable<string> EnumerateSourceFiles(string basePath)
    {
        if (basePath.Contains("克朗代克"))
            basePath = Path.GetDirectoryName(Path.GetDirectoryName(basePath));
        basePath = Path.GetDirectoryName(basePath);
        if (basePath == null)
            yield break;
        foreach (string pattern in new[] { "*.xlsx", "*.xlsm" })
        foreach (
            string path in Directory.EnumerateFiles(basePath, pattern, SearchOption.AllDirectories)
        )
            yield return path;
    }

    private static IEnumerable<IFormulaEditSheet> Sheets(object app, object book)
    {
        dynamic workbook = book;
        foreach (object sheet in workbook.Worksheets)
            yield return new ExcelComEditGrid(app, book, sheet, PluginLog.Write);
    }
}
