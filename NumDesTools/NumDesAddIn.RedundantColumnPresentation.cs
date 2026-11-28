using MsoCTPDockPosition = ExcelDna.Integration.CustomUI.MsoCTPDockPosition;
using NumDesTools.UI;

namespace NumDesTools;

public partial class NumDesAddIn
{
    // Optional host adapters allow the real result handler to be exercised without Excel or windows.
    internal Action<string, string>? RedundantColumnMessageOverride { get; set; }
    internal Action<List<(string, string, int, string)>>? RedundantColumnChangesOverride { get; set; }
    internal Action<string>? RedundantColumnStatusOverride { get; set; }

    private void RedundantColumnMessage(string text, string title)
    {
        if (RedundantColumnMessageOverride is { } presenter) presenter(text, title);
        else if (title.Length == 0) MessageBox.Show(text);
        else MessageBox.Show(text, title);
    }

    private void RedundantColumnChanges(List<(string, string, int, string)> changes)
    {
        if (RedundantColumnChangesOverride is { } presenter) { presenter(changes); return; }
        const string name = "有改动的表格文件";
        NumDesCTP.DeleteCTP(true, name);
        _ = (SheetSeachResult)NumDesCTP.ShowCTP(
            800, name, true, name, new SheetSeachResult(changes), MsoCTPDockPosition.msoCTPDockPositionRight);
    }

    private void RedundantColumnStatus(string text)
    {
        if (RedundantColumnStatusOverride is { } presenter) presenter(text);
        else App.StatusBar = text;
    }
}
