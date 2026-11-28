using ExcelDna.Integration.CustomUI;

namespace NumDesTools;

public partial class NumDesAddIn
{
    // Headless tests replace only the two shared-writer Ribbon error dialogs.
    internal System.Action<string, Exception, IRibbonControl> NumChangesErrorPresenter { get; set; }
}
