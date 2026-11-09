namespace NumDesTools;

public partial class NumDesAddIn
{
    internal static void RestoreInteractionControllers(Application app)
    {
        if (CellHiLightText == "高亮单元格：开启")
            CellHighlightController.Enable(app);
        else
            CellHighlightController.Disable();

        if (CellHistoryTipText == "谁的锅：开启")
            CellGitHistoryController.Enable(app);
        else
            CellGitHistoryController.Disable();
    }
}
