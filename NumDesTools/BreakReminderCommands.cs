namespace NumDesTools;

public partial class NumDesAddIn
{
    [ExcelCommand]
    public static void BreakReminderControl()
    {
        _breakReminderController?.ShowControl();
    }
}
