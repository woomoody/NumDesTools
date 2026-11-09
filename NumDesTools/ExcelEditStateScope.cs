namespace NumDesTools;

internal interface IExcelEditGlobalState
{
    int Calculation { get; set; }
    bool ScreenUpdating { get; set; }
    bool EnableEvents { get; set; }
}

internal sealed class ExcelEditStateScope : IDisposable
{
    private readonly IExcelEditGlobalState _state;
    private readonly Action<string> _log;
    private readonly int _calculation;
    private readonly bool _screenUpdating,
        _enableEvents;
    private bool _disposed;

    internal ExcelEditStateScope(IExcelEditGlobalState state, Action<string> log)
    {
        _state = state;
        _log = log;
        _calculation = state.Calculation;
        _screenUpdating = state.ScreenUpdating;
        _enableEvents = state.EnableEvents;
        try
        {
            state.ScreenUpdating = false;
            state.Calculation = -4135; // xlCalculationManual
            state.EnableEvents = false;
        }
        catch
        {
            Dispose();
            throw;
        }
    }

    public void Dispose()
    {
        if (_disposed)
            return;
        _disposed = true;
        Restore(() => _state.Calculation = _calculation, "Calculation");
        Restore(() => _state.ScreenUpdating = _screenUpdating, "ScreenUpdating");
        Restore(() => _state.EnableEvents = _enableEvents, "EnableEvents");
    }

    private void Restore(System.Action restore, string property)
    {
        try
        {
            restore();
        }
        catch (Exception ex)
        {
            try
            {
                _log($"[外链公式] 恢复{property}失败：{ex.Message}");
            }
            catch
            { /* A logging failure must not prevent the remaining restorations. */
            }
        }
    }
}
