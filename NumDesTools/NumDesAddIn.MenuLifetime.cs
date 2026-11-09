namespace NumDesTools;

public partial class NumDesAddIn
{
    private int _menuCloseDepth;
    private int _menuEventDepth;
    private bool _menuRetirementRequested;

    private ExcelRightClickMenuManager? GetWorkbookMenuManager()
    {
        if (_unloading || _menuCloseDepth != 0 || _menuEventDepth != 0)
            return null;
        if (_menuRetirementRequested)
            RetireWorkbookMenus();
        if (_unloading)
            return null;
        var app = _lifetimeApplication ?? App;
        return app == null ? null : _menuManager ??= new ExcelRightClickMenuManager(app);
    }

    private void RetireWorkbookMenus()
    {
        _menuRetirementRequested = true;
        _menuCloseDepth++;
        try
        {
            var manager = _menuManager;
            StopOwnedMenus();
            if (ReferenceEquals(_menuManager, manager))
                _menuManager = null;
            _menuRetirementRequested = false;
        }
        finally
        {
            _menuCloseDepth--;
        }
    }

    private void DispatchWorkbookMenuSelection(object sh, Range target)
    {
        var manager = GetWorkbookMenuManager();
        if (manager == null)
            return;
        _menuEventDepth++;
        try
        {
            manager.OnSelectionChange(sh, target);
        }
        finally
        {
            CompleteWorkbookMenuEvent();
        }
    }

    private void DispatchWorkbookMenuRightClick(object sh, Range target, ref bool cancel)
    {
        try
        {
            var manager = GetWorkbookMenuManager();
            if (manager == null)
                return;
            _menuEventDepth++;
            try
            {
                manager.UD_RightClickButton(sh, target, ref cancel);
            }
            finally
            {
                CompleteWorkbookMenuEvent();
            }
        }
        catch
        {
            cancel = true;
            throw;
        }
    }

    private void CompleteWorkbookMenuEvent()
    {
        _menuEventDepth--;
        if (_menuRetirementRequested)
            RetireWorkbookMenus();
    }

    private void ExcelApp_WorkbookBeforeClose(Workbook wb, ref bool cancel)
    {
        if (_unloading || cancel)
            return;
        if (_menuCloseDepth != 0)
        {
            cancel = true;
            return;
        }
        if (_menuEventDepth != 0)
        {
            // Add / Click+= may still return an owned button/handler. Cancel this
            // nested close, keep the original owner alive, then retire on return.
            _menuRetirementRequested = true;
            cancel = true;
            return;
        }

        _menuCloseDepth++;
        try
        {
            // Retire against the exact original CommandBar before any business
            // call can destroy its workbook window. Unknown owners stay pending.
            try
            {
                RetireWorkbookMenus();
            }
            catch
            {
                cancel = true;
                throw;
            }
            // Preserve the original business body's exception/cancellation contract.
            ExcelApp_WorkbookBeforeCloseCore(wb, ref cancel);
        }
        finally
        {
            _menuCloseDepth--;
        }
    }
}
