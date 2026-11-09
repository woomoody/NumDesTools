using System.Reflection;
using Excel = Microsoft.Office.Interop.Excel;

namespace NumDesTools.Tests;

public sealed class RightClickMenuLifetimeTests
{
    [Fact]
    public void Dispose_BorrowedApplication_PreservesOtherOwnersAndHostState()
    {
        var writes = new List<string>();
        var app = DispatchProxy.Create<Excel.Application, ApplicationProxy>();
        ((ApplicationProxy)(object)app).Call = (method, _) =>
        {
            if (method.Name.StartsWith("set_", StringComparison.Ordinal))
                writes.Add(method.Name);
            return method.Name == "get_Hwnd" ? 123 : null;
        };
        var otherOwner = app;
        var manager = new ExcelRightClickMenuManager(app);

        // The application is borrowed from Excel-DNA, not owned by the menu manager.
        // Disposing menus must neither release that shared RCW nor force user globals.
        Assert.Null(Record.Exception(manager.Dispose));
        Assert.Null(Record.Exception(manager.Dispose));
        Assert.Empty(writes);
        Assert.Equal(123, otherOwner.Hwnd);
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    [InlineData(true, true)]
    public void Dispose_DeletesOwnedButtonsDetachesClicksAndRejectsLateDelivery(
        bool refuseDetach,
        bool refuseDelete
    )
    {
        var writes = new List<string>();
        var app = DispatchProxy.Create<Excel.Application, ApplicationProxy>();
        ((ApplicationProxy)(object)app).Call = (method, _) =>
        {
            if (method.Name.StartsWith("set_", StringComparison.Ordinal))
                writes.Add(method.Name);
            return method.Name switch
            {
                "get_Calculation" => Excel.XlCalculation.xlCalculationManual,
                "get_ScreenUpdating" => true,
                _ => null,
            };
        };
        var deleted = 0;
        var detached = 0;
        var executed = 0;
        Microsoft.Office.Core._CommandBarButtonEvents_ClickEventHandler? listener = null;
        var button = DispatchProxy.Create<
            Microsoft.Office.Core.CommandBarButton,
            ApplicationProxy
        >();
        ((ApplicationProxy)(object)button).Call = (method, args) =>
        {
            if (method.Name == "add_Click")
                listener = (Microsoft.Office.Core._CommandBarButtonEvents_ClickEventHandler)
                    args![0]!;
            else if (method.Name == "remove_Click")
            {
                if (refuseDetach)
                {
                    refuseDetach = false;
                    throw new System.Runtime.InteropServices.COMException(
                        "temporary detach refusal"
                    );
                }
                detached++;
            }
            else if (method.Name == "Delete")
            {
                if (refuseDelete)
                {
                    refuseDelete = false;
                    throw new System.Runtime.InteropServices.COMException(
                        "temporary delete refusal"
                    );
                }
                deleted++;
            }
            return method.Name == "get_Tag" ? "NumDesTools_lifetime-test" : null;
        };
        var controls = DispatchProxy.Create<
            Microsoft.Office.Core.CommandBarControls,
            ApplicationProxy
        >();
        ((ApplicationProxy)(object)controls).Call = (method, _) =>
            method.Name == "Add" ? button : null;
        var bar = DispatchProxy.Create<Microsoft.Office.Core.CommandBar, ApplicationProxy>();
        ((ApplicationProxy)(object)bar).Call = (method, _) =>
            method.Name == "get_Controls" ? controls : null;
        var manager = new ExcelRightClickMenuManager(app);
        var configType = typeof(ExcelRightClickMenuManager).GetNestedType(
            "ButtonConfig",
            BindingFlags.NonPublic
        )!;
        Microsoft.Office.Core._CommandBarButtonEvents_ClickEventHandler execute = (
            Microsoft.Office.Core.CommandBarButton _,
            ref bool cancel
        ) => executed++;
        var config = Activator.CreateInstance(
            configType,
            true,
            "lifetime-test",
            "Test",
            execute,
            0
        );
        typeof(ExcelRightClickMenuManager)
            .GetMethod("AddSafeButton", BindingFlags.Instance | BindingFlags.NonPublic)!
            .Invoke(manager, [bar, config, 1]);
        Assert.NotNull(listener);

        manager.Dispose();
        manager.Dispose();
        Assert.Equal(1, detached);
        Assert.Equal(1, deleted);
        var cancel = false;
        listener!(button, ref cancel); // Already queued delivery, even after detach.
        Assert.True(cancel);
        Assert.Equal(0, executed);
        Assert.Empty(writes);
    }

    public class ApplicationProxy : DispatchProxy
    {
        internal Func<MethodInfo, object?[]?, object?> Call = null!;

        protected override object? Invoke(MethodInfo? method, object?[]? args) =>
            Call(method!, args);
    }
}
