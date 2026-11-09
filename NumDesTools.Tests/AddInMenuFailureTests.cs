using System.Reflection;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using ExcelDna.Integration;
using Excel = Microsoft.Office.Interop.Excel;
using Office = Microsoft.Office.Core;

namespace NumDesTools.Tests;

public sealed class AddInMenuFailureTests
{
    [Theory]
    [InlineData(true, false)]
    [InlineData(false, true)]
    [InlineData(true, true)]
    public void AutoClose_ReportsEveryRefusedOwnedMenuOperation(
        bool refuseDetach,
        bool refuseDelete
    )
    {
        var failures = new List<Exception>();
        var app = Proxy<Excel.Application>((method, _) => method.Name == "get_Hwnd" ? 123 : null);
        var button = Proxy<Office.CommandBarButton>(
            (method, _) =>
            {
                if (method.Name == "remove_Click" && refuseDetach)
                {
                    refuseDetach = false;
                    var failure = new COMException("owned menu detach refused");
                    failures.Add(failure);
                    throw failure;
                }
                if (method.Name == "Delete" && refuseDelete)
                {
                    refuseDelete = false;
                    var failure = new COMException("owned menu delete refused");
                    failures.Add(failure);
                    throw failure;
                }
                return method.Name == "get_Tag" ? "NumDesTools_menu-failure-test" : null;
            }
        );
        var controls = Proxy<Office.CommandBarControls>(
            (method, _) => method.Name == "Add" ? button : null
        );
        var bar = Proxy<Office.CommandBar>(
            (method, _) => method.Name == "get_Controls" ? controls : null
        );
        var manager = new ExcelRightClickMenuManager(app);
        var flags = BindingFlags.Instance | BindingFlags.NonPublic;
        var configType = typeof(ExcelRightClickMenuManager).GetNestedType(
            "ButtonConfig",
            BindingFlags.NonPublic
        )!;
        Office._CommandBarButtonEvents_ClickEventHandler handler = (
            Office.CommandBarButton _,
            ref bool cancel
        ) => { };
        var config = Activator.CreateInstance(
            configType,
            true,
            "menu-failure-test",
            "Test",
            handler,
            0
        );
        typeof(ExcelRightClickMenuManager)
            .GetMethod("AddSafeButton", flags)!
            .Invoke(manager, [bar, config, 1]);
        var addIn = (NumDesAddIn)RuntimeHelpers.GetUninitializedObject(typeof(NumDesAddIn));
        GC.SuppressFinalize(addIn);
        typeof(NumDesAddIn).GetField("_menuManager", flags)!.SetValue(addIn, manager);
        try
        {
            var error = Record.Exception(() => ((IExcelAddIn)addIn).AutoClose());
            Assert.NotEmpty(failures);
            Assert.NotNull(error);
            var reported = error is AggregateException all
                ? all.Flatten().InnerExceptions
                : new[] { error }.AsEnumerable();
            foreach (var failure in failures)
                Assert.Contains(
                    reported,
                    item => ReferenceEquals(item.GetBaseException(), failure)
                );
        }
        finally
        {
            manager.Dispose();
        }
    }

    private static T Proxy<T>(Func<MethodInfo, object?[]?, object?> call)
        where T : class
    {
        var value = DispatchProxy.Create<T, MenuProxy>();
        ((MenuProxy)(object)value).Call = call;
        return value;
    }

    public class MenuProxy : DispatchProxy
    {
        internal Func<MethodInfo, object?[]?, object?> Call = null!;

        protected override object? Invoke(MethodInfo? method, object?[]? args) =>
            Call(method!, args);
    }
}
