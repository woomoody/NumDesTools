using System.Reflection;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using Excel = Microsoft.Office.Interop.Excel;
using Office = Microsoft.Office.Core;

namespace NumDesTools.Tests;

public sealed class OrdinaryHostMenuCleanupTests
{
    [Theory]
    [InlineData(true, false)]
    [InlineData(false, true)]
    [InlineData(true, true)]
    public void HostShutdown_RetriesOwnedMenusAndDetachesIndependentResourcesBeforeAcknowledging(
        bool refuseDetach,
        bool refuseDelete
    )
    {
        var originalDetach = new COMException("ordinary host detach refusal");
        var originalDelete = new COMException("ordinary host delete refusal");
        var attempts = new List<string>();
        var app = Proxy<Excel.Application>((method, _) => method.Name == "get_Hwnd" ? 123 : null);
        var button = Proxy<Office.CommandBarButton>(
            (method, _) =>
            {
                if (method.Name == "remove_Click")
                {
                    attempts.Add("menu detach");
                    if (refuseDetach)
                        throw originalDetach;
                }
                if (method.Name == "Delete")
                {
                    attempts.Add("menu delete");
                    if (refuseDelete)
                        throw originalDelete;
                }
                return method.Name == "get_Tag" ? "NumDesTools_ordinary-host-test" : null;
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
            "ordinary-host-test",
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
        var events = new InteractionEventSubscriptions(
            (() => { }, () => attempts.Add("host event detach"))
        );
        var keys = new InteractionEventSubscriptions(
            (() => { }, () => attempts.Add("host shortcut detach"))
        );
        Assert.True(events.Attach());
        Assert.True(keys.Attach());
        typeof(NumDesAddIn).GetField("_hostEvents", flags)!.SetValue(addIn, events);
        typeof(NumDesAddIn).GetField("_hostShortcuts", flags)!.SetValue(addIn, keys);
        var sharedApp = NumDesAddIn.App;
        var previous = Environment.GetEnvironmentVariable("EXCELDNA_INTELLISENSE_DISABLEDVERSIONS");
        Environment.SetEnvironmentVariable("EXCELDNA_INTELLISENSE_DISABLEDVERSIONS", "1.9.0");
        System.Array custom = Array.Empty<object>();
        try
        {
            addIn.OnBeginShutdown(ref custom);
            Assert.Contains("menu detach", attempts);
            Assert.Contains("menu delete", attempts);
            Assert.Contains("host event detach", attempts);
            Assert.Contains("host shortcut detach", attempts);
            Assert.True(manager.HasPendingCleanup);
            if (refuseDetach)
                Assert.Contains(
                    manager.CleanupFailures,
                    error => ReferenceEquals(error.GetBaseException(), originalDetach)
                );
            if (refuseDelete)
                Assert.Contains(
                    manager.CleanupFailures,
                    error => ReferenceEquals(error.GetBaseException(), originalDelete)
                );
            Assert.Null(
                typeof(NumDesAddIn).GetField("_finalShutdownObservation", flags)!.GetValue(addIn)
            );
            Assert.Same(sharedApp, NumDesAddIn.App);

            refuseDetach = false;
            refuseDelete = false;
            addIn.OnBeginShutdown(ref custom);
            Assert.False(manager.HasPendingCleanup);
            Assert.Equal(1, attempts.Count(value => value == "host event detach"));
            Assert.Equal(1, attempts.Count(value => value == "host shortcut detach"));
            Assert.NotNull(
                typeof(NumDesAddIn).GetField("_finalShutdownObservation", flags)!.GetValue(addIn)
            );
            Assert.Same(sharedApp, NumDesAddIn.App);
        }
        finally
        {
            refuseDetach = false;
            refuseDelete = false;
            manager.Dispose();
            events.TryDetach();
            keys.TryDetach();
            Environment.SetEnvironmentVariable("EXCELDNA_INTELLISENSE_DISABLEDVERSIONS", previous);
        }
    }

    private static T Proxy<T>(Func<MethodInfo, object?[]?, object?> call)
        where T : class
    {
        var value = DispatchProxy.Create<T, HostMenuProxy>();
        ((HostMenuProxy)(object)value).Call = call;
        return value;
    }

    public class HostMenuProxy : DispatchProxy
    {
        internal Func<MethodInfo, object?[]?, object?> Call = null!;

        protected override object? Invoke(MethodInfo? method, object?[]? args) =>
            Call(method!, args);
    }
}
