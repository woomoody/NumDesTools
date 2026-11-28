using System.Reflection;
using Excel = Microsoft.Office.Interop.Excel;
using Office = Microsoft.Office.Core;

namespace NumDesTools.Tests;

[CollectionDefinition("Excel global state safety", DisableParallelization = true)]
public sealed class ExcelGlobalStateSafetyCollection { }

[Collection("Excel global state safety")]
public sealed class ExcelGlobalStateSafetyTests
{
    [Fact]
    public void RibbonScope_SetterFailureRestoresEarlierChangeAndPreservesException()
    {
        var host = new Host();
        var original = new InvalidOperationException("setup failed");
        host.Failure = (name, count) => name == "set_ScreenUpdating" && count == 1 ? original : null;
        var scope = typeof(NumDesAddIn).GetNestedType("ExcelStateScope", BindingFlags.NonPublic)!;
        var caught = Assert.Throws<TargetInvocationException>(() => Activator.CreateInstance(scope, host.App));
        Assert.Same(original, caught.GetBaseException());
        Assert.Equal(Excel.XlCalculation.xlCalculationAutomatic, host.Calculation);
        Assert.True(host.Screen);
        Assert.True(host.Events);
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    public void RibbonClick_ClearCrossFailureRestoresGlobalState(bool failRestore, bool failStatus)
    {
        var host = new Host();
        host.Failure = (name, count) =>
            failRestore && name == "set_Calculation" && count == 2 ? new InvalidOperationException("restore failure") :
            failStatus && name == "set_StatusBar" && count == 2 ? new InvalidOperationException("status failure") : null;
        var error = new InvalidOperationException("owner post failed");
        var overlay = new CrosslightOverlay(new ThrowingOwner(error), _ => IntPtr.Zero, _ => true);
        var instanceField = typeof(CrosslightOverlay).GetField("_instance", BindingFlags.Static | BindingFlags.NonPublic)!;
        var activeField = typeof(CrosslightController).GetField("_active", BindingFlags.Static | BindingFlags.NonPublic)!;
        var shutdownField = typeof(CrosslightController).GetField("_shutdown", BindingFlags.Static | BindingFlags.NonPublic)!;
        var oldOverlay = instanceField.GetValue(null);
        var oldActive = activeField.GetValue(null);
        var oldShutdown = shutdownField.GetValue(null);
        var oldApp = NumDesAddIn.App;
        var addIn = new NumDesAddIn();
        GC.SuppressFinalize(addIn);
        var control = Proxy<ExcelDna.Integration.CustomUI.IRibbonControl>((method, _) => method.Name switch
        {
            "get_Id" => "state-test",
            "get_Tag" => "test",
            _ => null,
        });
        try
        {
            NumDesAddIn.App = host.App;
            instanceField.SetValue(null, overlay);
            activeField.SetValue(null, true);
            shutdownField.SetValue(null, false);
            Assert.Same(error, Assert.Throws<InvalidOperationException>(() => addIn.OnButtonClick(control)));
            Assert.Equal(failRestore ? Excel.XlCalculation.xlCalculationManual : Excel.XlCalculation.xlCalculationAutomatic, host.Calculation);
            Assert.True(host.Screen);
            Assert.True(host.Events);
            if (!failStatus)
                Assert.Contains("执行失败", Assert.IsType<string>(host.Status));
        }
        finally
        {
            NumDesAddIn.App = oldApp;
            instanceField.SetValue(null, oldOverlay);
            activeField.SetValue(null, oldActive);
            shutdownField.SetValue(null, oldShutdown);
        }
    }

    [Theory]
    [InlineData("AutoInsertNumChanges")]
    [InlineData("AutoInsertExcelDataModelCreat")]
    public void SharedWriterRibbonFailure_PresentsErrorAndNeverReportsCompletion(string buttonId)
    {
        var host = new Host();
        var addIn = new NumDesAddIn();
        GC.SuppressFinalize(addIn);
        var root = Path.Combine(TestEnvironment.Root, Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        foreach (var name in new[] { "first.xlsx", "failed.xlsx" })
        {
            using var package = new OfficeOpenXml.ExcelPackage();
            var sheet = package.Workbook.Worksheets.Add("Sheet1");
            sheet.Cells[2, 2].Value = "id";
            sheet.Cells[2, 3].Value = "amount";
            sheet.Cells[5, 2].Value = "1";
            sheet.Cells[5, 3].Value = 1d;
            package.SaveAs(new FileInfo(Path.Combine(root, name)));
        }
        var writer = new AutoInsert.ExcelDataAutoInsertNumChanges(root, _ => { }, _ => { }, new());
        Exception? shown = null;
        addIn.NumChangesErrorPresenter = (_, ex, _) => shown = ex;
        var handlers = (Dictionary<string, System.Action<ExcelDna.Integration.CustomUI.IRibbonControl>>)
            typeof(NumDesAddIn).GetField("_handlers", BindingFlags.Instance | BindingFlags.NonPublic)!.GetValue(addIn)!;
        handlers[buttonId] = _ =>
        {
            if (buttonId == "AutoInsertNumChanges")
            {
                var period = 2;
                writer.ExportPeriods(true, 2, 4, value => period = value, () => { }, () => new()
                {
                    [period == 2 ? "first.xlsx" : "failed.xlsx"] = (["id", "amount"], [[period == 2 ? "1" : "missing", "7"]]),
                });
            }
            else
                writer.SetNumChangesData(new()
                {
                    ["first.xlsx"] = (["id", "amount"], [["1", "7"]]),
                    ["failed.xlsx"] = (["id", "amount"], [["missing", "7"]]),
                });
        };
        var control = Proxy<ExcelDna.Integration.CustomUI.IRibbonControl>((method, _) => method.Name switch
        {
            "get_Id" => buttonId,
            "get_Tag" => "test",
            _ => null,
        });
        var oldApp = NumDesAddIn.App;
        var active = typeof(CrosslightController).GetField("_active", BindingFlags.Static | BindingFlags.NonPublic)!;
        var oldActive = active.GetValue(null);
        try
        {
            active.SetValue(null, false);
            NumDesAddIn.App = host.App;
            addIn.OnButtonClick(control);
            Assert.NotNull(shown);
            Assert.Contains("first.xlsx", shown.Message);
            Assert.Contains("failed.xlsx", shown.Message);
            Assert.Contains("不会自动回滚", shown.Message);
            Assert.Contains("执行失败", Assert.IsType<string>(host.Status));
            Assert.DoesNotContain("执行完成", Assert.IsType<string>(host.Status));
        }
        finally
        {
            active.SetValue(null, oldActive);
            NumDesAddIn.App = oldApp;
        }
    }

    private sealed class ThrowingOwner(Exception error) : ICrosslightStaOwner
    {
        public bool TryPost(System.Action action) => throw error;
        public Task<bool> ExitAsync() => Task.FromResult(true);
    }

    [Fact]
    public void MenuClick_PreservesInitiallyDisabledEvents()
    {
        var host = new Host { Events = false };
        Office._CommandBarButtonEvents_ClickEventHandler? listener = null;
        var button = Proxy<Office.CommandBarButton>((method, args) =>
        {
            if (method.Name == "add_Click") listener = (Office._CommandBarButtonEvents_ClickEventHandler)args![0]!;
            return method.Name == "get_Tag" ? "test" : null;
        });
        var controls = Proxy<Office.CommandBarControls>((m, _) => m.Name == "Add" ? button : null);
        var bar = Proxy<Office.CommandBar>((m, _) => m.Name == "get_Controls" ? controls : null);
        var manager = new ExcelRightClickMenuManager(host.App);
        var type = typeof(ExcelRightClickMenuManager).GetNestedType("ButtonConfig", BindingFlags.NonPublic)!;
        var called = false;
        Office._CommandBarButtonEvents_ClickEventHandler action = (Office.CommandBarButton _, ref bool cancel) => called = true;
        var config = Activator.CreateInstance(type, true, "state-test", "Test", action, 0);
        typeof(ExcelRightClickMenuManager).GetMethod("AddSafeButton", BindingFlags.NonPublic | BindingFlags.Instance)!.Invoke(manager, [bar, config, 1]);
        Assert.NotNull(listener);
        var cancel = false;
        listener!(button, ref cancel);
        Assert.True(called);
        Assert.False(host.Events);
        Assert.True(host.Screen);
        Assert.Equal(Excel.XlCalculation.xlCalculationAutomatic, host.Calculation);
    }

    [Theory]
    [InlineData("get_Calculation")]
    [InlineData("get_ScreenUpdating")]
    [InlineData("get_EnableEvents")]
    [InlineData("set_Calculation")]
    [InlineData("set_ScreenUpdating")]
    [InlineData("set_EnableEvents")]
    public void RibbonClick_SetupFailureRestoresAttemptedValues(string failedMethod)
    {
        var host = new Host { FailAfterMutation = true };
        var failure = new InvalidOperationException("injected " + failedMethod);
        host.Failure = (name, count) => name == failedMethod && count == 1 ? failure : null;
        Assert.Same(failure, Assert.Throws<InvalidOperationException>(() => RunRibbon(host)));
        Assert.Equal(Excel.XlCalculation.xlCalculationAutomatic, host.Calculation);
        Assert.True(host.Screen);
        Assert.True(host.Events);
        if (failedMethod.StartsWith("get_"))
            Assert.DoesNotContain(host.Calls, pair => pair.Key.StartsWith("set_") && pair.Key != "set_StatusBar");
    }

    [Theory]
    [InlineData("set_Calculation")]
    [InlineData("set_ScreenUpdating")]
    [InlineData("set_EnableEvents")]
    public void RibbonClick_RestoreFailureStillAttemptsOtherRestores(string failedMethod)
    {
        var host = new Host();
        host.Failure = (name, count) => name == failedMethod && count == 2 ? new InvalidOperationException("restore " + name) : null;
        RunRibbon(host);
        Assert.Equal(2, host.Calls["set_Calculation"]);
        Assert.Equal(2, host.Calls["set_ScreenUpdating"]);
        Assert.Equal(2, host.Calls["set_EnableEvents"]);
        if (failedMethod != "set_Calculation") Assert.Equal(Excel.XlCalculation.xlCalculationAutomatic, host.Calculation);
        if (failedMethod != "set_ScreenUpdating") Assert.True(host.Screen);
        if (failedMethod != "set_EnableEvents") Assert.True(host.Events);
        Assert.Contains("restore " + failedMethod[4..] + " failed", System.IO.File.ReadAllText(Environment.GetEnvironmentVariable("NUMDESTOOLS_LOG_PATH")!));
    }

    [Theory]
    [InlineData(false, false, false)]
    [InlineData(false, false, true)]
    [InlineData(false, true, false)]
    [InlineData(false, true, true)]
    [InlineData(true, false, false)]
    [InlineData(true, false, true)]
    [InlineData(true, true, false)]
    [InlineData(true, true, true)]
    public void RibbonClick_RestoresOriginalCombinations(bool manual, bool screen, bool events)
    {
        var original = manual ? Excel.XlCalculation.xlCalculationManual : Excel.XlCalculation.xlCalculationAutomatic;
        var host = new Host { Calculation = original, Screen = screen, Events = events };
        RunRibbon(host);
        Assert.Equal(original, host.Calculation);
        Assert.Equal(screen, host.Screen);
        Assert.Equal(events, host.Events);
    }

    private static void RunRibbon(Host host)
    {
        var oldApp = NumDesAddIn.App;
        var addIn = new NumDesAddIn();
        GC.SuppressFinalize(addIn);
        var control = Proxy<ExcelDna.Integration.CustomUI.IRibbonControl>((method, _) => method.Name switch
        {
            "get_Id" => "state-test",
            "get_Tag" => "test",
            _ => null,
        });
        try { NumDesAddIn.App = host.App; addIn.OnButtonClick(control); }
        finally { NumDesAddIn.App = oldApp; }
    }

    [Fact]
    public void MenuClick_RestoresStateBeforeShowingFailure()
    {
        var host = new Host();
        var failure = new InvalidOperationException("business failure");
        Exception? presented = null;
        bool? screenAtPresentation = null, eventsAtPresentation = null;
        Excel.XlCalculation? calculationAtPresentation = null;
        var cancelled = RunMenu(host, (_, _) => throw failure, ex =>
        {
            presented = ex;
            screenAtPresentation = host.Screen;
            eventsAtPresentation = host.Events;
            calculationAtPresentation = host.Calculation;
        });
        Assert.True(cancelled);
        Assert.Same(failure, presented);
        Assert.True(screenAtPresentation);
        Assert.True(eventsAtPresentation);
        Assert.Equal(Excel.XlCalculation.xlCalculationAutomatic, calculationAtPresentation);
    }

    [Theory]
    [InlineData("get_Calculation")]
    [InlineData("get_ScreenUpdating")]
    [InlineData("get_EnableEvents")]
    [InlineData("set_Calculation")]
    [InlineData("set_ScreenUpdating")]
    [InlineData("set_EnableEvents")]
    public void MenuClick_SetupFailureRestoresAttemptedValues(string failedMethod)
    {
        var host = new Host { FailAfterMutation = true };
        var failure = new InvalidOperationException("injected " + failedMethod);
        host.Failure = (name, count) => name == failedMethod && count == 1 ? failure : null;
        Exception? presented = null;
        var executed = false;
        var cancelled = RunMenu(host, (_, _) => executed = true, ex => presented = ex);
        Assert.True(cancelled);
        Assert.False(executed);
        Assert.Same(failure, presented);
        Assert.Equal(Excel.XlCalculation.xlCalculationAutomatic, host.Calculation);
        Assert.True(host.Screen);
        Assert.True(host.Events);
        if (failedMethod.StartsWith("get_"))
            Assert.DoesNotContain(host.Calls, pair => pair.Key.StartsWith("set_") && pair.Key != "set_StatusBar");
    }

    [Theory]
    [InlineData("set_Calculation")]
    [InlineData("set_ScreenUpdating")]
    [InlineData("set_EnableEvents")]
    public void MenuClick_RestoreFailureStillAttemptsOtherRestores(string failedMethod)
    {
        var host = new Host();
        host.Failure = (name, count) => name == failedMethod && count == 2 ? new InvalidOperationException("restore " + name) : null;
        var cancel = RunMenu(host, (_, _) => { }, _ => { });
        Assert.False(cancel);
        Assert.Equal(2, host.Calls["set_Calculation"]);
        Assert.Equal(2, host.Calls["set_ScreenUpdating"]);
        Assert.Equal(2, host.Calls["set_EnableEvents"]);
        if (failedMethod != "set_Calculation") Assert.Equal(Excel.XlCalculation.xlCalculationAutomatic, host.Calculation);
        if (failedMethod != "set_ScreenUpdating") Assert.True(host.Screen);
        if (failedMethod != "set_EnableEvents") Assert.True(host.Events);
        Assert.Contains("restore " + failedMethod[4..] + " failed", System.IO.File.ReadAllText(Environment.GetEnvironmentVariable("NUMDESTOOLS_LOG_PATH")!));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Click_SetupAndRestoreFailurePreservesOriginalException(bool menu)
    {
        var host = new Host { FailAfterMutation = true };
        var original = new InvalidOperationException("original setup failure");
        var marker = "restore-injected-" + Guid.NewGuid();
        host.Failure = (name, count) =>
            name == "set_EnableEvents" && count == 1 ? original :
            name == "set_Calculation" && count == 2 ? new InvalidOperationException(marker) : null;
        Exception? reported = null;
        if (menu)
        {
            Assert.True(RunMenu(host, (_, _) => throw new Exception("must not execute"), ex => reported = ex));
        }
        else
        {
            reported = Assert.Throws<InvalidOperationException>(() => RunRibbon(host));
        }
        Assert.Same(original, reported);
        Assert.Equal(2, host.Calls["set_Calculation"]);
        Assert.Equal(2, host.Calls["set_ScreenUpdating"]);
        Assert.Equal(2, host.Calls["set_EnableEvents"]);
        Assert.True(host.Screen);
        Assert.True(host.Events);
        Assert.Contains(marker, System.IO.File.ReadAllText(Environment.GetEnvironmentVariable("NUMDESTOOLS_LOG_PATH")!));
    }

    [Theory]
    [InlineData(false, false, false)]
    [InlineData(false, false, true)]
    [InlineData(false, true, false)]
    [InlineData(false, true, true)]
    [InlineData(true, false, false)]
    [InlineData(true, false, true)]
    [InlineData(true, true, false)]
    [InlineData(true, true, true)]
    public void MenuClick_RestoresOriginalCombinations(bool manual, bool screen, bool events)
    {
        var original = manual ? Excel.XlCalculation.xlCalculationManual : Excel.XlCalculation.xlCalculationAutomatic;
        var host = new Host { Calculation = original, Screen = screen, Events = events };
        Assert.False(RunMenu(host, (_, _) => { }, _ => throw new Exception("unexpected presenter")));
        Assert.Equal(original, host.Calculation);
        Assert.Equal(screen, host.Screen);
        Assert.Equal(events, host.Events);
    }

    private static bool RunMenu(Host host, System.Action<Office.CommandBarButton, bool> execute, System.Action<Exception> present)
    {
        Office._CommandBarButtonEvents_ClickEventHandler? listener = null;
        var button = Proxy<Office.CommandBarButton>((method, args) =>
        {
            if (method.Name == "add_Click") listener = (Office._CommandBarButtonEvents_ClickEventHandler)args![0]!;
            return method.Name == "get_Tag" ? "test" : null;
        });
        var controls = Proxy<Office.CommandBarControls>((m, _) => m.Name == "Add" ? button : null);
        var bar = Proxy<Office.CommandBar>((m, _) => m.Name == "get_Controls" ? controls : null);
        var manager = new ExcelRightClickMenuManager(host.App) { ErrorPresenter = (ex, _) => present(ex) };
        var type = typeof(ExcelRightClickMenuManager).GetNestedType("ButtonConfig", BindingFlags.NonPublic)!;
        Office._CommandBarButtonEvents_ClickEventHandler action = (Office.CommandBarButton b, ref bool cancel) => execute(b, cancel);
        var config = Activator.CreateInstance(type, true, "state-test", "Test", action, 0);
        typeof(ExcelRightClickMenuManager).GetMethod("AddSafeButton", BindingFlags.NonPublic | BindingFlags.Instance)!.Invoke(manager, [bar, config, 1]);
        Assert.NotNull(listener);
        var cancelled = false;
        listener!(button, ref cancelled);
        return cancelled;
    }

    private static T Proxy<T>(Func<MethodInfo, object?[]?, object?> call) where T : class
    {
        var proxy = DispatchProxy.Create<T, HostProxy>();
        ((HostProxy)(object)proxy).Call = call;
        return proxy;
    }

    private sealed class Host
    {
        public Excel.XlCalculation Calculation = Excel.XlCalculation.xlCalculationAutomatic;
        public bool Screen = true, Events = true;
        public object? Status;
        public Func<string, int, Exception?>? Failure;
        public bool FailAfterMutation;
        public readonly Dictionary<string, int> Calls = new();
        public Excel.Application App { get; }
        public Host() { App = Proxy<Excel.Application>(Invoke); }
        private object? Invoke(MethodInfo method, object?[]? args)
        {
            var n = method.Name;
            Calls.TryGetValue(n, out var count);
            Calls[n] = ++count;
            var failure = Failure?.Invoke(n, count);
            if (failure != null && !(FailAfterMutation && n.StartsWith("set_"))) throw failure;
            switch (n)
            {
                case "get_Calculation": return Calculation;
                case "get_ScreenUpdating": return Screen;
                case "get_EnableEvents": return Events;
                case "set_Calculation": Calculation = (Excel.XlCalculation)args![0]!; break;
                case "set_ScreenUpdating": Screen = (bool)args![0]!; break;
                case "set_EnableEvents": Events = (bool)args![0]!; break;
                case "set_StatusBar": Status = args![0]; break;
            }
            if (failure != null) throw failure;
            return null;
        }
    }
    public class HostProxy : DispatchProxy
    {
        internal Func<MethodInfo, object?[]?, object?> Call = null!;
        protected override object? Invoke(MethodInfo? method, object?[]? args) => Call(method!, args);
    }
}
