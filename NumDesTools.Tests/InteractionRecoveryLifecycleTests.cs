using System.Reflection;
using Excel = Microsoft.Office.Interop.Excel;

namespace NumDesTools.Tests;

public sealed class InteractionRecoveryLifecycleTests
{
    [Fact]
    public void ClearAll_AfterTemporaryRefusal_RetriesTheSameOwnerSession()
    {
        var fill = new HighlightFill(false, 123);
        var deny = false;
        var session = new HighlightColorSession(
            _ => fill,
            (_, value) =>
            {
                if (deny)
                    throw new InvalidOperationException("temporary write refusal");
                fill = value;
            }
        );
        session.Refresh([new(5, 1)], new(false, 999));
        var app = Proxy<Excel.Application>(
            (method, _) => method.Name == "get_ScreenUpdating" ? true : null
        );
        var appProperty = typeof(AppServices).GetProperty(nameof(AppServices.App))!;
        var oldApp = appProperty.GetValue(null);
        var field = typeof(CellHighlighter).GetField(
            "_session",
            BindingFlags.Static | BindingFlags.NonPublic
        )!;
        var oldSession = field.GetValue(null);
        appProperty.SetValue(null, app);
        field.SetValue(null, session);
        try
        {
            deny = true;
            CellHighlighter.ClearAll();
            deny = false;
            CellHighlighter.ClearAll();
            Assert.Equal(new HighlightFill(false, 123), fill);
        }
        finally
        {
            field.SetValue(null, oldSession);
            appProperty.SetValue(null, oldApp);
        }
    }

    [Fact]
    public void Disable_WithPendingRestore_RetriesOnNextSelectionAndThenDetaches()
    {
        var fill = new HighlightFill(false, 123);
        var deny = false;
        var session = new HighlightColorSession(
            _ => fill,
            (_, value) =>
            {
                if (deny)
                    throw new InvalidOperationException("temporary refusal");
                fill = value;
            }
        );
        session.Refresh([new(5, 1)], new(false, 999));
        var handlers = new Dictionary<string, Delegate>();
        var app = Proxy<Excel.Application>(
            (method, args) =>
            {
                if (method.Name.StartsWith("add_", StringComparison.Ordinal))
                    handlers[method.Name[4..]] = (Delegate)args![0]!;
                else if (method.Name.StartsWith("remove_", StringComparison.Ordinal))
                    handlers.Remove(method.Name[7..]);
                else if (method.Name == "get_ScreenUpdating")
                    return true;
                return null;
            }
        );
        var appProperty = typeof(AppServices).GetProperty(nameof(AppServices.App))!;
        var oldApp = appProperty.GetValue(null);
        var field = typeof(CellHighlighter).GetField(
            "_session",
            BindingFlags.Static | BindingFlags.NonPublic
        )!;
        var oldSession = field.GetValue(null);
        appProperty.SetValue(null, app);
        field.SetValue(null, session);
        try
        {
            CellHighlightController.Enable(app);
            deny = true;
            CellHighlightController.Disable();
            Assert.True(handlers.ContainsKey("SheetSelectionChange"));
            deny = false;
            handlers["SheetSelectionChange"].DynamicInvoke(null, null);
            Assert.Equal(new HighlightFill(false, 123), fill);
            Assert.Empty(handlers);
        }
        finally
        {
            deny = false;
            CellHighlighter.ClearAll();
            CellHighlightController.Disable();
            field.SetValue(null, oldSession);
            appProperty.SetValue(null, oldApp);
        }
    }

    [Fact]
    public void ClosedWorksheet_DiscardsOnlyItsUnrecoverableSnapshot()
    {
        var ownerOpen = true;
        var deny = false;
        var fill = new HighlightFill(false, 123);
        var session = new HighlightColorSession(
            _ => ownerOpen ? fill : throw new InvalidOperationException("closed worksheet"),
            (_, value) =>
            {
                if (deny)
                    throw new InvalidOperationException("temporary refusal");
                fill = value;
            }
        );
        session.Refresh([new(5, 1)], new(false, 999));
        Excel.Worksheet? sheet = null;
        var sheets = Proxy<Excel.Sheets>(
            (method, _) =>
                method.Name == "GetEnumerator"
                    ? new[] { sheet! }.GetEnumerator()
                    : throw new InvalidOperationException(method.Name)
        );
        var book = Proxy<Excel.Workbook>(
            (method, _) =>
                method.Name == "get_Worksheets"
                    ? sheets
                    : throw new InvalidOperationException(method.Name)
        );
        sheet = Proxy<Excel.Worksheet>(
            (method, _) =>
                method.Name == "get_Parent"
                    ? book
                    : throw new InvalidOperationException(method.Name)
        );
        var books = Proxy<Excel.Workbooks>(
            (method, _) =>
                method.Name == "GetEnumerator"
                    ? (ownerOpen ? new[] { book } : Array.Empty<Excel.Workbook>()).GetEnumerator()
                    : throw new InvalidOperationException(method.Name)
        );
        var app = Proxy<Excel.Application>(
            (method, _) =>
                method.Name switch
                {
                    "get_ScreenUpdating" => true,
                    "set_ScreenUpdating" => null,
                    "get_Workbooks" => books,
                    _ => throw new InvalidOperationException(method.Name),
                }
        );
        var appProperty = typeof(AppServices).GetProperty(nameof(AppServices.App))!;
        var oldApp = appProperty.GetValue(null);
        var field = typeof(CellHighlighter).GetField(
            "_session",
            BindingFlags.Static | BindingFlags.NonPublic
        )!;
        var oldSession = field.GetValue(null);
        var surfaceField = typeof(CellHighlighter).GetField(
            "_surface",
            BindingFlags.Static | BindingFlags.NonPublic
        );
        var oldSurface = surfaceField?.GetValue(null);
        appProperty.SetValue(null, app);
        field.SetValue(null, session);
        // Equivalent to the production Highlight attachment, without dynamic COM paint.
        surfaceField?.SetValue(null, new CellHighlightComSurface(app, sheet));
        try
        {
            deny = true;
            CellHighlighter.ClearAll();
            Assert.NotNull(field.GetValue(null));
            ownerOpen = false;
            CellHighlighter.ClearAll();
            Assert.Null(field.GetValue(null));
        }
        finally
        {
            ownerOpen = true;
            deny = false;
            CellHighlighter.ClearAll();
            field.SetValue(null, oldSession);
            surfaceField?.SetValue(null, oldSurface);
            appProperty.SetValue(null, oldApp);
        }
    }

    [Fact]
    public void FinalShutdown_DetachesAndDropsSnapshotEvenWhenFormattingIsStillDenied()
    {
        var shutdown = typeof(CellHighlightController).GetMethod(
            "Shutdown",
            BindingFlags.Static | BindingFlags.Public | BindingFlags.NonPublic
        );
        Assert.NotNull(shutdown);
        var fill = new HighlightFill(false, 123);
        var deny = false;
        var session = new HighlightColorSession(
            _ => fill,
            (_, value) =>
            {
                if (deny)
                    throw new InvalidOperationException("protected until shutdown");
                fill = value;
            }
        );
        session.Refresh([new(5, 1)], new(false, 999));
        var handlers = new Dictionary<string, Delegate>();
        var app = Proxy<Excel.Application>(
            (method, args) =>
            {
                if (method.Name.StartsWith("add_", StringComparison.Ordinal))
                    handlers[method.Name[4..]] = (Delegate)args![0]!;
                else if (method.Name.StartsWith("remove_", StringComparison.Ordinal))
                    handlers.Remove(method.Name[7..]);
                else if (method.Name == "get_ScreenUpdating")
                    return true;
                return null;
            }
        );
        var appProperty = typeof(AppServices).GetProperty(nameof(AppServices.App))!;
        var oldApp = appProperty.GetValue(null);
        var field = typeof(CellHighlighter).GetField(
            "_session",
            BindingFlags.Static | BindingFlags.NonPublic
        )!;
        var oldSession = field.GetValue(null);
        appProperty.SetValue(null, app);
        field.SetValue(null, session);
        try
        {
            CellHighlightController.Enable(app);
            deny = true;
            shutdown!.Invoke(null, null);
            Assert.Empty(handlers);
            Assert.Null(field.GetValue(null));
            Assert.Null(
                typeof(CellHighlightController)
                    .GetField("_app", BindingFlags.Static | BindingFlags.NonPublic)!
                    .GetValue(null)
            );
            shutdown.Invoke(null, null);
        }
        finally
        {
            deny = false;
            CellHighlighter.ClearAll();
            CellHighlightController.Disable();
            field.SetValue(null, oldSession);
            appProperty.SetValue(null, oldApp);
        }
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    [InlineData(true, true)]
    public void Reload_RestoresEnabledControllersWithoutDuplicatingSubscriptions(
        bool highlight,
        bool history
    )
    {
        var restore = typeof(NumDesAddIn).GetMethod(
            "RestoreInteractionControllers",
            BindingFlags.Static | BindingFlags.NonPublic
        );
        Assert.NotNull(restore);
        var subscriptions = new Dictionary<string, List<Delegate>>();
        var adds = 0;
        var app = Proxy<Excel.Application>(
            (method, args) =>
            {
                if (method.Name.StartsWith("add_", StringComparison.Ordinal))
                {
                    var name = method.Name[4..];
                    if (!subscriptions.TryGetValue(name, out var list))
                        subscriptions[name] = list = [];
                    list.Add((Delegate)args![0]!);
                    adds++;
                }
                else if (
                    method.Name.StartsWith("remove_", StringComparison.Ordinal)
                    && subscriptions.TryGetValue(method.Name[7..], out var list)
                )
                    list.Remove((Delegate)args![0]!);
                else if (method.Name == "get_ScreenUpdating")
                    return true;
                return null;
            }
        );
        var appProperty = typeof(AppServices).GetProperty(nameof(AppServices.App))!;
        var oldApp = appProperty.GetValue(null);
        var oldHighlight = NumDesAddIn.CellHiLightText;
        var oldHistory = NumDesAddIn.CellHistoryTipText;
        appProperty.SetValue(null, app);
        try
        {
            NumDesAddIn.CellHiLightText = highlight ? "高亮单元格：开启" : "高亮单元格：关闭";
            NumDesAddIn.CellHistoryTipText = history ? "谁的锅：开启" : "谁的锅：关闭";
            var expected = (highlight ? 4 : 0) + (history ? 4 : 0);
            restore!.Invoke(null, [app]);
            Assert.Equal(expected, adds);
            restore.Invoke(null, [app]);
            Assert.Equal(expected, adds);
            Assert.Equal(history, CellGitHistoryController.IsActive);
            typeof(CellHighlightController)
                .GetMethod("Shutdown", BindingFlags.Static | BindingFlags.NonPublic)!
                .Invoke(null, null);
            CellGitHistoryController.Disable();
            Assert.All(subscriptions.Values, Assert.Empty);
            restore.Invoke(null, [app]);
            Assert.Equal(expected * 2, adds);
        }
        finally
        {
            typeof(CellHighlightController)
                .GetMethod("Shutdown", BindingFlags.Static | BindingFlags.NonPublic)!
                .Invoke(null, null);
            CellGitHistoryController.Disable();
            NumDesAddIn.CellHiLightText = oldHighlight;
            NumDesAddIn.CellHistoryTipText = oldHistory;
            appProperty.SetValue(null, oldApp);
        }
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public void UnsubscribeRefusal_RetainsFailedListenerForRetryWithoutDuplicateEnable(
        bool history,
        bool reenable
    )
    {
        var listeners = new Dictionary<string, List<Delegate>>();
        var refuse = true;
        var app = Proxy<Excel.Application>(
            (method, args) =>
            {
                if (method.Name.StartsWith("add_", StringComparison.Ordinal))
                {
                    var name = method.Name[4..];
                    if (!listeners.TryGetValue(name, out var list))
                        listeners[name] = list = [];
                    list.Add((Delegate)args![0]!);
                }
                else if (method.Name.StartsWith("remove_", StringComparison.Ordinal))
                {
                    var name = method.Name[7..];
                    if (name == "SheetSelectionChange" && refuse)
                    {
                        refuse = false;
                        throw new InvalidOperationException("temporary unsubscribe refusal");
                    }
                    if (listeners.TryGetValue(name, out var list))
                        list.Remove((Delegate)args![0]!);
                }
                else if (method.Name == "get_ScreenUpdating")
                    return true;
                return null;
            }
        );
        var appProperty = typeof(AppServices).GetProperty(nameof(AppServices.App))!;
        var oldApp = appProperty.GetValue(null);
        appProperty.SetValue(null, app);
        void Start()
        {
            if (history)
                CellGitHistoryController.Enable(app);
            else
                CellHighlightController.Enable(app);
        }
        void Stop()
        {
            if (history)
                CellGitHistoryController.Disable();
            else
                typeof(CellHighlightController)
                    .GetMethod("Shutdown", BindingFlags.Static | BindingFlags.NonPublic)!
                    .Invoke(null, null);
        }
        try
        {
            Start();
            Stop();
            Assert.Single(listeners["SheetSelectionChange"]);
            if (reenable)
            {
                Start();
                Assert.Single(listeners["SheetSelectionChange"]);
                Assert.Equal(4, listeners.Values.Sum(list => list.Count));
            }
            Stop();
            Assert.All(listeners.Values, Assert.Empty);
        }
        finally
        {
            refuse = false;
            Stop();
            appProperty.SetValue(null, oldApp);
        }
    }

    private static T Proxy<T>(Func<MethodInfo, object?[]?, object?> call)
        where T : class
    {
        var proxy = DispatchProxy.Create<T, ExcelProxy>();
        ((ExcelProxy)(object)proxy).Call = call;
        return proxy;
    }

    public class ExcelProxy : DispatchProxy
    {
        internal Func<MethodInfo, object?[]?, object?> Call = null!;

        protected override object? Invoke(MethodInfo? method, object?[]? args) =>
            Call(method!, args);
    }
}
