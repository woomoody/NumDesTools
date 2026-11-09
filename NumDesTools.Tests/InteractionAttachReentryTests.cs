using System.Reflection;
using Excel = Microsoft.Office.Interop.Excel;

namespace NumDesTools.Tests;

[Collection(nameof(OptionalFeatureLifetimeCollection))]
public sealed class InteractionAttachReentryTests
{
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void HighlightStopWithoutOwnedSnapshot_DoesNotReadApplication(bool finalShutdown)
    {
        var host = new EventHost();
        using var app = new AppScope(null!);
        try
        {
            CellHighlightController.Enable(host.App);
            var failure = Record.Exception(() => Stop(false, finalShutdown));
            Assert.Null(failure);
            Assert.Equal(0, host.ListenerCount);
            Assert.False(CellHighlighter.HasPendingRestoration);
        }
        finally
        {
            _ = Record.Exception(() => Stop(false, true));
        }
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public void StopInsideControllerAdd_CannotLoseOwnerOrReactivateRetiredEnable(bool history, bool reenable)
    {
        var host = new EventHost();
        using var app = new AppScope(host.App);
        host.OnAdd = _ =>
        {
            host.OnAdd = null;
            Stop(history);
            Assert.Same(host.App, Owner(history));
            if (reenable) Start(history, host.App);
            Assert.False(Active(history));
        };
        try
        {
            Start(history, host.App);
            Assert.False(Active(history));
            Assert.Null(Owner(history)); // No borrowed app root after deferred detach succeeds.
            Stop(history);
            Assert.Equal(0, host.ListenerCount);
            Assert.Null(Owner(history));
            Start(history, host.App);
            Start(history, host.App);
            Assert.True(Active(history));
            Assert.Equal(4, host.ListenerCount);
            Assert.All(host.Listeners.Values, list => Assert.Single(list));
        }
        finally
        {
            host.OnAdd = null;
            Stop(history, true);
        }
    }

    [Theory]
    [InlineData("zoom")]
    [InlineData("role")]
    [InlineData("highlight")]
    [InlineData("history")]
    public void StopWhileDetachingPreviousOwner_CannotTurnOriginalEnableIntoNewActivation(string kind)
    {
        var oldHost = new EventHost();
        var newHost = new EventHost();
        using var app = new AppScope(oldHost.App);
        var role = kind == "role" ? new CellSelectChangePro() : null;
        void Enable(Excel.Application owner)
        {
            if (role is not null) role.Enable(owner);
            else if (kind == "zoom") CellSelectChangeTip.Enable(owner);
            else Start(kind == "history", owner);
        }
        void Disable()
        {
            if (role is not null) role.Disable();
            else if (kind == "zoom") CellSelectChangeTip.Disable();
            else Stop(kind == "history");
        }
        bool IsActive() => role?.IsEnabled ?? (kind == "zoom" ? CellSelectChangeTip.IsActive : Active(kind == "history"));
        Enable(oldHost.App);
        oldHost.OnRemove = _ => { oldHost.OnRemove = null; Disable(); };
        try
        {
            Enable(newHost.App);
            Assert.False(IsActive());
            Assert.Equal(0, newHost.ListenerCount);
            Assert.Equal(0, oldHost.ListenerCount);
            Enable(newHost.App);
            Assert.True(IsActive());
            Assert.All(newHost.Listeners.Values, list => Assert.Single(list));
        }
        finally
        {
            oldHost.OnRemove = null;
            Disable();
            role?.Dispose();
        }
    }

    [Theory]
    [InlineData("zoom")]
    [InlineData("role")]
    [InlineData("highlight")]
    [InlineData("history")]
    public void StopInsideAddWithRemovalRefusal_RetainsOriginalOwnerAndNeverDuplicatesOnRetry(string kind)
    {
        var host = new EventHost { RefuseRemoval = true };
        var next = new EventHost();
        using var app = new AppScope(host.App);
        var role = kind == "role" ? new CellSelectChangePro() : null;
        if (role is not null) role.Disable();
        // The initial role subscription also needs a successful stop before the probe.
        if (role is not null) { host.RefuseRemoval = false; role.Disable(); host.RefuseRemoval = true; }
        void Enable(Excel.Application owner)
        {
            if (role is not null) role.Enable(owner);
            else if (kind == "zoom") CellSelectChangeTip.Enable(owner);
            else Start(kind == "history", owner);
        }
        void Disable()
        {
            if (role is not null) role.Disable();
            else if (kind == "zoom") CellSelectChangeTip.Disable();
            else Stop(kind == "history");
        }
        bool IsActive() => role?.IsEnabled ?? (kind == "zoom" ? CellSelectChangeTip.IsActive : Active(kind == "history"));
        host.OnAdd = name =>
        {
            if (name != (kind == "role" ? "SheetSelectionChange" : "WorkbookDeactivate")) return;
            host.OnAdd = null;
            Disable();
        };
        try
        {
            Enable(host.App);
            Assert.False(IsActive());
            Assert.Contains(host.Listeners, pair => pair.Value.Count != 0);
            Assert.NotNull(Record.Exception(() => Enable(next.App)));
            Assert.Equal(0, next.ListenerCount);
            Enable(host.App);
            Enable(host.App);
            Assert.True(IsActive());
            Assert.Equal(kind == "role" ? 1 : kind == "zoom" ? 3 : 4, host.ListenerCount);
            Assert.All(host.Listeners.Values, list => Assert.Single(list));
            host.RefuseRemoval = false;
            Disable();
            Assert.Equal(0, host.ListenerCount);
        }
        finally
        {
            host.OnAdd = null;
            host.RefuseRemoval = false;
            Disable();
            role?.Dispose();
        }
    }

    [Theory]
    [InlineData("zoom")]
    [InlineData("role")]
    [InlineData("highlight")]
    [InlineData("history")]
    public void ThrowingControllerAdd_PreservesOriginalExceptionAndUnknownRegistrationUntilStop(string kind)
    {
        var host = new EventHost();
        using var app = new AppScope(host.App);
        var role = kind == "role" ? new CellSelectChangePro() : null;
        role?.Disable();
        void Enable()
        {
            if (role is not null) role.Enable(host.App);
            else if (kind == "zoom") CellSelectChangeTip.Enable(host.App);
            else Start(kind == "history", host.App);
        }
        void Disable()
        {
            if (role is not null) role.Disable();
            else if (kind == "zoom") CellSelectChangeTip.Disable();
            else Stop(kind == "history");
        }
        var error = new InvalidOperationException("registered before add failure");
        host.AddFailure = error;
        try
        {
            var thrown = Record.Exception(Enable);
            Assert.NotNull(thrown);
            Assert.Same(error, thrown.GetBaseException()); // Real ComAwareEventInfo can wrap it again.
            Assert.Equal(1, host.ListenerCount);
            host.AddFailure = null;
            Enable();
            Assert.Equal(1, host.ListenerCount); // Unknown slot is not re-added.
            Disable();
            Assert.Equal(0, host.ListenerCount);
            Enable();
            Assert.All(host.Listeners.Values, list => Assert.Single(list));
        }
        finally
        {
            host.AddFailure = null;
            Disable();
            role?.Dispose();
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void HighlightStopWithOwnedSnapshot_RestoresOriginalFillAndExactScreenUpdating(bool finalShutdown)
    {
        var host = new EventHost();
        var screenUpdating = false;
        var reads = 0;
        var writes = new List<bool>();
        host.NonEventCall = (method, args) =>
        {
            if (method.Name == "get_ScreenUpdating") { reads++; return screenUpdating; }
            if (method.Name == "set_ScreenUpdating") { screenUpdating = (bool)args![0]!; writes.Add(screenUpdating); return null; }
            throw new InvalidOperationException(method.Name);
        };
        using var app = new AppScope(host.App);
        var fill = new HighlightFill(false, 123);
        var session = new HighlightColorSession(_ => fill, (_, value) => fill = value);
        session.Refresh([new(16, 5)], new(false, 999));
        var sessionField = typeof(CellHighlighter).GetField("_session", BindingFlags.Static | BindingFlags.NonPublic)!;
        var previous = sessionField.GetValue(null);
        sessionField.SetValue(null, session);
        try
        {
            CellHighlightController.Enable(host.App);
            Stop(false, finalShutdown);
            Assert.Equal(new HighlightFill(false, 123), fill);
            Assert.False(CellHighlighter.HasPendingRestoration);
            Assert.Equal(0, host.ListenerCount);
            Assert.Equal(1, reads);
            Assert.Equal(new[] { false, false }, writes);
            Assert.False(screenUpdating);
        }
        finally
        {
            Stop(false, true);
            sessionField.SetValue(null, previous);
        }
    }

    [Fact]
    public void HighlightDisableWithRefusedRestore_RetainsOriginalUntilSelectionRetry()
    {
        var host = new EventHost
        {
            NonEventCall = (method, _) => method.Name == "get_ScreenUpdating" ? false : null,
        };
        using var app = new AppScope(host.App);
        var fill = new HighlightFill(false, 123);
        var refuse = false;
        var session = new HighlightColorSession(_ => fill, (_, value) => { if (refuse) throw new InvalidOperationException("paint refused"); fill = value; });
        session.Refresh([new(16, 5)], new(false, 999));
        var field = typeof(CellHighlighter).GetField("_session", BindingFlags.Static | BindingFlags.NonPublic)!;
        var previous = field.GetValue(null);
        field.SetValue(null, session);
        try
        {
            CellHighlightController.Enable(host.App);
            refuse = true;
            CellHighlightController.Disable();
            Assert.True(CellHighlighter.HasPendingRestoration);
            Assert.Same(session, field.GetValue(null));
            Assert.Equal(new HighlightFill(false, 999), fill);
            Assert.Equal(4, host.ListenerCount);
            refuse = false;
            Assert.Single(host.Listeners["SheetSelectionChange"]).DynamicInvoke(null, null);
            Assert.Equal(new HighlightFill(false, 123), fill);
            Assert.False(CellHighlighter.HasPendingRestoration);
            Assert.Equal(0, host.ListenerCount);
        }
        finally
        {
            refuse = false;
            Stop(false, true);
            field.SetValue(null, previous);
        }
    }

    [Fact]
    public void HistoryStopInsideAdd_InvalidatesPreviouslyOwnedRefreshGeneration()
    {
        var host = new EventHost();
        using var app = new AppScope(host.App);
        var refresh = (HistoryRefreshQueue)typeof(CellGitHistoryController)
            .GetField("RefreshQueue", BindingFlags.Static | BindingFlags.NonPublic)!.GetValue(null)!;
        var generation = refresh.Begin();
        host.OnAdd = _ => { host.OnAdd = null; CellGitHistoryController.Disable(); };
        try
        {
            CellGitHistoryController.Enable(host.App);
            Assert.False(refresh.IsCurrent(generation));
            Assert.False(CellGitHistoryController.IsActive);
        }
        finally
        {
            host.OnAdd = null;
            CellGitHistoryController.Disable();
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void HighlightStopWithEmptySnapshot_ReleasesItsOwnerWithoutReadingApplication(bool finalShutdown)
    {
        var host = new EventHost();
        using var app = new AppScope(null!);
        var session = new HighlightColorSession(_ => throw new InvalidOperationException("no captured fill"), (_, _) => throw new InvalidOperationException("no fill write"));
        var field = typeof(CellHighlighter).GetField("_session", BindingFlags.Static | BindingFlags.NonPublic)!;
        var previous = field.GetValue(null);
        field.SetValue(null, session); // Real Highlight can leave this after its first Read throws.
        try
        {
            CellHighlightController.Enable(host.App);
            Stop(false, finalShutdown);
            Assert.Null(field.GetValue(null));
            Assert.Equal(0, host.ListenerCount);
        }
        finally
        {
            Stop(false, true);
            field.SetValue(null, previous);
        }
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public void KnownCancelledWorkbookClose_PreservesLiveFeatureAndOwnedWork(bool history, bool cancel)
    {
        var host = new EventHost();
        var hostReads = 0;
        host.NonEventCall = (method, _) =>
        {
            if (method.Name == "get_ScreenUpdating") { hostReads++; return false; }
            if (method.Name == "set_ScreenUpdating") return null;
            throw new InvalidOperationException(method.Name);
        };
        using var app = new AppScope(host.App);
        var fill = new HighlightFill(false, 123);
        var session = new HighlightColorSession(_ => fill, (_, value) => fill = value);
        session.Refresh([new(16, 5)], new(false, 999));
        var field = typeof(CellHighlighter).GetField("_session", BindingFlags.Static | BindingFlags.NonPublic)!;
        var previous = field.GetValue(null);
        if (!history) field.SetValue(null, session);
        var refresh = (HistoryRefreshQueue)typeof(CellGitHistoryController)
            .GetField("RefreshQueue", BindingFlags.Static | BindingFlags.NonPublic)!.GetValue(null)!;
        try
        {
            Start(history, host.App);
            var generation = refresh.Begin();
            object?[] args = [null, cancel];
            Assert.Single(host.Listeners["WorkbookBeforeClose"]).DynamicInvoke(args);
            Assert.Equal(cancel, args[1]);
            Assert.True(Active(history));
            Assert.Equal(4, host.ListenerCount);
            if (history)
                Assert.Equal(cancel, refresh.IsCurrent(generation));
            else
            {
                Assert.Equal(cancel ? new HighlightFill(false, 999) : new HighlightFill(false, 123), fill);
                Assert.Equal(cancel ? 0 : 1, hostReads);
                Assert.Equal(cancel, CellHighlighter.HasPendingRestoration);
                if (cancel) Assert.Same(session, field.GetValue(null));
            }
        }
        finally
        {
            Stop(history, true);
            if (!history) field.SetValue(null, previous);
        }
    }

    private static void Start(bool history, Excel.Application app)
    {
        if (history) CellGitHistoryController.Enable(app);
        else CellHighlightController.Enable(app);
    }

    private static void Stop(bool history, bool finalShutdown = false)
    {
        if (history) CellGitHistoryController.Disable();
        else if (finalShutdown)
            typeof(CellHighlightController).GetMethod("Shutdown", BindingFlags.Static | BindingFlags.NonPublic)!.Invoke(null, null);
        else CellHighlightController.Disable();
    }

    private static bool Active(bool history) => history ? CellGitHistoryController.IsActive
        : (bool)typeof(CellHighlightController).GetField("_active", BindingFlags.Static | BindingFlags.NonPublic)!.GetValue(null)!;
    private static object? Owner(bool history) => (history ? typeof(CellGitHistoryController) : typeof(CellHighlightController))
        .GetField("_app", BindingFlags.Static | BindingFlags.NonPublic)!.GetValue(null);

    private sealed class AppScope : IDisposable
    {
        private readonly PropertyInfo _property = typeof(AppServices).GetProperty(nameof(AppServices.App))!;
        private readonly object? _old;
        internal AppScope(Excel.Application app) { _old = _property.GetValue(null); _property.SetValue(null, app); }
        public void Dispose() => _property.SetValue(null, _old);
    }

    private sealed class EventHost
    {
        internal readonly Dictionary<string, List<Delegate>> Listeners = [];
        internal readonly Excel.Application App;
        internal int ListenerCount => Listeners.Values.Sum(list => list.Count);
        internal System.Action<string>? OnAdd;
        internal System.Action<string>? OnRemove;
        internal bool RefuseRemoval;
        internal Exception? AddFailure;
        internal Func<MethodInfo, object?[]?, object?>? NonEventCall;
        internal EventHost()
        {
            App = Proxy<Excel.Application>((method, args) =>
            {
                if (method.Name.StartsWith("add_", StringComparison.Ordinal))
                {
                    var name = method.Name[4..];
                    OnAdd?.Invoke(name);
                    if (!Listeners.TryGetValue(name, out var list)) Listeners[name] = list = [];
                    list.Add((Delegate)args![0]!);
                    if (AddFailure is not null) throw AddFailure;
                    return null;
                }
                if (method.Name.StartsWith("remove_", StringComparison.Ordinal))
                {
                    OnRemove?.Invoke(method.Name[7..]);
                    if (RefuseRemoval) throw new InvalidOperationException("injected remove refusal");
                    if (Listeners.TryGetValue(method.Name[7..], out var list))
                    {
                        var index = list.FindLastIndex(item => item.Equals((Delegate)args![0]!));
                        if (index >= 0) list.RemoveAt(index);
                    }
                    return null;
                }
                return NonEventCall is not null ? NonEventCall(method, args)
                    : throw new InvalidOperationException("Unexpected host read: " + method.Name);
            });
        }
    }

    private static T Proxy<T>(Func<MethodInfo, object?[]?, object?> call) where T : class
    {
        var result = DispatchProxy.Create<T, ExcelProxy>();
        ((ExcelProxy)(object)result).Call = call;
        return result;
    }
    public class ExcelProxy : DispatchProxy
    {
        internal Func<MethodInfo, object?[]?, object?> Call = null!;
        protected override object? Invoke(MethodInfo? method, object?[]? args) => Call(method!, args);
    }
}
