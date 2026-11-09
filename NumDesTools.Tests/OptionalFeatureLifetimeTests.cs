using System.Reflection;
using Excel = Microsoft.Office.Interop.Excel;

namespace NumDesTools.Tests;

[CollectionDefinition(nameof(OptionalFeatureLifetimeCollection), DisableParallelization = true)]
public sealed class OptionalFeatureLifetimeCollection { }

/// <summary>
/// Managed Excel event fakes: no Excel, COM activation or window construction.
/// A multicast list (not a delegate dictionary) exposes duplicate attachments.
/// </summary>
[Collection(nameof(OptionalFeatureLifetimeCollection))]
public sealed class OptionalFeatureLifetimeTests
{
    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public void OptionalStopInsideAdd_KeepsOwnerUntilReturnAndCannotReviveOldEnable(bool role, bool reenable)
    {
        var host = new EventHost();
        using var app = new AppScope(host.App);
        var preview = role ? new CellSelectChangePro() : null;
        void Start()
        {
            if (preview is not null) preview.Enable(host.App);
            else CellSelectChangeTip.Enable(host.App);
        }
        void Stop()
        {
            if (preview is not null) preview.Disable();
            else CellSelectChangeTip.Disable();
        }
        bool Active() => preview?.IsEnabled ?? CellSelectChangeTip.IsActive;
        bool Pending() => preview?.HasPendingCleanup ?? CellSelectChangeTip.HasPendingCleanup;
        if (role) Stop();
        host.OnAdd = _ =>
        {
            host.OnAdd = null;
            Stop();
            Assert.True(Pending()); // Add has not returned; losing the app here leaks listeners.
            if (reenable) Start();
            Assert.False(Active()); // Nested Enable is not a new activation.
        };
        try
        {
            Start();
            Assert.False(Active());
            Assert.False(Pending()); // Deferred cleanup completed when Add returned.
            Stop();
            Assert.Equal(0, host.ListenerCount);
            Assert.False(Pending());
            Start(); // A later, explicit Enable remains supported.
            Assert.True(Active());
            Assert.Equal(role ? 1 : 3, host.ListenerCount);
            Assert.All(host.Listeners.Values, list => Assert.Single(list));
            Assert.Null(ZoomInstance);
        }
        finally
        {
            host.OnAdd = null;
            Stop();
            preview?.Dispose();
            ResetZoomWithoutUi();
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ZoomStopInsideCutCopyMode_CannotUpgradeOldSelectionToRestartedGeneration(bool reenable)
    {
        var host = new EventHost();
        using var app = new AppScope(host.App);
        using var queue = new MacroQueueScope();
        var reads = 0;
        var target = Proxy<Excel.Range>((_, _) => { reads++; throw new InvalidOperationException("old target"); });
        host.NonEventCall = (method, _) =>
        {
            Assert.Equal("get_CutCopyMode", method.Name);
            CellSelectChangeTip.Disable();
            if (reenable) CellSelectChangeTip.Enable(host.App);
            return (Excel.XlCutCopyMode)0;
        };
        try
        {
            CellSelectChangeTip.Enable(host.App);
            CellSelectChangeTip.OnSelectionChange(null!, target);
            foreach (var pending in queue.Pending.ToArray()) pending();
            Assert.Equal(0, reads);
            Assert.Empty(queue.Pending); // Reject before queuing: old work never borrows a new ticket.
            Assert.Null(ZoomInstance);
        }
        finally
        {
            CellSelectChangeTip.Disable();
            ResetZoomWithoutUi();
        }
    }

    [Theory]
    [InlineData("get_ActiveSheet", "shutdown")]
    [InlineData("get_Name", "shutdown")]
    [InlineData("get_ActiveSheet", "disable")]
    [InlineData("get_Name", "disable")]
    [InlineData("get_ActiveSheet", "restart")]
    [InlineData("get_Name", "restart")]
    public void RoleStopInsideSheetRead_CannotPublishAutomaticOffFromRetiredEvent(string boundary, string stop)
    {
        var host = new EventHost();
        using var app = new AppScope(host.App);
        var notification = typeof(CellSelectChangePro).GetField("_notifyPreviewDisabled", BindingFlags.Static | BindingFlags.NonPublic)!;
        var previous = notification.GetValue(null);
        var notices = 0;
        var intentions = 0;
        var writes = 0;
        notification.SetValue(null, (System.Action)(() => notices++));
        CellSelectChangePro? preview = null;
        void Stop()
        {
            if (stop == "shutdown") preview!.Shutdown();
            else
            {
                preview!.Disable();
                if (stop == "restart") preview.Enable(host.App);
            }
        }
        var sheet = Proxy<Excel.Worksheet>((method, _) =>
        {
            Assert.Equal("get_Name", method.Name);
            if (boundary == method.Name) Stop();
            return "其他表";
        });
        host.NonEventCall = (method, _) =>
        {
            if (method.Name == "get_ActiveSheet")
            {
                if (boundary == method.Name) Stop();
                return sheet;
            }
            if (method.Name == "set_StatusBar") { writes++; return null; }
            throw new InvalidOperationException(method.Name);
        };
        preview = new CellSelectChangePro();
        preview.AutomaticallyDisabled += () => intentions++;
        try
        {
            Assert.Single(host.Listeners["SheetSelectionChange"]).DynamicInvoke(null, null);
            Assert.Equal(0, notices);
            Assert.Equal(0, intentions);
            Assert.Equal(0, writes);
            Assert.Equal(stop == "restart", preview.IsEnabled);
        }
        finally
        {
            preview.Dispose();
            notification.SetValue(null, previous);
        }
    }

    [Theory]
    [InlineData("get_Row", false)]
    [InlineData("get_Column", false)]
    [InlineData("get_Cells", false)]
    [InlineData("get_Row2", false)]
    [InlineData("get__Default", false)]
    [InlineData("get_Value2", false)]
    [InlineData("get_Range", false)]
    [InlineData("set_Value2", false)]
    [InlineData("ToString", false)]
    [InlineData("get_Row", true)]
    [InlineData("get_Column", true)]
    [InlineData("get_Cells", true)]
    [InlineData("get_Row2", true)]
    [InlineData("get__Default", true)]
    [InlineData("get_Value2", true)]
    [InlineData("get_Range", true)]
    [InlineData("set_Value2", true)]
    [InlineData("ToString", true)]
    public void RoleStopInsideSelectionBoundary_PerformsNoFurtherReadsOrWrites(string boundary, bool restart)
    {
        using var scenario = new RoleSelectionScenario(boundary, restart);
        scenario.Select();
        Assert.True(scenario.Stopped);
        Assert.Equal(0, scenario.OperationsAfterStop);
        Assert.Equal(restart, scenario.Preview.IsEnabled);
    }

    [Fact]
    public void RoleSuccessfulSelection_PreservesValueObjectAndStatusText()
    {
        using var scenario = new RoleSelectionScenario(null, false);
        scenario.Select();
        Assert.Same(scenario.RoleName, scenario.PreviewValue);
        Assert.Equal("角色：【角色甲】数据已经更新，右侧查看~！~→→→→→→→→→→→→→→→~！~", scenario.Status);
        Assert.True(scenario.Preview.IsEnabled);
    }

    [Theory]
    [InlineData("detach", false)]
    [InlineData("caption", false)]
    [InlineData("intent", false)]
    [InlineData("detach", true)]
    [InlineData("caption", true)]
    [InlineData("intent", true)]
    public void RoleAutomaticOff_RevalidatesAfterDetachAndEachNotification(string boundary, bool restart)
    {
        var host = new EventHost();
        using var app = new AppScope(host.App);
        var sheet = Proxy<Excel.Worksheet>((method, _) => method.Name == "get_Name"
            ? "其他表" : throw new InvalidOperationException(method.Name));
        var statusWrites = 0;
        host.NonEventCall = (method, _) => method.Name switch
        {
            "get_ActiveSheet" => sheet,
            "set_StatusBar" => CountStatus(),
            _ => throw new InvalidOperationException(method.Name),
        };
        object? CountStatus() { statusWrites++; return null; }
        var preview = new CellSelectChangePro();
        void Stop()
        {
            if (restart) { preview.Disable(); preview.Enable(host.App); }
            else preview.Shutdown();
        }
        var notification = typeof(CellSelectChangePro).GetField("_notifyPreviewDisabled", BindingFlags.Static | BindingFlags.NonPublic)!;
        var previous = notification.GetValue(null);
        var captions = 0;
        var intents = 0;
        var laterIntents = 0;
        notification.SetValue(null, (System.Action)(() => { captions++; if (boundary == "caption") Stop(); }));
        preview.AutomaticallyDisabled += () => { intents++; if (boundary == "intent") Stop(); };
        preview.AutomaticallyDisabled += () => laterIntents++;
        if (boundary == "detach") host.OnRemove = _ => { host.OnRemove = null; Stop(); };
        try
        {
            Assert.Single(host.Listeners["SheetSelectionChange"]).DynamicInvoke(null, null);
            Assert.Equal(boundary == "detach" ? 0 : 1, captions);
            Assert.Equal(boundary == "intent" ? 1 : 0, intents);
            Assert.Equal(0, laterIntents);
            Assert.Equal(0, statusWrites);
        }
        finally
        {
            host.OnRemove = null;
            preview.Dispose();
            notification.SetValue(null, previous);
        }
    }

    [Theory]
    [InlineData(15, 5, false, "当前行不是角色数据行，另选一行")]
    [InlineData(16, 4, false, "当前行不是角色数据行，另选一行")]
    [InlineData(16, 22, false, "当前行不是角色数据行，另选一行")]
    [InlineData(16, 5, true, "当前行没有角色数据，另选一行")]
    public void RoleNonPreviewSelection_PreservesOriginalStatusAndNeverWritesX1(int row, int column, bool empty, string expected)
    {
        using var scenario = new RoleSelectionScenario(null, false, row, column, empty);
        scenario.Select();
        Assert.Equal(expected, scenario.Status);
        Assert.Null(scenario.PreviewValue);
        Assert.True(scenario.Preview.IsEnabled);
    }

    private sealed class RoleSelectionScenario : IDisposable
    {
        internal readonly CellSelectChangePro Preview;
        internal readonly object? RoleName;
        internal object? PreviewValue;
        internal object? Status;
        internal bool Stopped;
        internal int OperationsAfterStop;
        private readonly EventHost _host = new();
        private readonly AppScope _app;
        private readonly string _previousCaption;
        private readonly Excel.Range _selection;
        internal RoleSelectionScenario(string? boundary, bool restart, int row = 16, int column = 5, bool empty = false)
        {
            _app = new AppScope(_host.App);
            _previousCaption = NumDesAddIn.LabelTextRoleDataPreview;
            NumDesAddIn.LabelTextRoleDataPreview = "角色数据预览：开启";
            void Boundary(string name)
            {
                if (Stopped) OperationsAfterStop++;
                if (name != boundary || Stopped) return;
                Stopped = true;
                Preview!.Disable();
                if (restart) Preview.Enable(_host.App);
            }
            RoleName = empty ? null : new CallbackText(() => Boundary("ToString"), "角色甲");
            var previewCell = Proxy<Excel.Range>((method, args) =>
            {
                if (method.Name == "set_Value2") PreviewValue = args![0];
                Boundary(method.Name);
                Assert.Equal("set_Value2", method.Name);
                return null;
            });
            var roleCell = Proxy<Excel.Range>((method, _) =>
            {
                Boundary(method.Name);
                Assert.Equal("get_Value2", method.Name);
                return RoleName;
            });
            var cells = Proxy<Excel.Range>((method, _) =>
            {
                Boundary(method.Name);
                Assert.Equal("get__Default", method.Name);
                return roleCell;
            });
            var sheet = Proxy<Excel.Worksheet>((method, _) =>
            {
                Boundary(method.Name);
                return method.Name switch
                {
                    "get_Name" => "角色基础",
                    "get_Cells" => cells,
                    "get_Range" => previewCell,
                    _ => throw new InvalidOperationException(method.Name),
                };
            });
            var rowReads = 0;
            _selection = Proxy<Excel.Range>((method, _) =>
            {
                Boundary(method.Name == "get_Row" && ++rowReads > 1 ? "get_Row2" : method.Name);
                return method.Name switch
                {
                    "get_Row" => row,
                    "get_Column" => column,
                    _ => throw new InvalidOperationException(method.Name),
                };
            });
            _host.NonEventCall = (method, args) =>
            {
                Boundary(method.Name);
                if (method.Name == "get_ActiveSheet") return sheet;
                if (method.Name == "set_StatusBar") { Status = args![0]; return null; }
                throw new InvalidOperationException(method.Name);
            };
            Preview = new CellSelectChangePro();
        }
        internal void Select() => Assert.Single(_host.Listeners["SheetSelectionChange"]).DynamicInvoke(null, _selection);
        public void Dispose()
        {
            Preview.Dispose();
            NumDesAddIn.LabelTextRoleDataPreview = _previousCaption;
            _app.Dispose();
        }
    }

    private sealed class CallbackText(System.Action callback, string text)
    {
        public override string ToString() { callback(); return text; }
    }

    [Fact]
    public void ZoomEnableTwice_AttachesEachListenerOnlyOnce()
    {
        var host = new EventHost();
        try
        {
            CellSelectChangeTip.Enable(host.App);
            CellSelectChangeTip.Enable(host.App);
            Assert.Equal(3, host.ListenerCount);
            Assert.All(host.Listeners.Values, list => Assert.Single(list));
        }
        finally
        {
            // Also safe against the unfixed implementation, whose Disable
            // constructs a native form. No production/UI constructor is called.
            ResetZoomWithoutUi();
        }
    }

    [Fact]
    public void ZoomDisableWithoutBubble_DetachesWithoutConstructingWindow()
    {
        var host = new EventHost();
        try
        {
            CellSelectChangeTip.Enable(host.App);
            var failure = Record.Exception(CellSelectChangeTip.Disable);
            Assert.Equal(0, host.ListenerCount);
            Assert.Null(failure);
            Assert.Null(ZoomInstance);
            CellSelectChangeTip.Disable();
        }
        finally
        {
            ResetZoomWithoutUi();
        }
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public void ZoomQueuedBeforeStop_IsRejectedEvenAfterReenable(bool disposeWindow, bool reenable)
    {
        var host = new EventHost
        {
            NonEventCall = (method, _) => method.Name == "get_CutCopyMode"
                ? (Excel.XlCutCopyMode)0
                : throw new InvalidOperationException(method.Name),
        };
        using var app = new AppScope(host.App);
        using var queue = new MacroQueueScope();
        var rangeReads = 0;
        var range = Proxy<Excel.Range>((_, _) =>
        {
            rangeReads++;
            throw new InvalidOperationException("A retired selection must not be read");
        });
        try
        {
            CellSelectChangeTip.Enable(host.App);
            CellSelectChangeTip.OnSelectionChange(null!, range);
            var queued = Assert.Single(queue.Pending);
            if (disposeWindow)
                CellSelectChangeTip.DisposeInstance();
            else
                CellSelectChangeTip.Disable();
            if (reenable)
                CellSelectChangeTip.Enable(host.App);
            var failure = Record.Exception(queued);
            Assert.Equal(0, rangeReads);
            Assert.Null(failure);
            Assert.Null(ZoomInstance);
        }
        finally
        {
            CellSelectChangeTip.Disable();
            ResetZoomWithoutUi();
        }
    }

    [Theory]
    [InlineData("SheetSelectionChange", false)]
    [InlineData("WindowDeactivate", false)]
    [InlineData("WorkbookDeactivate", false)]
    [InlineData("SheetSelectionChange", true)]
    [InlineData("WindowDeactivate", true)]
    [InlineData("WorkbookDeactivate", true)]
    public void ZoomDetachRefused_RetainsOwnerAndRetriesWithoutDuplicateEnable(string refusedEvent, bool reenable)
    {
        var host = new EventHost { RefuseRemoval = refusedEvent, RefuseOnce = true };
        using var app = new AppScope(host.App);
        try
        {
            CellSelectChangeTip.Enable(host.App);
            var failure = Record.Exception(CellSelectChangeTip.Disable);
            Assert.Null(failure);
            Assert.Single(host.Listeners[refusedEvent]);
            Assert.Equal(1, host.ListenerCount);
            Assert.Same(host.App, typeof(CellSelectChangeTip)
                .GetField("_app", BindingFlags.Static | BindingFlags.NonPublic)!.GetValue(null));
            if (reenable)
            {
                CellSelectChangeTip.Enable(host.App);
                CellSelectChangeTip.Enable(host.App);
                Assert.Equal(3, host.ListenerCount);
                Assert.All(host.Listeners.Values, list => Assert.Single(list));
            }
            CellSelectChangeTip.Disable();
            CellSelectChangeTip.Disable();
            Assert.Equal(0, host.ListenerCount);
            Assert.Same(host.App, AppServices.App); // Borrowed application is not cleared/released.
        }
        finally
        {
            host.RefuseRemoval = null;
            CellSelectChangeTip.Disable();
            ResetZoomWithoutUi();
        }
    }

    [Theory]
    [InlineData("WindowDeactivate", false)]
    [InlineData("WorkbookDeactivate", false)]
    [InlineData("WindowDeactivate", true)]
    [InlineData("WorkbookDeactivate", true)]
    public void ZoomDeactivation_RetiresQueuedShowWithoutCreatingWindow(string eventName, bool stopped)
    {
        var host = new EventHost
        {
            NonEventCall = (method, _) => method.Name == "get_CutCopyMode"
                ? (Excel.XlCutCopyMode)0 : throw new InvalidOperationException(method.Name),
        };
        using var app = new AppScope(host.App);
        using var queue = new MacroQueueScope();
        var reads = 0;
        var range = Proxy<Excel.Range>((_, _) =>
        {
            reads++;
            throw new InvalidOperationException("retired target");
        });
        try
        {
            CellSelectChangeTip.Enable(host.App);
            CellSelectChangeTip.OnSelectionChange(null!, range);
            var queued = Assert.Single(queue.Pending);
            var deactivate = Assert.Single(host.Listeners[eventName]);
            if (stopped)
                CellSelectChangeTip.Disable();
            var failure = Record.Exception(() => deactivate.DynamicInvoke(
                eventName == "WindowDeactivate" ? [null, null] : new object?[] { null }));
            Assert.Null(failure);
            Assert.Null(Record.Exception(queued));
            Assert.Equal(0, reads);
            Assert.Null(ZoomInstance);
        }
        finally
        {
            CellSelectChangeTip.Disable();
            ResetZoomWithoutUi();
        }
    }

    [Fact]
    public void RoleDispose_DetachesSelectionAndRejectsCapturedLateCallback()
    {
        var host = new EventHost();
        using var app = new AppScope(host.App);
        var preview = new CellSelectChangePro();
        var late = Assert.Single(host.Listeners["SheetSelectionChange"]);
        try
        {
            if (preview is IDisposable disposable)
                disposable.Dispose();
            Assert.Equal(0, host.ListenerCount);
            Assert.Null(Record.Exception(() => late.DynamicInvoke(null, null)));
            Assert.Same(host.App, AppServices.App);
            if (preview is IDisposable again)
                again.Dispose();
        }
        finally
        {
            if (preview is IDisposable cleanup)
                cleanup.Dispose();
        }
    }

    [Fact]
    public void RoleDisableEnable_IsIdempotentAndRejectsStoppedCallbacks()
    {
        var host = new EventHost();
        using var app = new AppScope(host.App);
        var preview = new CellSelectChangePro();
        var late = Assert.Single(host.Listeners["SheetSelectionChange"]);
        try
        {
            RoleCall(preview, "Disable");
            RoleCall(preview, "Disable");
            Assert.Equal(0, host.ListenerCount);
            Assert.Null(Record.Exception(() => late.DynamicInvoke(null, null)));
            RoleCall(preview, "Enable", host.App);
            RoleCall(preview, "Enable", host.App);
            Assert.Single(host.Listeners["SheetSelectionChange"]);
            RoleCall(preview, "Disable");
            Assert.Equal(0, host.ListenerCount);
        }
        finally
        {
            preview.Dispose();
        }
    }

    [Fact]
    public void RoleDisposeRefusal_RequiresSuccessfulShutdownBeforeDroppingOwner()
    {
        var host = new EventHost { RefuseRemoval = "SheetSelectionChange", RefuseOnce = true };
        using var app = new AppScope(host.App);
        var preview = new CellSelectChangePro();
        var late = Assert.Single(host.Listeners["SheetSelectionChange"]);
        try
        {
            Assert.Null(Record.Exception(preview.Dispose));
            Assert.Equal(1, host.ListenerCount);
            Assert.True(preview.HasPendingCleanup);
            Assert.False(preview.IsEnabled);
            Assert.Null(Record.Exception(() => late.DynamicInvoke(null, null)));
            var complete = RoleCall(preview, "Shutdown");
            Assert.Equal(0, host.ListenerCount);
            Assert.Equal(true, complete);
            Assert.False(preview.HasPendingCleanup);
            Assert.Throws<ObjectDisposedException>(() => preview.Enable(host.App));
            Assert.Same(host.App, AppServices.App);
        }
        finally
        {
            host.RefuseRemoval = null;
            preview.Dispose();
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void OptionalOwnerReplacement_WaitsForDetachAndRejectsOldHostCallbacks(bool role)
    {
        var oldHost = new EventHost { RefuseRemoval = "SheetSelectionChange" };
        var nextHost = new EventHost();
        using var app = new AppScope(oldHost.App);
        CellSelectChangePro? preview = role ? new CellSelectChangePro() : null;
        void Start(Excel.Application owner)
        {
            if (preview is not null) preview.Enable(owner);
            else CellSelectChangeTip.Enable(owner);
        }
        void Stop()
        {
            if (preview is not null) preview.Disable();
            else CellSelectChangeTip.Disable();
        }
        try
        {
            Start(oldHost.App);
            var oldSelection = Assert.Single(oldHost.Listeners["SheetSelectionChange"]);
            Assert.NotNull(Record.Exception(() => Start(nextHost.App)));
            Assert.Equal(0, nextHost.ListenerCount);
            Assert.Equal(1, oldHost.ListenerCount);
            oldHost.RefuseRemoval = null;
            Start(nextHost.App);
            Assert.Equal(0, oldHost.ListenerCount);
            Assert.Equal(role ? 1 : 3, nextHost.ListenerCount);
            // An event already handed to a retired host must not read the new host.
            Assert.Null(Record.Exception(() => oldSelection.DynamicInvoke(null, null)));
            Stop();
            Assert.Equal(0, nextHost.ListenerCount);
        }
        finally
        {
            oldHost.RefuseRemoval = null;
            Stop();
            preview?.Dispose();
            ResetZoomWithoutUi();
        }
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    [InlineData(true, true)]
    public void ZoomStopDuringMacroRead_CannotConstructOrShowABubble(bool disposeWindow, bool stopInTextConversion)
    {
        var host = new EventHost
        {
            NonEventCall = (method, _) => method.Name == "get_CutCopyMode"
                ? (Excel.XlCutCopyMode)0 : throw new InvalidOperationException(method.Name),
        };
        using var app = new AppScope(host.App);
        using var queue = new MacroQueueScope();
        void Stop()
        {
            if (disposeWindow) CellSelectChangeTip.DisposeInstance();
            else CellSelectChangeTip.Disable();
        }
        var count = Proxy<Excel.Range>((method, _) => method.Name == "get_Count"
            ? 1 : throw new InvalidOperationException(method.Name));
        var range = Proxy<Excel.Range>((method, _) =>
        {
            if (method.Name is "get_Rows" or "get_Columns") return count;
            if (method.Name == "get_Value")
            {
                if (stopInTextConversion) return new StoppingText(Stop);
                Stop();
                return "retired value";
            }
            throw new InvalidOperationException(method.Name);
        });
        try
        {
            CellSelectChangeTip.Enable(host.App);
            CellSelectChangeTip.OnSelectionChange(null!, range);
            Assert.Null(Record.Exception(Assert.Single(queue.Pending)));
            Assert.Null(ZoomInstance);
        }
        finally
        {
            CellSelectChangeTip.Disable();
            ResetZoomWithoutUi();
        }
    }

    [Fact]
    public void RoleAutomaticOffOnOtherSheet_DetachesItsSelectionListener()
    {
        var sheet = Proxy<Excel.Worksheet>((method, _) => method.Name == "get_Name"
            ? "其他表" : throw new InvalidOperationException(method.Name));
        var statusWrites = 0;
        var host = new EventHost
        {
            NonEventCall = (method, _) =>
            {
                if (method.Name == "get_ActiveSheet") return sheet;
                if (method.Name == "set_StatusBar") { statusWrites++; return null; }
                throw new InvalidOperationException(method.Name);
            },
        };
        using var app = new AppScope(host.App);
        var notification = typeof(CellSelectChangePro).GetField("_notifyPreviewDisabled", BindingFlags.Static | BindingFlags.NonPublic);
        var previous = notification?.GetValue(null);
        var notices = 0;
        notification?.SetValue(null, (System.Action)(() => notices++));
        var preview = new CellSelectChangePro();
        try
        {
            Assert.Single(host.Listeners["SheetSelectionChange"]).DynamicInvoke(null, null);
            Assert.Equal(0, host.ListenerCount);
            Assert.False(preview.IsEnabled);
            Assert.Equal(1, notices);
            Assert.Equal(1, statusWrites);
        }
        finally
        {
            preview.Dispose();
            notification?.SetValue(null, previous);
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void OptionalDetachFailure_IsReportedUntilSuccessfulRetry(bool role)
    {
        var host = new EventHost { RefuseRemoval = "SheetSelectionChange" };
        using var app = new AppScope(host.App);
        var preview = role ? new CellSelectChangePro() : null;
        void Stop()
        {
            if (preview is not null) preview.Disable();
            else CellSelectChangeTip.Disable();
        }
        IReadOnlyList<Exception> Failures() =>
            (IReadOnlyList<Exception>?) (role ? typeof(CellSelectChangePro) : typeof(CellSelectChangeTip))
                .GetProperty("DetachFailures")?.GetValue(preview) ?? Array.Empty<Exception>();
        try
        {
            if (!role) CellSelectChangeTip.Enable(host.App);
            Stop();
            Assert.Single(Failures());
            Exception cause = Failures()[0];
            while (cause is TargetInvocationException { InnerException: not null }) cause = cause.InnerException;
            Assert.Same(host.RemovalFailure, cause);
            Assert.Equal(1, host.ListenerCount);
            host.RefuseRemoval = null;
            Stop();
            Assert.Empty(Failures());
            Assert.Equal(0, host.ListenerCount);
        }
        finally
        {
            host.RefuseRemoval = null;
            Stop();
            preview?.Dispose();
            ResetZoomWithoutUi();
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ZoomStop_ReleasesQueuedRangeBeforeMacroQueueDrains(bool disposeWindow)
    {
        var host = new EventHost
        {
            NonEventCall = (method, _) => method.Name == "get_CutCopyMode"
                ? (Excel.XlCutCopyMode)0 : throw new InvalidOperationException(method.Name),
        };
        using var app = new AppScope(host.App);
        using var queue = new MacroQueueScope();
        try
        {
            CellSelectChangeTip.Enable(host.App);
            var target = QueueWeakTarget();
            Assert.Single(queue.Pending);
            if (disposeWindow) CellSelectChangeTip.DisposeInstance();
            else CellSelectChangeTip.Disable();
            for (var i = 0; i < 3; i++) { GC.Collect(); GC.WaitForPendingFinalizers(); GC.Collect(); }
            Assert.False(target.IsAlive);
            // Excel-DNA may retain the callback until it drains: the callback
            // itself survives but no longer owns the borrowed selection RCW.
            Assert.Null(Record.Exception(Assert.Single(queue.Pending)));
        }
        finally
        {
            CellSelectChangeTip.Disable();
            ResetZoomWithoutUi();
        }
    }

    [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.NoInlining)]
    private static WeakReference QueueWeakTarget()
    {
        var target = Proxy<Excel.Range>((method, _) => throw new InvalidOperationException("retired target " + method.Name));
        CellSelectChangeTip.OnSelectionChange(null!, target);
        return new WeakReference(target);
    }

    [Fact]
    public void ZoomAfterLastWorkbookStop_RestartsAndProcessesFreshSelections()
    {
        var host = new EventHost
        {
            NonEventCall = (method, _) => method.Name == "get_CutCopyMode"
                ? (Excel.XlCutCopyMode)0 : throw new InvalidOperationException(method.Name),
        };
        using var app = new AppScope(host.App);
        using var queue = new MacroQueueScope();
        var count = Proxy<Excel.Range>((method, _) => method.Name == "get_Count"
            ? 1 : throw new InvalidOperationException(method.Name));
        var emptyReads = 0;
        var empty = Proxy<Excel.Range>((method, _) =>
        {
            if (method.Name is "get_Rows" or "get_Columns") return count;
            if (method.Name == "get_Value") { emptyReads++; return null; }
            throw new InvalidOperationException(method.Name);
        });
        var unreadableReads = 0;
        var unreadable = Proxy<Excel.Range>((_, _) =>
        {
            unreadableReads++;
            throw new InvalidOperationException("Injected stale range");
        });
        try
        {
            CellSelectChangeTip.Enable(host.App);
            CellSelectChangeTip.Disable();
            CellSelectChangeTip.DisposeInstance();
            CellSelectChangeTip.Enable(host.App);
            CellSelectChangeTip.Enable(host.App);
            CellSelectChangeTip.OnSelectionChange(null!, empty);
            CellSelectChangeTip.OnSelectionChange(null!, unreadable);
            Assert.Equal(2, queue.Pending.Count);
            Assert.Null(Record.Exception(queue.Pending[0]));
            Assert.Null(Record.Exception(queue.Pending[1]));
            Assert.Equal(1, emptyReads);
            Assert.Equal(1, unreadableReads);
            Assert.Equal(3, host.ListenerCount);
            Assert.Null(ZoomInstance);
        }
        finally
        {
            CellSelectChangeTip.Disable();
            ResetZoomWithoutUi();
        }
    }

    [Fact]
    public void RoleReenableAfterDetachRefusal_ReusesOneListenerAndRemainsRestartable()
    {
        var host = new EventHost { RefuseRemoval = "SheetSelectionChange", RefuseOnce = true };
        using var app = new AppScope(host.App);
        var preview = new CellSelectChangePro();
        try
        {
            preview.Disable();
            Assert.True(preview.HasPendingCleanup);
            Assert.Single(host.Listeners["SheetSelectionChange"]);
            preview.Enable(host.App);
            preview.Enable(host.App);
            Assert.True(preview.IsEnabled);
            Assert.Single(host.Listeners["SheetSelectionChange"]);
            preview.Disable();
            Assert.Equal(0, host.ListenerCount);
            preview.Enable(host.App);
            Assert.Single(host.Listeners["SheetSelectionChange"]);
            Assert.True(preview.Shutdown());
            Assert.True(preview.Shutdown());
            Assert.Equal(0, host.ListenerCount);
        }
        finally
        {
            host.RefuseRemoval = null;
            preview.Dispose();
        }
    }

    [Fact]
    public void InactiveStops_RequireNeitherApplicationNorWindow()
    {
        var host = new EventHost();
        CellSelectChangePro preview;
        using (new AppScope(host.App)) preview = new CellSelectChangePro();
        using var noApplication = new AppScope(null!);
        try
        {
            Assert.True(preview.Shutdown());
            Assert.True(preview.Shutdown());
            CellSelectChangeTip.Disable();
            CellSelectChangeTip.DisposeInstance();
            CellSelectChangeTip.Disable();
            CellSelectChangeTip.DisposeInstance();
            Assert.False(CellSelectChangeTip.IsActive);
            Assert.False(CellSelectChangeTip.HasPendingCleanup);
            Assert.Null(ZoomInstance);
            Assert.Equal(0, host.ListenerCount);
        }
        finally
        {
            preview.Dispose();
            ResetZoomWithoutUi();
        }
    }

    [Fact]
    public void RoleAutomaticOff_ReportsIntentButHostDisableDoesNot()
    {
        var sheet = Proxy<Excel.Worksheet>((method, _) => method.Name == "get_Name"
            ? "其他表" : throw new InvalidOperationException(method.Name));
        var host = new EventHost
        {
            NonEventCall = (method, _) => method.Name switch
            {
                "get_ActiveSheet" => sheet,
                "set_StatusBar" => null,
                _ => throw new InvalidOperationException(method.Name),
            },
        };
        using var app = new AppScope(host.App);
        var notification = typeof(CellSelectChangePro).GetField("_notifyPreviewDisabled", BindingFlags.Static | BindingFlags.NonPublic)!;
        var previous = notification.GetValue(null);
        var notices = 0;
        notification.SetValue(null, (System.Action)(() => notices++));
        var preview = new CellSelectChangePro();
        var automaticOff = 0;
        var automaticEvent = typeof(CellSelectChangePro).GetEvent("AutomaticallyDisabled");
        System.Action onAutomaticOff = () =>
        {
            Assert.False(preview.IsEnabled);
            Assert.Equal(1, notices); // Parent persistence sees the already-closed caption.
            automaticOff++;
        };
        automaticEvent?.AddEventHandler(preview, onAutomaticOff);
        try
        {
            preview.Disable(); // AutoClose/reload stop must not erase persisted enable intent.
            Assert.Equal(0, notices);
            Assert.Equal(0, automaticOff);
            preview.Enable(host.App);
            var selection = Assert.Single(host.Listeners["SheetSelectionChange"]);
            selection.DynamicInvoke(null, null);
            Assert.Equal(1, automaticOff);
            selection.DynamicInvoke(null, null);
            Assert.Equal(1, automaticOff);
            Assert.Equal(0, host.ListenerCount);
        }
        finally
        {
            automaticEvent?.RemoveEventHandler(preview, onAutomaticOff);
            preview.Dispose();
            notification.SetValue(null, previous);
        }
    }

    private sealed class StoppingText(System.Action stop)
    {
        public override string ToString() { stop(); return "retired value"; }
    }

    private static object? RoleCall(CellSelectChangePro preview, string method, params object?[] args) =>
        typeof(CellSelectChangePro).GetMethod(method)?.Invoke(preview, args);

    private static object? ZoomInstance => typeof(CellSelectChangeTip)
        .GetField("_instance", BindingFlags.Static | BindingFlags.NonPublic)!.GetValue(null);

    private static void ResetZoomWithoutUi()
    {
        foreach (var name in new[] { "_app", "_subscriptions", "_subscriptionTicket" })
            typeof(CellSelectChangeTip)
                .GetField(name, BindingFlags.Static | BindingFlags.NonPublic)
                ?.SetValue(null, null);
        typeof(CellSelectChangeTip).GetField("_active", BindingFlags.Static | BindingFlags.NonPublic)?.SetValue(null, false);
    }

    private sealed class AppScope : IDisposable
    {
        private readonly PropertyInfo _property = typeof(AppServices).GetProperty(nameof(AppServices.App))!;
        private readonly object? _old;
        internal AppScope(Excel.Application app)
        {
            _old = _property.GetValue(null);
            _property.SetValue(null, app);
        }
        public void Dispose() => _property.SetValue(null, _old);
    }

    private sealed class MacroQueueScope : IDisposable
    {
        internal readonly List<System.Action> Pending;
        private readonly FieldInfo? _field;
        private readonly object? _old;
        internal MacroQueueScope()
        {
            _field = typeof(CellSelectChangeTip).GetField("_queueMacro", BindingFlags.Static | BindingFlags.NonPublic);
            if (_field is not null)
            {
                Pending = [];
                _old = _field.GetValue(null);
                _field.SetValue(null, (System.Action<System.Action>)Pending.Add);
            }
            else
            {
                // The original source has no scheduler seam. Its source-linked
                // RED harness supplies only Excel-DNA's external queue boundary.
                System.Runtime.CompilerServices.RuntimeHelpers.RunClassConstructor(
                    typeof(ExcelDna.Integration.ExcelAsyncUtil).TypeHandle);
                Pending = (List<System.Action>)AppContext.GetData("OptionalLifetimeHarness.MacroQueue")!;
                Assert.NotNull(Pending);
                Pending.Clear();
            }
        }
        public void Dispose()
        {
            Pending.Clear();
            if (_field is not null)
                _field.SetValue(null, _old);
        }
    }

    private sealed class EventHost
    {
        internal readonly Dictionary<string, List<Delegate>> Listeners = [];
        internal readonly Excel.Application App;
        internal int ListenerCount => Listeners.Values.Sum(list => list.Count);
        internal Func<MethodInfo, object?[]?, object?>? NonEventCall;
        internal System.Action<string>? OnAdd;
        internal System.Action<string>? OnRemove;
        internal string? RefuseRemoval;
        internal bool RefuseOnce;
        internal readonly Exception RemovalFailure = new InvalidOperationException("injected unsubscribe refusal before removal");

        internal EventHost()
        {
            App = Proxy<Excel.Application>((method, args) =>
            {
                if (method.Name.StartsWith("add_", StringComparison.Ordinal))
                {
                    var name = method.Name[4..];
                    OnAdd?.Invoke(name);
                    if (!Listeners.TryGetValue(name, out var list))
                        Listeners[name] = list = [];
                    list.Add((Delegate)args![0]!);
                    return null;
                }
                if (method.Name.StartsWith("remove_", StringComparison.Ordinal))
                {
                    var name = method.Name[7..];
                    OnRemove?.Invoke(name);
                    if (RefuseRemoval == name)
                    {
                        if (RefuseOnce)
                            RefuseRemoval = null;
                        throw RemovalFailure;
                    }
                    if (Listeners.TryGetValue(name, out var list))
                    {
                        var index = list.FindLastIndex(item => item.Equals((Delegate)args![0]!));
                        if (index >= 0)
                            list.RemoveAt(index); // Match managed multicast remove-one semantics.
                    }
                    return null;
                }
                return NonEventCall is not null
                    ? NonEventCall(method, args)
                    : throw new InvalidOperationException("Unexpected host access: " + method.Name);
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
