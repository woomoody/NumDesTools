using System.Collections;
using System.Reflection;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using Excel = Microsoft.Office.Interop.Excel;
using Office = Microsoft.Office.Core;

namespace NumDesTools.Tests;

[CollectionDefinition("Menu workbook lifetime", DisableParallelization = true)]
public sealed class MenuWorkbookLifetimeCollection { }

[Collection("Menu workbook lifetime")]
public sealed class MenuWorkbookLifetimeTests
{
    [Fact]
    public void BeforeClose_RetiresOriginalMenuBeforeFirstBusinessHostRead()
    {
        using var host = new MenuHost();
        host.SeedButton();
        host.BusinessRead = () => host.OwnerAlive = false;

        Assert.False(host.Close());

        Assert.False(host.PendingAtBusinessRead);
        Assert.False(host.InitialManager.HasPendingCleanup);
        Assert.Empty(host.Items);
        Assert.Equal(1, host.Deletes);
    }

    [Fact]
    public void BeforeClose_KnownCancellationDoesNotReadHostOrRetireMenu()
    {
        using var host = new MenuHost();
        host.SeedButton();
        host.BusinessRead = () =>
            throw new InvalidOperationException("Known cancel must be read-free.");

        Assert.True(host.Close(true));

        Assert.True(host.InitialManager.HasPendingCleanup);
        Assert.Equal(0, host.Deletes);
        Assert.Single(host.Items);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AfterClose_NextMenuEventRebuildsButBusinessReentryDoesNot(bool rightClick)
    {
        using var host = new MenuHost();
        host.SeedButton();
        var oldAdds = host.Adds;
        host.BusinessRead = () =>
        {
            host.Selection();
            host.RightClick();
            Assert.Equal(oldAdds, host.Adds);
        };

        Assert.False(host.Close());
        Assert.Empty(host.Items);
        // Excel may close, or its later Save dialog may cancel. Either way the
        // next independent menu event must be able to create an owned menu.
        if (rightClick)
            host.RightClick();
        else
            host.Selection();

        Assert.NotSame(host.InitialManager, Field("_menuManager").GetValue(host.Root));
        Assert.Equal(oldAdds + 1, host.Adds);
        Assert.Single(host.Items);
    }

    [Fact]
    public void BeforeClose_UnknownOwnerRetainsOriginalFailureAndNextEventRetriesExactManager()
    {
        using var host = new MenuHost();
        host.SeedButton();
        var failure = new COMException("original Delete refusal", unchecked((int)0x800A01A8));
        host.DeleteFailure = failure;
        host.OwnerAlive = false;
        var cancel = false;

        var error = Assert.Throws<AggregateException>(() => host.CloseDirect(ref cancel));

        Assert.True(cancel);
        Assert.Same(host.InitialManager, Field("_menuManager").GetValue(host.Root));
        Assert.Same(failure, Assert.Single(host.InitialManager.CleanupFailures));
        Assert.Contains(error.InnerExceptions, e => ReferenceEquals(e.GetBaseException(), failure));
        Assert.Equal(0, host.BusinessReads);
        Assert.Single(host.Items);
        // This is recovery of the retained original owner, not a fresh same-name bar.
        host.OwnerAlive = true;
        host.DeleteFailure = null;
        host.Selection();

        Assert.False(host.InitialManager.HasPendingCleanup);
        Assert.NotSame(host.InitialManager, Field("_menuManager").GetValue(host.Root));
        Assert.Equal(2, host.Deletes);
        Assert.Equal(2, host.Adds);
        Assert.Single(host.Items);
    }

    [Theory]
    [InlineData("control-add")]
    [InlineData("click-add")]
    public void BeforeClose_DuringMenuAddCancelsAndRetiresOnlyAfterOriginalAddReturns(
        string boundary
    )
    {
        using var host = new MenuHost();
        var nestedCancelled = false;
        host.AddBoundary = boundary;
        host.InFlight = () => nestedCancelled = host.Close();

        host.Selection();

        Assert.True(nestedCancelled);
        Assert.Equal(0, host.BusinessReads);
        Assert.False(host.InitialManager.HasPendingCleanup);
        Assert.Empty(host.Items);
        Assert.Equal(0, host.Attachments);
        host.InFlight = null;
        host.Selection();
        Assert.Single(host.Items);
        Assert.Equal(1, host.Attachments);
        Assert.NotSame(host.InitialManager, Field("_menuManager").GetValue(host.Root));
    }

    [Fact]
    public void BeforeClose_DeleteReentryCannotResurrectMenuOrRunNestedCloseBusiness()
    {
        using var host = new MenuHost();
        host.SeedButton();
        var nestedCancelled = false;
        host.Deleting = () =>
        {
            host.Selection();
            host.RightClick();
            nestedCancelled = host.Close();
        };

        Assert.False(host.Close());

        Assert.True(nestedCancelled);
        Assert.Equal(1, host.BusinessReads);
        Assert.Equal(1, host.Adds);
        Assert.Equal(1, host.Deletes);
        Assert.Equal(0, host.Attachments);
        Assert.Empty(host.Items);
    }

    [Fact]
    public void AfterClose_BusinessFailurePreservesLegacyCancellationAndAllowsLaterMenu()
    {
        using var host = new MenuHost();
        host.SeedButton();
        var failure = new COMException("business host refusal", unchecked((int)0x80010001));
        host.BusinessRead = () => throw failure;
        var cancel = false;

        Assert.Same(failure, Assert.Throws<COMException>(() => host.CloseDirect(ref cancel)));

        // Only failed menu retirement adds cancellation; preserve the original business body.
        Assert.False(cancel);
        Assert.False(host.InitialManager.HasPendingCleanup);
        Assert.Empty(host.Items);
        host.BusinessRead = null;
        host.Selection();
        Assert.Single(host.Items);
        Assert.NotSame(host.InitialManager, Field("_menuManager").GetValue(host.Root));
    }

    [Fact]
    public void MenuEvent_DeferredRetirementFailureEscapesAndRetainsExactOriginalOwner()
    {
        using var host = new MenuHost();
        var failure = new COMException(
            "deferred original Delete refusal",
            unchecked((int)0x800A01A8)
        );
        host.AddBoundary = "control-add";
        host.InFlight = () =>
        {
            Assert.True(host.Close());
            host.DeleteFailure = failure;
            host.OwnerAlive = false;
        };

        var error = Assert.Throws<TargetInvocationException>(() => host.Selection());

        Assert.Contains(
            Assert.IsType<AggregateException>(error.InnerException).InnerExceptions,
            e => ReferenceEquals(e.GetBaseException(), failure)
        );
        Assert.True(host.InitialManager.HasPendingCleanup);
        Assert.Same(host.InitialManager, Field("_menuManager").GetValue(host.Root));
        Assert.Same(failure, Assert.Single(host.InitialManager.CleanupFailures));
        var retry = Assert.Throws<TargetInvocationException>(() => host.Selection());
        Assert.IsType<AggregateException>(retry.InnerException);
        Assert.Equal(1, host.Adds);
        Assert.Equal(0, host.BusinessReads);
        host.InFlight = null;
        host.DeleteFailure = null;
        host.OwnerAlive = true;
        host.Selection();
        Assert.False(host.InitialManager.HasPendingCleanup);
        Assert.Equal(2, host.Adds);
        Assert.Single(host.Items);
    }

    [Fact]
    public void AfterClose_UnloadingDoesNotCreateReplacementOrReadTarget()
    {
        using var host = new MenuHost();
        host.SeedButton();
        Assert.False(host.Close());
        Field("_unloading").SetValue(host.Root, true);
        host.Selection();
        host.RightClick();
        Assert.Null(Field("_menuManager").GetValue(host.Root));
        Assert.Equal(1, host.Adds);
        Assert.Empty(host.Items);
    }

    [Fact]
    public void RightClick_RetryRefusalCancelsPopupAndPreservesOriginalHResult()
    {
        using var host = new MenuHost();
        host.SeedButton();
        var failure = new COMException("original pending Delete", unchecked((int)0x800A01A8));
        host.DeleteFailure = failure;
        host.OwnerAlive = false;
        var closeCancelled = false;
        Assert.Throws<AggregateException>(() => host.CloseDirect(ref closeCancelled));
        var cancel = false;

        var error = Assert.Throws<AggregateException>(() => host.RightClickDirect(ref cancel));

        Assert.True(cancel);
        Assert.Contains(error.InnerExceptions, e => ReferenceEquals(e.GetBaseException(), failure));
        Assert.Equal(
            unchecked((int)0x800A01A8),
            Assert.Single(host.InitialManager.CleanupFailures).HResult
        );
        Assert.Same(host.InitialManager, Field("_menuManager").GetValue(host.Root));
        Assert.Equal(1, host.Adds);
    }

    private sealed class MenuHost : IDisposable
    {
        internal readonly NumDesAddIn Root;
        internal readonly Excel.Application App;
        internal readonly Excel.Workbook Workbook;
        internal readonly Excel.Worksheet Sheet;
        internal readonly Excel.Range Target;
        internal readonly Office.CommandBar Bar;
        internal readonly List<object> Items = new();
        internal readonly ExcelRightClickMenuManager InitialManager;
        internal bool OwnerAlive = true;
        internal bool PendingAtBusinessRead;
        internal int Deletes;
        internal int Adds;
        internal int BusinessReads;
        internal Exception? DeleteFailure;
        internal System.Action? InFlight;
        internal System.Action? Deleting;
        internal string? AddBoundary;
        internal int Attachments;
        internal System.Action? BusinessRead;
        private readonly Excel.Application _previousApp;
        private readonly COMException _missing = new(
            "original owner expired",
            unchecked((int)0x800A01A8)
        );

        internal MenuHost()
        {
            var controls = Proxy<Office.CommandBarControls>(
                (method, args) =>
                    method.Name switch
                    {
                        "Add" => NewButton(),
                        "get_Count" => Items.Count,
                        "GetEnumerator" => Items.ToArray().GetEnumerator(),
                        _ => null,
                    }
            );
            Bar = Proxy<Office.CommandBar>(
                (method, _) =>
                {
                    if (method.Name == "get_Controls")
                        return OwnerAlive ? controls : throw _missing;
                    return null;
                }
            );
            var bars = Proxy<Office.CommandBars>(
                (method, _) => method.Name == "get_Item" ? Bar : null
            );
            var books = Proxy<Excel.Workbooks>(
                (method, _) => method.Name == "get_Count" ? 2 : null
            );
            App = Proxy<Excel.Application>(
                (method, _) =>
                {
                    if (method.Name == "get_Workbooks")
                    {
                        BusinessReads++;
                        PendingAtBusinessRead = InitialManager!.HasPendingCleanup;
                        BusinessRead?.Invoke();
                        return books;
                    }
                    return method.Name == "get_CommandBars" ? bars : null;
                }
            );
            Workbook = Proxy<Excel.Workbook>(
                (method, _) =>
                    method.Name switch
                    {
                        "get_FullName" => "C:\\scratch\\MenuWorkbookLifetime.xlsx",
                        "get_Name" => "MenuWorkbookLifetime.xlsx",
                        _ => null,
                    }
            );
            Sheet = Proxy<Excel.Worksheet>(
                (method, _) =>
                    method.Name switch
                    {
                        "get_Parent" => Workbook,
                        "get_Name" => "Sheet1",
                        _ => null,
                    }
            );
            var column = Proxy<Excel.Range>(
                (method, _) => method.Name == "get_Address" ? "$A:$A" : null
            );
            var row = Proxy<Excel.Range>(
                (method, _) => method.Name == "get_Address" ? "$1:$1" : null
            );
            Target = Proxy<Excel.Range>(
                (method, _) =>
                    method.Name switch
                    {
                        "get_EntireColumn" => column,
                        "get_EntireRow" => row,
                        "get_Address" => "$A$1",
                        "get_Value2" => "menu-lifetime",
                        "get_Column" => 1,
                        _ => null,
                    }
            );
            Root = (NumDesAddIn)RuntimeHelpers.GetUninitializedObject(typeof(NumDesAddIn));
            GC.SuppressFinalize(Root);
            _previousApp = NumDesAddIn.App;
            NumDesAddIn.App = App;
            InitialManager = new ExcelRightClickMenuManager(App);
            Field("_menuManager").SetValue(Root, InitialManager);
            Field("_lifetimeApplication").SetValue(Root, App);
        }

        internal void SeedButton()
        {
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
                "workbook-lifetime",
                "Test",
                handler,
                0
            );
            typeof(ExcelRightClickMenuManager)
                .GetMethod("AddSafeButton", Flags)!
                .Invoke(InitialManager, [Bar, config, 1]);
            Assert.True(InitialManager.HasPendingCleanup); // Invalid proxy setup cannot count as behavior RED.
            Assert.Single(Items);
        }

        internal bool Close(bool cancel = false)
        {
            object?[] args = [Workbook, cancel];
            Method("ExcelApp_WorkbookBeforeClose").Invoke(Root, args);
            return (bool)args[1]!;
        }

        private delegate void CloseHandler(Excel.Workbook wb, ref bool cancel);

        internal void CloseDirect(ref bool cancel) =>
            Method("ExcelApp_WorkbookBeforeClose")
                .CreateDelegate<CloseHandler>(Root)(Workbook, ref cancel);

        internal void Selection() => Method("OnMenuSelectionChange").Invoke(Root, [Sheet, Target]);

        private delegate void RightClickHandler(object sheet, Excel.Range target, ref bool cancel);

        internal void RightClickDirect(ref bool cancel) =>
            Method("OnSheetRightClick")
                .CreateDelegate<RightClickHandler>(Root)(Sheet, Target, ref cancel);

        internal void RightClick()
        {
            object?[] args = [Sheet, Target, false];
            Method("OnSheetRightClick").Invoke(Root, args);
            Assert.False((bool)args[2]!);
        }

        private Office.CommandBarButton NewButton()
        {
            Adds++;
            Office.CommandBarButton button = null!;
            button = Proxy<Office.CommandBarButton>(
                (method, _) =>
                {
                    if (method.Name == "add_Click")
                    {
                        Attachments++;
                        if (AddBoundary == "click-add")
                            InFlight?.Invoke();
                    }
                    if (method.Name == "remove_Click")
                        Attachments--;
                    if (method.Name == "Delete")
                    {
                        Deletes++;
                        Deleting?.Invoke();
                        if (DeleteFailure != null)
                            throw DeleteFailure;
                        if (!OwnerAlive)
                            throw _missing;
                        Items.Remove(button);
                    }
                    return null;
                }
            );
            Items.Add(button);
            if (AddBoundary == "control-add")
                InFlight?.Invoke();
            return button;
        }

        public void Dispose()
        {
            OwnerAlive = true;
            DeleteFailure = null;
            BusinessRead = null;
            InFlight = null;
            Deleting = null;
            (Field("_menuManager").GetValue(Root) as ExcelRightClickMenuManager)?.Dispose();
            InitialManager.Dispose();
            NumDesAddIn.App = _previousApp;
        }
    }

    private const BindingFlags Flags = BindingFlags.Instance | BindingFlags.NonPublic;

    private static FieldInfo Field(string name) => typeof(NumDesAddIn).GetField(name, Flags)!;

    private static MethodInfo Method(string name) => typeof(NumDesAddIn).GetMethod(name, Flags)!;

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
