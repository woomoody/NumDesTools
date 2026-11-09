using System.Collections;
using System.Reflection;
using System.Runtime.InteropServices;
using Excel = Microsoft.Office.Interop.Excel;
using Office = Microsoft.Office.Core;

namespace NumDesTools.Tests;

public sealed class MenuExternalDeletionTests
{
    [Fact]
    public void Dispose_ExternallyDeletedOwnedControl_CompletesCleanup()
    {
        var owner = new MenuOwner();
        var button = owner.NewButton();
        var manager = CreateManager();
        AddButton(manager, owner, "external-deletion");
        var lateClick = Assert.Single(button.Listeners);
        owner.Items.Remove(button.Control); // Excel/another owner already removed this exact control.
        button.DeleteFailure = MissingControl();
        button.FailStaleReads = true;

        manager.Dispose();

        Assert.False(manager.HasPendingCleanup);
        Assert.Empty(manager.CleanupFailures);
        Assert.Equal(1, button.DetachAttempts);
        Assert.Equal(1, button.DeleteAttempts);
        Assert.Equal(1, owner.Enumerations);
        var cancel = false;
        lateClick(button.Control, ref cancel);
        Assert.True(cancel);
    }

    [Fact]
    public void Rebuild_ExternalDeletion_PreservesSameTagReplacementAndOtherOwners()
    {
        var owner = new MenuOwner();
        var button = owner.NewButton();
        var manager = CreateManager();
        AddButton(manager, owner, "replacement");
        owner.Items.Remove(button.Control);
        button.DeleteFailure = MissingControl();
        button.FailStaleReads = true;
        var unexpectedDeletes = new List<string>();
        foreach (
            var tag in new[] { button.Tag!, "NumDesTools_another-instance", "OtherPlugin_control" }
        )
        {
            var foreign = Proxy<Office.CommandBarControl>(
                (method, _) =>
                {
                    if (method.Name == "Delete")
                        unexpectedDeletes.Add(tag);
                    return method.Name == "get_Tag" ? tag : null;
                }
            );
            owner.Items.Add(foreign);
        }
        var replacements = owner.Items.ToArray();

        var error = Record.Exception(() => CleanButtons(manager, owner));

        Assert.Null(error);
        Assert.False(manager.HasPendingCleanup);
        Assert.Empty(manager.CleanupFailures);
        Assert.Empty(unexpectedDeletes);
        Assert.Equal(replacements, owner.Items);
        Assert.Equal(1, button.DeleteAttempts);
        manager.Dispose();
        Assert.Empty(unexpectedDeletes);
    }

    [Fact]
    public void Dispose_TruncatedOwnerEnumeration_RetainsOriginalFailureForRetry()
    {
        var owner = new MenuOwner();
        var button = owner.NewButton();
        var manager = CreateManager();
        AddButton(manager, owner, "still-present");
        var failure = MissingControl();
        button.DeleteFailure = failure;
        owner.EnumerationFactory = () => Array.Empty<object>().GetEnumerator();

        manager.Dispose();

        Assert.True(manager.HasPendingCleanup);
        Assert.Same(failure, Assert.Single(manager.CleanupFailures));
        Assert.Contains(button.Control, owner.Items);
        owner.EnumerationFactory = null;
        button.DeleteFailure = null;
        manager.Dispose();
        Assert.False(manager.HasPendingCleanup);
        Assert.Empty(manager.CleanupFailures);
        Assert.Equal(1, button.DetachAttempts);
        Assert.Equal(2, button.DeleteAttempts);
    }

    [Fact]
    public void Dispose_StillPresentWithSameHResult_RetainsExactFailureAndRetries()
    {
        var owner = new MenuOwner();
        var button = owner.NewButton();
        var manager = CreateManager();
        AddButton(manager, owner, "still-present");
        // Tags can change independently of control identity.
        button.Tag = "OtherPlugin_retagged";
        var failure = MissingControl();
        button.DeleteFailure = failure;

        manager.Dispose();

        Assert.True(manager.HasPendingCleanup);
        Assert.Same(failure, Assert.Single(manager.CleanupFailures));
        Assert.Contains(button.Control, owner.Items);
        button.DeleteFailure = null;
        manager.Dispose();
        Assert.False(manager.HasPendingCleanup);
        Assert.Empty(manager.CleanupFailures);
        Assert.Equal(1, button.DetachAttempts);
        Assert.Equal(2, button.DeleteAttempts);
    }

    [Fact]
    public void Dispose_ProvenAbsentWithDifferentException_UsesEvidenceNotHResult()
    {
        var owner = new MenuOwner();
        var button = owner.NewButton();
        var manager = CreateManager();
        AddButton(manager, owner, "different-error");
        owner.Items.Remove(button.Control);
        button.DeleteFailure = new InvalidOperationException("already removed by the host");

        manager.Dispose();

        Assert.False(manager.HasPendingCleanup);
        Assert.Empty(manager.CleanupFailures);
        Assert.Equal(1, owner.Enumerations);
    }

    [Theory]
    [InlineData("controls-read")]
    [InlineData("controls-null")]
    [InlineData("count-read")]
    [InlineData("enumerator-throws")]
    [InlineData("enumerator-null")]
    [InlineData("move-next")]
    [InlineData("current")]
    [InlineData("tail")]
    [InlineData("dispose")]
    [InlineData("unknown-item")]
    [InlineData("count-changed")]
    public void Dispose_UncertainEnumeration_RetainsOriginalFailureAndOwnerForRetry(string fault)
    {
        var owner = new MenuOwner();
        var button = owner.NewButton();
        var manager = CreateManager();
        AddButton(manager, owner, "uncertain");
        owner.Items.Remove(button.Control);
        var originalFailure = MissingControl();
        var verificationFailure = new COMException("owner enumeration refused");
        button.DeleteFailure = originalFailure;
        var unrelated = Proxy<Office.CommandBarControl>((_, _) => null);
        owner.Items.Add(unrelated);
        switch (fault)
        {
            case "controls-read":
                owner.ControlsFailure = verificationFailure;
                break;
            case "controls-null":
                owner.ReturnNullControls = true;
                break;
            case "count-read":
                owner.CountReader = () => throw verificationFailure;
                break;
            case "enumerator-throws":
                owner.EnumerationFactory = () => throw verificationFailure;
                break;
            case "enumerator-null":
                owner.EnumerationFactory = () => null;
                break;
            case "unknown-item":
                owner.Items[0] = new object();
                break;
            case "count-changed":
                var countReads = 0;
                owner.CountReader = () => ++countReads;
                break;
            default:
                owner.EnumerationFactory = () =>
                    new RefusedEnumerator(unrelated, fault, verificationFailure);
                break;
        }

        manager.Dispose();

        Assert.True(manager.HasPendingCleanup);
        Assert.Same(originalFailure, Assert.Single(manager.CleanupFailures));
        Assert.Equal(1, button.DetachAttempts);
        owner.ControlsFailure = null;
        owner.ReturnNullControls = false;
        owner.CountReader = null;
        owner.EnumerationFactory = null;
        owner.Items.Clear();
        owner.Items.Add(unrelated);
        // Delete still throws the same exception. Only fresh positive evidence may clear it.
        manager.Dispose();
        Assert.False(manager.HasPendingCleanup);
        Assert.Empty(manager.CleanupFailures);
        Assert.Equal(1, button.DetachAttempts);
        Assert.Equal(2, button.DeleteAttempts);
    }

    [Fact]
    public void Dispose_ProvenAbsence_DoesNotHideDetachFailureOrForgetHandlerOwner()
    {
        var owner = new MenuOwner();
        var button = owner.NewButton();
        var manager = CreateManager();
        AddButton(manager, owner, "detach-refused");
        var lateClick = Assert.Single(button.Listeners);
        owner.Items.Remove(button.Control);
        button.DeleteFailure = MissingControl();
        var detachFailure = new COMException("original handler detach refusal");
        button.DetachFailure = detachFailure;

        manager.Dispose();

        Assert.True(manager.HasPendingCleanup);
        Assert.Same(detachFailure, Assert.Single(manager.CleanupFailures).GetBaseException());
        Assert.Same(lateClick, Assert.Single(button.Listeners));
        var reads = owner.ControlsReads;
        owner.ControlsFailure = new COMException("do not revisit confirmed deletion");
        button.DetachFailure = null;
        manager.Dispose();
        Assert.False(manager.HasPendingCleanup);
        Assert.Empty(manager.CleanupFailures);
        Assert.Empty(button.Listeners);
        Assert.Equal(2, button.DetachAttempts);
        Assert.Equal(1, button.DeleteAttempts);
        Assert.Equal(reads, owner.ControlsReads);
        var cancel = false;
        lateClick(button.Control, ref cancel);
        Assert.True(cancel);
    }

    [Fact]
    public void Rebuild_RetryUsesOriginalOwner_NotTheNewEmptyMenu()
    {
        var originalOwner = new MenuOwner();
        var button = originalOwner.NewButton();
        var manager = CreateManager();
        AddButton(manager, originalOwner, "original-owner");
        originalOwner.Items.Remove(button.Control);
        var failure = MissingControl();
        button.DeleteFailure = failure;
        originalOwner.ControlsFailure = new COMException("original owner temporarily unavailable");
        var newOwner = new MenuOwner();

        var error = Assert.Throws<TargetInvocationException>(() => CleanButtons(manager, newOwner));

        Assert.IsType<InvalidOperationException>(error.InnerException);
        Assert.True(manager.HasPendingCleanup);
        Assert.Same(failure, Assert.Single(manager.CleanupFailures));
        Assert.Equal(0, newOwner.ControlsReads);
        originalOwner.ControlsFailure = null;
        CleanButtons(manager, newOwner);
        Assert.False(manager.HasPendingCleanup);
        Assert.Empty(manager.CleanupFailures);
        Assert.Equal(1, originalOwner.Enumerations);
        Assert.Equal(0, newOwner.ControlsReads);
        var nextButton = newOwner.NewButton();
        AddButton(manager, newOwner, "new-owner");
        manager.Dispose();
        Assert.False(manager.HasPendingCleanup);
        Assert.Equal(1, nextButton.DeleteAttempts);
    }

    [Fact]
    public void Rebuild_SuccessfulOwnedDelete_IsNotRepeatedThroughTagScanning()
    {
        var owner = new MenuOwner();
        var button = owner.NewButton();
        var manager = CreateManager();
        AddButton(manager, owner, "single-delete");
        // A stale collection can still enumerate a just-deleted RCW. It is not a new owner.
        button.RetainDeletedInCollection = true;

        CleanButtons(manager, owner);
        CleanButtons(manager, owner);
        manager.Dispose();

        Assert.False(manager.HasPendingCleanup);
        Assert.Equal(1, button.DeleteAttempts);
        Assert.Equal(1, button.DetachAttempts);
        Assert.Equal(0, owner.Enumerations);
    }

    [Fact]
    public void Dispose_MultipleOriginalOwners_RetriesOnlyTheUnprovenControl()
    {
        var firstOwner = new MenuOwner();
        var secondOwner = new MenuOwner();
        var first = firstOwner.NewButton();
        var second = secondOwner.NewButton();
        var manager = CreateManager();
        AddButton(manager, firstOwner, "first-owner");
        AddButton(manager, secondOwner, "second-owner");
        firstOwner.Items.Remove(first.Control);
        first.DeleteFailure = MissingControl();
        var stillPresentFailure = MissingControl();
        second.DeleteFailure = stillPresentFailure;

        manager.Dispose();

        Assert.True(manager.HasPendingCleanup);
        Assert.Same(stillPresentFailure, Assert.Single(manager.CleanupFailures));
        firstOwner.ControlsFailure = new COMException("retired owner must not be read again");
        secondOwner.Items.Remove(second.Control);
        manager.Dispose();
        Assert.False(manager.HasPendingCleanup);
        Assert.Empty(manager.CleanupFailures);
        Assert.Equal(1, first.DeleteAttempts);
        Assert.Equal(2, second.DeleteAttempts);
        Assert.Equal(1, first.DetachAttempts);
        Assert.Equal(1, second.DetachAttempts);
    }

    private static void CleanButtons(ExcelRightClickMenuManager manager, MenuOwner owner) =>
        typeof(ExcelRightClickMenuManager)
            .GetMethod("CleanExistingButtons", BindingFlags.Instance | BindingFlags.NonPublic)!
            .Invoke(manager, [owner.Bar]);

    private static COMException MissingControl() =>
        new("owned control no longer exists", unchecked((int)0x800A01A8));

    private static ExcelRightClickMenuManager CreateManager() =>
        new(
            Proxy<Excel.Application>(
                (method, _) =>
                    throw new InvalidOperationException(
                        "Cleanup must use the original menu owner: " + method.Name
                    )
            )
        );

    private static void AddButton(ExcelRightClickMenuManager manager, MenuOwner owner, string tag)
    {
        var flags = BindingFlags.Instance | BindingFlags.NonPublic;
        var configType = typeof(ExcelRightClickMenuManager).GetNestedType(
            "ButtonConfig",
            BindingFlags.NonPublic
        )!;
        Office._CommandBarButtonEvents_ClickEventHandler handler = (
            Office.CommandBarButton _,
            ref bool cancel
        ) => throw new InvalidOperationException("A retired menu must not execute its handler.");
        var config = Activator.CreateInstance(configType, true, tag, "Test", handler, 0);
        typeof(ExcelRightClickMenuManager)
            .GetMethod("AddSafeButton", flags)!
            .Invoke(manager, [owner.Bar, config, 1]);
        Assert.True(manager.HasPendingCleanup);
    }

    private sealed class MenuOwner
    {
        internal readonly List<object> Items = new();
        internal readonly Queue<MenuButton> NewButtons = new();
        internal readonly Office.CommandBar Bar;
        internal int Enumerations;
        internal Func<IEnumerator?>? EnumerationFactory;
        internal Func<int>? CountReader;
        internal Exception? ControlsFailure;
        internal bool ReturnNullControls;
        internal int ControlsReads;

        internal MenuOwner()
        {
            var controls = Proxy<Office.CommandBarControls>(
                (method, _) =>
                {
                    if (method.Name == "Add")
                    {
                        var button = NewButtons.Dequeue();
                        Items.Add(button.Control);
                        return button.Control;
                    }
                    if (method.Name == "GetEnumerator")
                    {
                        Enumerations++;
                        return EnumerationFactory != null
                            ? EnumerationFactory()
                            : ((IEnumerable)Items.ToArray()).GetEnumerator();
                    }
                    if (method.Name == "get_Count")
                        return CountReader != null ? CountReader() : Items.Count;
                    throw new NotSupportedException(method.Name);
                }
            );
            Bar = Proxy<Office.CommandBar>(
                (method, _) =>
                {
                    if (method.Name != "get_Controls")
                        throw new NotSupportedException(method.Name);
                    ControlsReads++;
                    if (ControlsFailure != null)
                        throw ControlsFailure;
                    return ReturnNullControls ? null : controls;
                }
            );
        }

        internal MenuButton NewButton()
        {
            var button = new MenuButton(this);
            NewButtons.Enqueue(button);
            return button;
        }
    }

    private sealed class MenuButton
    {
        internal readonly Office.CommandBarButton Control;
        internal readonly List<Office._CommandBarButtonEvents_ClickEventHandler> Listeners = new();
        internal Exception? DeleteFailure;
        internal Exception? DetachFailure;
        internal bool FailStaleReads;
        internal bool RetainDeletedInCollection;
        internal int DetachAttempts;
        internal int DeleteAttempts;
        internal string? Tag;

        internal MenuButton(MenuOwner owner)
        {
            Control = Proxy<Office.CommandBarButton>(
                (method, args) =>
                {
                    if (method.Name == "add_Click")
                        Listeners.Add((Office._CommandBarButtonEvents_ClickEventHandler)args![0]!);
                    else if (method.Name == "remove_Click")
                    {
                        DetachAttempts++;
                        if (DetachFailure != null)
                            throw DetachFailure;
                        Listeners.Remove(
                            (Office._CommandBarButtonEvents_ClickEventHandler)args![0]!
                        );
                    }
                    else if (method.Name == "Delete")
                    {
                        DeleteAttempts++;
                        if (DeleteFailure != null)
                            throw DeleteFailure;
                        if (!RetainDeletedInCollection)
                            owner.Items.Remove(Control!);
                    }
                    else if (method.Name == "set_Tag")
                        Tag = (string?)args![0];
                    else if (method.Name == "get_Tag")
                    {
                        if (FailStaleReads && !owner.Items.Contains(Control!))
                            throw MissingControl();
                        return Tag;
                    }
                    else if (!method.Name.StartsWith("set_", StringComparison.Ordinal))
                        throw new NotSupportedException(method.Name);
                    return null;
                }
            );
        }
    }

    private sealed class RefusedEnumerator(object item, string fault, Exception failure)
        : IEnumerator,
            IDisposable
    {
        private int _index = -1;

        public object Current => fault == "current" ? throw failure : item;

        public bool MoveNext()
        {
            if (fault == "move-next" || (fault == "tail" && _index == 0))
                throw failure;
            return ++_index == 0;
        }

        public void Reset() => throw new NotSupportedException();

        public void Dispose()
        {
            if (fault == "dispose")
                throw failure;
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
