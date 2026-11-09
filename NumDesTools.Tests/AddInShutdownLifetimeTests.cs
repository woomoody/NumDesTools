using System.Reflection;
using System.Runtime.CompilerServices;
using ExcelDna.Integration;
using Excel = Microsoft.Office.Interop.Excel;

namespace NumDesTools.Tests;

public sealed class AddInShutdownLifetimeTests
{
    [Fact]
    public void AutoClose_PartialInitialization_DoesNotSkipBorrowedReferenceCleanup()
    {
        // No Excel, COM server, add-in constructor, WPF Application or visible window.
        // AutoOpen can fail before the menu manager is assigned. Its cleanup must not
        // prevent the remaining teardown from ending this add-in's borrowed reference.
        var owner = DispatchProxy.Create<Excel.Application, ExcelProxy>();
        ((ExcelProxy)(object)owner).Call = (method, _) => method.Name == "get_Hwnd" ? 123 : null;
        var addIn = (NumDesAddIn)RuntimeHelpers.GetUninitializedObject(typeof(NumDesAddIn));
        GC.SuppressFinalize(addIn);
        var oldApp = NumDesAddIn.App;
        var disabled = Environment.GetEnvironmentVariable("EXCELDNA_INTELLISENSE_DISABLEDVERSIONS");
        NumDesAddIn.App = owner;
        Environment.SetEnvironmentVariable("EXCELDNA_INTELLISENSE_DISABLEDVERSIONS", "1.9.0");
        try
        {
            _ = Record.Exception(() => ((IExcelAddIn)addIn).AutoClose());
            Assert.Null(NumDesAddIn.App);
            // The shared application is borrowed, not released or mutated by cleanup.
            Assert.Equal(123, owner.Hwnd);
        }
        finally
        {
            NumDesAddIn.App = oldApp;
            Environment.SetEnvironmentVariable("EXCELDNA_INTELLISENSE_DISABLEDVERSIONS", disabled);
        }
    }

    [Fact]
    public void AutoClose_RefusedEventDoesNotSkipLaterEventsOrShortcuts_AndRetryUsesItsOwner()
    {
        var notes = new List<string>();
        var refuse = true;
        var failure = new InvalidOperationException("owned event unsubscribe refused");
        var owner = DispatchProxy.Create<Excel.Application, ExcelProxy>();
        ((ExcelProxy)(object)owner).Call = (method, args) =>
        {
            if (method.Name.StartsWith("remove_", StringComparison.Ordinal))
            {
                notes.Add(method.Name);
                if (method.Name == "remove_WorkbookActivate" && refuse)
                {
                    refuse = false;
                    throw failure;
                }
            }
            if (method.Name == "OnKey")
                notes.Add("key:" + args![0]);
            return method.Name == "get_Hwnd" ? 123 : null;
        };
        var addIn = (NumDesAddIn)RuntimeHelpers.GetUninitializedObject(typeof(NumDesAddIn));
        GC.SuppressFinalize(addIn);
        var oldApp = NumDesAddIn.App;
        var disabled = Environment.GetEnvironmentVariable("EXCELDNA_INTELLISENSE_DISABLEDVERSIONS");
        NumDesAddIn.App = owner;
        typeof(NumDesAddIn)
            .GetField("_menuManager", BindingFlags.Instance | BindingFlags.NonPublic)!
            .SetValue(addIn, new ExcelRightClickMenuManager(owner));
        Environment.SetEnvironmentVariable("EXCELDNA_INTELLISENSE_DISABLEDVERSIONS", "1.9.0");
        try
        {
            // Existing AutoClose directly detaches from App. The repaired path records
            // the same owner at registration; do not run AutoOpen/authorization in a unit test.
            var flags = BindingFlags.Instance | BindingFlags.NonPublic;
            typeof(NumDesAddIn).GetMethod("AttachMainHostEvents", flags)?.Invoke(addIn, [owner]);
            typeof(NumDesAddIn).GetMethod("AttachMainHostShortcuts", flags)?.Invoke(addIn, [owner]);
            notes.Clear();
            var first = Record.Exception(() => ((IExcelAddIn)addIn).AutoClose());
            Assert.Equal(
                4,
                notes.Count(note => note.StartsWith("remove_", StringComparison.Ordinal))
            );
            Assert.Contains("key:^%l", notes);
            Assert.Contains("key:^%+b", notes);
            Assert.NotNull(first);
            var errors = first is AggregateException all
                ? all.Flatten().InnerExceptions
                : new[] { first }.AsEnumerable();
            Assert.Contains(errors, error => ReferenceEquals(error.GetBaseException(), failure));
            Assert.Null(NumDesAddIn.App);
            notes.Clear();
            Assert.Null(Record.Exception(() => ((IExcelAddIn)addIn).AutoClose()));
            Assert.Equal(["remove_WorkbookActivate"], notes);
            Assert.Equal(123, owner.Hwnd);
        }
        finally
        {
            refuse = false;
            _ = Record.Exception(() => ((IExcelAddIn)addIn).AutoClose());
            NumDesAddIn.App = oldApp;
            Environment.SetEnvironmentVariable("EXCELDNA_INTELLISENSE_DISABLEDVERSIONS", disabled);
        }
    }

    [Fact]
    public void Dispose_DoesNotClearAnApplicationBorrowedByAReplacementOwner()
    {
        var owner = DispatchProxy.Create<Excel.Application, ExcelProxy>();
        ((ExcelProxy)(object)owner).Call = (_, _) => null;
        var replacement = DispatchProxy.Create<Excel.Application, ExcelProxy>();
        ((ExcelProxy)(object)replacement).Call = (method, _) =>
            method.Name == "get_Hwnd" ? 456 : null;
        var addIn = (NumDesAddIn)RuntimeHelpers.GetUninitializedObject(typeof(NumDesAddIn));
        GC.SuppressFinalize(addIn);
        var oldApp = NumDesAddIn.App;
        // Simulate this instance's original borrowed owner without running its UI constructor.
        typeof(NumDesAddIn)
            .GetField("_lifetimeApplication", BindingFlags.Instance | BindingFlags.NonPublic)
            ?.SetValue(addIn, owner);
        NumDesAddIn.App = replacement;
        try
        {
            addIn.Dispose();
            Assert.Same(replacement, NumDesAddIn.App);
            Assert.Equal(456, replacement.Hwnd);
        }
        finally
        {
            NumDesAddIn.App = oldApp;
        }
    }

    [Theory]
    [InlineData("OnMenuSelectionChange", 2)]
    [InlineData("OnSheetRightClick", 3)]
    [InlineData("ExcelApp_WorkbookActivate", 1)]
    [InlineData("ExcelApp_WorkbookBeforeClose", 2)]
    public void RetiredHostCallbacks_DoNotReadTheHostOrTarget(string name, int argumentCount)
    {
        var addIn = (NumDesAddIn)RuntimeHelpers.GetUninitializedObject(typeof(NumDesAddIn));
        GC.SuppressFinalize(addIn);
        var flags = BindingFlags.Instance | BindingFlags.NonPublic;
        typeof(NumDesAddIn).GetField("_unloading", flags)?.SetValue(addIn, true);
        var args = new object?[argumentCount];
        if (name is "OnSheetRightClick" or "ExcelApp_WorkbookBeforeClose")
            args[^1] = false;
        var callback = typeof(NumDesAddIn).GetMethod(name, flags)!;
        Assert.Null(Record.Exception(() => callback.Invoke(addIn, args)));
    }

    [Fact]
    public void RetiredRibbonClick_DoesNotReadControlOrHostState()
    {
        var addIn = (NumDesAddIn)RuntimeHelpers.GetUninitializedObject(typeof(NumDesAddIn));
        GC.SuppressFinalize(addIn);
        typeof(NumDesAddIn)
            .GetField("_unloading", BindingFlags.Instance | BindingFlags.NonPublic)
            ?.SetValue(addIn, true);
        var authorization = typeof(NumDesAddIn).GetField(
            "_authorized",
            BindingFlags.Static | BindingFlags.NonPublic
        )!;
        var previous = authorization.GetValue(null);
        try
        {
            // Frozen-old has no retirement guard; never enter its authorization modal.
            authorization.SetValue(null, true);
            Assert.Null(Record.Exception(() => addIn.OnButtonClick(null!)));
        }
        finally
        {
            authorization.SetValue(null, previous);
        }
    }

    [Fact]
    public void CancelledWorkbookClose_DoesNotRetireTheLiveWorkbookOrReadHostState()
    {
        var reads = 0;
        var owner = DispatchProxy.Create<Excel.Application, ExcelProxy>();
        ((ExcelProxy)(object)owner).Call = (_, _) =>
        {
            reads++;
            throw new InvalidOperationException("Cancelled close must not touch the host.");
        };
        var addIn = (NumDesAddIn)RuntimeHelpers.GetUninitializedObject(typeof(NumDesAddIn));
        GC.SuppressFinalize(addIn);
        var previous = NumDesAddIn.App;
        try
        {
            NumDesAddIn.App = owner;
            var callback = typeof(NumDesAddIn).GetMethod(
                "ExcelApp_WorkbookBeforeClose",
                BindingFlags.Instance | BindingFlags.NonPublic
            )!;
            Assert.Null(Record.Exception(() => callback.Invoke(addIn, [null, true])));
            Assert.Equal(0, reads);
        }
        finally
        {
            NumDesAddIn.App = previous;
        }
    }

    [Theory]
    [InlineData("AttachMainHostEvents")]
    [InlineData("AttachMainHostShortcuts")]
    public void HostAttachment_RetiredInsideAdd_DoesNotResurrectListeners(string entry)
    {
        var addIn = (NumDesAddIn)RuntimeHelpers.GetUninitializedObject(typeof(NumDesAddIn));
        GC.SuppressFinalize(addIn);
        var attached = new Dictionary<string, List<object>>();
        var reentered = false;
        var owner = DispatchProxy.Create<Excel.Application, ExcelProxy>();
        ((ExcelProxy)(object)owner).Call = (method, args) =>
        {
            string? key = null;
            object? listener = null;
            var adding = false;
            if (
                method.Name.StartsWith("add_", StringComparison.Ordinal)
                || method.Name.StartsWith("remove_", StringComparison.Ordinal)
            )
            {
                adding = method.Name.StartsWith("add_", StringComparison.Ordinal);
                key = method.Name[(adding ? 4 : 7)..];
                listener = args![0];
            }
            else if (method.Name == "OnKey")
            {
                key = (string)args![0]!;
                adding = args.Length > 1 && args[1] is string;
                listener = key;
            }
            if (key is not null)
            {
                if (!attached.TryGetValue(key, out var listeners))
                    attached[key] = listeners = new List<object>();
                if (adding)
                {
                    listeners.Add(listener!);
                    if (!reentered)
                    {
                        reentered = true;
                        _ = Record.Exception(() => ((IExcelAddIn)addIn).AutoClose());
                    }
                }
                else
                    listeners.Remove(listener!);
            }
            return method.Name == "get_Hwnd" ? 123 : null;
        };
        var previous = NumDesAddIn.App;
        try
        {
            NumDesAddIn.App = owner;
            var method = typeof(NumDesAddIn).GetMethod(
                entry,
                BindingFlags.Instance | BindingFlags.NonPublic
            )!;
            var error = Record.Exception(() => method.Invoke(addIn, [owner]));
            Assert.True(reentered);
            Assert.Equal(0, attached.Values.Sum(values => values.Count));
            Assert.NotNull(error);
            Assert.IsType<OperationCanceledException>(error.GetBaseException());
        }
        finally
        {
            _ = Record.Exception(() => ((IExcelAddIn)addIn).AutoClose());
            NumDesAddIn.App = previous;
        }
    }

    [Theory]
    [InlineData("AttachMainHostEvents")]
    [InlineData("AttachMainHostShortcuts")]
    public void HostAttachment_StopDuringOldOwnerRemoval_DoesNotBindAReplacement(string entry)
    {
        var addIn = (NumDesAddIn)RuntimeHelpers.GetUninitializedObject(typeof(NumDesAddIn));
        GC.SuppressFinalize(addIn);
        var reentered = false;
        var newAdds = 0;
        var oldOwner = DispatchProxy.Create<Excel.Application, ExcelProxy>();
        ((ExcelProxy)(object)oldOwner).Call = (method, args) =>
        {
            var removing =
                method.Name.StartsWith("remove_", StringComparison.Ordinal)
                || method.Name == "OnKey" && !(args!.Length > 1 && args[1] is string);
            if (removing && !reentered)
            {
                reentered = true;
                _ = Record.Exception(() => ((IExcelAddIn)addIn).AutoClose());
            }
            return method.Name == "get_Hwnd" ? 123 : null;
        };
        var replacement = DispatchProxy.Create<Excel.Application, ExcelProxy>();
        ((ExcelProxy)(object)replacement).Call = (method, args) =>
        {
            if (
                method.Name.StartsWith("add_", StringComparison.Ordinal)
                || method.Name == "OnKey" && args!.Length > 1 && args[1] is string
            )
                newAdds++;
            return method.Name == "get_Hwnd" ? 456 : null;
        };
        var previous = NumDesAddIn.App;
        try
        {
            NumDesAddIn.App = oldOwner;
            var method = typeof(NumDesAddIn).GetMethod(
                entry,
                BindingFlags.Instance | BindingFlags.NonPublic
            )!;
            method.Invoke(addIn, [oldOwner]);
            var error = Record.Exception(() => method.Invoke(addIn, [replacement]));
            Assert.True(reentered);
            Assert.Equal(0, newAdds);
            Assert.NotNull(error);
            Assert.IsType<OperationCanceledException>(error.GetBaseException());
        }
        finally
        {
            _ = Record.Exception(() => ((IExcelAddIn)addIn).AutoClose());
            NumDesAddIn.App = previous;
        }
    }

    public class ExcelProxy : DispatchProxy
    {
        public Func<MethodInfo, object?[]?, object?> Call { get; set; } = null!;

        protected override object? Invoke(MethodInfo? method, object?[]? args) =>
            Call(method!, args);
    }
}
