extern alias EditorHost;
using System.IO;
using System.Collections;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Threading;

namespace NumDesTools.Ui.Tests;

public sealed partial class EditorSaveCommitTests
{
    [Fact]
    public Task WorkbookClose_ChildClosingThrows_RemainsReadOnlyAndCompletesWorkbookCleanup() => sta.Run(async () =>
    {
        using var close = new ClosingHost { Choice = MessageBoxResult.No };
        var host = close.Host;
        var sheet = host.Sheets[0];
        var child = OpenFullValue(host, sheet);
        var sibling = OpenFullValue(host, sheet);
        var siblingClosed = false;
        sibling.Closed += (_, _) => siblingClosed = true;
        var text = (TextBox)child.Content;
        text.Text = "discarded";
        var before = File.ReadAllBytes(host.Path);
        System.ComponentModel.CancelEventHandler fail = (_, _) => throw new IOException("synthetic child close failure");
        child.Closing += fail;
        var unhandled = new List<Exception>();
        DispatcherUnhandledExceptionEventHandler onUnhandled = (_, e) =>
        {
            unhandled.Add(e.Exception);
            e.Handled = true;
        };
        host.Window.Dispatcher.UnhandledException += onUnhandled;
        try
        {
            close.CloseTab();
            await host.Window.Dispatcher.InvokeAsync(() => { }, DispatcherPriority.ApplicationIdle);
            Assert.Empty(unhandled);
            Assert.Empty(close.Tabs.Items);
            Assert.True(text.IsReadOnly);
            Assert.True(siblingClosed);
            Assert.Contains("工作簿已关闭", child.Title);
            Assert.Contains("synthetic child close failure", host.Status.Text);
            Assert.Equal(before, File.ReadAllBytes(host.Path));
        }
        finally
        {
            host.Window.Dispatcher.UnhandledException -= onUnhandled;
            child.Closing -= fail;
            child.Close();
        }
    });

    [Fact]
    public Task WorkbookClose_VetoedChildClose_BecomesReadOnlyAndExplainsWhy() => sta.Run(async () =>
    {
        using var close = new ClosingHost { Choice = MessageBoxResult.No };
        var host = close.Host;
        var sheet = host.Sheets[0];
        var child = OpenFullValue(host, sheet);
        var text = (TextBox)child.Content;
        text.Text = "discarded";
        var bytes = File.ReadAllBytes(host.Path);
        System.ComponentModel.CancelEventHandler veto = (_, e) => e.Cancel = true;
        child.Closing += veto;
        var closed = false;
        child.Closed += (_, _) => closed = true;
        close.CloseTab();
        Assert.Empty(close.Tabs.Items);
        Assert.False(closed);
        Assert.True(text.IsReadOnly);
        Assert.Contains("工作簿已关闭", child.Title);
        Assert.Equal(bytes, File.ReadAllBytes(host.Path));
        var oldAfter = sheet.Store.GetCell(4, 2);
        // A vetoed old child can outlive closing and reopening the identical path.
        const BindingFlags flags = BindingFlags.Instance | BindingFlags.NonPublic;
        var type = host.Window.GetType();
        type.GetProperty("FreezeLookup", flags)!.SetValue(host.Window,
            (Func<string, string, (int, int)>)((_, _) => (0, 0)));
        type.GetMethod("LoadFile", flags)!.Invoke(host.Window, [host.Path]);
        var loading = (ICollection<string>)type.GetField("_loadingFiles", flags)!.GetValue(host.Window)!;
        for (var i = 0; i < 500 && loading.Count > 0; i++) await Task.Delay(10);
        Assert.Empty(loading);
        var states = (IDictionary)type.GetField("_sheets", flags)!.GetValue(host.Window)!;
        var state = states.Values.Cast<object>().Single(s => (string?)s.GetType().GetProperty("SheetName")!.GetValue(s) == "Sheet1");
        var reopened = (EditorHost::NumDesTools.XlsxEditor.ColumnStore)state.GetType().GetProperty("Store")!.GetValue(state)!;
        Assert.NotSame(sheet.Store, reopened);
        text.Text = "programmatic-late-change";
        child.Closing -= veto;
        child.Close();
        await host.Window.Dispatcher.InvokeAsync(() => { }, DispatcherPriority.ApplicationIdle);
        Assert.True(closed);
        Assert.Equal(oldAfter, sheet.Store.GetCell(4, 2));
        Assert.Equal("Sheet1-r5-c3", reopened.GetCell(4, 2));
        Assert.Empty(reopened.DirtyCells);
        Assert.DoesNotContain(host.Path, host.DirtyFiles);
        Assert.Equal(bytes, File.ReadAllBytes(host.Path));
    });

    [Fact]
    public Task WorkbookClose_MultipleOwnedChildren_AllClose() => sta.Run(async () =>
    {
        using var close = new ClosingHost { Choice = MessageBoxResult.No };
        var host = close.Host;
        var first = OpenFullValue(host, host.Sheets[0]);
        var second = OpenFullValue(host, host.Sheets[0]);
        ((TextBox)first.Content).Text = "discarded";
        var firstClosed = false;
        var secondClosed = false;
        first.Closed += (_, _) => firstClosed = true;
        second.Closed += (_, _) => secondClosed = true;
        var before = File.ReadAllBytes(host.Path);
        close.CloseTab();
        await host.Window.Dispatcher.InvokeAsync(() => { }, DispatcherPriority.ApplicationIdle);
        Assert.True(firstClosed);
        Assert.True(secondClosed);
        Assert.Equal(before, File.ReadAllBytes(host.Path));
        Assert.Empty(close.Tabs.Items);
    });

    [Fact]
    public Task WorkbookClose_Cancel_ChildRemainsEditableAndNormalCloseCommits() => sta.Run(async () =>
    {
        using var close = new ClosingHost();
        var host = close.Host;
        var a = host.Sheets[0];
        var child = OpenFullValue(host, a);
        var text = (TextBox)child.Content;
        text.Text = "first-draft";
        var bytes = File.ReadAllBytes(host.Path);
        var closed = false;
        child.Closed += (_, _) => closed = true;
        close.Choice = MessageBoxResult.Cancel;
        close.CloseTab();
        await host.Window.Dispatcher.InvokeAsync(() => { }, DispatcherPriority.ApplicationIdle);
        Assert.Single(close.Prompts);
        Assert.Single(close.Tabs.Items);
        Assert.False(closed);
        Assert.False(text.IsReadOnly);
        Assert.Equal("first-draft", text.Text);
        Assert.Equal(bytes, File.ReadAllBytes(host.Path));
        text.Text = "continued-edit";
        child.Close();
        Assert.True(closed);
        Assert.Equal("continued-edit", a.Store.GetCell(4, 2));
        Assert.Contains(host.Path, host.DirtyFiles);
        Assert.Equal(bytes, File.ReadAllBytes(host.Path));
    });

    [Fact]
    public Task WorkbookClose_SaveFailure_ChildRemainsEditableAndRetrySaves() => sta.Run(async () =>
    {
        using var close = new ClosingHost { Choice = MessageBoxResult.Yes };
        var host = close.Host;
        var child = OpenFullValue(host, host.Sheets[0]);
        var text = (TextBox)child.Content;
        text.Text = "before-failure";
        var before = File.ReadAllBytes(host.Path);
        var closed = false;
        child.Closed += (_, _) => closed = true;
        using (var blocker = new FileStream(host.Path, FileMode.Open, FileAccess.Read, FileShare.Read))
        {
            close.CloseTab();
            await close.WaitFor(() => host.Errors.Count == 1 && close.Tabs.IsEnabled);
            Assert.Single(close.Prompts);
            Assert.Single(close.Tabs.Items);
            Assert.False(closed);
            Assert.False(text.IsReadOnly);
            Assert.Equal("before-failure", text.Text);
            Assert.Equal(before, File.ReadAllBytes(host.Path));
            text.Text = "continued-after-failure";
        }
        close.CloseTab();
        await close.WaitFor(() => close.Tabs.Items.Count == 0);
        Assert.True(closed);
        host.AssertDiskCell("Sheet1", 5, "continued-after-failure");
        Assert.Single(host.Errors);
    });

    [Fact]
    public Task WorkbookClose_Conflict_PreservesChildTextAndPreventsClose() => sta.Run(async () =>
    {
        using var close = new ClosingHost { Choice = MessageBoxResult.Yes };
        var host = close.Host;
        var sheet = host.Sheets[0];
        var child = OpenFullValue(host, sheet);
        var text = (TextBox)child.Content;
        text.Text = "conflicting-draft";
        sheet.Store.InsertRow(0);
        var before = File.ReadAllBytes(host.Path);
        var closed = false;
        child.Closed += (_, _) => closed = true;
        close.CloseTab();
        await host.Window.Dispatcher.InvokeAsync(() => { }, DispatcherPriority.ApplicationIdle);
        Assert.Empty(close.Prompts);
        Assert.Single(close.Tabs.Items);
        Assert.False(closed);
        Assert.False(text.IsReadOnly);
        Assert.Equal("conflicting-draft", text.Text);
        Assert.Contains("结构已改变", child.Title);
        Assert.Equal(before, File.ReadAllBytes(host.Path));
        text.Text = "Sheet1-r5-c3";
        child.Close();
        Assert.True(closed);
    });

    [Fact]
    public Task WorkbookClose_ReopenSamePath_OldChildStaysClosedAndCannotAffectNew() => sta.Run(async () =>
    {
        using var close = new ClosingHost { Choice = MessageBoxResult.No };
        var host = close.Host;
        var oldSheet = host.Sheets[0];
        var child = OpenFullValue(host, oldSheet);
        var text = (TextBox)child.Content;
        text.Text = "discarded-A";
        var bytes = File.ReadAllBytes(host.Path);
        var closed = false;
        child.Closed += (_, _) => closed = true;
        close.CloseTab();
        Assert.Empty(close.Tabs.Items);
        Assert.True(closed);
        var oldAfter = oldSheet.Store.GetCell(4, 2);
        const BindingFlags flags = BindingFlags.Instance | BindingFlags.NonPublic;
        var type = host.Window.GetType();
        type.GetProperty("FreezeLookup", flags)!.SetValue(host.Window,
            (Func<string, string, (int, int)>)((_, _) => (0, 0)));
        type.GetMethod("LoadFile", flags)!.Invoke(host.Window, [host.Path]);
        var loading = (ICollection<string>)type.GetField("_loadingFiles", flags)!.GetValue(host.Window)!;
        for (var i = 0; i < 500 && loading.Count > 0; i++) await Task.Delay(10);
        Assert.Empty(loading);
        Assert.Single(close.Tabs.Items);
        var states = (IDictionary)type.GetField("_sheets", flags)!.GetValue(host.Window)!;
        var state = states.Values.Cast<object>().Single(s => (string?)s.GetType().GetProperty("SheetName")!.GetValue(s) == "Sheet1");
        var store = (EditorHost::NumDesTools.XlsxEditor.ColumnStore)state.GetType().GetProperty("Store")!.GetValue(state)!;
        Assert.NotSame(oldSheet.Store, store);
        text.Text = "late-programmatic-edit";
        child.Close();
        Assert.Equal(oldAfter, oldSheet.Store.GetCell(4, 2));
        Assert.Equal("Sheet1-r5-c3", store.GetCell(4, 2));
        Assert.Empty(store.DirtyCells);
        Assert.DoesNotContain(host.Path, host.DirtyFiles);
        Assert.Equal(bytes, File.ReadAllBytes(host.Path));
    });

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public Task WorkbookClose_RetiresOnlyItsOwnFullValueWindows(bool save) => sta.Run(async () =>
    {
        using var close = new ClosingHost();
        var host = close.Host;
        var a = host.Sheets[0];
        var b = host.Sheets[1];
        var aChild = OpenFullValue(host, a);
        var aText = (TextBox)aChild.Content;
        aText.Text = "A-uncommitted";
        var aClosed = false;
        aChild.Closed += (_, _) => aClosed = true;
        var bPath = close.SplitSecondWorkbook();
        var aBytes = File.ReadAllBytes(host.Path);
        var bBytes = File.ReadAllBytes(bPath);
        close.Tabs.SelectedIndex = 1;
        var bChild = OpenFullValue(host, b);
        var bText = (TextBox)bChild.Content;
        bText.Text = "B-uncommitted";
        var bClosed = false;
        bChild.Closed += (_, _) => bClosed = true;
        close.Choice = save ? MessageBoxResult.Yes : MessageBoxResult.No;
        close.CloseTab();
        await close.WaitFor(() => close.Tabs.Items.Count == 1);
        await host.Window.Dispatcher.InvokeAsync(() => { }, DispatcherPriority.ApplicationIdle);
        Assert.Single(close.Prompts);
        Assert.True(aClosed); // RED: old child remains open and silently ignores later edits.
        Assert.False(bClosed);
        Assert.Equal("B-uncommitted", bText.Text);
        Assert.Equal(bBytes, File.ReadAllBytes(bPath));
        if (save) host.AssertDiskCell("Sheet1", 5, "A-uncommitted");
        else Assert.Equal(aBytes, File.ReadAllBytes(host.Path));
        var aAfter = a.Store.GetCell(4, 2);
        bText.Text = "B-final";
        bChild.Close();
        Assert.True(bClosed);
        Assert.Equal("B-final", b.Store.GetCell(4, 2));
        Assert.Equal(aAfter, a.Store.GetCell(4, 2));
        Assert.Contains(bPath, host.DirtyFiles);
        Assert.DoesNotContain(host.Path, host.DirtyFiles);
    });
}
