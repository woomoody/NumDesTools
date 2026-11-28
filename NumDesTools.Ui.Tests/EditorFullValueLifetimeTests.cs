extern alias EditorHost;
using System.Collections;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Threading;

namespace NumDesTools.Ui.Tests;

public sealed partial class EditorSaveCommitTests
{
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public Task Load_CancelException_RestoresOpenOrDoesNotTouchClosedWindow(bool closeWindow) => sta.Run(async () =>
    {
        using var host = new SaveHost();
        var type = host.Window.GetType();
        const BindingFlags flags = BindingFlags.Instance | BindingFlags.NonPublic;
        object Field(string name) => type.GetField(name, flags)!.GetValue(host.Window)!;
        var tabs = (TabControl)host.Window.FindName("Tabs");
        tabs.Items.Clear();
        ((IDictionary)Field("_sheets")).Clear();
        ((IDictionary)Field("_fileVersions")).Clear();
        host.DirtyFiles.Clear();
        var bytes = System.IO.File.ReadAllBytes(host.Path);
        using var entered = new ManualResetEventSlim();
        using var release = new ManualResetEventSlim();
        type.GetProperty("BeforeLoadRead", flags)!.SetValue(host.Window,
            (Action)(() => { entered.Set(); release.Wait(TimeSpan.FromSeconds(15)); throw new OperationCanceledException("synthetic cancellation"); }));
        type.GetMethod("LoadFile", flags)!.Invoke(host.Window, [host.Path]);
        try
        {
            Assert.True(await Task.Run(() => entered.Wait(TimeSpan.FromSeconds(5))));
            if (closeWindow) host.Window.Close();
            var beforeStatus = host.Status.Text;
            var beforeEnabled = tabs.IsEnabled;
            release.Set();
            var loading = (ICollection<string>)Field("_loadingFiles");
            for (var i = 0; i < 500 && loading.Count > 0; i++) await Task.Delay(10);
            Assert.Empty(loading);
            await host.Window.Dispatcher.InvokeAsync(() => { }, DispatcherPriority.ApplicationIdle);
            Assert.Empty(tabs.Items);
            Assert.Empty((IDictionary)Field("_sheets"));
            Assert.Empty((IDictionary)Field("_fileVersions"));
            Assert.Equal(bytes, System.IO.File.ReadAllBytes(host.Path));
            if (closeWindow)
            {
                Assert.Equal(beforeStatus, host.Status.Text);
                Assert.Equal(beforeEnabled, tabs.IsEnabled);
            }
            else
            {
                Assert.True(tabs.IsEnabled);
                Assert.Contains("加载失败", host.Status.Text);
            }
        }
        finally { release.Set(); }
    });

    private static Window OpenFullValue(SaveHost host, Sheet sheet)
    {
        host.Select(sheet);
        host.Edit(sheet.Main, 4, sheet.Store.GetCell(4, 2)!);
        sheet.Main.CancelEdit(DataGridEditingUnit.Cell);
        sheet.Main.CancelEdit(DataGridEditingUnit.Row);
        sheet.Main.CurrentCell = new DataGridCellInfo(sheet.Main.Items[4], sheet.Main.Columns[2]);
        Window? child = null;
        typeof(EditorHost::NumDesTools.XlsxEditor.MainWindow)
            .GetProperty("FullValuePresenter", BindingFlags.Instance | BindingFlags.NonPublic)!
            .SetValue(host.Window, (Action<Window>)(window => child = window));
        var toolbar = ((Grid)host.Window.Content).Children.OfType<ToolBar>().Single();
        var button = toolbar.Items.OfType<Button>().Single(b => (string?)b.Content == "查看完整值");
        button.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
        Assert.NotNull(child);
        Assert.False(child.IsVisible);
        return child;
    }

    [Fact]
    public Task FullValue_ConcurrentCellChange_PreservesBothAndKeepsChildOpen() => sta.Run(async () =>
    {
        using var close = new ClosingHost();
        var host = close.Host;
        var sheet = host.Sheets[0];
        var child = OpenFullValue(host, sheet);
        ((TextBox)child.Content).Text = "child-edit";
        sheet.Store.SetCell(4, 2, "newer-grid-edit");
        host.DirtyFiles.Add(host.Path);
        var closed = false;
        child.Closed += (_, _) => closed = true;
        child.Close();
        await host.Window.Dispatcher.InvokeAsync(() => { }, DispatcherPriority.ApplicationIdle);
        Assert.Equal("newer-grid-edit", sheet.Store.GetCell(4, 2));
        Assert.False(closed);
        Assert.Equal("child-edit", ((TextBox)child.Content).Text);
        Assert.Contains(host.Path, host.DirtyFiles);
        ((TextBox)child.Content).Text = "Sheet1-r5-c3";
        child.Close();
        Assert.True(closed);
        Assert.Equal("newer-grid-edit", sheet.Store.GetCell(4, 2));
    });

    [Fact]
    public Task FullValue_AfterMainWindowClosed_CallbackCannotEditOldStore() => sta.Run(async () =>
    {
        using var close = new ClosingHost();
        var host = close.Host;
        var sheet = host.Sheets[0];
        var child = OpenFullValue(host, sheet);
        ((TextBox)child.Content).Text = "after-close";
        close.Choice = MessageBoxResult.No; // discard is now explicit, not a silent clean close
        host.Window.Close();
        Assert.True(close.Closed);
        var beforeLateCallback = sheet.Store.GetCell(4, 2);
        ((TextBox)child.Content).Text = "late-after-parent-close";
        child.Close();
        await host.Window.Dispatcher.InvokeAsync(() => { }, DispatcherPriority.ApplicationIdle);
        Assert.Equal(beforeLateCallback, sheet.Store.GetCell(4, 2));
        Assert.Empty(host.DirtyFiles);
    });

    [Fact]
    public Task FullValue_StructureChangesWhileOpen_DoesNotEditDifferentRow() => sta.Run(async () =>
    {
        using var close = new ClosingHost();
        var host = close.Host;
        var sheet = host.Sheets[0];
        var child = OpenFullValue(host, sheet);
        ((TextBox)child.Content).Text = "should-not-target-shifted-row";
        sheet.Store.InsertRow(0);
        var shiftedCell = sheet.Store.GetCell(4, 2);
        var actualOriginal = sheet.Store.GetCell(5, 2);
        var closed = false;
        child.Closed += (_, _) => closed = true;
        child.Close();
        await host.Window.Dispatcher.InvokeAsync(() => { }, DispatcherPriority.ApplicationIdle);
        Assert.Equal(shiftedCell, sheet.Store.GetCell(4, 2));
        Assert.Equal(actualOriginal, sheet.Store.GetCell(5, 2));
        Assert.True(sheet.Store.StructureChanged);
        Assert.False(closed); // retain the user's text, not silently discard it
        ((TextBox)child.Content).Text = "Sheet1-r5-c3"; // abandon child edit
        child.Close();
        Assert.True(closed);
    });

    [Fact]
    public Task FullValue_ClosedAndReopenedSamePath_LateCallbackCannotAffectNewGeneration() => sta.Run(async () =>
    {
        using var close = new ClosingHost();
        var host = close.Host;
        var old = host.Sheets[0];
        var otherPath = close.SplitSecondWorkbook();
        var child = OpenFullValue(host, old);
        ((TextBox)child.Content).Text = "obsolete-edit";
        close.Tabs.SelectedIndex = 1;
        close.Choice = MessageBoxResult.No;
        close.CloseTab();
        var oldAfterClose = old.Store.GetCell(4, 2);
        const BindingFlags flags = BindingFlags.Instance | BindingFlags.NonPublic;
        var type = host.Window.GetType();
        type.GetProperty("FreezeLookup", flags)!.SetValue(host.Window,
            (Func<string, string, (int, int)>)((_, _) => (0, 0)));
        type.GetMethod("LoadFile", flags)!.Invoke(host.Window, [host.Path]);
        var loading = (ICollection<string>)type.GetField("_loadingFiles", flags)!.GetValue(host.Window)!;
        for (var i = 0; i < 500 && loading.Count > 0; i++) await Task.Delay(10);
        Assert.Empty(loading);
        Assert.Equal(2, close.Tabs.Items.Count);
        var states = (IDictionary)type.GetField("_sheets", flags)!.GetValue(host.Window)!;
        var reopened = states.Values.Cast<object>().Single(s =>
            (string?)s.GetType().GetProperty("FilePath")!.GetValue(s) == host.Path &&
            (string?)s.GetType().GetProperty("SheetName")!.GetValue(s) == "Sheet1");
        var newStore = (EditorHost::NumDesTools.XlsxEditor.ColumnStore)reopened.GetType().GetProperty("Store")!.GetValue(reopened)!;
        Assert.NotSame(old.Store, newStore);
        ((TextBox)child.Content).Text = "late-obsolete-edit";
        child.Close();
        await host.Window.Dispatcher.InvokeAsync(() => { }, DispatcherPriority.ApplicationIdle);
        Assert.Equal(oldAfterClose, old.Store.GetCell(4, 2));
        Assert.Equal("Sheet1-r5-c3", newStore.GetCell(4, 2));
        Assert.Empty(newStore.DirtyCells);
        Assert.DoesNotContain(host.Path, host.DirtyFiles);
        Assert.DoesNotContain(otherPath, host.DirtyFiles);
    });

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public Task FullValue_UnchangedOrRestoredText_DoesNotMarkDirty(bool changedThenRestored) => sta.Run(async () =>
    {
        using var close = new ClosingHost();
        var host = close.Host;
        var sheet = host.Sheets[0];
        var child = OpenFullValue(host, sheet);
        var text = (TextBox)child.Content;
        if (changedThenRestored) { text.Text = "discard"; text.Text = "Sheet1-r5-c3"; }
        child.Close();
        await host.Window.Dispatcher.InvokeAsync(() => { }, DispatcherPriority.ApplicationIdle);
        Assert.Equal("Sheet1-r5-c3", sheet.Store.GetCell(4, 2));
        Assert.Empty(sheet.Store.DirtyCells);
        Assert.Empty(host.DirtyFiles);
    });

    [Fact]
    public Task FullValue_ClosedWorkbook_LateCallbackDoesNotEditOrMarkAnother() => sta.Run(async () =>
    {
        using var close = new ClosingHost();
        var host = close.Host;
        var old = host.Sheets[0];
        var other = host.Sheets[1];
        var otherPath = close.SplitSecondWorkbook();
        var child = OpenFullValue(host, old);
        ((TextBox)child.Content).Text = "late-A-value";
        close.Tabs.SelectedIndex = 1;
        close.Choice = MessageBoxResult.No;
        close.CloseTab();
        Assert.Single(close.Tabs.Items);
        Assert.Empty(host.DirtyFiles);
        var oldAfterClose = old.Store.GetCell(4, 2);
        ((TextBox)child.Content).Text = "later-still";
        child.Close();
        await host.Window.Dispatcher.InvokeAsync(() => { }, DispatcherPriority.ApplicationIdle);
        Assert.Equal(oldAfterClose, old.Store.GetCell(4, 2));
        Assert.Equal("Sheet2-r5-c3", other.Store.GetCell(4, 2));
        Assert.DoesNotContain(host.Path, host.DirtyFiles);
        Assert.DoesNotContain(otherPath, host.DirtyFiles);

    });

    [Fact]
    public Task FullValue_SwitchWorkbook_ChangedTextMarksOriginalOwnerOnly() => sta.Run(async () =>
    {
        using var close = new ClosingHost();
        var host = close.Host;
        var old = host.Sheets[0];
        var other = host.Sheets[1];
        var otherPath = close.SplitSecondWorkbook();
        var child = OpenFullValue(host, old);
        ((TextBox)child.Content).Text = "owner-A-value";
        close.Tabs.SelectedIndex = 1;
        child.Close();
        await host.Window.Dispatcher.InvokeAsync(() => { }, DispatcherPriority.ApplicationIdle);
        Assert.Equal("owner-A-value", old.Store.GetCell(4, 2));
        Assert.Equal("Sheet2-r5-c3", other.Store.GetCell(4, 2));
        Assert.Contains(host.Path, host.DirtyFiles);
        Assert.DoesNotContain(otherPath, host.DirtyFiles);
        Assert.Contains((4, 2), old.Store.DirtyCells);
        close.Tabs.SelectedIndex = 0;
        var toolbar = ((Grid)host.Window.Content).Children.OfType<ToolBar>().Single();
        var undo = toolbar.Items.OfType<Button>().Single(b => (b.Content as string)?.StartsWith("撤销") == true);
        var redo = toolbar.Items.OfType<Button>().Single(b => (b.Content as string)?.StartsWith("重做") == true);
        undo.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
        Assert.Equal("Sheet1-r5-c3", old.Store.GetCell(4, 2));
        redo.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
        Assert.Equal("owner-A-value", old.Store.GetCell(4, 2));
        var otherBytes = System.IO.File.ReadAllBytes(otherPath);
        Assert.True(await host.Save(), string.Join("; ", host.Errors));
        host.AssertDiskCell("Sheet1", 5, "owner-A-value");
        Assert.Equal(otherBytes, System.IO.File.ReadAllBytes(otherPath));
    });
}
