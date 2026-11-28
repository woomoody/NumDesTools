extern alias EditorHost;
using System.Reflection;
using System.Collections;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Threading;

namespace NumDesTools.Ui.Tests;

public sealed partial class EditorSaveCommitTests
{
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public Task Saving_LateStructuralEdit_RemainsDirtyAndCanBeSaved(bool append) => sta.Run(async () =>
    {
        using var host = new SaveHost();
        var store = host.Sheets[0].Store;
        host.Select(host.Sheets[0]);
        store.SetCell(4, 2, "snapshot");
        using var entered = new ManualResetEventSlim();
        using var release = new ManualResetEventSlim();
        typeof(EditorHost::NumDesTools.XlsxEditor.MainWindow)
            .GetProperty("BeforeSaveWrite", BindingFlags.Instance | BindingFlags.NonPublic)!
            .SetValue(host.Window, (Action)(() => { entered.Set(); release.Wait(TimeSpan.FromSeconds(15)); }));
        var save = host.Save();
        try
        {
            Assert.True(await Task.Run(() => entered.Wait(TimeSpan.FromSeconds(5))));
            if (append) store.AppendRow(); else store.InsertRow(store.RowCount);
            store.SetCell(6, 2, "late-row");
            release.Set();
            Assert.False(await save);
            Assert.True(store.StructureChanged);
            Assert.Contains(host.Path, host.DirtyFiles);
            host.AssertDiskCell("Sheet1", 5, "snapshot");
            Assert.True(await host.Save(), string.Join("; ", host.Errors));
            host.AssertDiskCell("Sheet1", 7, "late-row");
            Assert.DoesNotContain(host.Path, host.DirtyFiles);
        }
        finally { release.Set(); await save; }
    });

    [Fact]
    public Task Saving_FullPlan_LateCellEditRemainsDirty() => sta.Run(async () =>
    {
        using var host = new SaveHost();
        var store = host.Sheets[0].Store;
        host.Select(host.Sheets[0]);
        store.InsertRow(6);
        store.SetCell(6, 2, "snapshot");
        using var entered = new ManualResetEventSlim();
        using var release = new ManualResetEventSlim();
        typeof(EditorHost::NumDesTools.XlsxEditor.MainWindow)
            .GetProperty("BeforeSaveWrite", BindingFlags.Instance | BindingFlags.NonPublic)!
            .SetValue(host.Window, (Action)(() => { entered.Set(); release.Wait(TimeSpan.FromSeconds(15)); }));
        var save = host.Save();
        try
        {
            Assert.True(await Task.Run(() => entered.Wait(TimeSpan.FromSeconds(5))));
            store.SetCell(6, 2, "later");
            release.Set();
            Assert.False(await save);
            host.AssertDiskCell("Sheet1", 7, "snapshot");
            Assert.Contains((6, 2), store.DirtyCells);
            Assert.Contains(host.Path, host.DirtyFiles);
            Assert.True(await host.Save(), string.Join("; ", host.Errors));
            host.AssertDiskCell("Sheet1", 7, "later");
        }
        finally { release.Set(); await save; }
    });

    [Fact]
    public Task ClosedWorkbook_QueuedContextCommand_DoesNotModifyOtherWorkbook() => sta.Run(async () =>
    {
        using var close = new ClosingHost();
        var host = close.Host;
        var oldGrid = host.Sheets[0].Main;
        var other = host.Sheets[1];
        var otherPath = close.SplitSecondWorkbook();
        close.Tabs.SelectedIndex = 1;
        var count = other.Store.RowCount;
        var command = oldGrid.ContextMenu!.Items.OfType<MenuItem>()
            .Single(item => (string)item.Header == "在下方插入行");
        var queued = host.Window.Dispatcher.BeginInvoke(DispatcherPriority.Background,
            new Action(() => command.RaiseEvent(new RoutedEventArgs(MenuItem.ClickEvent))));
        close.CloseTab();
        Assert.Single(close.Tabs.Items);
        await queued.Task;
        Assert.Equal(count, other.Store.RowCount);
        Assert.DoesNotContain(otherPath, host.DirtyFiles);
    });

    [Fact]
    public Task Load_AfterWindowClosed_MustNotPublishWorkbook() => sta.Run(async () =>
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
        type.GetProperty("FreezeLookup", flags)!.SetValue(host.Window,
            (Func<string, string, (int, int)>)((_, _) => (0, 0)));
        using var entered = new ManualResetEventSlim();
        using var release = new ManualResetEventSlim();
        type.GetProperty("BeforeLoadRead", flags)!.SetValue(host.Window,
            (Action)(() => { entered.Set(); release.Wait(TimeSpan.FromSeconds(15)); }));
        var closed = false;
        host.Window.Closed += (_, _) => closed = true;
        type.GetMethod("LoadFile", flags)!.Invoke(host.Window, [host.Path]);
        try
        {
            Assert.True(await Task.Run(() => entered.Wait(TimeSpan.FromSeconds(5))));
            host.Window.Close();
            Assert.True(closed);
            release.Set();
            var loading = (ICollection<string>)Field("_loadingFiles");
            for (var i = 0; i < 500 && loading.Count > 0; i++) await Task.Delay(10);
            Assert.Empty(loading);
            await host.Window.Dispatcher.InvokeAsync(() => { }, DispatcherPriority.ApplicationIdle);
            Assert.Empty(tabs.Items);
            Assert.Empty((IDictionary)Field("_sheets"));
            Assert.Empty((IDictionary)Field("_fileVersions"));
        }
        finally { release.Set(); }
    });

    [Fact]
    public Task Saving_LateStoreEdit_RemainsDirtyAndCanBeSaved() => sta.Run(async () =>
    {
        using var close = new ClosingHost();
        var host = close.Host;
        var sheet = host.Sheets[0];
        host.Select(sheet);
        sheet.Store.SetCell(4, 2, "snapshot");
        host.DirtyFiles.Add(host.Path);
        using var entered = new ManualResetEventSlim();
        using var release = new ManualResetEventSlim();
        typeof(EditorHost::NumDesTools.XlsxEditor.MainWindow)
            .GetProperty("BeforeSaveWrite", BindingFlags.Instance | BindingFlags.NonPublic)!
            .SetValue(host.Window, (Action)(() => { entered.Set(); release.Wait(TimeSpan.FromSeconds(15)); }));
        var save = host.Save();
        try
        {
            Assert.True(await Task.Run(() => entered.Wait(TimeSpan.FromSeconds(5))));
            sheet.Store.SetCell(4, 2, "Sheet1-r5-c3"); // revert to pre-save original
            release.Set();
            await save;
            host.AssertDiskCell("Sheet1", 5, "snapshot");
            Assert.Equal("Sheet1-r5-c3", sheet.Store.GetCell(4, 2));
            Assert.Contains(host.Path, host.DirtyFiles);
            Assert.Contains((4, 2), sheet.Store.DirtyCells);
            host.Window.Close();
            await host.Window.Dispatcher.InvokeAsync(() => { }, DispatcherPriority.ApplicationIdle);
            Assert.Single(close.Prompts);
            Assert.False(close.Closed);
            Assert.True(await host.Save(), string.Join("; ", host.Errors));
            host.AssertDiskCell("Sheet1", 5, "Sheet1-r5-c3");
            Assert.DoesNotContain(host.Path, host.DirtyFiles);
        }
        finally { release.Set(); await save; }
    });

    [Fact]
    public Task Saving_QueuedUndo_MustNotLoseUnsavedEdit() => sta.Run(async () =>
    {
        using var close = new ClosingHost();
        var host = close.Host;
        var sheet = host.Sheets[0];
        host.Select(sheet);
        host.Edit(sheet.Main, 4, "published-by-save");
        Assert.True(sheet.Main.CommitEdit(DataGridEditingUnit.Cell, true));
        Assert.True(sheet.Main.CommitEdit(DataGridEditingUnit.Row, true));
        using var entered = new ManualResetEventSlim();
        using var release = new ManualResetEventSlim();
        typeof(EditorHost::NumDesTools.XlsxEditor.MainWindow)
            .GetProperty("BeforeSaveWrite", BindingFlags.Instance | BindingFlags.NonPublic)!
            .SetValue(host.Window, (Action)(() => { entered.Set(); release.Wait(TimeSpan.FromSeconds(15)); }));
        var toolbar = ((Grid)host.Window.Content).Children.OfType<ToolBar>().Single();
        var undo = toolbar.Items.OfType<Button>().Single(b => (b.Content as string)?.StartsWith("撤销") == true);
        var save = host.Save();
        try
        {
            Assert.True(await Task.Run(() => entered.Wait(TimeSpan.FromSeconds(5))));
            // Routed delivery simulates an already-queued/programmatic click, not native input.
            undo.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
            var afterUndo = sheet.Store.GetCell(4, 2);
            release.Set();
            Assert.True(await save, string.Join("; ", host.Errors));
            host.AssertDiskCell("Sheet1", 5, "published-by-save");
            if (afterUndo != "published-by-save")
            {
                Assert.Equal("Sheet1-r5-c3", afterUndo);
                Assert.Contains(host.Path, host.DirtyFiles);
                Assert.Contains((4, 2), sheet.Store.DirtyCells);
                host.Window.Close();
                await host.Window.Dispatcher.InvokeAsync(() => { }, DispatcherPriority.ApplicationIdle);
                Assert.Single(close.Prompts);
                Assert.False(close.Closed);
            }
            else
                Assert.Equal("published-by-save", sheet.Store.GetCell(4, 2));
        }
        finally { release.Set(); await save; }
    });
}
