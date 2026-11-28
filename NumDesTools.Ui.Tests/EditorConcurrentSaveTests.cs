extern alias EditorHost;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;

namespace NumDesTools.Ui.Tests;

public sealed partial class EditorSaveCommitTests
{
    [Fact]
    public Task Saving_RejectsRepeatAndBothCloseEntries_UntilSaveFinishes() => sta.Run(async () =>
    {
        using var closing = new ClosingHost();
        var host = closing.Host;
        using var entered = new ManualResetEventSlim();
        using var release = new ManualResetEventSlim();
        typeof(EditorHost::NumDesTools.XlsxEditor.MainWindow)
            .GetProperty("BeforeSaveWrite", BindingFlags.Instance | BindingFlags.NonPublic)!
            .SetValue(host.Window, (Action)(() => { entered.Set(); release.Wait(TimeSpan.FromSeconds(15)); }));
        host.Sheets[0].Store.SetCell(4, 2, "saved");
        host.DirtyFiles.Add(host.Path);
        var save = host.Save();
        try
        {
            Assert.True(await Task.Run(() => entered.Wait(TimeSpan.FromSeconds(5))));
            Assert.False(host.Window.IsEnabled);
            Assert.False(await host.Save());
            closing.CloseTab();
            Assert.Single(closing.Tabs.Items);
            host.Window.Close();
            Assert.False(closing.Closed);
            Assert.Empty(closing.Prompts);
            Assert.Contains(host.Path, host.DirtyFiles);
            release.Set();
            Assert.True(await save, string.Join("; ", host.Errors));
            Assert.True(host.Window.IsEnabled);
            host.AssertDiskCell("Sheet1", 5, "saved");
            closing.CloseTab();
            Assert.Empty(closing.Tabs.Items);
            var versions = (System.Collections.IDictionary)typeof(EditorHost::NumDesTools.XlsxEditor.MainWindow)
                .GetField("_fileVersions", BindingFlags.Instance | BindingFlags.NonPublic)!.GetValue(host.Window)!;
            Assert.False(versions.Contains(host.Path));
        }
        finally { release.Set(); await save; }
    });

    [Fact]
    public Task Saving_ConcurrentToolbarEdit_IsBlockedOrRemainsDirty() => sta.Run(async () =>
    {
        using var host = new SaveHost();
        using var entered = new ManualResetEventSlim();
        using var release = new ManualResetEventSlim();
        typeof(EditorHost::NumDesTools.XlsxEditor.MainWindow)
            .GetProperty("BeforeSaveWrite", BindingFlags.Instance | BindingFlags.NonPublic)!
            .SetValue(host.Window, (Action)(() => { entered.Set(); release.Wait(TimeSpan.FromSeconds(15)); }));
        host.Sheets[0].Store.SetCell(4, 2, "first-save");
        var save = host.Save();
        try
        {
            Assert.True(await Task.Run(() => entered.Wait(TimeSpan.FromSeconds(5))));
            var toolbar = ((Grid)host.Window.Content).Children.OfType<ToolBar>().Single();
            var add = toolbar.Items.OfType<Button>().Single(b => (b.Content as string)?.StartsWith("增行") == true);
            // Raise the real routed command while the worker is stalled; this also probes
            // handler-level protection against already-queued/reentrant command delivery.
            add.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
            var rows = host.Sheets[0].Store.RowCount;
            release.Set();
            Assert.True(await save, string.Join("; ", host.Errors));
            host.AssertDiskCell("Sheet1", 5, "first-save");
            if (rows != 6)
                Assert.Contains(host.Path, host.DirtyFiles); // later edit must not be silently cleared
            else
                Assert.Equal(6, rows); // blocked while saving
        }
        finally { release.Set(); await save; }
    });
}
