using System.Collections;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Threading;

namespace NumDesTools.Ui.Tests;

public sealed partial class EditorSaveCommitTests
{
    [Fact]
    public Task Search_OpenWorkbook_NormalResultsArePublished() => sta.Run(async () =>
    {
        using var close = new ClosingHost();
        var host = close.Host;
        var returned = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        host.Window.GetType().GetProperty("AfterSearchWork", BindingFlags.Instance | BindingFlags.NonPublic)!
            .SetValue(host.Window, (Action)(() => returned.TrySetResult()));
        ((TextBox)host.Window.FindName("SearchBox")).Text = "Sheet1-r5-c3";
        var searchPanel = ((Grid)host.Window.Content).Children.OfType<Grid>().Single();
        searchPanel.Children.OfType<Button>().Single(b => (string?)b.Content == "搜索")
            .RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
        await returned.Task.WaitAsync(TimeSpan.FromSeconds(5));
        await host.Window.Dispatcher.InvokeAsync(() => { }, DispatcherPriority.ApplicationIdle);
        var results = (ListBox)host.Window.FindName("SearchResults");
        Assert.Single(results.Items);
        Assert.Equal(Visibility.Visible, results.Visibility);
        Assert.Equal("1 条结果", ((TextBlock)host.Window.FindName("SearchResultText")).Text);
    });

    [Fact]
    public Task Search_ClosedAndReopenedWorkbook_DoesNotPublishOldResults() => sta.Run(async () =>
    {
        using var close = new ClosingHost();
        var host = close.Host;
        var type = host.Window.GetType();
        const BindingFlags flags = BindingFlags.Instance | BindingFlags.NonPublic;
        using var entered = new ManualResetEventSlim();
        using var release = new ManualResetEventSlim();
        var returned = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        type.GetProperty("BeforeSearchWork", flags)!.SetValue(host.Window,
            (Action)(() => { entered.Set(); release.Wait(TimeSpan.FromSeconds(15)); }));
        type.GetProperty("AfterSearchWork", flags)!.SetValue(host.Window, (Action)(() => returned.TrySetResult()));
        ((TextBox)host.Window.FindName("SearchBox")).Text = "Sheet1-r5-c3";
        var searchPanel = ((Grid)host.Window.Content).Children.OfType<Grid>().Single();
        searchPanel.Children.OfType<Button>().Single(b => (string?)b.Content == "搜索")
            .RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
        try
        {
            Assert.True(await Task.Run(() => entered.Wait(TimeSpan.FromSeconds(5))));
            close.CloseTab();
            Assert.Empty(close.Tabs.Items);
            type.GetProperty("FreezeLookup", flags)!.SetValue(host.Window,
                (Func<string, string, (int, int)>)((_, _) => (0, 0)));
            type.GetMethod("LoadFile", flags)!.Invoke(host.Window, [host.Path]);
            var loading = (ICollection<string>)type.GetField("_loadingFiles", flags)!.GetValue(host.Window)!;
            for (var i = 0; i < 500 && loading.Count > 0; i++) await Task.Delay(10);
            Assert.Empty(loading);
            Assert.Single(close.Tabs.Items);
            release.Set();
            await returned.Task.WaitAsync(TimeSpan.FromSeconds(5));
            await host.Window.Dispatcher.InvokeAsync(() => { }, DispatcherPriority.ApplicationIdle);
            var results = (ListBox)host.Window.FindName("SearchResults");
            Assert.True(results.Items.Count == 0, "Obsolete results must not target a new instance at the same path.");
            Assert.NotEqual("1 条结果", ((TextBlock)host.Window.FindName("SearchResultText")).Text);
        }
        finally { release.Set(); }
    });
}
