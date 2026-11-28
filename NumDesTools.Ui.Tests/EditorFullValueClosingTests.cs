using System.IO;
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
    public Task FullValueConflict_BlocksParentCloseAndPreservesText(bool tab) => sta.Run(async () =>
    {
        using var close = new ClosingHost();
        var host = close.Host;
        var sheet = host.Sheets[0];
        var child = OpenFullValue(host, sheet);
        ((TextBox)child.Content).Text = "child-pending";
        sheet.Store.InsertRow(0);
        var originalAtOldIndex = sheet.Store.GetCell(4, 2);
        var before = File.ReadAllBytes(host.Path);
        close.Choice = MessageBoxResult.Yes;
        close.RequestClose(tab);
        await host.Window.Dispatcher.InvokeAsync(() => { }, DispatcherPriority.ApplicationIdle);
        Assert.False(close.Closed);
        Assert.Single(close.Tabs.Items);
        Assert.Empty(close.Prompts);
        Assert.Equal("child-pending", ((TextBox)child.Content).Text);
        Assert.Equal(originalAtOldIndex, sheet.Store.GetCell(4, 2));
        Assert.True(sheet.Store.StructureChanged);
        Assert.Equal(before, File.ReadAllBytes(host.Path));
        ((TextBox)child.Content).Text = "Sheet1-r5-c3";
        child.Close();
    });

    [Fact]
    public Task FullValuePending_TabSave_NewChildEditDuringWrite_PreventsCloseUntilSaved() => sta.Run(async () =>
    {
        using var close = new ClosingHost();
        var host = close.Host;
        var child = OpenFullValue(host, host.Sheets[0]);
        var text = (TextBox)child.Content;
        text.Text = "first-snapshot";
        using var entered = new ManualResetEventSlim();
        using var release = new ManualResetEventSlim();
        host.Window.GetType().GetProperty("BeforeSaveWrite", BindingFlags.Instance | BindingFlags.NonPublic)!
            .SetValue(host.Window, (Action)(() => { entered.Set(); release.Wait(TimeSpan.FromSeconds(15)); }));
        close.Choice = MessageBoxResult.Yes;
        close.CloseTab();
        try
        {
            Assert.True(await Task.Run(() => entered.Wait(TimeSpan.FromSeconds(5))));
            text.Text = "later-edit";
            release.Set();
            await close.WaitFor(() => host.Window.IsEnabled);
            Assert.Single(close.Tabs.Items);
            Assert.Single(close.Prompts);
            host.AssertDiskCell("Sheet1", 5, "first-snapshot");
            Assert.Contains(host.Path, host.DirtyFiles);
            close.CloseTab();
            await close.WaitFor(() => close.Tabs.Items.Count == 0);
            Assert.Equal(2, close.Prompts.Count);
            host.AssertDiskCell("Sheet1", 5, "later-edit");
            child.Close();
        }
        finally { release.Set(); }
    });

    [Theory]
    [InlineData(false, true)]
    [InlineData(false, false)]
    [InlineData(true, true)]
    [InlineData(true, false)]
    public Task FullValuePending_CloseSaveOrDiscard_UsesOneConfirmation(bool tab, bool save) => sta.Run(async () =>
    {
        using var close = new ClosingHost();
        var host = close.Host;
        var sheet = host.Sheets[0];
        var child = OpenFullValue(host, sheet);
        ((TextBox)child.Content).Text = "pending-child";
        var bytes = File.ReadAllBytes(host.Path);
        close.Choice = save ? MessageBoxResult.Yes : MessageBoxResult.No;
        close.RequestClose(tab);
        await close.WaitFor(() => tab ? close.Tabs.Items.Count == 0 : close.Closed);
        Assert.Single(close.Prompts);
        if (save) host.AssertDiskCell("Sheet1", 5, "pending-child");
        else Assert.Equal(bytes, File.ReadAllBytes(host.Path));
        var after = File.ReadAllBytes(host.Path);
        child.Close();
        await host.Window.Dispatcher.InvokeAsync(() => { }, DispatcherPriority.ApplicationIdle);
        Assert.Equal(after, File.ReadAllBytes(host.Path));
        Assert.DoesNotContain(host.Path, host.DirtyFiles);
    });

    [Fact]
    public Task FullValuePending_InactiveWorkbookTabSave_OnlySavesItsOwner() => sta.Run(async () =>
    {
        using var close = new ClosingHost();
        var host = close.Host;
        var child = OpenFullValue(host, host.Sheets[0]);
        ((TextBox)child.Content).Text = "inactive-A";
        var otherPath = close.SplitSecondWorkbook();
        var otherBytes = File.ReadAllBytes(otherPath);
        close.Tabs.SelectedIndex = 1;
        close.Choice = MessageBoxResult.Yes;
        close.CloseTab();
        await close.WaitFor(() => close.Tabs.Items.Count == 1);
        Assert.Single(close.Prompts);
        host.AssertDiskCell("Sheet1", 5, "inactive-A");
        Assert.Equal(otherBytes, File.ReadAllBytes(otherPath));
        Assert.DoesNotContain(otherPath, host.DirtyFiles);
        child.Close();
    });

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public Task FullValuePending_CloseCancel_PreservesChildAndWorkbook(bool tab) => sta.Run(async () =>
    {
        using var close = new ClosingHost();
        var host = close.Host;
        var child = OpenFullValue(host, host.Sheets[0]);
        var text = (TextBox)child.Content;
        text.Text = "pending-child";
        var bytes = File.ReadAllBytes(host.Path);
        var childClosed = false;
        child.Closed += (_, _) => childClosed = true;
        close.RequestClose(tab);
        await host.Window.Dispatcher.InvokeAsync(() => { }, DispatcherPriority.ApplicationIdle);
        Assert.Single(close.Prompts);
        Assert.False(close.Closed);
        Assert.Single(close.Tabs.Items);
        Assert.False(childClosed);
        Assert.Equal("pending-child", text.Text);
        Assert.Equal(bytes, File.ReadAllBytes(host.Path));
    });
}
