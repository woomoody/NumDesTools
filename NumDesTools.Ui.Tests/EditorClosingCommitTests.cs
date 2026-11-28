extern alias EditorHost;
extern alias EditorCore;

using System.Collections;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Threading;
using EditorHost::NumDesTools.XlsxEditor;
using OfficeOpenXml;

namespace NumDesTools.Ui.Tests;

// Keep the actual Editor tests in one class/STA fixture: WPF permits one Application per process.
// This partial adds real Closing/tab-button regressions, not just compiled-call guards.
public sealed partial class EditorSaveCommitTests
{
    [Fact]
    public Task ClosingApp_CleanDirtyFiles_PendingTextBoxEdit_PromptsBeforeClosing() =>
        sta.Run(async () =>
        {
            using var close = new ClosingHost();
            var host = close.Host;
            var sheet = host.Sheets[1];
            host.Select(sheet);
            host.Edit(sheet.Main, 4, "close-save-no-enter");
            Assert.Empty(host.DirtyFiles);
            Assert.Empty(sheet.Store.DirtyCells);
            Assert.True(Editing(sheet.Main).IsEditingItem);
            Assert.Equal("Sheet2-r5-c3", sheet.Store.GetCell(4, 2));
            var before = File.ReadAllBytes(host.Path);
            var lastWrite = File.GetLastWriteTimeUtc(host.Path);

            host.Window.Close(); // Actual WPF Closing event, never Show/Activate/native input.
            await host.Window.Dispatcher.InvokeAsync(() => { }, DispatcherPriority.ApplicationIdle);

            Assert.Single(close.Prompts); // RED: pre-fix clean gate closes silently, zero prompts.
            Assert.False(close.Closed);
            Assert.Equal("close-save-no-enter", sheet.Store.GetCell(4, 2));
            Assert.False(Editing(sheet.Main).IsEditingItem);
            Assert.Contains(host.Path, host.DirtyFiles);
            Assert.Equal(before, File.ReadAllBytes(host.Path));
            Assert.Equal(lastWrite, File.GetLastWriteTimeUtc(host.Path));
            Assert.True(close.Tabs.IsEnabled);
            Assert.False(host.Window.IsVisible);
            Assert.Empty(host.Errors);
        });

    [Fact]
    public Task ClosingTab_CleanDirtyFiles_PendingTextBoxEdit_PromptsBeforeRemovingWorkbook() =>
        sta.Run(async () =>
        {
            using var close = new ClosingHost();
            var host = close.Host;
            var sheet = host.Sheets[1];
            host.Select(sheet);
            host.Edit(sheet.Main, 4, "tab-save-no-enter");
            Assert.Empty(host.DirtyFiles);
            Assert.Empty(sheet.Store.DirtyCells);
            Assert.True(Editing(sheet.Main).IsEditingItem);
            var before = File.ReadAllBytes(host.Path);
            var lastWrite = File.GetLastWriteTimeUtc(host.Path);

            close.CloseTab(); // Real BuildWorkbookTab button and its Click handler.
            await host.Window.Dispatcher.InvokeAsync(() => { }, DispatcherPriority.ApplicationIdle);

            Assert.Single(close.Prompts); // RED: old tab path removes a clean-marked editing file.
            Assert.Single(close.Tabs.Items);
            Assert.False(close.Closed);
            Assert.Equal("tab-save-no-enter", sheet.Store.GetCell(4, 2));
            Assert.False(Editing(sheet.Main).IsEditingItem);
            Assert.Contains(host.Path, host.DirtyFiles);
            Assert.Equal(before, File.ReadAllBytes(host.Path));
            Assert.Equal(lastWrite, File.GetLastWriteTimeUtc(host.Path));
            Assert.True(close.Tabs.IsEnabled);
            Assert.Empty(host.Errors);
        });

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public Task Closing_MultipleFiles_PendingInactiveWorkbook_IsMarkedAndPrompted(bool tab) =>
        sta.Run(async () =>
        {
            using var close = new ClosingHost();
            var host = close.Host;
            var editing = host.Sheets[0];
            host.Select(editing);
            host.Edit(editing.Main, 4, "inactive-file-last-edit");
            var otherPath = close.SplitSecondWorkbook();
            close.Tabs.SelectedIndex = 1; // current file is clean, pending editor belongs to file 1
            Assert.Empty(host.DirtyFiles);
            Assert.True(Editing(editing.Main).IsEditingItem);
            var before = File.ReadAllBytes(host.Path);
            var otherBefore = File.ReadAllBytes(otherPath);

            if (tab)
                close.CloseTab(); // close the inactive first workbook, not the selected clean one
            else
                host.Window.Close();
            await host.Window.Dispatcher.InvokeAsync(() => { }, DispatcherPriority.ApplicationIdle);

            Assert.Contains(host.Path, host.DirtyFiles);
            Assert.DoesNotContain(otherPath, host.DirtyFiles);
            var prompt = Assert.Single(close.Prompts);
            Assert.Contains(System.IO.Path.GetFileName(host.Path), prompt.Message);
            Assert.DoesNotContain(System.IO.Path.GetFileName(otherPath), prompt.Message);
            Assert.Equal(2, close.Tabs.Items.Count);
            Assert.False(close.Closed);
            Assert.False(Editing(editing.Main).IsEditingItem);
            Assert.Equal("inactive-file-last-edit", editing.Store.GetCell(4, 2));
            Assert.Equal(before, File.ReadAllBytes(host.Path));
            Assert.Equal(otherBefore, File.ReadAllBytes(otherPath));
            Assert.True(close.Tabs.IsEnabled);
            Assert.Empty(host.Errors);
        });

    [Theory]
    [InlineData(false, false, false)]
    [InlineData(false, false, true)]
    [InlineData(false, true, false)]
    [InlineData(false, true, true)]
    [InlineData(true, false, false)]
    [InlineData(true, false, true)]
    [InlineData(true, true, false)]
    [InlineData(true, true, true)]
    public Task Closing_ValidationRefusal_CancelsBeforePromptAndRetainsDirty_ThenCanSave(
        bool tab,
        bool frozen,
        bool rowValidation
    ) =>
        sta.Run(async () =>
        {
            using var close = new ClosingHost { Choice = MessageBoxResult.No };
            var host = close.Host;
            var first = host.Sheets[0];
            var last = host.Sheets[1];
            host.Select(first);
            host.Edit(first.Main, 4, "0012");
            Assert.True(first.Main.CommitEdit(DataGridEditingUnit.Cell, true));
            Assert.True(first.Main.CommitEdit(DataGridEditingUnit.Row, true));
            host.Select(last);
            var grid = frozen ? last.Frozen : last.Main;
            var row = frozen ? 0 : 4;
            var rule = new SaveValidationRule();
            if (rowValidation)
                grid.RowValidationRules.Add(rule);
            else
                grid.CellEditEnding += (_, args) =>
                {
                    if (args.EditAction == DataGridEditAction.Commit)
                        args.Cancel = !rule.Validate(
                            ((TextBox)args.EditingElement).Text,
                            CultureInfo.InvariantCulture
                        ).IsValid;
                };
            host.Edit(grid, row, "rejected-last-edit");
            var before = File.ReadAllBytes(host.Path);
            var lastWrite = File.GetLastWriteTimeUtc(host.Path);
            var cursor = host.Window.Cursor;

            close.RequestClose(tab);
            await host.Window.Dispatcher.InvokeAsync(() => { }, DispatcherPriority.ApplicationIdle);

            Assert.True(rule.Calls > 0);
            Assert.Empty(close.Prompts); // even No/discard must not bypass rejected validation
            Assert.False(close.Closed);
            Assert.Single(close.Tabs.Items);
            Assert.True(Editing(grid).IsEditingItem);
            Assert.Contains((4, 2), first.Store.DirtyCells);
            Assert.Contains(host.Path, host.DirtyFiles);
            Assert.Equal(before, File.ReadAllBytes(host.Path));
            Assert.Equal(lastWrite, File.GetLastWriteTimeUtc(host.Path));
            Assert.Contains("文件未写入", host.Status.Text);
            Assert.True(close.Tabs.IsEnabled);
            Assert.Same(cursor, host.Window.Cursor);
            Assert.Empty(host.Errors);

            rule.Accept = true;
            close.Choice = MessageBoxResult.Yes;
            close.RequestClose(tab);
            await close.WaitFor(() => tab ? close.Tabs.Items.Count == 0 : close.Closed);
            Assert.Single(close.Prompts);
            host.AssertDiskCell("Sheet1", 5, "0012");
            host.AssertDiskCell("Sheet2", row + 1, "rejected-last-edit");
            Assert.Empty(first.Store.DirtyCells);
            Assert.Empty(last.Store.DirtyCells);
            Assert.Empty(host.DirtyFiles);
            Assert.False(Editing(grid).IsEditingItem);
            Assert.True(close.Tabs.IsEnabled);
            Assert.Same(Cursors.Arrow, host.Window.Cursor);
            Assert.Empty(host.Errors);
        });

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public Task Closing_AllMainAndFrozenGrids_CommitBeforePrompt_YesSavesAllSheets(bool tab) =>
        sta.Run(async () =>
        {
            using var close = new ClosingHost();
            var host = close.Host;
            foreach (var sheet in host.Sheets)
            {
                host.Select(sheet);
                host.Edit(sheet.Main, 4, sheet.Name + "-main-pending");
                host.Edit(sheet.Frozen, 0, sheet.Name + "-frozen-pending");
            }
            Assert.Empty(host.DirtyFiles);
            var before = File.ReadAllBytes(host.Path);

            close.RequestClose(tab);
            await host.Window.Dispatcher.InvokeAsync(() => { }, DispatcherPriority.ApplicationIdle);

            Assert.Single(close.Prompts);
            Assert.False(close.Closed);
            Assert.Single(close.Tabs.Items);
            Assert.Equal(before, File.ReadAllBytes(host.Path));
            foreach (var sheet in host.Sheets)
            {
                Assert.Equal(sheet.Name + "-main-pending", sheet.Store.GetCell(4, 2));
                Assert.Equal(sheet.Name + "-frozen-pending", sheet.Store.GetCell(0, 2));
                Assert.False(Editing(sheet.Main).IsEditingItem);
                Assert.False(Editing(sheet.Frozen).IsEditingItem);
                sheet.Main.Items.Refresh();
                sheet.Frozen.Items.Refresh();
            }

            close.Choice = MessageBoxResult.Yes;
            close.RequestClose(tab);
            await close.WaitFor(() => tab ? close.Tabs.Items.Count == 0 : close.Closed);
            Assert.Equal(2, close.Prompts.Count);
            foreach (var sheet in host.Sheets)
            {
                host.AssertDiskCell(sheet.Name, 5, sheet.Name + "-main-pending");
                host.AssertDiskCell(sheet.Name, 1, sheet.Name + "-frozen-pending");
                Assert.Empty(sheet.Store.DirtyCells);
            }
            Assert.Empty(host.DirtyFiles);
            Assert.True(close.Tabs.IsEnabled);
            Assert.Same(Cursors.Arrow, host.Window.Cursor);
            Assert.Empty(host.Errors);
        });

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public Task Closing_YesWriteFailure_KeepsWorkbookAndDirty_RestoresControls_ThenCanRetry(
        bool tab
    ) =>
        sta.Run(async () =>
        {
            using var close = new ClosingHost { Choice = MessageBoxResult.Yes };
            var host = close.Host;
            var sheet = host.Sheets[1];
            host.Select(sheet);
            host.Edit(sheet.Main, 4, "write-failure-last-edit");
            Assert.Empty(host.DirtyFiles);
            var before = File.ReadAllBytes(host.Path);
            var lastWrite = File.GetLastWriteTimeUtc(host.Path);
            using (
                var blocker = new FileStream(
                    host.Path,
                    FileMode.Open,
                    FileAccess.Read,
                    FileShare.Read
                )
            )
            {
                close.RequestClose(tab);
                await close.WaitFor(() => host.Errors.Count == 1 && close.Tabs.IsEnabled);

                Assert.Single(close.Prompts);
                Assert.False(close.Closed);
                Assert.Single(close.Tabs.Items);
                Assert.Contains(host.Path, host.DirtyFiles);
                Assert.Contains((4, 2), sheet.Store.DirtyCells);
                Assert.Equal("write-failure-last-edit", sheet.Store.GetCell(4, 2));
                Assert.False(Editing(sheet.Main).IsEditingItem);
                Assert.Equal(before, File.ReadAllBytes(host.Path));
                Assert.Equal(lastWrite, File.GetLastWriteTimeUtc(host.Path));
                Assert.True(close.Tabs.IsEnabled);
                Assert.Same(Cursors.Arrow, host.Window.Cursor);
                // SaveFailureReporter captures only this scratch failure: no modal/log write.
            }

            close.RequestClose(tab);
            await close.WaitFor(() => tab ? close.Tabs.Items.Count == 0 : close.Closed);
            host.AssertDiskCell("Sheet2", 5, "write-failure-last-edit");
            Assert.Empty(host.DirtyFiles);
            Assert.Empty(sheet.Store.DirtyCells);
            Assert.Single(host.Errors);
            Assert.True(close.Tabs.IsEnabled);
            Assert.Same(Cursors.Arrow, host.Window.Cursor);
        });

    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public Task Closing_CleanOrExplicitNo_ClosesWithoutWriting(bool tab, bool edit) =>
        sta.Run(async () =>
        {
            using var close = new ClosingHost { Choice = MessageBoxResult.No };
            var host = close.Host;
            if (edit)
            {
                host.Select(host.Sheets[1]);
                host.Edit(host.Sheets[1].Main, 4, "explicitly-discarded");
            }
            var before = File.ReadAllBytes(host.Path);
            var lastWrite = File.GetLastWriteTimeUtc(host.Path);

            close.RequestClose(tab);
            await close.WaitFor(() => tab ? close.Tabs.Items.Count == 0 : close.Closed);

            Assert.Equal(edit ? 1 : 0, close.Prompts.Count);
            Assert.Equal(before, File.ReadAllBytes(host.Path));
            Assert.Equal(lastWrite, File.GetLastWriteTimeUtc(host.Path));
            Assert.Empty(host.DirtyFiles);
            Assert.True(close.Tabs.IsEnabled);
            Assert.Empty(host.Errors);
        });

    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public Task Closing_UnrealizedCleanEditItem_CancelsBeforeCleanGate(bool tab, bool frozen) =>
        sta.Run(async () =>
        {
            using var close = new ClosingHost { Choice = MessageBoxResult.No };
            var host = close.Host;
            var sheet = host.Sheets[0];
            var grid = frozen ? sheet.Frozen : sheet.Main;
            Editing(grid).EditItem(grid.Items[0]);
            Assert.False(grid.CurrentCell.IsValid);
            Assert.True(Editing(grid).IsEditingItem);
            Assert.Empty(host.DirtyFiles);
            var before = File.ReadAllBytes(host.Path);
            var lastWrite = File.GetLastWriteTimeUtc(host.Path);

            close.RequestClose(tab);
            await host.Window.Dispatcher.InvokeAsync(() => { }, DispatcherPriority.ApplicationIdle);

            Assert.False(close.Closed);
            Assert.Single(close.Tabs.Items);
            Assert.Empty(close.Prompts);
            Assert.True(Editing(grid).IsEditingItem);
            Assert.Empty(host.DirtyFiles);
            Assert.Equal(before, File.ReadAllBytes(host.Path));
            Assert.Equal(lastWrite, File.GetLastWriteTimeUtc(host.Path));
            Assert.Contains("文件未写入", host.Status.Text);
            Assert.True(close.Tabs.IsEnabled);
            Assert.Empty(host.Errors);
            Editing(grid).CommitEdit(); // cleanup only; production must not bypass grid validation
        });

    [Fact]
    public Task ClosingApp_MultipleDirtyFiles_YesSavesOnlyCurrent_AndKeepsOthersOpen() =>
        sta.Run(async () =>
        {
            using var close = new ClosingHost { Choice = MessageBoxResult.Yes };
            var host = close.Host;
            host.Select(host.Sheets[0]);
            host.Edit(host.Sheets[0].Main, 4, "first-file-pending");
            var otherPath = close.SplitSecondWorkbook();
            close.Tabs.SelectedIndex = 1;
            var selected = close.Tabs.SelectedItem;
            host.Edit(host.Sheets[1].Main, 4, "current-file-pending");
            Assert.Empty(host.DirtyFiles);
            var firstBefore = File.ReadAllBytes(host.Path);

            host.Window.Close();
            await close.WaitFor(() =>
                host.Status.Text.StartsWith("已保存：") && close.Tabs.IsEnabled
            );

            Assert.Single(close.Prompts);
            Assert.False(close.Closed);
            Assert.Equal(2, close.Tabs.Items.Count);
            Assert.Same(selected, close.Tabs.SelectedItem);
            Assert.Contains(host.Path, host.DirtyFiles);
            Assert.DoesNotContain(otherPath, host.DirtyFiles);
            Assert.Equal(firstBefore, File.ReadAllBytes(host.Path));
            using (var package = new ExcelPackage(new FileInfo(otherPath)))
                Assert.Equal(
                    "current-file-pending",
                    package.Workbook.Worksheets["Sheet2"].Cells[5, 3].Value
                );
            Assert.False(Editing(host.Sheets[0].Main).IsEditingItem);
            Assert.False(Editing(host.Sheets[1].Main).IsEditingItem);
            Assert.True(close.Tabs.IsEnabled);
            Assert.Same(Cursors.Arrow, host.Window.Cursor);
            Assert.Empty(host.Errors);
        });

    [Fact]
    public Task ClosingTab_InactivePendingWorkbook_YesSavesItsFile_NotCurrentCleanFile() =>
        sta.Run(async () =>
        {
            using var close = new ClosingHost { Choice = MessageBoxResult.Yes };
            var host = close.Host;
            host.Select(host.Sheets[0]);
            host.Edit(host.Sheets[0].Main, 4, "inactive-tab-save-pending");
            var otherPath = close.SplitSecondWorkbook();
            close.Tabs.SelectedIndex = 1;
            var otherBefore = File.ReadAllBytes(otherPath);
            Assert.Empty(host.DirtyFiles);

            close.CloseTab();
            await close.WaitFor(() => close.Tabs.Items.Count == 1 && close.Tabs.IsEnabled);

            Assert.Single(close.Prompts);
            Assert.False(close.Closed);
            host.AssertDiskCell("Sheet1", 5, "inactive-tab-save-pending");
            Assert.Equal(otherBefore, File.ReadAllBytes(otherPath));
            Assert.Empty(host.DirtyFiles);
            Assert.False(Editing(host.Sheets[0].Main).IsEditingItem);
            Assert.True(close.Tabs.IsEnabled);
            Assert.Same(Cursors.Arrow, host.Window.Cursor);
            Assert.Empty(host.Errors);
        });

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public Task Closing_YesWithStructuralFallback_IncludesPendingLastCell(bool tab) =>
        sta.Run(async () =>
        {
            using var close = new ClosingHost { Choice = MessageBoxResult.Yes };
            var host = close.Host;
            var first = host.Sheets[0];
            first.Store.InsertRow(first.Store.RowCount); // preserves existing EPPlus fallback route
            first.Store.SetCell(first.Store.RowCount - 1, 2, "new-last-row");
            host.Select(host.Sheets[1]);
            host.Edit(host.Sheets[1].Main, 4, "fallback-pending-no-enter");
            Assert.True(first.Store.StructureChanged);
            Assert.Empty(host.DirtyFiles);

            close.RequestClose(tab);
            await close.WaitFor(() => tab ? close.Tabs.Items.Count == 0 : close.Closed);

            Assert.Single(close.Prompts);
            host.AssertDiskCell("Sheet1", 7, "new-last-row");
            host.AssertDiskCell("Sheet2", 5, "fallback-pending-no-enter");
            Assert.False(first.Store.StructureChanged);
            Assert.Empty(host.DirtyFiles);
            Assert.True(close.Tabs.IsEnabled);
            Assert.Same(Cursors.Arrow, host.Window.Cursor);
            Assert.Empty(host.Errors);
        });

    [Fact]
    public async Task ClosingHarness_ClassFixtureDisposal_DoesNotInvalidateLaterXamlResources()
    {
        // Other no-window UI classes can execute after this class in the same test process.
        // Application.Shutdown is process-global and must wait until framework teardown.
        sta.Dispose();
        await sta.Run(async () =>
        {
            using var close = new ClosingHost();
            Assert.False(close.Host.Window.IsVisible);
            Assert.Single(close.Tabs.Items);
            await Task.CompletedTask;
        });
    }

    private sealed class ClosingHost : IDisposable
    {
        private const BindingFlags Instance = BindingFlags.Instance | BindingFlags.NonPublic;
        public SaveHost Host { get; } = new();
        public TabControl Tabs => (TabControl)Host.Window.FindName("Tabs");
        public TabItem Workbook => (TabItem)Tabs.Items[0];
        public List<(string Message, string Caption)> Prompts { get; } = [];
        public MessageBoxResult Choice { get; set; } = MessageBoxResult.Cancel;
        public bool Closed { get; private set; }

        public ClosingHost()
        {
            Host.DirtyFiles.Clear(); // The last edit has never raised CellEditEnding/dirty marking.
            var type = typeof(MainWindow);
            var oldWorkbook = Workbook;
            var sheetTabs = (TabControl)oldWorkbook.Content;
            oldWorkbook.Content = null;
            Tabs.Items.Clear();
            Tabs.Items.Add(
                type.GetMethod("BuildWorkbookTab", Instance)!
                    .Invoke(Host.Window, [System.IO.Path.GetFileName(Host.Path), sheetTabs])
            );
            Tabs.SelectedIndex = 0;
            var byPath = (IDictionary)
                type.GetField("_workbookByPath", Instance)!.GetValue(Host.Window)!;
            var byWorkbook = (IDictionary)
                type.GetField("_workbookSheets", Instance)!.GetValue(Host.Window)!;
            byPath.Add(Host.Path, Workbook);
            byWorkbook.Add(Workbook, Host.Sheets.Select(sheet => sheet.Tab).ToList());
            Host.Window.Closed += (_, _) => Closed = true;
            // Replace presentation only; require the seam so a missing test hook fails fast,
            // rather than allowing a regression to display a modal dialog on this hidden STA.
            var confirmation = type.GetProperty("CloseConfirmation", Instance);
            Assert.NotNull(confirmation);
            confirmation.SetValue(
                Host.Window,
                (Func<string, string, MessageBoxResult>)(
                    (message, caption) =>
                    {
                        Prompts.Add((message, caption));
                        return Choice;
                    }
                )
            );
        }

        public void CloseTab() =>
            ((StackPanel)Workbook.Header)
                .Children.OfType<Button>()
                .Single()
                .RaiseEvent(new RoutedEventArgs(Button.ClickEvent));

        public void RequestClose(bool tab)
        {
            if (tab)
                CloseTab();
            else
                Host.Window.Close();
        }

        public async Task WaitFor(Func<bool> completed)
        {
            for (var attempt = 0; attempt < 500 && !completed(); attempt++)
                await Task.Delay(10);
            Assert.True(completed(), "Close/save did not reach its awaited completion boundary.");
        }

        public string SplitSecondWorkbook()
        {
            var type = typeof(MainWindow);
            var states = (IDictionary)type.GetField("_sheets", Instance)!.GetValue(Host.Window)!;
            var byPath = (IDictionary)
                type.GetField("_workbookByPath", Instance)!.GetValue(Host.Window)!;
            var byWorkbook = (IDictionary)
                type.GetField("_workbookSheets", Instance)!.GetValue(Host.Window)!;
            var moved = Host.Sheets[1];
            var path = System.IO.Path.Combine(
                System.IO.Path.GetDirectoryName(Host.Path)!,
                "other-clean.xlsx"
            );
            File.Copy(Host.Path, path);
            ((IDictionary)type.GetField("_fileVersions", Instance)!.GetValue(Host.Window)!)[path] =
                EditorCore::NumDesTools.ConflictResolver.FileVersionSnapshot.Capture(path);
            var state = states[moved.Tab]!;
            state.GetType().GetProperty("FilePath")!.SetValue(state, path);
            var originalTabs = (TabControl)((Border)Workbook.Content).Child;
            originalTabs.Items.Remove(moved.Tab);
            byWorkbook[Workbook] = new List<TabItem> { Host.Sheets[0].Tab };
            var sheetTabs = new TabControl();
            sheetTabs.Items.Add(moved.Tab);
            sheetTabs.SelectedIndex = 0;
            var workbook = (TabItem)
                type.GetMethod("BuildWorkbookTab", Instance)!
                    .Invoke(Host.Window, [System.IO.Path.GetFileName(path), sheetTabs])!;
            Tabs.Items.Add(workbook);
            byPath.Add(path, workbook);
            byWorkbook.Add(workbook, new List<TabItem> { moved.Tab });
            return path;
        }

        public void Dispose()
        {
            foreach (var sheet in Host.Sheets)
            {
                sheet.Main.CancelEdit(DataGridEditingUnit.Cell);
                sheet.Main.CancelEdit(DataGridEditingUnit.Row);
                sheet.Frozen.CancelEdit(DataGridEditingUnit.Cell);
                sheet.Frozen.CancelEdit(DataGridEditingUnit.Row);
                sheet.Store.ClearDirty();
            }
            Host.DirtyFiles.Clear();
            Host.Dispose();
        }
    }
}
