extern alias EditorHost;

using System.IO;
using System.Globalization;
using System.Windows;
using System.Windows.Controls;
using EditorHost::NumDesTools.XlsxEditor;

namespace NumDesTools.Ui.Tests;

public sealed partial class EditorSaveCommitTests
{
    [Theory]
    [InlineData("Save", false, true)]
    [InlineData("Save", true, true)]
    [InlineData("AppCancel", false, true)]
    [InlineData("AppCancel", true, true)]
    [InlineData("TabCancel", false, true)]
    [InlineData("TabCancel", true, true)]
    [InlineData("AppCancel", false, false)]
    [InlineData("AppCancel", true, false)]
    [InlineData("TabCancel", false, false)]
    [InlineData("TabCancel", true, false)]
    public Task PendingOwner_Preflight_ClearsOnlyOwnerRedo_AndPreservesExistingDirtyMarkers(
        string entry, bool frozen, bool sameFile) => sta.Run(async () =>
        {
            using var host = new PendingOwnerHost();
            var owner = host.Sheets[0];
            var selected = host.Sheets[sameFile ? 1 : 2];
            var opposite = host.Sheets[2];
            // Populate redo through actual grid edits and actual toolbar Undo, not fake actions.
            foreach (var sheet in new[] { owner, selected })
            {
                host.Select(sheet);
                host.Edit(sheet.Main, 4, sheet.Name + "-redo-seed");
                Assert.True(sheet.Main.CommitEdit(DataGridEditingUnit.Cell, true));
                Assert.True(sheet.Main.CommitEdit(DataGridEditingUnit.Row, true));
                host.Undo();
                Assert.Empty(sheet.Undo);
                Assert.Single(sheet.Redo);
                sheet.Store.ClearDirty();
            }
            var selectedRedo = selected.Redo.Peek();
            host.DirtyFiles.Clear();
            // A prior marker must survive even though B's store is now clean.
            host.DirtyFiles.Add(opposite.Path);
            var row = frozen ? 0 : 4;
            var grid = frozen ? owner.Frozen : owner.Main;
            host.Select(owner);
            host.Edit(grid, row, "owner-new-branch");
            host.Select(selected);

            if (entry == "Save")
                Assert.True(await host.Save(), string.Join("\n", host.Errors));
            else if (entry == "AppCancel")
                host.Window.Close();
            else
                host.CloseTab(owner);
            await host.Drain();

            Assert.Single(owner.Undo);
            Assert.Empty(owner.Redo);
            Assert.Empty(selected.Undo);
            Assert.Same(selectedRedo, Assert.Single(selected.Redo));
            Assert.Contains(opposite.Path, host.DirtyFiles);
            Assert.False(Editing(grid).IsEditingItem);
            Assert.False(host.Closed);
            Assert.Equal(2, host.Tabs.Items.Count);
            if (entry == "Save")
            {
                Assert.Empty(host.Prompts);
                Assert.DoesNotContain(owner.Path, host.DirtyFiles);
                host.AssertCells(owner.Path, (owner.Name, row + 1, "owner-new-branch"));
            }
            else
            {
                Assert.Single(host.Prompts);
                Assert.Contains(owner.Path, host.DirtyFiles);
                host.AssertOriginalBytes();
            }

            // Undo on the selected non-owner must not consume A's edit or B's existing redo.
            host.Select(selected);
            host.Undo();
            host.AssertUnchangedStore(selected);
            Assert.Empty(selected.Undo);
            Assert.Same(selectedRedo, Assert.Single(selected.Redo));
            host.Select(owner);
            host.Undo();
            Assert.True(await host.Save(), string.Join("\n", host.Errors));
            host.AssertCells(owner.Path);
            host.AssertOppositeBytes(owner.Path);
            host.Redo();
            Assert.True(await host.Save(), string.Join("\n", host.Errors));
            host.AssertCells(owner.Path, (owner.Name, row + 1, "owner-new-branch"));
            host.AssertOppositeBytes(owner.Path);
            Assert.Same(selectedRedo, Assert.Single(selected.Redo));
            Assert.Contains(opposite.Path, host.DirtyFiles);
            Assert.Empty(host.Errors);
        });

    [Theory]
    [InlineData("Save", false, false)]
    [InlineData("Save", false, true)]
    [InlineData("Save", true, false)]
    [InlineData("Save", true, true)]
    [InlineData("App", false, false)]
    [InlineData("App", false, true)]
    [InlineData("App", true, false)]
    [InlineData("App", true, true)]
    [InlineData("Tab", false, false)]
    [InlineData("Tab", false, true)]
    [InlineData("Tab", true, false)]
    [InlineData("Tab", true, true)]
    public Task PendingOwner_ValidationRefusal_HistoryStaysWithInactiveOwner_WithoutWriting(
        string entry, bool frozen, bool rowValidation) => sta.Run(async () =>
        {
            using var host = new PendingOwnerHost { Choice = MessageBoxResult.No };
            var owner = host.Sheets[0];
            var other = host.Sheets[entry == "Save" ? 1 : 2];
            var opposite = host.Sheets[2];
            var grid = frozen ? owner.Frozen : owner.Main;
            var row = frozen ? 0 : 4;
            owner.Store.SetCell(5, 2, "pre-existing-owner-dirty");
            host.DirtyFiles.Add(owner.Path);
            host.DirtyFiles.Add(opposite.Path);
            var rule = new SaveValidationRule();
            if (rowValidation)
                grid.RowValidationRules.Add(rule);
            else
                grid.CellEditEnding += (_, args) =>
                {
                    if (args.EditAction == DataGridEditAction.Commit)
                        args.Cancel = !rule.Validate(((TextBox)args.EditingElement).Text,
                            CultureInfo.InvariantCulture).IsValid;
                };
            host.Select(owner);
            host.Edit(grid, row, "inactive-rejected-edit");
            host.Select(other);
            using var load = new CancellationTokenSource();
            owner.State.GetType().GetProperty("LoadCts")!.SetValue(owner.State, load);
            var timestamp = File.GetLastWriteTimeUtc(owner.Path);
            var cursor = host.Window.Cursor;

            if (entry == "Save")
                Assert.False(await host.Save());
            else if (entry == "App")
                host.Window.Close();
            else
                host.CloseTab(owner);
            await host.Drain();

            Assert.True(rule.Calls > 0);
            Assert.Empty(host.Prompts); // even No/discard must not bypass validation
            Assert.False(host.Closed);
            Assert.Equal(2, host.Tabs.Items.Count);
            Assert.True(Editing(grid).IsEditingItem);
            Assert.False(load.IsCancellationRequested);
            Assert.Equal(timestamp, File.GetLastWriteTimeUtc(owner.Path));
            host.AssertOriginalBytes();
            Assert.Single(owner.Undo); // existing callback publishes before later WPF refusal
            Assert.Empty(other.Undo);
            Assert.Empty(other.Redo);
            Assert.Contains((5, 2), owner.Store.DirtyCells);
            Assert.Contains(owner.Path, host.DirtyFiles);
            Assert.Contains(opposite.Path, host.DirtyFiles);
            Assert.Contains("文件未写入", host.Status.Text);
            Assert.True(host.Tabs.IsEnabled);
            Assert.Same(cursor, host.Window.Cursor);
            Assert.Empty(host.Errors);

            rule.Accept = true;
            host.Select(owner);
            Assert.True(await host.Save(), string.Join("\n", host.Errors));
            Assert.Single(owner.Undo); // retry is not a second edit/history action
            Assert.False(Editing(grid).IsEditingItem);
            host.AssertCells(owner.Path, (owner.Name, row + 1, "inactive-rejected-edit"),
                (owner.Name, 6, "pre-existing-owner-dirty"));
            host.AssertOppositeBytes(owner.Path);
            host.Undo();
            Assert.True(await host.Save(), string.Join("\n", host.Errors));
            host.AssertCells(owner.Path, (owner.Name, 6, "pre-existing-owner-dirty"));
            host.Redo();
            Assert.True(await host.Save(), string.Join("\n", host.Errors));
            host.AssertCells(owner.Path, (owner.Name, row + 1, "inactive-rejected-edit"),
                (owner.Name, 6, "pre-existing-owner-dirty"));
            host.AssertOppositeBytes(owner.Path);
            Assert.Contains(opposite.Path, host.DirtyFiles);
            Assert.Empty(host.Errors);
        });

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public Task PendingOwner_SaveCurrent_DoesNotCommitAnotherWorkbook(bool frozen) =>
        sta.Run(async () =>
        {
            using var host = new PendingOwnerHost();
            var owner = host.Sheets[0];
            var other = host.Sheets[2];
            var row = frozen ? 0 : 4;
            var grid = frozen ? owner.Frozen : owner.Main;
            host.Select(owner);
            host.Edit(grid, row, "other-file-not-in-save-scope");
            host.Select(other);

            Assert.True(await host.Save(), string.Join("\n", host.Errors));

            Assert.True(Editing(grid).IsEditingItem);
            Assert.Empty(owner.Undo);
            Assert.Empty(other.Undo);
            Assert.Empty(host.DirtyFiles);
            host.AssertOriginalBytes();
            host.Window.Close();
            await host.Drain();
            Assert.Single(host.Prompts);
            Assert.Single(owner.Undo);
            Assert.Empty(other.Undo);
            await host.AssertReplayAndSave(owner, other, row, "other-file-not-in-save-scope");
        });

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public Task PendingOwner_AppCloseYes_PreservesCurrentFileOnlySavePolicy(bool frozen) =>
        sta.Run(async () =>
        {
            using var host = new PendingOwnerHost { Choice = MessageBoxResult.Yes };
            var owner = host.Sheets[0];
            var other = host.Sheets[2];
            var row = frozen ? 0 : 4;
            host.Select(owner);
            host.Edit(frozen ? owner.Frozen : owner.Main, row, "A-inactive-pending");
            host.Select(other);
            host.Edit(other.Main, 4, "B-current-pending");
            Assert.Empty(host.DirtyFiles);

            host.Window.Close();
            await host.WaitFor(() => host.Status.Text.StartsWith("已保存：", StringComparison.Ordinal)
                && host.Tabs.IsEnabled);

            Assert.Single(host.Prompts);
            Assert.False(host.Closed);
            Assert.Equal(2, host.Tabs.Items.Count);
            Assert.Same(other.Workbook, host.Tabs.SelectedItem);
            Assert.Single(owner.Undo);
            Assert.Single(other.Undo);
            Assert.Equal(new[] { owner.Path }, host.DirtyFiles.ToArray());
            host.AssertOriginalBytes(owner.Path);
            host.AssertCells(other.Path, (other.Name, 5, "B-current-pending"));
            host.Undo();
            Assert.True(await host.Save(), string.Join("\n", host.Errors));
            host.AssertCells(other.Path);
            host.AssertOriginalBytes(owner.Path);
            host.Redo();
            Assert.True(await host.Save(), string.Join("\n", host.Errors));
            host.AssertCells(other.Path, (other.Name, 5, "B-current-pending"));
            host.AssertOriginalBytes(owner.Path);
            Assert.Single(owner.Undo);
            Assert.Empty(owner.Redo);
            Assert.Empty(host.Errors);
        });

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public Task PendingOwner_TabCloseYes_InactiveWorkbook_SavesOnlyItsOwner(bool frozen) =>
        sta.Run(async () =>
        {
            using var host = new PendingOwnerHost { Choice = MessageBoxResult.Yes };
            var owner = host.Sheets[0];
            var other = host.Sheets[2];
            var row = frozen ? 0 : 4;
            host.Select(owner);
            host.Edit(frozen ? owner.Frozen : owner.Main, row, "A-tab-pending");
            host.Select(other);
            Assert.Empty(host.DirtyFiles);

            host.CloseTab(owner);
            await host.WaitFor(() => host.Tabs.Items.Count == 1 && host.Tabs.IsEnabled);

            Assert.Single(host.Prompts);
            Assert.False(host.Closed);
            Assert.Same(other.Workbook, Assert.Single(host.Tabs.Items.Cast<TabItem>()));
            Assert.Single(owner.Undo);
            Assert.Empty(other.Undo);
            host.AssertCells(owner.Path, (owner.Name, row + 1, "A-tab-pending"));
            host.AssertOppositeBytes(owner.Path);
            Assert.Empty(host.DirtyFiles);
            Assert.Empty(host.Errors);
        });

    [Theory]
    [InlineData("Save", false)]
    [InlineData("Save", true)]
    [InlineData("App", false)]
    [InlineData("App", true)]
    [InlineData("Tab", false)]
    [InlineData("Tab", true)]
    public Task PendingOwner_WriteFailure_RetainsInactiveHistoryAndBytes_ThenUndoRedoCanSave(
        string entry, bool frozen) => sta.Run(async () =>
        {
            using var host = new PendingOwnerHost { Choice = MessageBoxResult.Yes };
            var owner = host.Sheets[0];
            var other = host.Sheets[2];
            var row = frozen ? 0 : 4;
            host.Select(owner);
            host.Edit(frozen ? owner.Frozen : owner.Main, row, "owner-write-retry");
            host.Select(entry == "Tab" ? other : host.Sheets[1]);
            using (var blocker = new FileStream(owner.Path, FileMode.Open, FileAccess.Read, FileShare.Read))
            {
                if (entry == "Save")
                    Assert.False(await host.Save());
                else if (entry == "App")
                    host.Window.Close();
                else
                    host.CloseTab(owner);
                await host.WaitFor(() => host.Errors.Count == 1 && host.Tabs.IsEnabled);

                Assert.Equal(entry == "Save" ? 0 : 1, host.Prompts.Count);
                Assert.False(host.Closed);
                Assert.Equal(2, host.Tabs.Items.Count);
                Assert.Single(owner.Undo);
                Assert.Empty(other.Undo);
                Assert.Contains((row, 2), owner.Store.DirtyCells);
                Assert.Equal(new[] { owner.Path }, host.DirtyFiles.ToArray());
                host.AssertOriginalBytes();
            }

            host.Select(owner);
            host.Undo();
            Assert.True(await host.Save());
            host.AssertCells(owner.Path);
            host.AssertOppositeBytes(owner.Path);
            host.Redo();
            Assert.True(await host.Save());
            host.AssertCells(owner.Path, (owner.Name, row + 1, "owner-write-retry"));
            host.AssertOppositeBytes(owner.Path);
            Assert.Single(host.Errors); // only the real, scratch-file sharing failure
            Assert.Empty(host.DirtyFiles);
            Assert.Empty(owner.Store.DirtyCells);
        });

    [Theory]
    [InlineData("Save")]
    [InlineData("AppCancel")]
    [InlineData("TabCancel")]
    public Task PendingOwner_AllGrids_KeepTwoActionsPerSheet_ThroughActualUndoRedoAndSave(
        string entry) => sta.Run(async () =>
        {
            using var host = new PendingOwnerHost();
            var first = host.Sheets[0];
            var last = host.Sheets[1];
            foreach (var sheet in new[] { first, last })
            {
                host.Select(sheet);
                host.Edit(sheet.Main, 4, sheet.Name + "-main");
                host.Edit(sheet.Frozen, 0, sheet.Name + "-frozen");
            }
            Assert.Empty(host.DirtyFiles);
            if (entry == "Save")
                Assert.True(await host.Save());
            else if (entry == "AppCancel")
                host.Window.Close();
            else
                host.CloseTab(first);
            await host.Drain();

            Assert.Equal(2, first.Undo.Count);
            Assert.Equal(2, last.Undo.Count);
            Assert.All(host.Sheets.Skip(2), sheet => Assert.Empty(sheet.Undo));
            if (entry != "Save")
            {
                Assert.Single(host.Prompts);
                host.AssertOriginalBytes();
            }
            host.Select(first);
            host.Undo();
            host.Undo();
            Assert.Empty(first.Undo);
            Assert.Equal(2, last.Undo.Count);
            Assert.True(await host.Save());
            host.AssertCells(first.Path, (last.Name, 5, last.Name + "-main"),
                (last.Name, 1, last.Name + "-frozen"));
            host.AssertOppositeBytes(first.Path);
            host.Redo();
            host.Redo();
            host.Select(last);
            host.Undo();
            host.Undo();
            Assert.Empty(last.Undo);
            Assert.Equal(2, first.Undo.Count);
            Assert.True(await host.Save());
            host.AssertCells(first.Path, (first.Name, 5, first.Name + "-main"),
                (first.Name, 1, first.Name + "-frozen"));
            host.AssertOppositeBytes(first.Path);
            host.Redo();
            host.Redo();
            Assert.True(await host.Save());
            host.AssertCells(first.Path, (first.Name, 5, first.Name + "-main"),
                (first.Name, 1, first.Name + "-frozen"), (last.Name, 5, last.Name + "-main"),
                (last.Name, 1, last.Name + "-frozen"));
            host.AssertOppositeBytes(first.Path);
            Assert.Empty(host.Errors);
        });

    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public Task PendingOwner_ExplicitNo_CloseDiscardsWithoutWriting_AndNeverTouchesOtherHistory(
        bool tab, bool frozen) => sta.Run(async () =>
        {
            using var host = new PendingOwnerHost { Choice = MessageBoxResult.No };
            var owner = host.Sheets[0];
            var other = host.Sheets[2];
            host.Select(owner);
            host.Edit(frozen ? owner.Frozen : owner.Main, frozen ? 0 : 4, "explicitly-discarded");
            host.Select(other);

            if (tab)
                host.CloseTab(owner);
            else
                host.Window.Close();
            await host.Drain();

            Assert.Single(host.Prompts);
            Assert.Equal(!tab, host.Closed);
            Assert.Single(owner.Undo);
            Assert.Empty(owner.Redo);
            Assert.Empty(other.Undo);
            Assert.Empty(other.Redo);
            host.AssertOriginalBytes();
            Assert.Empty(host.DirtyFiles);
            Assert.Empty(host.Errors);
            if (tab)
                Assert.Same(other.Workbook, Assert.Single(host.Tabs.Items.Cast<TabItem>()));
        });
}
