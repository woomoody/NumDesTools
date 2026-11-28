extern alias EditorHost;
extern alias EditorCore;

using System.Collections;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Threading;
using EditorHost::NumDesTools.XlsxEditor;
using OfficeOpenXml;
using OfficeOpenXml.Style;

namespace NumDesTools.Ui.Tests;

// Share the existing persistent plain-Application STA. No App.OnStartup, Show, Excel or COM.
public sealed partial class EditorSaveCommitTests
{
    [Fact]
    public Task PendingOwner_AppCloseCancel_InactiveWorkbook_HistoryAndSavedCellsStayWithOwner() =>
        sta.Run(async () =>
        {
            using var host = new PendingOwnerHost();
            var owner = host.Sheets[0];
            var other = host.Sheets[2];
            host.Select(owner);
            host.Edit(owner.Main, 4, "A-pending-edit");
            host.Select(other);
            Assert.Empty(host.DirtyFiles);
            Assert.Empty(owner.Store.DirtyCells);
            Assert.True(Editing(owner.Main).IsEditingItem);

            host.Window.Close(); // Actual Closing preflight; only the modal choice is substituted.
            await host.Drain();

            Assert.Single(host.Prompts);
            Assert.False(host.Closed);
            Assert.Equal("A-pending-edit", owner.Store.GetCell(4, 2));
            host.AssertOriginalBytes();
            Assert.Single(owner.Undo); // RED: CurrentSheetState puts A's action on selected B.
            Assert.Empty(other.Undo);
            Assert.Equal(new[] { owner.Path }, host.DirtyFiles.Order().ToArray());
            await host.AssertReplayAndSave(owner, other, 4, "A-pending-edit");
        });

    [Fact]
    public Task PendingOwner_RealFrozenGrid_InactiveCommit_MarksOnlyItsWorkbook()
        => sta.Run(async () =>
        {
            using var host = new PendingOwnerHost();
            var owner = host.Sheets[0];
            var other = host.Sheets[2];
            host.Select(owner);
            host.Edit(owner.Frozen, 0, "A-frozen-pending");
            host.Select(other);
            Assert.Empty(host.DirtyFiles);

            Assert.True(owner.Frozen.CommitEdit(DataGridEditingUnit.Cell, true));
            Assert.True(owner.Frozen.CommitEdit(DataGridEditingUnit.Row, true));

            Assert.Single(owner.Undo);
            Assert.Empty(other.Undo);
            Assert.Equal(new[] { owner.Path }, host.DirtyFiles.Order().ToArray());
            host.AssertOriginalBytes();
            await host.AssertReplayAndSave(owner, other, 0, "A-frozen-pending");
        });

    private sealed record PendingOwnerSheet(
        string Name,
        string Path,
        ColumnStore Store,
        DataGrid Main,
        DataGrid Frozen,
        TabItem Tab,
        TabItem Workbook,
        TabControl SheetTabs,
        Stack<IUndoableAction> Undo,
        Stack<IUndoableAction> Redo,
        object State
    );

    private sealed record PendingOwnerCell(
        string Sheet,
        int Row,
        int Col,
        string? Value,
        string? Type,
        long? DoubleBits,
        string Text,
        string Formula,
        int Style,
        string Format,
        bool Bold,
        bool Italic,
        string? FontColor,
        string? FillColor
    );

    private sealed class PendingOwnerHost : IDisposable
    {
        private const BindingFlags Instance = BindingFlags.Instance | BindingFlags.NonPublic;
        private readonly string _directory;
        private readonly Dictionary<string, byte[]> _originalBytes = new();
        private readonly Dictionary<string, PendingOwnerCell[]> _originalCells = new();
        private readonly Dictionary<(string Path, string Sheet), string?[]> _originalStores = new();
        public MainWindow Window { get; } = new();
        public List<PendingOwnerSheet> Sheets { get; } = [];
        public List<Exception> Errors { get; } = [];
        public List<string> Prompts { get; } = [];
        public MessageBoxResult Choice { get; set; } = MessageBoxResult.Cancel;
        public bool Closed { get; private set; }
        public TabControl Tabs => (TabControl)Window.FindName("Tabs");
        public TextBlock Status => (TextBlock)Window.FindName("StatusText");
        public HashSet<string> DirtyFiles => (HashSet<string>)Field("_dirtyFiles");

        public PendingOwnerHost()
        {
            var scratch = Environment.GetEnvironmentVariable("TMPDIR")
                ?? Environment.GetEnvironmentVariable("TEMP");
            if (scratch is null || !Path.IsPathFullyQualified(scratch))
                throw new InvalidOperationException("An absolute scratch root is required.");
            _directory = Path.Combine(scratch, "EditorPendingOwner-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(_directory);
            typeof(MainWindow).GetProperty("SaveFailureReporter", Instance)!
                .SetValue(Window, (Action<Exception>)Errors.Add);
            typeof(MainWindow).GetProperty("CloseConfirmation", Instance)!
                .SetValue(Window, (Func<string, string, MessageBoxResult>)((message, _) =>
                {
                    Prompts.Add(message);
                    return Choice;
                }));
            Window.Closed += (_, _) => Closed = true;
            ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
            var stateType = typeof(MainWindow).GetNestedType("SheetState", BindingFlags.NonPublic)!;
            var states = (IDictionary)Field("_sheets");
            var byPath = (IDictionary)Field("_workbookByPath");
            var byWorkbook = (IDictionary)Field("_workbookSheets");
            foreach (var label in new[] { "A", "B" })
            {
                var path = Path.Combine(_directory, label + ".xlsx");
                using (var package = new ExcelPackage())
                {
                    for (var index = 0; index < 2; index++)
                    {
                        var sheet = package.Workbook.Worksheets.Add("Data" + index);
                        for (var row = 1; row <= 6; row++)
                        {
                            sheet.Cells[row, 1].Value = row + 0.125;
                            sheet.Cells[row, 2].Value = row % 2 == 0;
                            sheet.Cells[row, 3].Value = $"{label}-{index}-{row}-3";
                            sheet.Cells[row, 1].Style.Numberformat.Format = "0.000";
                            sheet.Cells[row, 3].Style.Numberformat.Format = "@";
                            sheet.Cells[row, 3].Style.Font.Bold = row % 2 == 1;
                            sheet.Cells[row, 3].Style.Font.Italic = row % 2 == 0;
                            sheet.Cells[row, 3].Style.Font.Color.SetColor(System.Drawing.Color.DarkBlue);
                            sheet.Cells[row, 3].Style.Fill.PatternType = ExcelFillStyle.Solid;
                            sheet.Cells[row, 3].Style.Fill.BackgroundColor.SetColor(System.Drawing.Color.LightYellow);
                        }
                        sheet.Cells[6, 1].Value = null; // persisted null is part of the full oracle
                    }
                    package.SaveAs(new FileInfo(path));
                }
                ((IDictionary)Field("_fileVersions"))[path] =
                    EditorCore::NumDesTools.ConflictResolver.FileVersionSnapshot.Capture(path);
                _originalBytes.Add(path, File.ReadAllBytes(path));
                _originalCells.Add(path, Snapshot(path));
                var sheetTabs = new TabControl();
                var workbook = (TabItem)Call("BuildWorkbookTab", Path.GetFileName(path), sheetTabs)!;
                var sheetItems = new List<TabItem>();
                for (var index = 0; index < 2; index++)
                {
                    var name = "Data" + index;
                    var store = ColumnStoreExcelLoader.Load(path, name);
                    _originalStores.Add((path, name), StoreValues(store));
                    var comments = new Dictionary<(int Row, int Col), string>();
                    var state = Activator.CreateInstance(stateType,
                        BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.Instance,
                        null, [name, store, comments, path, store.RowCount], null)!;
                    var main = (DataGrid)Call("BuildGrid", store, comments)!;
                    main.ItemsSource = (IEnumerable)stateType.GetProperty("View")!.GetValue(state)!;
                    stateType.GetProperty("MainGrid")!.SetValue(state, main);
                    // Unlike the older save fixture, exercise the actual frozen-grid handler.
                    var frozen = (DataGrid)Call("BuildFrozenGrid", state)!;
                    frozen.ItemsSource = new RowRangeView(store, 0, 4);
                    stateType.GetProperty("FrozenGrid")!.SetValue(state, frozen);
                    var tab = new TabItem { Header = name };
                    states.Add(tab, state);
                    sheetTabs.Items.Add(tab);
                    sheetItems.Add(tab);
                    Sheets.Add(new PendingOwnerSheet(name, path, store, main, frozen, tab,
                        workbook, sheetTabs,
                        (Stack<IUndoableAction>)stateType.GetProperty("UndoStack")!.GetValue(state)!,
                        (Stack<IUndoableAction>)stateType.GetProperty("RedoStack")!.GetValue(state)!,
                        state));
                }
                sheetTabs.SelectedIndex = 0;
                Tabs.Items.Add(workbook);
                byPath.Add(path, workbook);
                byWorkbook.Add(workbook, sheetItems);
            }
            Tabs.SelectedIndex = 0;
        }

        public void Select(PendingOwnerSheet sheet)
        {
            Tabs.SelectedItem = sheet.Workbook;
            sheet.SheetTabs.SelectedItem = sheet.Tab;
        }

        public void Edit(DataGrid grid, int row, string value)
        {
            Layout(grid);
            var item = grid.Items[row];
            grid.ScrollIntoView(item, grid.Columns[2]);
            grid.CurrentCell = new DataGridCellInfo(item, grid.Columns[2]);
            Layout(grid);
            Assert.True(grid.BeginEdit(), "The real no-window grid must enter edit mode.");
            Layout(grid);
            Assert.IsType<TextBox>(((DataGridTextColumn)grid.Columns[2]).GetCellContent(item)).Text = value;
            grid.Dispatcher.Invoke(() => { }, DispatcherPriority.DataBind);
            Assert.True(Editing(grid).IsEditingItem);
        }

        private static void Layout(DataGrid grid)
        {
            if (!grid.IsInitialized)
            {
                grid.BeginInit();
                grid.EndInit();
            }
            grid.ApplyTemplate();
            grid.Measure(new Size(640, 320));
            grid.Arrange(new Rect(0, 0, 640, 320));
            grid.UpdateLayout();
        }

        public async Task Drain() =>
            await Window.Dispatcher.InvokeAsync(() => { }, DispatcherPriority.ApplicationIdle);

        // Actual toolbar actions, not UndoableStack calls or synthetic history entries.
        public void Undo() => ClickToolbar("撤销(");
        public void Redo() => ClickToolbar("重做(");
        private void ClickToolbar(string prefix) =>
            ((Grid)Window.Content).Children.OfType<ToolBar>().Single().Items.OfType<Button>()
                .Single(button => button.Content is string text && text.StartsWith(prefix, StringComparison.Ordinal))
                .RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
        public Task<bool> Save() => (Task<bool>)Call("SaveCurrentFileAsync")!;
        public void CloseTab(PendingOwnerSheet sheet) =>
            ((StackPanel)sheet.Workbook.Header).Children.OfType<Button>().Single()
                .RaiseEvent(new RoutedEventArgs(Button.ClickEvent));

        private static string?[] StoreValues(ColumnStore store) =>
            Enumerable.Range(0, store.RowCount).SelectMany(row =>
                Enumerable.Range(0, store.ColumnCount).Select(col => store.GetCell(row, col))).ToArray();

        public void AssertUnchangedStore(PendingOwnerSheet sheet) =>
            Assert.Equal(_originalStores[(sheet.Path, sheet.Name)], StoreValues(sheet.Store));

        public void AssertOriginalBytes()
        {
            foreach (var (path, bytes) in _originalBytes)
                Assert.Equal(bytes, File.ReadAllBytes(path));
        }

        public void AssertOriginalBytes(string path) =>
            Assert.Equal(_originalBytes[path], File.ReadAllBytes(path));

        public void AssertOppositeBytes(string savedPath)
        {
            foreach (var path in _originalBytes.Keys.Where(path => path != savedPath))
                AssertOriginalBytes(path);
        }

        public void AssertCells(string path, params (string Sheet, int Row, string Value)[] changes)
        {
            var expected = _originalCells[path].Select(cell =>
            {
                var match = changes.FirstOrDefault(change => change.Sheet == cell.Sheet
                    && change.Row == cell.Row && cell.Col == 3);
                return match.Value is null ? cell : cell with
                {
                    Value = match.Value, Type = typeof(string).FullName, DoubleBits = null, Text = match.Value,
                };
            }).ToArray();
            Assert.Equal(expected, Snapshot(path));
        }

        public async Task AssertReplayAndSave(PendingOwnerSheet owner, PendingOwnerSheet other,
            int row, string pending)
        {
            Select(other);
            Undo();
            AssertUnchangedStore(other);
            AssertOriginalBytes(other.Path);
            Redo();
            AssertUnchangedStore(other);
            AssertOriginalBytes(other.Path);
            Assert.Empty(other.Undo);
            Assert.Empty(other.Redo);
            Assert.True(await Save(), string.Join("\n", Errors));
            AssertCells(other.Path);
            Assert.Equal(_originalBytes[other.Path], File.ReadAllBytes(other.Path));
            Select(owner);
            Undo();
            Assert.Empty(owner.Undo);
            Assert.Single(owner.Redo);
            Assert.True(await Save(), string.Join("\n", Errors));
            AssertCells(owner.Path);
            Assert.Equal(_originalBytes[other.Path], File.ReadAllBytes(other.Path));
            Redo();
            Assert.Single(owner.Undo);
            Assert.Empty(owner.Redo);
            Assert.Equal(pending, owner.Store.GetCell(row, 2));
            Assert.True(await Save(), string.Join("\n", Errors));
            AssertCells(owner.Path, (owner.Name, row + 1, pending));
            Assert.Equal(_originalBytes[other.Path], File.ReadAllBytes(other.Path));
            Assert.Empty(Errors);
            Assert.Empty(owner.Store.DirtyCells);
            Assert.False(Editing(owner.Main).IsEditingItem);
            Assert.False(Editing(owner.Frozen).IsEditingItem);
            Assert.False(Window.IsVisible);
        }

        private static PendingOwnerCell[] Snapshot(string path)
        {
            ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
            using var package = new ExcelPackage(new FileInfo(path));
            return package.Workbook.Worksheets.SelectMany(sheet =>
                Enumerable.Range(1, 6).SelectMany(row => Enumerable.Range(1, 3).Select(col =>
                {
                    var cell = sheet.Cells[row, col];
                    return new PendingOwnerCell(sheet.Name, row, col,
                        Convert.ToString(cell.Value, CultureInfo.InvariantCulture),
                        cell.Value?.GetType().FullName,
                        cell.Value is double number ? BitConverter.DoubleToInt64Bits(number) : null,
                        cell.Text, cell.Formula, cell.StyleID, cell.Style.Numberformat.Format,
                        cell.Style.Font.Bold, cell.Style.Font.Italic,
                        cell.Style.Font.Color.Rgb, cell.Style.Fill.BackgroundColor.Rgb);
                }))).ToArray();
        }

        public async Task WaitFor(Func<bool> completed)
        {
            for (var attempt = 0; attempt < 500 && !completed(); attempt++)
                await Task.Delay(10);
            Assert.True(completed(), "Actual close/save did not complete.");
        }

        private object Field(string name) => typeof(MainWindow).GetField(name, Instance)!.GetValue(Window)!;
        private object? Call(string name, params object[] args) =>
            typeof(MainWindow).GetMethod(name, Instance)!.Invoke(Window, args);

        public void Dispose()
        {
            foreach (var sheet in Sheets)
            {
                sheet.Main.CancelEdit(DataGridEditingUnit.Cell);
                sheet.Main.CancelEdit(DataGridEditingUnit.Row);
                sheet.Frozen.CancelEdit(DataGridEditingUnit.Cell);
                sheet.Frozen.CancelEdit(DataGridEditingUnit.Row);
                sheet.Store.ClearDirty();
            }
            DirtyFiles.Clear();
            // Retain the production constructor without retaining a test window in static theme events.
            var theme = typeof(MainWindow).Assembly.GetType("NumDesTools.XlsxEditor.ThemeService")!;
            var handler = Delegate.CreateDelegate(typeof(Action), Window,
                typeof(MainWindow).GetMethod("OnAppThemeModeChanged", Instance)!);
            theme.GetEvent("ModeChanged", BindingFlags.Static | BindingFlags.NonPublic)!
                .GetRemoveMethod(true)!.Invoke(null, [handler]);
            ((IDictionary)Field("_sheets")).Clear(); // fixture cleanup is not another close preflight
            if (!Closed)
                Window.Close();
            Directory.Delete(_directory, recursive: true);
        }
    }
}
