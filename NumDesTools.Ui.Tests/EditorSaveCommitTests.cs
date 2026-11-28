extern alias EditorHost;
extern alias EditorCore;

using System.Collections;
using System.ComponentModel;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Reflection.Emit;
using System.Runtime.CompilerServices;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Threading;
using EditorHost::NumDesTools.XlsxEditor;
using OfficeOpenXml;

namespace NumDesTools.Ui.Tests;

/// <summary>
/// Real MainWindow/ColumnStore/DataGrid transactions, on STA without Show/Excel/COM.
/// Only the save error presenter is replaced, so RED cannot display a modal dialog
/// or write the production error log. Workbooks are generated in an owned scratch directory.
/// </summary>
public sealed partial class EditorSaveCommitTests(EditorSaveCommitSta sta)
    : IClassFixture<EditorSaveCommitSta>
{
    [Fact]
    public Task SaveCurrentFile_CommitsLastActiveCellBeforeSnapshot_AndEndsRowBeforeRefresh() =>
        sta.Run(async () =>
        {
            using var host = new SaveHost();
            var first = host.Sheets[0];
            var last = host.Sheets[1];
            host.Select(first);
            host.Edit(first.Main, 4, "0012");
            Assert.True(first.Main.CommitEdit(DataGridEditingUnit.Cell, true));
            Assert.True(first.Main.CommitEdit(DataGridEditingUnit.Row, true));
            host.Select(last);
            host.Edit(last.Main, 4, "second-edit");
            Assert.Equal("Sheet2-r5-c3", last.Store.GetCell(4, 2));
            Assert.True(Editing(last.Main).IsEditingItem);

            var saved = await host.Save();

            Assert.True(saved, string.Join("\n", host.Errors.Select(e => e.ToString())));
            Assert.Empty(host.Errors);
            host.AssertDiskCell("Sheet1", 5, "0012");
            host.AssertDiskCell("Sheet2", 5, "second-edit");
            Assert.Contains("写入 2 格", host.Status.Text);
            foreach (var sheet in host.Sheets)
            {
                Assert.Empty(sheet.Store.DirtyCells);
                Assert.False(Editing(sheet.Main).IsEditingItem);
                Assert.False(Editing(sheet.Frozen).IsEditingItem);
                sheet.Main.Items.Refresh();
                sheet.Frozen.Items.Refresh();
            }
            Assert.DoesNotContain(host.Path, host.DirtyFiles);
            Assert.False(host.Window.IsVisible);
        });

    [Fact]
    public Task SaveCurrentFile_CommitsEveryMainAndFrozenGrid_IncludingInactiveSheet() =>
        sta.Run(async () =>
        {
            using var host = new SaveHost();
            foreach (var sheet in host.Sheets)
            {
                host.Select(sheet);
                host.Edit(sheet.Main, 4, sheet.Name + "-main-last");
                host.Edit(sheet.Frozen, 0, sheet.Name + "-frozen-last");
            }
            foreach (var sheet in host.Sheets)
            {
                Assert.True(Editing(sheet.Main).IsEditingItem);
                Assert.True(Editing(sheet.Frozen).IsEditingItem);
                Assert.Empty(sheet.Store.DirtyCells); // all four values are still in editors
            }

            Assert.True(await host.Save(), string.Join("\n", host.Errors));

            foreach (var sheet in host.Sheets)
            {
                host.AssertDiskCell(sheet.Name, 5, sheet.Name + "-main-last");
                host.AssertDiskCell(sheet.Name, 1, sheet.Name + "-frozen-last");
                Assert.False(Editing(sheet.Main).IsEditingItem);
                Assert.False(Editing(sheet.Frozen).IsEditingItem);
                sheet.Main.Items.Refresh();
                sheet.Frozen.Items.Refresh();
                Assert.Empty(sheet.Store.DirtyCells);
            }
            Assert.Contains("写入 4 格", host.Status.Text);
            Assert.Empty(host.Errors);
        });

    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public Task SaveCurrentFile_ValidationRefusal_DoesNotWriteOrClearDirty_ThenCanRetry(
        bool frozen,
        bool rowValidation
    ) =>
        sta.Run(async () =>
        {
            using var host = new SaveHost();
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
            {
                // CellEditEnding is WPF's cancellable cell-validation boundary. Keep the
                // production edit/undo handler installed; refusal must not write even if
                // that handler already published the pending text to ColumnStore.
                grid.CellEditEnding += (_, args) =>
                {
                    if (args.EditAction == DataGridEditAction.Commit)
                        args.Cancel = !rule.Validate(
                            ((TextBox)args.EditingElement).Text,
                            CultureInfo.InvariantCulture
                        ).IsValid;
                };
            }
            host.Edit(grid, row, "pending-last");
            var before = File.ReadAllBytes(host.Path);
            var lastWrite = File.GetLastWriteTimeUtc(host.Path);

            var saved = await host.Save();

            Assert.Equal(before, File.ReadAllBytes(host.Path));
            Assert.Equal(lastWrite, File.GetLastWriteTimeUtc(host.Path));
            Assert.False(saved);
            Assert.True(rule.Calls > 0, "Real WPF validation must have refused the commit.");
            Assert.True(Editing(grid).IsEditingItem);
            Assert.Contains((4, 2), first.Store.DirtyCells);
            Assert.Contains(host.Path, host.DirtyFiles);
            Assert.Contains("文件未写入", host.Status.Text);
            Assert.True(((TabControl)host.Window.FindName("Tabs")).IsEnabled);
            Assert.Empty(host.Errors); // validation refusal is not a swallowed Refresh exception

            rule.Accept = true;
            Assert.True(await host.Save(), string.Join("\n", host.Errors));
            host.AssertDiskCell("Sheet1", 5, "0012");
            host.AssertDiskCell("Sheet2", row + 1, "pending-last");
            Assert.Empty(first.Store.DirtyCells);
            Assert.Empty(last.Store.DirtyCells);
            Assert.False(Editing(grid).IsEditingItem);
            grid.Items.Refresh();
            Assert.DoesNotContain(host.Path, host.DirtyFiles);
        });

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public Task SaveCurrentFile_UnrealizedEditItem_IsRefusedEvenIfCommitEditReturnsTrue(
        bool frozen
    ) =>
        sta.Run(async () =>
        {
            using var host = new SaveHost();
            var first = host.Sheets[0];
            first.Store.SetCell(4, 2, "already-dirty");
            var grid = frozen ? first.Frozen : first.Main;
            // No current-cell container: DataGrid.CommitEdit returns true without ending this view edit.
            Editing(grid).EditItem(grid.Items[0]);
            Assert.False(grid.CurrentCell.IsValid);
            Assert.True(Editing(grid).IsEditingItem);
            Assert.True(grid.CommitEdit(DataGridEditingUnit.Cell, true));
            Assert.True(grid.CommitEdit(DataGridEditingUnit.Row, true));
            Assert.True(Editing(grid).IsEditingItem);
            host.Select(host.Sheets[1]);
            var before = File.ReadAllBytes(host.Path);

            Assert.False(await host.Save());

            Assert.Equal(before, File.ReadAllBytes(host.Path));
            Assert.Contains((4, 2), first.Store.DirtyCells);
            Assert.Contains(host.Path, host.DirtyFiles);
            Assert.True(Editing(grid).IsEditingItem);
            Assert.Empty(host.Errors);
            Editing(grid).CommitEdit(); // cleanup only; RowView is not IEditableObject/Cancelable
        });

    [Fact]
    public void SaveEntryPoints_InvokeTheSharedPipeline()
    {
        const BindingFlags flags =
            BindingFlags.Instance | BindingFlags.NonPublic | BindingFlags.DeclaredOnly;
        MethodInfo Method(string name) => typeof(MainWindow).GetMethod(name, flags)!;
        var save = Method("SaveCurrentFileAsync");
        Assert.Contains(save, CalledMethods(Method("OnSaveClick")));
        Assert.Contains(save, CalledMethods(Method("OnClosing")));
        Assert.Contains(save, CalledMethods(Method("OnWorkbookCloseClick")));
        Assert.Contains(Method("OnSaveClick"), CalledMethods(Method("OnKeyDown")));
    }

    private static IEnumerable<MethodBase> CalledMethods(MethodInfo method)
    {
        if (method.GetCustomAttribute<AsyncStateMachineAttribute>() is { } asyncState)
            method = asyncState.StateMachineType.GetMethod(
                "MoveNext",
                BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.Instance
            )!;
        var opCodes = typeof(OpCodes)
            .GetFields(BindingFlags.Public | BindingFlags.Static)
            .Where(field => field.FieldType == typeof(OpCode))
            .Select(field => (OpCode)field.GetValue(null)!)
            .ToDictionary(op => unchecked((ushort)op.Value));
        var il = method.GetMethodBody()!.GetILAsByteArray()!;
        for (var offset = 0; offset < il.Length; )
        {
            ushort value = il[offset++];
            if (value == 0xfe)
                value = (ushort)(0xfe00 | il[offset++]);
            var code = opCodes[value];
            if (code == OpCodes.Call || code == OpCodes.Callvirt)
                yield return method.Module.ResolveMethod(BitConverter.ToInt32(il, offset))!;
            offset += code.OperandType switch
            {
                OperandType.InlineNone => 0,
                OperandType.ShortInlineBrTarget
                or OperandType.ShortInlineI
                or OperandType.ShortInlineVar => 1,
                OperandType.InlineVar => 2,
                OperandType.InlineI8 or OperandType.InlineR => 8,
                OperandType.InlineSwitch => 4 + 4 * BitConverter.ToInt32(il, offset),
                _ => 4,
            };
        }
    }

    private sealed class SaveValidationRule : ValidationRule
    {
        public bool Accept { get; set; }
        public int Calls { get; private set; }

        public override ValidationResult Validate(object value, CultureInfo cultureInfo)
        {
            Calls++;
            return Accept
                ? ValidationResult.ValidResult
                : new ValidationResult(false, "synthetic refusal");
        }
    }

    private static IEditableCollectionView Editing(DataGrid grid) => grid.Items;

    private sealed record Sheet(
        string Name,
        ColumnStore Store,
        DataGrid Main,
        DataGrid Frozen,
        TabItem Tab
    );

    private sealed class SaveHost : IDisposable
    {
        private const BindingFlags Instance = BindingFlags.Instance | BindingFlags.NonPublic;
        private readonly string _directory;
        private readonly TabControl _sheetTabs = new();
        private readonly List<DataGrid> _grids = [];
        public MainWindow Window { get; } = new();
        public List<Exception> Errors { get; } = [];
        public List<Sheet> Sheets { get; } = [];
        public string Path { get; }
        public TextBlock Status => (TextBlock)Window.FindName("StatusText");
        public HashSet<string> DirtyFiles => (HashSet<string>)Field("_dirtyFiles");

        public SaveHost(Action<ExcelPackage>? prepare = null)
        {
            var scratch =
                Environment.GetEnvironmentVariable("TMPDIR")
                ?? Environment.GetEnvironmentVariable("TEMP");
            if (scratch is null || !System.IO.Path.IsPathFullyQualified(scratch))
                throw new InvalidOperationException(
                    "An absolute TMPDIR/TEMP scratch root is required."
                );
            _directory = System.IO.Path.Combine(
                scratch,
                "EditorSaveCommit-" + Guid.NewGuid().ToString("N")
            );
            Directory.CreateDirectory(_directory);
            Path = System.IO.Path.Combine(_directory, "synthetic-two-sheets.xlsx");
            ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
            using (var package = new ExcelPackage())
            {
                foreach (var name in new[] { "Sheet1", "Sheet2" })
                {
                    var sheet = package.Workbook.Worksheets.Add(name);
                    for (var row = 1; row <= 6; row++)
                    for (var col = 1; col <= 3; col++)
                        sheet.Cells[row, col].Value = $"{name}-r{row}-c{col}";
                }
                prepare?.Invoke(package);
                package.SaveAs(new FileInfo(Path));
            }
            typeof(MainWindow)
                .GetProperty("SaveFailureReporter", Instance)!
                .SetValue(Window, (Action<Exception>)Errors.Add);
            // This fixture constructs the same stores directly to avoid loading user freeze config.
            ((IDictionary)Field("_fileVersions"))[Path] =
                EditorCore::NumDesTools.ConflictResolver.FileVersionSnapshot.Capture(Path);
            var states = (IDictionary)Field("_sheets");
            var stateType = typeof(MainWindow).GetNestedType("SheetState", BindingFlags.NonPublic)!;
            foreach (var name in new[] { "Sheet1", "Sheet2" })
            {
                var store = ColumnStoreExcelLoader.Load(Path, name);
                var comments = new Dictionary<(int Row, int Col), string>();
                var state = Activator.CreateInstance(
                    stateType,
                    BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.Instance,
                    null,
                    [name, store, comments, Path, store.RowCount],
                    null
                )!;
                var main = (DataGrid)Call("BuildGrid", store, comments)!;
                main.ItemsSource = stateType.GetProperty("View")!.GetValue(state) as IEnumerable;
                var frozen = (DataGrid)Call("BuildGrid", store, comments)!;
                frozen.ItemsSource = new RowRangeView(store, 0, 4);
                stateType.GetProperty("MainGrid")!.SetValue(state, main);
                stateType.GetProperty("FrozenGrid")!.SetValue(state, frozen);
                var tab = new TabItem { Header = name };
                states.Add(tab, state);
                _sheetTabs.Items.Add(tab);
                _grids.Add(main);
                _grids.Add(frozen);
                Sheets.Add(new Sheet(name, store, main, frozen, tab));
            }
            var tabs = (TabControl)Window.FindName("Tabs");
            tabs.Items.Add(new TabItem { Content = _sheetTabs });
            tabs.SelectedIndex = 0;
            _sheetTabs.SelectedIndex = 0;
            // The already committed Sheet1 edit must survive a later validation refusal too.
            DirtyFiles.Add(Path);
        }

        public void Select(Sheet sheet) => _sheetTabs.SelectedItem = sheet.Tab;

        public void Edit(DataGrid grid, int row, string value)
        {
            Layout(grid);
            var item = grid.Items[row];
            grid.ScrollIntoView(item, grid.Columns[2]);
            grid.CurrentCell = new DataGridCellInfo(item, grid.Columns[2]);
            Layout(grid);
            var cell = typeof(DataGrid)
                .GetProperty("CurrentCellContainer", Instance)!
                .GetValue(grid);
            Assert.True(
                grid.BeginEdit(),
                $"No-window edit: current={grid.CurrentCell.IsValid}, cell={cell}, "
                    + $"row={grid.ItemContainerGenerator.ContainerFromItem(item)}, enabled={grid.IsEnabled}, "
                    + $"visible={grid.IsVisible}, template={grid.Template}"
            );
            Layout(grid);
            var text = Assert.IsType<TextBox>(
                ((DataGridTextColumn)grid.Columns[2]).GetCellContent(item)
            );
            text.Text = value;
            // A shown host naturally reaches DataBind between typing and Save. Register the
            // real cell bindings with the row BindingGroup without loading/showing a window.
            grid.Dispatcher.Invoke(() => { }, DispatcherPriority.DataBind);
            Assert.True(Editing(grid).IsEditingItem);
        }

        public Task<bool> Save() => (Task<bool>)Call("SaveCurrentFileAsync")!;

        public void AssertDiskCell(string sheet, int row, string expected)
        {
            using var package = new ExcelPackage(new FileInfo(Path));
            Assert.Equal(expected, package.Workbook.Worksheets[sheet].Cells[row, 3].Value);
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

        private object Field(string name) =>
            typeof(MainWindow).GetField(name, Instance)!.GetValue(Window)!;

        private object? Call(string name, params object[] arguments) =>
            typeof(MainWindow).GetMethod(name, Instance)!.Invoke(Window, arguments);

        public void Dispose()
        {
            foreach (var grid in _grids)
            {
                grid.CancelEdit(DataGridEditingUnit.Cell);
                grid.CancelEdit(DataGridEditingUnit.Row);
            }
            foreach (var sheet in Sheets)
                sheet.Store.ClearDirty(); // Fixture disposal is not another user close attempt.
            var stateType = typeof(MainWindow).GetNestedType("SheetState", BindingFlags.NonPublic)!;
            foreach (var state in ((IDictionary)Field("_sheets")).Values)
                ((ColumnStore)stateType.GetProperty("Store")!.GetValue(state)!).ClearDirty();
            DirtyFiles.Clear();
            // Constructor only subscribes; App.OnStartup/ThemeService.LoadMode is never run.
            var theme = typeof(MainWindow).Assembly.GetType("NumDesTools.XlsxEditor.ThemeService")!;
            var handler = Delegate.CreateDelegate(
                typeof(Action),
                Window,
                typeof(MainWindow).GetMethod("OnAppThemeModeChanged", Instance)!
            );
            theme
                .GetEvent("ModeChanged", BindingFlags.Static | BindingFlags.NonPublic)!
                .GetRemoveMethod(true)!
                .Invoke(null, [handler]);
            Window.Close();
            Directory.Delete(_directory, recursive: true);
        }
    }
}

/// <summary>One persistent STA keeps shared production WPF resources on their owning thread.</summary>
public sealed class EditorSaveCommitSta : IDisposable
{
    private static EditorSaveCommitSta? _assemblyInstance;
    private readonly Thread _thread;
    private readonly Dispatcher _dispatcher;

    public EditorSaveCommitSta()
    {
        var ready = new TaskCompletionSource<Dispatcher>();
        _thread = new Thread(() =>
        {
            // Plain Application supplies resource lookup only: no Editor App startup/config/Show.
            _ = new Application { ShutdownMode = ShutdownMode.OnExplicitShutdown };
            ready.SetResult(Dispatcher.CurrentDispatcher);
            Dispatcher.Run();
        })
        {
            IsBackground = true,
            Name = "Editor save no-window regression STA",
        };
        _thread.SetApartmentState(ApartmentState.STA);
        _thread.Start();
        _dispatcher = ready.Task.GetAwaiter().GetResult();
        if (Interlocked.CompareExchange(ref _assemblyInstance, this, null) is not null)
            throw new InvalidOperationException(
                "The Editor STA must be shared by one test fixture."
            );
    }

    public Task Run(Func<Task> action) =>
        _dispatcher.InvokeAsync(action).Task.Unwrap().WaitAsync(TimeSpan.FromSeconds(30));

    public void Dispose()
    {
        // xUnit class disposal is too early: later UI classes still load WPF XAML resources.
        // EditorWpfTestFramework owns final shutdown, after every test collection finishes.
    }

    internal static void EndAssembly()
    {
        var instance = Interlocked.Exchange(ref _assemblyInstance, null);
        if (instance is null)
            return; // discovery-only framework runs never create the Editor Application
        instance._dispatcher.Invoke(() => Application.Current.Shutdown());
        // Application.Run was intentionally never called, so Application does not own this loop.
        instance._dispatcher.BeginInvokeShutdown(DispatcherPriority.ApplicationIdle);
        Assert.True(instance._thread.Join(TimeSpan.FromSeconds(10)));
    }
}
