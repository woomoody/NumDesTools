using System.Data;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Text;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Data;
using System.Windows.Input;
using System.Windows.Media;
using DataGridExtensions;
using Microsoft.Win32;
using OfficeOpenXml;

namespace NumDesTools.XlsxEditor;

/// <summary>
/// WPF + MahApps.Metro 版本。两级 tab：工作簿（带 ✕ 关闭）→ sheet（DataGrid）。
/// 数据层后台线程 + range 批量枚举懒加载；UI 层 WPF DataGrid 虚拟化 + MetroWindow 深色主题。
/// 冻结窗格：列 = 原生 FrozenColumnCount；行 = 双 DataGrid（顶部冻结行 grid + 主 grid，
/// 共享同 DataTable 的两个 ListCollectionView 按行号谓词切分，横向滚 + 列宽 + 冻列数三同步）。
/// </summary>
public partial class MainWindow : Wpf.Ui.Controls.FluentWindow
{
    private static readonly Brush DirtyCellBrush = new SolidColorBrush(Color.FromRgb(43, 145, 76));
    private static readonly IMultiValueConverter DirtyCellConverter = new DirtyCellStateConverter();

    // 主题色刷（引用 ThemeBrushes 可变实例，主题切换时自动更新颜色）
    private static readonly Brush GridLineBrush = ThemeBrushes.GridLine;
    private static readonly Brush HeaderBackgroundBrush = ThemeBrushes.HeaderBackground;

    // 聚光灯：选中区域外框（亮黄色），行列用半透明背景色指示
    private static readonly Brush SpotlightRowColBrush = new SolidColorBrush(
        Color.FromArgb(40, 0, 120, 215)
    );

    // 选区高亮：选中区域的背景色（独立于聚光灯，不受 SpotlightToggle 开关影响，永远生效）。
    private static readonly Brush SelectionBackgroundBrush = new SolidColorBrush(
        Color.FromArgb(60, 0, 120, 215)
    );

    // 复制态标识：复制后的格子用红色前景色（不改 Background 避免触发布局重排导致单元格变大）
    private static readonly Brush MarqueeForegroundBrush = new SolidColorBrush(
        Color.FromRgb(220, 50, 50)
    );

    // sheet tab -> state（扁平，所有打开工作簿的 sheet 都在这，便于机械替换）
    private readonly Dictionary<TabItem, SheetState> _sheets = new();

    // 工作簿 tab -> 该工作簿的所有 sheet tab（关工作簿时批量清理）
    private readonly Dictionary<TabItem, List<TabItem>> _workbookSheets = new();

    // filePath -> 工作簿 tab（LoadFile 复用 + 关工作簿反查路径）
    private readonly Dictionary<string, TabItem> _workbookByPath = new(StringComparer.OrdinalIgnoreCase);

    private readonly HashSet<string> _dirtyFiles = new();
    private SheetState? _activeSheetState;

    // ── 逻辑选区元状态 ──────────────────────────────────────────────────
    // 不把 6.5 万个格子加入 grid.SelectedCells，只记录"选中了什么"。
    // 复制/删除时从元状态枚举全部行；选区高亮独立于聚光灯，只作用于可见容器。
    private SelectionKind _selectionKind = SelectionKind.None;
    private int _selRow1,
        _selCol1,
        _selRow2,
        _selCol2; // 范围两端（SingleCell 时 _selRow1==_selRow2）
    private int _anchorRow,
        _anchorCol; // Shift 锚点
    private bool _isDraggingHeader; // 列头/行号拖动中
    private int _dragStartIndex; // 拖动起始列号/行号

    // 复制态: 记录复制时的选区范围, 渲染虚线边框(marquee selection), 下次选区变化时清除
    private bool _hasCopiedSelection;
    private SelectionKind _copiedKind;
    private int _copiedR1,
        _copiedR2,
        _copiedC1,
        _copiedC2;

    private enum SelectionKind
    {
        None,
        SingleCell,
        Range,
        EntireColumn,
        EntireRow,
    }

    public MainWindow()
    {
        InitializeComponent();
        // 注册系统主题监听（System 模式时随系统深浅色自动切换）
        Wpf.Ui.Appearance.SystemThemeWatcher.Watch(this);
        ApplyWorkbookTabStyle();
        InitThemeSelector();
        ThemeService.ModeChanged += OnAppThemeModeChanged;
        Closed += (_, _) => _windowClosed = true;
    }

    private void InitThemeSelector()
    {
        ThemeButton.Content = ThemeService.ModeLabel(ThemeService.CurrentMode);
    }

    private void OnThemeButtonClick(object sender, RoutedEventArgs e)
    {
        var next = ThemeService.CurrentMode switch
        {
            AppThemeMode.System => AppThemeMode.Light,
            AppThemeMode.Light => AppThemeMode.Dark,
            AppThemeMode.Dark => AppThemeMode.System,
            _ => AppThemeMode.System,
        };
        ThemeService.SetMode(next);
    }

    private void OnAppThemeModeChanged()
    {
        if (!Dispatcher.CheckAccess())
        {
            Dispatcher.Invoke(OnAppThemeModeChanged);
            return;
        }
        try
        {
            ThemeBrushes.ApplyTheme(ThemeService.CurrentMode);
            ThemeButton.Content = ThemeService.ModeLabel(ThemeService.CurrentMode);
            // 刷新所有 DataGrid UI
            foreach (var state in _sheets.Values)
            {
                state.MainGrid?.Items.Refresh();
                state.FrozenGrid?.Items.Refresh();
            }
            // 重建 tab 样式（颜色已变，样式需重新应用）
            ApplyWorkbookTabStyle();
            // 重建各工作簿内嵌 sheet tab 样式
            foreach (var wbTab in Tabs.Items.OfType<TabItem>())
            {
                if (GetSheetTabs(wbTab) is { } sheetTabs)
                    RebuildSheetTabStyle(sheetTabs);
            }
        }
        catch (Exception ex)
        {
            System.Diagnostics.Debug.WriteLine(
                $"[Theme] OnAppThemeModeChanged error: {ex.Message}"
            );
        }
    }

    // ── 当前选中定位（集中逻辑，供 ~22 处机械替换用） ──────────────────

    private TabItem? CurrentWorkbookTab => Tabs.SelectedItem as TabItem;

    private static TabControl? GetSheetTabs(TabItem workbookTab) =>
        workbookTab.Content switch
        {
            Border { Child: TabControl sheetTabs } => sheetTabs,
            TabControl sheetTabs => sheetTabs,
            _ => null,
        };

    /// <summary>
    /// 当前工作簿内嵌 TabControl 的选中 sheet tab。
    /// SelectionChanged 是冒泡路由事件，内层 sheet 切换会冒泡到外层 OnTabsSelectionChanged，
    /// 所以这里直接读内层 SelectedItem 即可覆盖两层切换。
    /// </summary>
    private TabItem? CurrentSheetTab =>
        Tabs.SelectedItem is TabItem workbookTab && GetSheetTabs(workbookTab) is { } sheetTabs
            ? sheetTabs.SelectedItem as TabItem
            : null;

    private SheetState? CurrentSheetState =>
        CurrentSheetTab is TabItem t && _sheets.TryGetValue(t, out var s) ? s : null;

    /// <summary>
    /// 当前选中 sheet 所属文件路径（null 表示无选中）。
    /// </summary>
    private string? CurrentFilePath => CurrentSheetState?.FilePath;

    /// <summary>
    /// 当前 sheet 的主 DataGrid（冻结行模式下显示 row N..end；非冻结显示全表）。
    /// 替代旧版 `Content is DataGrid` 的机械解包。
    /// </summary>
    private DataGrid? CurrentMainGrid => CurrentSheetState?.MainGrid;

    /// <summary>
    /// 焦点是否在文本输入控件里（筛选框 / 单元格编辑器 / 搜索框）。此时窗口级快捷键不应劫持
    /// 文本编辑键（Delete/Backspace 等），否则用户在筛选框里删不了字（#7）。
    /// 纯静态、可单测：只看焦点元素类型。
    /// </summary>
    internal static bool IsTextInputFocused(IInputElement? focused) =>
        focused is TextBox or System.Windows.Controls.Primitives.TextBoxBase;

    /// <summary>
    /// 行号头文本（1-based 绝对 Excel 行号）。#4：优先用 <see cref="RowView.RowIndex"/>（真实 store 行号），
    /// 冻结/主区/排序/筛选下都稳定对齐；拿不到 RowView 时回退到 grid 内的相对索引 +1。纯静态、可单测。
    /// </summary>
    internal static int RowHeaderNumber(object? rowItem, int fallbackIndex) =>
        rowItem is RowView view ? view.RowIndex + 1 : fallbackIndex + 1;

    private void OnKeyDown(object sender, KeyEventArgs e)
    {
        if (_isSaving)
        {
            e.Handled = true;
            return;
        }
        var editingText = IsTextInputFocused(Keyboard.FocusedElement);

        if (Keyboard.Modifiers == ModifierKeys.Control)
        {
            switch (e.Key)
            {
                case Key.O:
                    OnOpenClick(sender, e);
                    e.Handled = true;
                    break;
                case Key.S:
                    OnSaveClick(sender, e);
                    e.Handled = true;
                    break;
                case Key.N:
                    OnAddRowClick(sender, e);
                    e.Handled = true;
                    break;
                case Key.D:
                    OnDeleteRowClick(sender, e);
                    e.Handled = true;
                    break;
                case Key.Z when !editingText:
                    OnUndoClick(sender, e);
                    e.Handled = true;
                    break;
                case Key.Y when !editingText:
                    OnRedoClick(sender, e);
                    e.Handled = true;
                    break;
                case Key.V when !editingText:
                    OnPaste(sender, e);
                    e.Handled = true;
                    break;
                case Key.C when !editingText:
                    // 窗口级拦截 Ctrl+C（在 grid PreviewKeyDown 之前，避免 IME 拦截 C 键 keydown）
                    if (CurrentSheetState is { } state)
                        CopySelectionToClipboard(state.MainGrid);
                    e.Handled = true;
                    break;
            }
        }
        else if (e.Key == Key.Escape)
        {
            Close();
        }
        else if (e.Key is Key.Back or Key.Delete && !editingText)
        {
            // #7：焦点在筛选框/单元格编辑器/搜索框内时，不劫持 Delete/Backspace，
            // 让 TextBox 正常删除字符。仅在焦点不在文本输入时才走"清空选中单元格"。
            DeleteSelectedCells();
            e.Handled = true;
        }
    }

    /// <summary>
    /// 删除选区内容（Backspace/Delete）。从 _selectionKind 元状态枚举全部行×列，
    /// 不依赖 grid.SelectedCells。整列删除 6.5 万行不卡。
    /// </summary>
    private void DeleteSelectedCells()
    {
        if (CurrentSheetState is not { } state)
            return;
        var grid = state.MainGrid;
        if (_selectionKind == SelectionKind.None)
            return;

        var rowCount = grid.Items.Count;
        // 整列选择删所有行; 整行/范围/单格按 _selRow 范围
        var (r1, r2) =
            _selectionKind == SelectionKind.EntireColumn
                ? (0, rowCount - 1)
                : (_selRow1 <= _selRow2 ? (_selRow1, _selRow2) : (_selRow2, _selRow1));
        var (c1, c2) = (_selCol1 <= _selCol2) ? (_selCol1, _selCol2) : (_selCol2, _selCol1);
        var colCount = state.Store.ColumnCount;

        var batch = new List<CellEditRecord>();
        // 从元状态枚举全部行×列，用 RowView[colIndex] 数字索引（O(1)），不经 ResolveColumn
        for (var r = r1; r <= r2 && r < grid.Items.Count; r++)
        {
            if (grid.Items[r] is not RowView view)
                continue;

            // 整行选择删全部列; 整列选择只删选中列范围; 范围/单格按 c1/c2
            var colStart = _selectionKind == SelectionKind.EntireRow ? 0 : c1;
            var colEnd = _selectionKind == SelectionKind.EntireRow ? colCount - 1 : c2;

            for (var c = colStart; c <= colEnd; c++)
            {
                if (c < 0 || c >= colCount)
                    continue;
                var oldValue = view[c];
                batch.Add(new CellEditRecord(view.RowIndex, c, oldValue, string.Empty));
                view[c] = string.Empty; // RowView 索引器 → SetCell 标脏
            }
        }

        if (batch.Count > 0)
        {
            state.UndoStack.Push(new CellBatchAction(batch));
            state.RedoStack.Clear();
        }
        MarkCurrentFileDirty();
    }

    private void OnOpenClick(object sender, RoutedEventArgs e)
    {
        var dlg = new OpenFileDialog { Filter = "Excel (*.xlsx)|*.xlsx" };
        if (dlg.ShowDialog(this) == true)
        {
            LoadFile(dlg.FileName);
        }
    }

    internal async void LoadFile(string path)
    {
        if (_windowClosed)
            return;
        path = Path.GetFullPath(path);
        // Reopening must not mix newly loaded sheets with an existing preview.
        if (_workbookByPath.TryGetValue(path, out var openTab))
        {
            Tabs.SelectedItem = openTab;
            return;
        }
        if (_loadingFiles.Contains(path))
            return;
        // P14：文件名带 #（如 #【A-LTE】配置模版【cent】.xlsx）的文件拒绝打开——这类文件
        // 通常含隐藏 sheet / 外链表，Sylvan 枚举不到会崩溃。给友好提示而不是抛未捕获异常。
        var fileNameForCheck = Path.GetFileName(path);
        if (fileNameForCheck.StartsWith('#'))
        {
            StatusText.Text = $"跳过：{fileNameForCheck}（文件名以 # 开头，暂不支持打开）";
            return;
        }

        Tabs.IsEnabled = false;
        Cursor = Cursors.Wait;
        StatusText.Text = $"正在加载：{Path.GetFileName(path)}…";

        var sw = Stopwatch.StartNew();
        // P3.2: 一次性流式构建 ColumnStore（弃用旧的"首屏 200 行 + 后台逐行 Dispatcher.Invoke 灌 DataTable"路径）。
        List<(string, ColumnStore, Dictionary<(int Row, int Col), string>, int)> built;
        NumDesTools.ConflictResolver.FileVersionSnapshot version;
        _loadingFiles.Add(path);
        try
        {
            (built, version) = await Task.Run(() =>
            {
                BeforeLoadRead?.Invoke();
                var initial = NumDesTools.ConflictResolver.FileVersionSnapshot.Capture(path);
                if (!initial.Exists)
                    throw new FileNotFoundException("工作簿不存在。", path);
                var loaded = BuildStoresFromExcel(path);
                initial.EnsureUnchanged("工作簿");
                return (loaded, initial);
            });
        }
        catch (Exception ex)
        {
            if (_windowClosed)
                return;
            // 不恢复的话窗口会卡在禁用+等待光标，只能强关
            Tabs.IsEnabled = true;
            Cursor = Cursors.Arrow;
            StatusText.Text = $"加载失败：{Path.GetFileName(path)}（{ex.Message}）";
            return;
        }
        finally
        {
            _loadingFiles.Remove(path);
        }
        if (_windowClosed)
            return;
        _fileVersions[path] = version;
        InvalidateSearchResults();

        var fileName = Path.GetFileName(path);

        // 复用已有工作簿 tab（同一文件再次打开则追加 sheet），否则建工作簿 tab + 内嵌 sheet TabControl
        TabItem wbTab;
        TabControl sheetTabs;
        if (_workbookByPath.TryGetValue(path, out var existing))
        {
            wbTab = existing;
            sheetTabs = GetSheetTabs(wbTab)!;
        }
        else
        {
            sheetTabs = new TabControl();
            wbTab = BuildWorkbookTab(fileName, sheetTabs);
            _workbookByPath[path] = wbTab;
            _workbookSheets[wbTab] = new List<TabItem>();
            Tabs.Items.Add(wbTab);
        }

        TabItem? firstNewTab = null;
        foreach (var (name, store, comments, totalRows) in built)
        {
            // 双 DataGrid 布局：外层 Grid(panel) 含两行——row0=冻结行 grid（按需出现），row1=主 grid。
            // 主 grid 永远在 row1，冻结行 grid 由 ApplyFreezeLayout 在冻结行时插入 row0。
            var grid = BuildGrid(store, comments);
            var panel = new Grid();
            panel.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto }); // 冻结行槽（空时 Auto=0 高度）
            panel.RowDefinitions.Add(
                new RowDefinition { Height = new GridLength(1, GridUnitType.Star) }
            );
            panel.Children.Add(grid);
            Grid.SetRow(grid, 1);

            var sheetTab = new TabItem
            {
                Header = new TextBlock { Text = name, FontSize = 11 },
                Content = panel,
            };
            var state = new SheetState(name, store, comments, path, totalRows)
            {
                MainGrid = grid,
                Panel = panel,
            };
            grid.ItemsSource = state.View;
            // 默认定位到 A1：加载完成后光标停在第一个单元格，方便立即编辑
            _ = grid.Dispatcher.BeginInvoke(
                System.Windows.Threading.DispatcherPriority.Loaded,
                new Action(() =>
                {
                    if (grid.Items.Count > 0 && grid.Columns.Count > 0)
                    {
                        grid.Focus();
                        grid.CurrentCell = new DataGridCellInfo(grid.Items[0], grid.Columns[0]);
                        grid.ScrollIntoView(grid.Items[0]);
                    }
                })
            );
            // P5：把 DataGridExtensions 的筛选路由到 ColumnStore（ICustomFilter 适配器设为 grid.DataContext）。
            // 列类型一次性采样缓存，避免每次筛选变化都重新 DetectColumnType。
            var typeCache = new Dictionary<int, ColumnType>();
            ColumnType TypeResolver(int col)
            {
                if (!typeCache.TryGetValue(col, out var t))
                {
                    t = DetectColumnType(store, col);
                    typeCache[col] = t;
                }

                return t;
            }

            var stateForStatus = state;
            var filterAdapter = new ColumnStoreFilterAdapter(
                store,
                state.View,
                TypeResolver,
                filteredCount =>
                {
                    if (CurrentSheetState == stateForStatus)
                    {
                        StatusText.Text =
                            filteredCount == store.RowCount
                                ? $"已加载全部 {store.RowCount} 行"
                                : $"筛选后 {filteredCount}/{store.RowCount} 行";
                    }
                }
            );
            state.Filter = filterAdapter;
            grid.DataContext = filterAdapter;
            // 行号头（#4）：直接用 RowView 的绝对 store 行号 +1，冻结/非冻结/排序/筛选下都对齐、连续。
            // 冻结区 RowRangeView(0,n) → 行号 1..n；主区 RowRangeView(n,..) → 行号 n+1..，无缝衔接。
            grid.LoadingRow += (_, args) =>
                args.Row.Header = RowHeaderNumber(args.Row.Item, args.Row.GetIndex());
            sheetTabs.Items.Add(sheetTab);
            _sheets[sheetTab] = state;
            _workbookSheets[wbTab].Add(sheetTab);
            firstNewTab ??= sheetTab;

            // 应用冻结配置：列冻结（原生 FrozenColumnCount）+ 行冻结（P4 重做，RowRangeView 双 grid）
            var (fc, fr) = FreezeLookup is { } lookup
                ? lookup(fileName, name)
                : FreezeConfig.GetFreeze(fileName, name);
            if (fc > 0 && fc <= grid.Columns.Count)
            {
                grid.FrozenColumnCount = fc;
                state.FrozenColumns = fc;
                ApplyFreezeColumnDivider(state, fc);
            }
            if (fr > 0 && fr < store.RowCount)
            {
                state.FrozenRows = fr;
                ApplyFreezeRows(state);
            }
        }

        // 选中新工作簿 + 其第一个 sheet
        Tabs.SelectedItem = wbTab;
        if (firstNewTab is not null)
            sheetTabs.SelectedItem = firstNewTab;

        sw.Stop();
        Tabs.IsEnabled = true;
        Cursor = Cursors.Arrow;
        UpdateTitle();
        if (CurrentSheetState is { } currentState)
        {
            StatusText.Text =
                $"已加载全部 {currentState.TotalRows} 行（{currentState.SheetName}），耗时 {sw.ElapsedMilliseconds} ms";
        }
    }

    /// <summary>
    /// 建工作簿 tab：Header = 文件名 + ✕ 关闭按钮，Content = 内嵌 sheet TabControl。
    /// </summary>
    private TabItem BuildWorkbookTab(string fileName, TabControl sheetTabs)
    {
        sheetTabs.Padding = new Thickness(4, 0, 4, 2);
        sheetTabs.Background = ThemeBrushes.SheetPanelBg;
        BuildSheetTabStyle(sheetTabs);
        // 文件 tab 和 sheet tab 之间用粗亮线分隔（Excel 风格的凹凸感）
        var sheetTabsBorder = new Border
        {
            Margin = new Thickness(0, 10, 0, 0),
            Padding = new Thickness(0),
            BorderBrush = ThemeBrushes.SheetBorderSeparator,
            BorderThickness = new Thickness(0, 6, 0, 2),
            Background = ThemeBrushes.SheetPanelBg,
            Child = sheetTabs,
        };
        var header = new StackPanel { Orientation = Orientation.Horizontal };
        header.Children.Add(
            new TextBlock { Text = fileName, VerticalAlignment = VerticalAlignment.Center }
        );
        var closeBtn = new Button
        {
            Content = "✕",
            Margin = new Thickness(6, 0, 0, 0),
            Padding = new Thickness(2),
            BorderThickness = new Thickness(0),
            Background = Brushes.Transparent,
            Foreground = ThemeBrushes.TextForeground,
            Cursor = Cursors.Hand,
        };
        var wbTab = new TabItem { Header = header, Content = sheetTabsBorder };
        closeBtn.Tag = wbTab; // click 时反查所属工作簿 tab
        closeBtn.Click += OnWorkbookCloseClick;
        header.Children.Add(closeBtn);
        return wbTab;
    }

    /// <summary>
    /// 给外层工作簿 TabControl 设选中高亮样式（与 sheet tab 同样的视觉风格）。
    /// </summary>
    private void ApplyWorkbookTabStyle()
    {
        Tabs.ItemContainerStyle = BuildWorkbookTabItemStyle();
    }

    private static Style BuildWorkbookTabItemStyle()
    {
        var style = new Style(
            typeof(TabItem),
            Application.Current.TryFindResource(typeof(TabItem)) as Style
        );
        style.Setters.Add(new Setter(Control.BackgroundProperty, ThemeBrushes.WbTabUnselectedBg));
        style.Setters.Add(new Setter(Control.ForegroundProperty, ThemeBrushes.TextSecondary));
        style.Triggers.Add(
            new Trigger
            {
                Property = Selector.IsSelectedProperty,
                Value = true,
                Setters =
                {
                    new Setter(Control.BackgroundProperty, ThemeBrushes.WbTabSelectedBg),
                    new Setter(Control.ForegroundProperty, ThemeBrushes.TextForeground),
                    new Setter(Control.BorderBrushProperty, ThemeBrushes.SheetTabBorder),
                    new Setter(Control.BorderThicknessProperty, new Thickness(3, 0, 0, 0)),
                },
            }
        );
        return style;
    }

    private static void BuildSheetTabStyle(TabControl sheetTabs)
    {
        var style = new Style(
            typeof(TabItem),
            Application.Current.TryFindResource(typeof(TabItem)) as Style
        );
        style.Setters.Add(new Setter(Control.FontSizeProperty, 11.0));
        style.Setters.Add(new Setter(TextBlock.FontSizeProperty, 11.0));
        style.Setters.Add(
            new Setter(Control.BackgroundProperty, ThemeBrushes.SheetTabUnselectedBg)
        );
        style.Setters.Add(new Setter(Control.ForegroundProperty, ThemeBrushes.TextSecondary));
        style.Setters.Add(new Setter(Control.FontWeightProperty, FontWeights.Normal));
        style.Triggers.Add(
            new Trigger
            {
                Property = Selector.IsSelectedProperty,
                Value = true,
                Setters =
                {
                    new Setter(Control.BackgroundProperty, ThemeBrushes.SheetTabSelectedBg),
                    new Setter(Control.ForegroundProperty, ThemeBrushes.TextForeground),
                    new Setter(Control.FontWeightProperty, FontWeights.Bold),
                    new Setter(Control.BorderBrushProperty, ThemeBrushes.SheetTabBorder),
                    new Setter(Control.BorderThicknessProperty, new Thickness(3, 0, 0, 0)),
                },
            }
        );
        sheetTabs.ItemContainerStyle = style;
    }

    private static void RebuildSheetTabStyle(TabControl sheetTabs)
    {
        // 主题切换时重建 sheet tab 样式（颜色已变，样式需重新应用）
        BuildSheetTabStyle(sheetTabs);
    }

    /// <summary>
    /// ✕ 关闭工作簿：有脏数据先提示保存，然后移除 tab + 清理所有相关 state。
    /// </summary>
    private async void OnWorkbookCloseClick(object sender, RoutedEventArgs e)
    {
        if (_isSaving)
            return;
        if (sender is not Button btn || btn.Tag is not TabItem wbTab)
            return;
        var filePath = _workbookByPath.FirstOrDefault(kv => kv.Value == wbTab).Key;
        if (filePath is null)
            return;

        // Closing must publish/validate live editor text before treating this file as clean.
        var closingSheets = _sheets.Values.Where(s => s.FilePath == filePath).ToList();
        if (!TryCommitFullValueEdits(closingSheets) || !TryCommitClosingEdits(closingSheets))
            return;

        if (_dirtyFiles.Contains(filePath))
        {
            Tabs.SelectedItem = wbTab; // 切到该工作簿，让 SaveCurrentFileAsync 取到当前 sheet
            var result = AskToSaveChanges(
                $"{Path.GetFileName(filePath)} 有未保存的更改，是否保存？",
                "关闭工作簿"
            );
            switch (result)
            {
                case MessageBoxResult.Yes:
                {
                    var ok = await SaveCurrentFileAsync();
                    if (!ok)
                        return; // 保存失败不关
                    if (!TryCommitFullValueEdits(closingSheets) || _dirtyFiles.Contains(filePath))
                        return; // The child may have changed again during the background save.
                    break;
                }
                case MessageBoxResult.Cancel:
                    return;
                case MessageBoxResult.No:
                    break; // 不保存直接关
            }
        }

        // 批量清理该工作簿的所有 sheet state + 索引
        foreach (var sheetTab in _workbookSheets[wbTab])
        {
            _sheets[sheetTab].LoadCts?.Cancel();
            _sheets.Remove(sheetTab);
        }
        RetireFullValueEdits(closingSheets);
        _workbookSheets.Remove(wbTab);
        _workbookByPath.Remove(filePath);
        _fileVersions.Remove(filePath);
        _dirtyFiles.Remove(filePath);
        Tabs.Items.Remove(wbTab);
        InvalidateSearchResults();
        UpdateTitle();
    }

    /// <summary>
    /// 后台线程执行：只读取首屏，避免打开大表时等待完整工作表解析。
    /// 列名用 Excel 原生列名（A, B, ... Z, AA, AB, ...）。
    /// </summary>
    private static List<(
        string Name,
        DataTable Table,
        Dictionary<(int Row, int Col), string> Comments,
        int TotalRows,
        int LoadedRows
    )> BuildAllSheetsLazy(string path)
    {
        const int firstScreenRows = 200;
        var result =
            new List<(string, DataTable, Dictionary<(int Row, int Col), string>, int, int)>();
        foreach (var sheetName in OoxmlLazyReader.ReadSheetNames(path))
        {
            if (sheetName.StartsWith('#'))
            {
                continue;
            }

            var (rowCount, colCount) = OoxmlLazyReader.ReadDimension(path, sheetName);
            if (rowCount is 0 || colCount is 0)
            {
                continue;
            }

            var rawRows = OoxmlLazyReader
                .ReadRows(path, sheetName, maxRows: firstScreenRows, skipRows: 0)
                .ToList();
            var comments = new Dictionary<(int Row, int Col), string>();
            var table = new DataTable(sheetName);
            for (var c = 1; c <= colCount; c++)
            {
                // Excel 列名：1→A, 26→Z, 27→AA
                table.Columns.Add(GetExcelColumnName(c), typeof(string));
            }

            table.BeginLoadData();
            foreach (var rawRow in rawRows)
            {
                AddRawRow(table, comments, rawRow);
            }

            table.EndLoadData();
            result.Add((sheetName, table, comments, rowCount, rawRows.Count));
        }

        return result;
    }

    private static void AddRawRow(
        DataTable table,
        Dictionary<(int Row, int Col), string> comments,
        RawRow rawRow
    )
    {
        var row = table.NewRow();
        for (var column = 0; column < table.Columns.Count; column++)
        {
            var columnName = table.Columns[column].ColumnName;
            row[column] = rawRow.Cells.GetValueOrDefault(columnName, string.Empty);
        }

        table.Rows.Add(row);
        foreach (var (cell, comment) in rawRow.Comments)
        {
            comments[cell] = comment;
        }
    }

    /// <summary>
    /// P3.2 新加载路径：一次性流式把每个非 <c>#</c> 前缀、非空 sheet 读进 <see cref="ColumnStore"/>。
    /// 用 <see cref="ColumnStoreExcelLoader.LoadAll"/>（同一 Sylvan reader 顺序读完各 sheet），不再首屏 200 行 + 后台逐行
    /// Dispatcher.Invoke 灌 DataTable。批注（comment）当前不随流式加载读取（Sylvan 只读值），
    /// 故 comments 为空字典——批注提示是已知降级，见 status.md。
    /// </summary>
    private static List<(
        string Name,
        ColumnStore Store,
        Dictionary<(int Row, int Col), string> Comments,
        int TotalRows
    )> BuildStoresFromExcel(string path)
    {
        var result = new List<(string, ColumnStore, Dictionary<(int Row, int Col), string>, int)>();
        foreach (var (sheetName, store) in ColumnStoreExcelLoader.LoadAll(path))
        {
            result.Add(
                (sheetName, store, new Dictionary<(int Row, int Col), string>(), store.RowCount)
            );
        }

        return result;
    }

    /// <summary>
    /// 把 1-based 列序号转成 Excel 列名（1=A, 26=Z, 27=AA, 703=AAA）。
    /// </summary>
    private static string GetExcelColumnName(int col)
    {
        var name = string.Empty;
        while (col > 0)
        {
            var rem = (col - 1) % 26;
            name = (char)('A' + rem) + name;
            col = (col - 1) / 26;
        }

        return name;
    }

    /// <summary>
    /// #P8-1：列头样式——强制 Excel 字母坐标（A/B/C，来自 <see cref="ColumnStore.ColumnNames"/>）在深色主题下
    /// 以白色粗体可见。根因：DataGridExtensions 的列头模板（ColumnHeaderTemplateKey）用一个
    /// <c>ContentPresenter Content="{Binding}"</c> 呈现列头对象（即字母字符串），其前景色继承自
    /// <see cref="DataGridColumnHeader"/>；而 WPF-UI 深色皮肤未给该 ContentPresenter 明确前景，
    /// 导致字母以近乎不可见的颜色绘制（UIA 仍能读到 HeaderItem.Name="A"，但视觉上看不见——这正是
    /// "UIA 读到字母 vs 截图看不到字母"两组观察的调和点：内容模型有字母，只是没被painted出来）。
    /// 显式设 Foreground=White + Background=深色 + 足够行高，字母才真正可见。两个 grid（主 + 冻结）
    /// 共用同一套样式，保证冻结态/非冻结态下字母都可见。
    /// </summary>
    private static Style BuildColumnHeaderStyle()
    {
        var style = new Style(typeof(DataGridColumnHeader));
        style.Setters.Add(new Setter(Control.ForegroundProperty, ThemeBrushes.TextForeground));
        // #P9-1：DGX 列头模板里的 PART_Content 是 ContentPresenter，字母（"A"/"B"...）以 TextBlock 呈现；
        // 其颜色靠 TextElement.Foreground 继承。WPF-UI 深色皮肤的 DataGridColumnHeader 模板可能自带内层
        // ContentPresenter 前景，盖过 Control.Foreground（截图证实冻结后主区字母不可见）。同时显式设
        // TextElement.Foreground + TextBlock.Foreground=White，让字母无论经哪层呈现都强制白色。
        style.Setters.Add(
            new Setter(
                System.Windows.Documents.TextElement.ForegroundProperty,
                ThemeBrushes.TextForeground
            )
        );
        style.Setters.Add(new Setter(TextBlock.ForegroundProperty, ThemeBrushes.TextForeground));
        style.Setters.Add(new Setter(Control.FontWeightProperty, FontWeights.Bold));
        style.Setters.Add(new Setter(Control.BackgroundProperty, HeaderBackgroundBrush));
        style.Setters.Add(new Setter(Control.BorderBrushProperty, GridLineBrush));
        style.Setters.Add(new Setter(Control.BorderThicknessProperty, new Thickness(0, 0, 1, 1)));
        style.Setters.Add(
            new Setter(Control.HorizontalContentAlignmentProperty, HorizontalAlignment.Left)
        );
        style.Setters.Add(
            new Setter(Control.VerticalContentAlignmentProperty, VerticalAlignment.Center)
        );
        style.Setters.Add(new Setter(Control.PaddingProperty, new Thickness(6, 2, 2, 2)));
        style.Setters.Add(new Setter(FrameworkElement.MinHeightProperty, 24d));
        return style;
    }

    private DataGrid BuildGrid(ColumnStore store, Dictionary<(int Row, int Col), string> commentMap)
    {
        var grid = new DataGrid
        {
            // ItemsSource = state.View 在 LoadFile 里构建 state 后设置（虚拟化视图包装 ColumnStore）。
            AutoGenerateColumns = false,
            CanUserAddRows = false,
            CanUserDeleteRows = false,
            CanUserSortColumns = false,
            EnableRowVirtualization = true,

            EnableColumnVirtualization = true,
            SelectionUnit = DataGridSelectionUnit.Cell,
            HeadersVisibility = DataGridHeadersVisibility.All,
            GridLinesVisibility = DataGridGridLinesVisibility.All,
            HorizontalGridLinesBrush = GridLineBrush,
            VerticalGridLinesBrush = GridLineBrush,
            BorderBrush = GridLineBrush,
            BorderThickness = new Thickness(1),
            RowHeight = double.NaN,
        };

        // #P8-1：列头样式（Excel 字母坐标白色粗体可见）
        grid.ColumnHeaderStyle = BuildColumnHeaderStyle();
        VirtualizingPanel.SetScrollUnit(grid, ScrollUnit.Pixel);

        // 行号列：用 RowHeaderTemplate 强制渲染 TextBlock，不依赖主题默认 RowHeader 可见性
        var rowHeaderTemplate = new DataTemplate();
        var factory = new FrameworkElementFactory(typeof(TextBlock));
        factory.SetBinding(
            TextBlock.TextProperty,
            new Binding("Header")
            {
                RelativeSource = new RelativeSource(
                    RelativeSourceMode.FindAncestor,
                    typeof(DataGridRow),
                    1
                ),
            }
        );
        factory.SetValue(TextBlock.ForegroundProperty, ThemeBrushes.TextForeground);
        factory.SetValue(TextBlock.FontWeightProperty, FontWeights.Bold);
        factory.SetValue(FrameworkElement.HorizontalAlignmentProperty, HorizontalAlignment.Center);
        factory.SetValue(FrameworkElement.VerticalAlignmentProperty, VerticalAlignment.Center);
        factory.SetValue(TextBlock.MarginProperty, new Thickness(6, 0, 6, 0));
        rowHeaderTemplate.VisualTree = factory;
        grid.RowHeaderTemplate = rowHeaderTemplate;

        var rowStyle = new Style(typeof(DataGridRow));
        rowStyle.Setters.Add(new Setter(Control.BorderBrushProperty, GridLineBrush));
        rowStyle.Setters.Add(new Setter(Control.BorderThicknessProperty, new Thickness(0.5)));
        rowStyle.Setters.Add(new Setter(Control.ForegroundProperty, ThemeBrushes.TextForeground));
        grid.RowStyle = rowStyle;
        grid.RowHeaderWidth = 50;

        // 行头样式：显式设背景+前景，确保深色主题下可见
        var rowHeaderStyle = new Style(typeof(DataGridRowHeader));
        rowHeaderStyle.Setters.Add(
            new Setter(Control.ForegroundProperty, ThemeBrushes.TextForeground)
        );
        rowHeaderStyle.Setters.Add(new Setter(Control.BackgroundProperty, GridLineBrush));
        rowHeaderStyle.Setters.Add(new Setter(Control.BorderBrushProperty, GridLineBrush));
        rowHeaderStyle.Setters.Add(new Setter(Control.BorderThicknessProperty, new Thickness(0.5)));
        rowHeaderStyle.Setters.Add(
            new Setter(Control.HorizontalContentAlignmentProperty, HorizontalAlignment.Center)
        );
        grid.RowHeaderStyle = rowHeaderStyle;

        // P5：必须在添加列之前开启 DataGridExtensions 浮动筛选行——DGX 通过 Columns.CollectionChanged
        // 给"新加入且 HeaderTemplate==null 且 IsFilterVisible"的列套上筛选头模板；若在加列之后才开启，
        // 既有列不会被回溯套模板，筛选行就不渲染（实测踩坑）。筛选执行由 grid.DataContext 上的
        // ColumnStoreFilterAdapter(ICustomFilter) 路由到 VirtualizingSortableView.ApplyFilter（不整表物化）。
        // #P9-2：先注入 DGX 筛选框深色样式资源（覆盖 ColumnHeaderSearchTextBoxStyleKey），保证筛选框深底白字。
        ApplyDarkFilterResources(grid);
        DataGridExtensions.DataGridFilter.SetIsAutoFilterEnabled(grid, true);

        // 数据列 + 列头筛选 TextBox
        BuildDataColumns(grid, store, withFilterBox: true);

        // 单元格样式：深色主题边框 + 脏数据高亮 + 备注提示
        var cellStyle = new Style(typeof(DataGridCell));
        cellStyle.Setters.Add(new Setter(Control.BorderBrushProperty, GridLineBrush));
        cellStyle.Setters.Add(new Setter(Control.BorderThicknessProperty, new Thickness(0.5)));
        // NoWrap/Trimming 不挂 cellStyle（属性继承优先级低，粘贴时旧 TextBlock 压不住）
        // 改为挂 ElementStyle（直接作用于 TextBlock 本地值），见 BuildDataColumns
        AddDirtyBackgroundTrigger(cellStyle);
        // P13-2：不再对单元格设 MaxHeight 限高——RowHeight=NaN 撑高整行后，被限高的单元格会悬空
        // 居中在高行中间，自身四边框如实画出，视觉上呈现为行内部多余的横线。改为默认 Stretch，
        // 单元格随行高拉伸铺满，消除悬空边框。
        cellStyle.Setters.Add(
            new EventSetter(
                MouseEnterEvent,
                new MouseEventHandler(
                    (s, _) =>
                    {
                        if (s is not DataGridCell { DataContext: RowView view } cell)
                            return;
                        var rowIndex = view.RowIndex;
                        var colIndex = cell.Column.DisplayIndex;
                        ToolTipService.SetToolTip(
                            cell,
                            commentMap.TryGetValue((rowIndex + 1, colIndex + 1), out var text)
                                ? text
                                : null
                        );
                    }
                )
            )
        );
        grid.CellStyle = cellStyle;

        // 编辑提交 → 撤销栈
        grid.CellEditEnding += (_, args) =>
        {
            if (
                args.EditAction != DataGridEditAction.Commit
                || args.Column is not DataGridBoundColumn
                || args.Row.Item is not RowView view
            )
                return;

            var rowIndex = view.RowIndex;
            var colIndex = args.Column.DisplayIndex;
            var oldValue = view[colIndex];
            var newValue = (args.EditingElement as TextBox)?.Text ?? string.Empty;
            if (oldValue == newValue)
                return;
            var state = FindEditOwner(grid, store);
            if (state is null)
                return;
            // 写回 ColumnStore（RowView 索引器 set → SetCell 标脏）。DataGrid 提交时会自己写回，
            // 这里显式写一次确保脏跟踪一致（等值早已 return，不会重复标脏）。
            view[colIndex] = newValue;
            state.UndoStack.Push(
                new CellBatchAction([new CellEditRecord(rowIndex, colIndex, oldValue, newValue)])
            );
            state.RedoStack.Clear();
            MarkEditedFileDirty(state);

            // P13：修复编辑态残留的 MaxHeight，强制重新测量行高
            _ = grid.Dispatcher.BeginInvoke(
                System.Windows.Threading.DispatcherPriority.Loaded,
                new Action(() =>
                {
                    args.Row.InvalidateMeasure();
                })
            );
        };

        // 右键菜单：增删行列
        var ctxMenu = new ContextMenu();
        var miInsertRowBelow = new MenuItem { Header = "在下方插入行" };
        miInsertRowBelow.Click += (_, _) => InsertRowBelow(grid);
        var miDeleteRow = new MenuItem { Header = "删除当前行" };
        miDeleteRow.Click += (_, _) => DeleteCurrentRow(grid);
        var sep1 = new Separator();
        var miInsertColRight = new MenuItem { Header = "在右侧插入列" };
        miInsertColRight.Click += (_, _) => InsertColumnRight(grid);
        var miDeleteCol = new MenuItem { Header = "删除当前列" };
        miDeleteCol.Click += (_, _) => DeleteCurrentColumn(grid);
        ctxMenu.Items.Add(miInsertRowBelow);
        ctxMenu.Items.Add(miDeleteRow);
        ctxMenu.Items.Add(sep1);
        ctxMenu.Items.Add(miInsertColRight);
        ctxMenu.Items.Add(miDeleteCol);
        grid.ContextMenu = ctxMenu;

        // ── Excel 式选择手势：点列头选整列、点行号选整行、Shift 扩展范围、拖动连续多列/行 ──
        grid.PreviewMouseLeftButtonDown += (_, args) =>
        {
            if (args.OriginalSource is not DependencyObject d)
                return;

            // 点到筛选框/TextBox 时不拦截（让用户正常输入筛选条件）
            if (FindVisualAncestor<TextBox>(d) is not null)
                return;

            _selectionGrid = grid;

            // 列头点击？
            var colHeader = FindVisualAncestor<DataGridColumnHeader>(d);
            if (colHeader is not null)
            {
                var curCol = colHeader.Column?.DisplayIndex ?? -1;
                if (curCol < 0)
                    return;

                if (
                    Keyboard.Modifiers == ModifierKeys.Shift
                    && _selectionKind is SelectionKind.EntireColumn or SelectionKind.SingleCell
                )
                {
                    // Shift+点列头：从锚点列扩展到当前列
                    _selCol2 = curCol;
                    _selectionKind = SelectionKind.EntireColumn;
                }
                else
                {
                    _selectionKind = SelectionKind.EntireColumn;
                    _selCol1 = curCol;
                    _selCol2 = curCol;
                    _anchorCol = curCol;
                    _anchorRow = 0;
                }
                _isDraggingHeader = true;
                _dragStartIndex = curCol;
                grid.SelectedCells.Clear();
                SetCurrentCellToSelectionStart(grid);
                ApplySelectionHighlight();
                if (SpotlightToggle.IsChecked is true)
                    ApplySpotlight();
                try
                {
                    grid.CaptureMouse();
                }
                catch { }
                args.Handled = true;
                return;
            }

            // 行头点击？
            var rowHeader = FindVisualAncestor<DataGridRowHeader>(d);
            if (rowHeader is not null)
            {
                if (rowHeader.DataContext is not RowView rv)
                    return;
                var curRow = grid.Items.IndexOf(rv);

                if (
                    Keyboard.Modifiers == ModifierKeys.Shift
                    && _selectionKind is SelectionKind.EntireRow or SelectionKind.SingleCell
                )
                {
                    // Shift+点行号：从锚点行扩展到当前行
                    _selRow2 = curRow;
                    _selectionKind = SelectionKind.EntireRow;
                }
                else
                {
                    _selectionKind = SelectionKind.EntireRow;
                    _selRow1 = curRow;
                    _selRow2 = curRow;
                    _anchorRow = curRow;
                    _anchorCol = 0;
                }
                _isDraggingHeader = true;
                _dragStartIndex = curRow;
                grid.SelectedCells.Clear();
                SetCurrentCellToSelectionStart(grid);
                ApplySelectionHighlight();
                if (SpotlightToggle.IsChecked is true)
                    ApplySpotlight();
                try
                {
                    grid.CaptureMouse();
                }
                catch { }
                args.Handled = true;
                return;
            }

            // 单元格点击
            var cell = FindVisualAncestor<DataGridCell>(d);
            if (cell?.Column is null || cell.DataContext is not RowView cellRv)
                return;
            var cellRow = grid.Items.IndexOf(cellRv);
            var cellCol = cell.Column.DisplayIndex;

            if (Keyboard.Modifiers == ModifierKeys.Shift)
            {
                // Shift+点单元格：从锚点格矩形范围
                _selRow1 = _anchorRow;
                _selCol1 = _anchorCol;
                _selRow2 = cellRow;
                _selCol2 = cellCol;
                _selectionKind = SelectionKind.Range;
                // 不清空 grid.SelectedCells — 让 DataGrid 原生 Shift+点击多选生效，复制时从 SelectedCells 读
                args.Handled = false;
            }
            else if (Keyboard.Modifiers != ModifierKeys.Control)
            {
                _selectionKind = SelectionKind.SingleCell;

                // 单格点击不清空 SelectedCells, 不 Handled — 让 DataGrid 正常处理 CurrentCell + 编辑态
                _selRow1 = cellRow;
                _selCol1 = cellCol;
                _selRow2 = cellRow;
                _selCol2 = cellCol;
                _anchorRow = cellRow;
                _anchorCol = cellCol;
            }
            ApplySelectionHighlight();
            // 单格选择由聚光灯负责扩展行列, 但只在聚光灯开时触发
            if (SpotlightToggle.IsChecked is true && _selectionKind == SelectionKind.SingleCell)
                ApplySpotlight();
            // 单元格非 Shift 点击不 Handled, 让 DataGrid 正常处理 CurrentCell + 编辑，让 DataGrid 正常处理 CurrentCell
        };

        // 拖动列头/行号 → 实时扩展选区。用 hit-test 找行（不依赖行号头），支持拖到 grid 任意位置。
        grid.PreviewMouseMove += (_, args) =>
        {
            if (!_isDraggingHeader)
                return;

            var pos = Mouse.GetPosition(grid);
            var hitResult = VisualTreeHelper.HitTest(grid, pos);
            if (hitResult?.VisualHit is not DependencyObject d)
                return;

            if (_selectionKind == SelectionKind.EntireColumn)
            {
                var colHeader = FindVisualAncestor<DataGridColumnHeader>(d);
                if (colHeader?.Column is null)
                    return;
                var curCol = colHeader.Column.DisplayIndex;
                if (curCol != _selCol2)
                {
                    _selCol1 = Math.Min(_dragStartIndex, curCol);
                    _selCol2 = Math.Max(_dragStartIndex, curCol);
                    ApplySelectionHighlight();
                }
            }
            else if (_selectionKind == SelectionKind.EntireRow)
            {
                var dataRow = FindVisualAncestor<DataGridRow>(d);
                if (dataRow?.DataContext is not RowView rv)
                    return;
                var curRow = grid.Items.IndexOf(rv);
                if (curRow >= 0 && curRow != _selRow2)
                {
                    _selRow1 = Math.Min(_dragStartIndex, curRow);
                    _selRow2 = Math.Max(_dragStartIndex, curRow);
                    ApplySelectionHighlight();
                }
            }
        };

        grid.PreviewMouseLeftButtonUp += (_, _) =>
        {
            if (_isDraggingHeader)
            {
                _isDraggingHeader = false;
                try
                {
                    grid.ReleaseMouseCapture();
                }
                catch { }
            }
        };

        // Ctrl+C 复制 / Ctrl+V 粘贴
        grid.PreviewKeyDown += (_, args) =>
        {
            var keyC = args.Key == Key.C || args.ImeProcessedKey == Key.C;
            var keyV = args.Key == Key.V || args.ImeProcessedKey == Key.V;
            var ctrlDown = (Keyboard.Modifiers & ModifierKeys.Control) != 0;
            if (keyC && ctrlDown)
            {
                CopySelectionToClipboard(grid);
                args.Handled = true;
            }
            else if (keyV && ctrlDown)
            {
                PasteFromClipboard(grid);
                args.Handled = true;
            }
        };

        return grid;
    }

    /// <summary>
    /// 设 CurrentCell 到选区第一个可见格，给焦点框 + 粘贴起点。
    /// </summary>
    private void SetCurrentCellToSelectionStart(DataGrid grid)
    {
        var (r1, c1) = (_selRow1 <= _selRow2) ? (_selRow1, _selRow2) : (_selRow2, _selRow1);
        var (col1, col2) = (_selCol1 <= _selCol2) ? (_selCol1, _selCol2) : (_selCol2, _selCol1);

        // 找第一个可见行
        var targetRow = r1;
        for (var i = r1; i <= _selRow2 && i < grid.Items.Count; i++)
        {
            if (grid.ItemContainerGenerator.ContainerFromIndex(i) is not null)
            {
                targetRow = i;
                break;
            }
        }

        if (targetRow < grid.Items.Count && col1 < grid.Columns.Count)
        {
            grid.CurrentCell = new DataGridCellInfo(grid.Items[targetRow], grid.Columns[col1]);
        }
    }

    /// <summary>
    /// 显示态 TextBlock 样式：NoWrap + CharacterEllipsis。挂在 DataGridTextColumn.ElementStyle
    /// （直接作用于 TextBlock 本地值，不靠 cellStyle 属性继承），强制单行，杜绝粘贴/编辑后行高变化。
    /// </summary>
    private static readonly Style DataGridElementTextBlockStyle = BuildElementTextBlockStyle();

    private static Style BuildElementTextBlockStyle()
    {
        var style = new Style(typeof(TextBlock));
        style.Setters.Add(new Setter(TextBlock.TextWrappingProperty, TextWrapping.NoWrap));
        style.Setters.Add(
            new Setter(TextBlock.TextTrimmingProperty, TextTrimming.CharacterEllipsis)
        );
        return style;
    }

    /// <summary>
    /// P12：单元格编辑态样式——超长文本自动换行显示（不再横向裁切/触发横向自动滚动），Enter 键
    /// 提交编辑而不插入换行符（<see cref="TextBox.AcceptsReturn"/>=false）。行高由 <c>RowHeight=NaN</c>
    /// 自适应换行后的实际高度（见 BuildGrid/BuildFrozenGrid）。
    /// </summary>
    private static readonly Style DataGridEditingTextBoxStyle = BuildDataGridEditingTextBoxStyle();

    private static Style BuildDataGridEditingTextBoxStyle()
    {
        var style = new Style(typeof(TextBox));
        style.Setters.Add(new Setter(TextBox.TextWrappingProperty, TextWrapping.Wrap));
        style.Setters.Add(new Setter(TextBox.AcceptsReturnProperty, false));
        style.Setters.Add(
            new Setter(TextBox.VerticalScrollBarVisibilityProperty, ScrollBarVisibility.Disabled)
        );
        style.Setters.Add(
            new Setter(FrameworkElement.VerticalAlignmentProperty, VerticalAlignment.Stretch)
        );
        return style;
    }

    /// <summary>
    /// 构造数据列（DataGridTextColumn）。P5：列头筛选改由 DataGridExtensions 的浮动筛选行提供
    /// （<c>DataGridFilter.IsAutoFilterEnabled</c> 在 BuildGrid 开启），本方法只建纯列名头 + 标记
    /// 每列的 store 列号（SortMemberPath）+ 是否显示筛选框（withFilterBox → SetIsFilterVisible）。
    /// 类型感知的匹配在 <see cref="ColumnStoreFilterAdapter"/> 里按列类型执行，下沉 ColumnStore。
    /// withFilterBox=false（冻结行 grid）：仍可编辑，但不显示筛选框（冻结模式筛选禁用）。
    /// </summary>
    private void BuildDataColumns(DataGrid grid, ColumnStore store, bool withFilterBox)
    {
        grid.Columns.Clear();
        for (var c = 0; c < store.ColumnCount; c++)
        {
            var colIndex = c;
            var columnName = store.ColumnNames[c];

            var column = new DataGridTextColumn
            {
                Header = columnName,
                // RowView 的 this[int col] 索引器 —— 与旧 DataRowView[int] 相同的索引器绑定语法。
                Binding = new Binding($"[{colIndex}]"),
                Width = new DataGridLength(160),
                IsReadOnly = false, // 两个 grid 都可编辑（冻结区也可编辑）
                CanUserResize = true,
                // 携带 store 列号，供 ColumnStoreFilterAdapter 从 DataGridColumn 反查列（列不可重排）。
                SortMemberPath = colIndex.ToString(),
                ElementStyle = DataGridElementTextBlockStyle,
                EditingElementStyle = DataGridEditingTextBoxStyle,
            };
            // DataGridExtensions 浮动筛选行：主 grid 显示筛选框，冻结 grid 不显示。
            column.SetIsFilterVisible(withFilterBox);
            if (withFilterBox)
            {
                // #2：给筛选框套暗色主题模板（默认 DGX 筛选框是白底，与 Fluent 暗色皮肤不搭）。
                column.SetTemplate(DarkFilterTemplate);
            }
            grid.Columns.Add(column);
        }
    }

    // #2/#P8-2：DataGridExtensions 暗色筛选框模板——TextBox 深底白字，双向绑定到列的 Filter 属性
    // （DGX 约定：模板里控件绑 DataGridFilterColumnControl.Filter）。全列共享一个只读模板实例。
    private static readonly ControlTemplate DarkFilterTemplate = BuildDarkFilterTemplate();

    // #P8-2：筛选框 TextBox 自己的显式 ControlTemplate——用我们自己的 Border 画深色背景，
    // 彻底绕开 WPF-UI 隐式 TextBox 样式和任何主题默认模板。全列共享一个只读实例。
    private static readonly ControlTemplate DarkFilterTextBoxTemplate =
        BuildDarkFilterTextBoxTemplate();

    // #P8-2：筛选框 TextBox 的显式 Style（非 null）——WPF 只有在 Style 为"未设置"时才回落到隐式样式；
    // 上一轮把 Style 设成 null 并不能可靠阻断 ControlsDictionary 里 {x:Type TextBox} 隐式样式的应用，
    // 于是筛选框仍走 WPF-UI Fluent 模板（白底）。这里给一个显式非 null Style（自带深色 ControlTemplate），
    // 显式 Style 会硬性阻断隐式样式查找，深色背景由我们的模板 Border 亲自绘制，白底不再有机会出现。
    private static readonly Style DarkFilterTextBoxStyle = BuildDarkFilterTextBoxStyle();

    /// <summary>
    /// #P9-2：把 DGX 筛选框 TextBox 的暗色样式注入到 grid 自身的 Resources，键 = DGX 的
    /// <c>DataGridFilter.ColumnHeaderSearchTextBoxStyleKey</c>。DGX 的默认列头模板（ColumnHeaderTemplateKey）
    /// 内部的筛选 TextBox 用 <c>DynamicResource {ColumnHeaderSearchTextBoxStyleKey}</c> 取样式（见 DGX Generic.xaml），
    /// 默认那份是浅色/透明（白底）。在 grid.Resources 里用同一个 key 覆盖成深色，命中的是 DGX 真正使用的那个
    /// TextBox——不依赖 <c>column.SetTemplate</c> 是否成功替换整个筛选控件模板（P7/P8 靠 SetTemplate 在
    /// 主 grid 生效但冻结 grid 仍白底，说明 SetTemplate 路径在两个 grid 上不稳定；grid 级 Resources 覆盖是
    /// DGX 原生样式钩子，对该 grid 内所有筛选框稳定生效）。两个 grid（主 + 冻结）都注入同一份，保证一致。
    /// </summary>
    private static void ApplyDarkFilterResources(DataGrid grid)
    {
        grid.Resources[DataGridFilter.ColumnHeaderSearchTextBoxStyleKey] =
            BuildDgxSearchTextBoxDarkStyle();
    }

    /// <summary>
    /// 构造 DGX 筛选框 TextBox 的深色 Style：深底(45,45,45)白字 + 自带深色 Border 模板（含 PART_ContentHost），
    /// 保留 DGX 默认的"无值时 Opacity=0、悬停/聚焦时 Opacity=1"触发器（否则空筛选框会一直占位可见）。
    /// </summary>
    private static Style BuildDgxSearchTextBoxDarkStyle()
    {
        var style = new Style(typeof(TextBox));
        style.Setters.Add(new Setter(FrameworkElement.MinWidthProperty, 20d));
        style.Setters.Add(new Setter(FrameworkElement.MarginProperty, new Thickness(4, 0, 2, 0)));
        style.Setters.Add(
            new Setter(Control.BackgroundProperty, new SolidColorBrush(Color.FromRgb(45, 45, 45)))
        );
        style.Setters.Add(new Setter(Control.ForegroundProperty, ThemeBrushes.TextForeground));
        style.Setters.Add(new Setter(TextBox.CaretBrushProperty, ThemeBrushes.TextForeground));
        style.Setters.Add(
            new Setter(Control.BorderBrushProperty, new SolidColorBrush(Color.FromRgb(90, 90, 90)))
        );
        style.Setters.Add(new Setter(Control.BorderThicknessProperty, new Thickness(1)));
        style.Setters.Add(new Setter(Control.TemplateProperty, DarkFilterTextBoxTemplate));

        // DGX 默认：空值时隐藏筛选框（Opacity=0），悬停/聚焦时显示——保留该交互，否则每列都常驻一个深色框。
        var emptyTrigger = new Trigger { Property = TextBox.TextProperty, Value = "" };
        emptyTrigger.Setters.Add(new Setter(UIElement.OpacityProperty, 0d));
        var hoverTrigger = new Trigger { Property = UIElement.IsMouseOverProperty, Value = true };
        hoverTrigger.Setters.Add(new Setter(UIElement.OpacityProperty, 1d));
        var focusTrigger = new Trigger { Property = UIElement.IsFocusedProperty, Value = true };
        focusTrigger.Setters.Add(new Setter(UIElement.OpacityProperty, 1d));
        style.Triggers.Add(emptyTrigger);
        style.Triggers.Add(hoverTrigger);
        style.Triggers.Add(focusTrigger);
        return style;
    }

    private static ControlTemplate BuildDarkFilterTextBoxTemplate()
    {
        // Border { Background=45,45,45; BorderBrush=90,90,90 } > ScrollViewer x:Name=PART_ContentHost
        var border = new FrameworkElementFactory(typeof(Border));
        border.SetValue(Border.BackgroundProperty, new SolidColorBrush(Color.FromRgb(45, 45, 45)));
        border.SetValue(Border.BorderBrushProperty, new SolidColorBrush(Color.FromRgb(90, 90, 90)));
        border.SetValue(Border.BorderThicknessProperty, new Thickness(1));
        border.SetValue(Border.SnapsToDevicePixelsProperty, true);

        var host = new FrameworkElementFactory(typeof(ScrollViewer), "PART_ContentHost");
        host.SetValue(ScrollViewer.FocusableProperty, false);
        host.SetValue(
            ScrollViewer.HorizontalScrollBarVisibilityProperty,
            ScrollBarVisibility.Hidden
        );
        host.SetValue(ScrollViewer.VerticalScrollBarVisibilityProperty, ScrollBarVisibility.Hidden);
        host.SetValue(FrameworkElement.MarginProperty, new Thickness(2, 0, 2, 0));
        border.AppendChild(host);

        return new ControlTemplate(typeof(TextBox)) { VisualTree = border };
    }

    private static Style BuildDarkFilterTextBoxStyle()
    {
        var style = new Style(typeof(TextBox));
        style.Setters.Add(
            new Setter(Control.BackgroundProperty, new SolidColorBrush(Color.FromRgb(45, 45, 45)))
        );
        style.Setters.Add(new Setter(Control.ForegroundProperty, ThemeBrushes.TextForeground));
        style.Setters.Add(new Setter(TextBox.CaretBrushProperty, ThemeBrushes.TextForeground));
        style.Setters.Add(
            new Setter(Control.BorderBrushProperty, new SolidColorBrush(Color.FromRgb(90, 90, 90)))
        );
        style.Setters.Add(new Setter(Control.BorderThicknessProperty, new Thickness(1)));
        style.Setters.Add(new Setter(Control.PaddingProperty, new Thickness(2, 0, 2, 0)));
        // 关键：显式 ControlTemplate（我们的深色 Border），彻底绕开任何主题默认/隐式模板。
        style.Setters.Add(new Setter(Control.TemplateProperty, DarkFilterTextBoxTemplate));
        return style;
    }

    private static ControlTemplate BuildDarkFilterTemplate()
    {
        var tb = new FrameworkElementFactory(typeof(TextBox));
        // #P8-2：给 TextBox 一个显式非 null Style（自带深色 ControlTemplate）。上一轮（P7）把 Style
        // 设为 null 试图退出 WPF-UI 隐式样式，实机证明无效（截图仍白底）——WPF 对 Style=null 与 Style
        // 未设置在隐式样式回落上行为不可靠。显式 Style 会硬性阻断 {x:Type TextBox} 隐式样式，深色背景
        // 由该 Style 里的 ControlTemplate Border 亲自绘制，45,45,45 真正落地。
        tb.SetValue(FrameworkElement.StyleProperty, DarkFilterTextBoxStyle);
        tb.SetValue(Control.BackgroundProperty, new SolidColorBrush(Color.FromRgb(45, 45, 45)));
        tb.SetValue(Control.ForegroundProperty, ThemeBrushes.TextForeground);
        tb.SetValue(Control.BorderBrushProperty, new SolidColorBrush(Color.FromRgb(90, 90, 90)));
        tb.SetValue(Control.BorderThicknessProperty, new Thickness(1));
        tb.SetValue(FrameworkElement.MarginProperty, new Thickness(1));
        tb.SetValue(Control.PaddingProperty, new Thickness(2, 0, 2, 0));
        tb.SetValue(FrameworkElement.MinHeightProperty, 20d);
        tb.SetValue(TextBox.CaretBrushProperty, ThemeBrushes.TextForeground);
        tb.SetValue(FrameworkElement.ToolTipProperty, "输入筛选值（回车/停顿后生效）");
        // 绑定到 DataGridFilterColumnControl.Filter（DGX 把该控件作为模板承载者）
        tb.SetBinding(
            TextBox.TextProperty,
            new Binding("Filter")
            {
                RelativeSource = new RelativeSource(
                    RelativeSourceMode.FindAncestor,
                    typeof(DataGridExtensions.DataGridFilterColumnControl),
                    1
                ),
                UpdateSourceTrigger = UpdateSourceTrigger.PropertyChanged,
                Mode = BindingMode.TwoWay,
            }
        );
        return new ControlTemplate(typeof(DataGridExtensions.DataGridFilterColumnControl))
        {
            VisualTree = tb,
        };
    }

    /// <summary>
    /// 从 ColumnStore 采样前 100 行非空值推断列类型（等价旧 ColumnTypeDetector.Detect(DataTable,...) 的规则）。
    /// </summary>
    private static ColumnType DetectColumnType(ColumnStore store, int col, int sampleSize = 100)
    {
        if (store.RowCount is 0)
            return ColumnType.Text;
        var table = new DataTable();
        var name = store.ColumnNames[col];
        table.Columns.Add(name, typeof(string));
        var maxRows = Math.Min(sampleSize, store.RowCount);
        for (var r = 0; r < maxRows; r++)
        {
            var row = table.NewRow();
            row[0] = store.GetCell(r, col) ?? string.Empty;
            table.Rows.Add(row);
        }

        return ColumnTypeDetector.Detect(table, name, sampleSize);
    }

    /// <summary>
    /// P5：清除当前 sheet 的所有列头筛选。清 DataGridExtensions 的浮动筛选行（会触发 ICustomFilter
    /// 的 OnFilterChanged → View.ClearFilter），并兜底直接 ClearFilter 恢复全部行。
    /// </summary>
    private void OnClearFilterClick(object sender, RoutedEventArgs e)
    {
        if (CurrentSheetState is not { } state)
            return;

        // 冻结模式下筛选行本就禁用，只需确保视图无残留筛选
        if (state.FrozenRows > 0)
        {
            StatusText.Text = "冻结模式下列筛选不可用";
            return;
        }

        // 清 DataGridExtensions 各列筛选框（触发 adapter.OnFilterChanged → View.ClearFilter）
        DataGridExtensions.DataGridFilter.GetFilter(state.MainGrid)?.Clear();
        // 兜底：直接清视图筛选（若无激活筛选，Clear 不回调 adapter）
        state.View.ClearFilter();
        StatusText.Text = $"筛选已清除（{state.Store.RowCount} 行）";
    }

    private void OnAddRowClick(object sender, RoutedEventArgs e)
    {
        if (_isSaving)
            return;
        if (CurrentSheetState is not { } state)
            return;
        var at = state.Store.RowCount;
        state.Store.AppendRow(); // ColumnStore 末尾追加空行（AppendRow 不标脏、不置 StructureChanged）
        state.TotalRows = state.Store.RowCount;
        state.LoadedRows = state.Store.RowCount;
        RefreshMainViewAfterStructuralChange(state);
        // #6：增行进撤销栈（撤销=删该行，重做=在同位再插空行），不再清空撤销栈。
        state.UndoStack.Push(new InsertRowAction(at));
        state.RedoStack.Clear();
        MarkCurrentFileDirty();
    }

    private void OnDeleteRowClick(object sender, RoutedEventArgs e)
    {
        if (CurrentSheetState is not { } state)
            return;
        DeleteCurrentRow(state.MainGrid);
    }

    /// <summary>
    /// 在当前选中行下方插入空行。<see cref="ColumnStore.InsertRow"/> 现 remap 脏跟踪并置 StructureChanged（P4 WF1）。
    /// </summary>
    private void InsertRowBelow(DataGrid grid)
    {
        if (_windowClosed || CurrentSheetState is not { } state || !ReferenceEquals(state.MainGrid, grid))
            return;
        var insertAt = GetCurrentRowIndex(grid);
        if (insertAt < 0)
            insertAt = state.Store.RowCount; // 没选中则追加到末尾
        else
            insertAt += 1; // 在下方

        state.Store.InsertRow(insertAt);
        state.TotalRows = state.Store.RowCount;
        state.LoadedRows = state.Store.RowCount;
        RefreshMainViewAfterStructuralChange(state);
        // #6：插行进撤销栈（撤销=删该行，重做=在同位再插空行）。
        state.UndoStack.Push(new InsertRowAction(insertAt));
        state.RedoStack.Clear();
        MarkCurrentFileDirty();
    }

    /// <summary>
    /// 删除当前选中行（支持多选）。<see cref="ColumnStore.DeleteRow"/> 现 remap 脏跟踪并置 StructureChanged（P4 WF1）。
    /// 多选时按行号降序删除，避免删除后行号移位。#6：删除前抓取每行完整内容快照，压 <see cref="DeleteRowsAction"/>
    /// 供 Ctrl+Z 精确还原内容 + 位置。
    /// </summary>
    private void DeleteCurrentRow(DataGrid grid)
    {
        if (_windowClosed || CurrentSheetState is not { } state || !ReferenceEquals(state.MainGrid, grid))
            return;
        var rowIndices = grid
            .SelectedItems.OfType<RowView>()
            .Select(v => v.RowIndex)
            .Distinct()
            .OrderByDescending(i => i)
            .ToList();
        if (rowIndices.Count is 0)
        {
            var cur = GetCurrentRowIndex(grid);
            if (cur >= 0)
                rowIndices.Add(cur);
        }

        var store = state.Store;
        var cols = store.ColumnCount;
        // #6：删除前抓取被删行的完整内容快照（行号 + 整行值），供撤销时按位置回填。
        var snapshots = new List<(int Row, string?[] Values)>(rowIndices.Count);
        foreach (var rowIndex in rowIndices)
        {
            if (rowIndex >= 0 && rowIndex < store.RowCount)
            {
                var values = new string?[cols];
                for (var c = 0; c < cols; c++)
                    values[c] = store.GetCell(rowIndex, c);
                snapshots.Add((rowIndex, values));
                store.DeleteRow(rowIndex);
            }
        }

        state.TotalRows = store.RowCount;
        state.LoadedRows = store.RowCount;
        RefreshMainViewAfterStructuralChange(state);
        if (snapshots.Count > 0)
        {
            state.UndoStack.Push(new DeleteRowsAction(snapshots));
            state.RedoStack.Clear();
        }
        MarkCurrentFileDirty();
    }

    /// <summary>
    /// 结构变更（增删行）后刷新视图：冻结模式下重建两个 RowRangeView（行数变了），否则重建 SortableView 行序。
    /// </summary>
    private void RefreshMainViewAfterStructuralChange(SheetState state)
    {
        if (state.FrozenRows > 0 && state.FrozenRows < state.Store.RowCount)
        {
            ApplyFreezeRows(state);
        }
        else
        {
            state.View.ClearFilter(); // 重建 _rowOrder 到 [0..RowCount)（结构变更后同步视图 + Reset）
        }
    }

    /// <summary>
    /// 在当前选中列右侧插入空列。ColumnStore 仅支持在末尾扩列（<see cref="ColumnStore.EnsureColumnCount"/>），
    /// 故新列固定加到最右，不支持任意位置插入（已知限制，见 status.md）。
    /// </summary>
    private void InsertColumnRight(DataGrid grid)
    {
        if (_windowClosed || CurrentSheetState is not { } state || !ReferenceEquals(state.MainGrid, grid))
            return;
        var store = state.Store;
        var newCount = store.ColumnCount + 1;
        // 列名工厂：与撤销后重做保持一致（同一 store 状态下生成相同列名）。
        string NameFactory(int col) => NextColumnName(store, col);
        store.EnsureColumnCount(newCount, NameFactory);

        RebuildGridColumns(grid, store);
        // #6：插列进撤销栈（撤销=删最右列，重做=再加一列）。
        state.UndoStack.Push(new InsertColumnAction(NameFactory));
        state.RedoStack.Clear();
        MarkCurrentFileDirty();
    }

    /// <summary>
    /// 删除当前选中列：ColumnStore 不支持删列（无 RemoveColumn API），当前作为已知限制提示用户。
    /// </summary>
    private void DeleteCurrentColumn(DataGrid grid)
    {
        if (_windowClosed || CurrentSheetState is not { } state || !ReferenceEquals(state.MainGrid, grid))
            return;
        _ = state;
        StatusText.Text = "删除列在 P3.2 列式存储下暂不支持（已知限制）";
    }

    /// <summary>为末尾新增列生成不重复的 Excel 列名。</summary>
    private static string NextColumnName(ColumnStore store, int col)
    {
        var name = GetExcelColumnName(col + 1);
        var existing = store.ColumnNames.ToList();
        while (existing.Contains(name))
            name += "_";
        return name;
    }

    /// <summary>
    /// 重建主 DataGrid 列（增删列后调用，因为 AutoGenerateColumns=false）。
    /// </summary>
    private void RebuildGridColumns(DataGrid grid, ColumnStore store)
    {
        BuildDataColumns(grid, store, withFilterBox: true);
    }

    /// <summary>
    /// 获取当前选中单元格的行索引（ColumnStore 行号）。
    /// </summary>
    private static int GetCurrentRowIndex(DataGrid grid)
    {
        if (grid.CurrentCell.Item is RowView view)
            return view.RowIndex;
        return -1;
    }

    /// <summary>
    /// 获取当前选中单元格的列索引。
    /// </summary>
    private static int GetCurrentColumnIndex(DataGrid grid)
    {
        return grid.CurrentCell.Column?.DisplayIndex ?? -1;
    }

    private async void OnSaveClick(object sender, RoutedEventArgs e) =>
        await SaveCurrentFileAsync();

    /// <summary>
    /// 保存当前 sheet 所属文件的所有 sheet。返回 true=成功（_dirtyFiles 已移除），
    /// false=失败/无可保存项（已弹错误框+写日志）。供保存按钮(OnSaveClick)和
    /// OnClosing(Yes 分支 await 后再 Close)、OnWorkbookCloseClick 共用。
    /// </summary>
    private async Task<bool> SaveCurrentFileAsync()
    {
        if (_isSaving)
            return false;
        var curState = CurrentSheetState;
        if (curState is null)
            return false;
        var filePath = curState.FilePath;
        if (filePath is null)
            return false;
        var sw = Stopwatch.StartNew();

        // P4: 在 UI 线程从 ColumnStore 组装写回计划（纯数据，不把 Store 传进后台线程）。
        // 无结构变更(StructureChanged=false) → 只写 DirtyCells（增量）；有结构变更 → 整表全量写回。
        var savedStores = _sheets.Values.Where(s => s.FilePath == filePath).ToList();
        if (!TryCommitFullValueEdits(savedStores) || !TryCommitSaveEdits(savedStores))
        {
            StatusText.Text = "无法保存：单元格或行编辑尚未通过验证，请更正后重试（文件未写入）";
            return false;
        }

        var plans = savedStores
            .Select(s =>
            {
                var store = s.Store;
                var rows = store.RowCount;
                var cols = store.ColumnCount;
                if (store.StructureChanged)
                {
                    var data = new string[rows, cols];
                    for (var r = 0; r < rows; r++)
                    for (var c = 0; c < cols; c++)
                        data[r, c] = store.GetCell(r, c) ?? string.Empty;
                    return new SheetWritePlan(s.SheetName, Full: true, rows, cols, data, []);
                }

                var dirty = store
                    .DirtyCells.Select(cell =>
                        (cell.Row, cell.Col, (string?)store.GetCell(cell.Row, cell.Col))
                    )
                    .ToList();
                return new SheetWritePlan(s.SheetName, Full: false, rows, cols, null, dirty);
            })
            .ToList();
        var structureRevisions = savedStores.Select(s => s.Store.StructureRevision).ToArray();

        var totalDirty = plans.Sum(p => p.Full ? p.RowCount * p.ColCount : p.DirtyCells.Count);

        _isSaving = true;
        var wasWindowEnabled = IsEnabled;
        IsEnabled = false; // Disable toolbar, search, keyboard and titlebar, not only the tabs.
        Tabs.IsEnabled = false;
        Cursor = Cursors.Wait;
        StatusText.Text = $"正在保存：{Path.GetFileName(filePath)}…";

        try
        {
            if (!_fileVersions.TryGetValue(filePath, out var expectedVersion))
                throw new InvalidOperationException("缺少加载时文件版本，无法安全保存；请关闭并重新打开工作簿。");
            var (elapsedMs, error, savedVersion) = await Task.Run(() =>
            {
                try
                {
                    BeforeSaveWrite?.Invoke();
                    byte[]? writtenHash = null;
                    var result = AtomicFileWriter.Write(
                        filePath,
                        tempPath =>
                        {
                            if (!IncrementalOoxmlWriteBack.TryWrite(filePath, tempPath, plans))
                                ExcelWriteBack.Write(filePath, tempPath, plans);
                            using var stream = File.OpenRead(tempPath);
                            writtenHash = System.Security.Cryptography.SHA256.HashData(stream);
                        },
                        expectedVersion
                    );
                    if (result.Error is not null)
                        return (sw.ElapsedMilliseconds, result.Error, (NumDesTools.ConflictResolver.FileVersionSnapshot?)null);

                    // Do not accept an external write between publication and recapture as
                    // our own new baseline. Compare with the bytes actually published.
                    var updated = NumDesTools.ConflictResolver.FileVersionSnapshot.Capture(filePath);
                    byte[] actualHash;
                    using (var stream = File.OpenRead(filePath))
                        actualHash = System.Security.Cryptography.SHA256.HashData(stream);
                    updated.EnsureUnchanged("工作簿");
                    if (!actualHash.SequenceEqual(writtenHash!))
                        throw new InvalidOperationException("保存后文件又被外部修改；请重新打开工作簿。");
                    return (sw.ElapsedMilliseconds, (Exception?)null, updated);
                }
                catch (Exception ex)
                {
                    return (0L, ex, (NumDesTools.ConflictResolver.FileVersionSnapshot?)null);
                }
            });

            if (error is not null)
                throw error;
            _fileVersions[filePath] = savedVersion!;

            sw.Stop();
            // Only acknowledge the snapshot actually written, not any later UI callbacks.
            for (var i = 0; i < savedStores.Count; i++)
            {
                var s = savedStores[i];
                s.Store.AcceptSavedPlan(plans[i], structureRevisions[i]);
                RefreshDirtyCellBackgrounds(s);
            }
            var hasLaterEdits = savedStores.Any(s => s.Store.StructureChanged || s.Store.DirtyCells.Count > 0);
            if (hasLaterEdits)
                _dirtyFiles.Add(filePath);
            else
                _dirtyFiles.Remove(filePath);
            UpdateTitle();
            StatusText.Text =
                $"已保存：{Path.GetFileName(filePath)}（耗时 {elapsedMs} ms，写入 {totalDirty} 格）"
                + (hasLaterEdits ? "；仍有后续未保存的更改" : "");
            return !hasLaterEdits;
        }
        catch (Exception ex)
        {
            ReportSaveFailure(ex);
            return false;
        }
        finally
        {
            Tabs.IsEnabled = true;
            IsEnabled = wasWindowEnabled;
            _isSaving = false;
            Cursor = Cursors.Arrow;
        }
    }

    private void OnUndoClick(object sender, RoutedEventArgs e)
    {
        if (_isSaving)
            return;
        if (CurrentSheetState is not { } state)
            return;
        if (state.UndoStack.Count == 0)
            return;
        // #6：撤销单元是 IUndoableAction（单格/粘贴/增删行列统一）。结构性动作撤销后需刷新行序/列。
        var isStructural = state.UndoStack.Peek().IsStructural;
        UndoableStack.Undo(state.Store, state.UndoStack, state.RedoStack);
        AfterUndoRedo(state, isStructural);
    }

    private void OnRedoClick(object sender, RoutedEventArgs e)
    {
        if (CurrentSheetState is not { } state)
            return;
        if (state.RedoStack.Count == 0)
            return;
        var isStructural = state.RedoStack.Peek().IsStructural;
        UndoableStack.Redo(state.Store, state.UndoStack, state.RedoStack);
        AfterUndoRedo(state, isStructural);
    }

    /// <summary>
    /// 撤销/重做后刷新 UI：结构性动作（增删行列）需重建行序/列并同步行数；非结构性只刷新单元格显示。
    /// </summary>
    private void AfterUndoRedo(SheetState state, bool isStructural)
    {
        if (isStructural)
        {
            // 列数可能变了（增删列）→ 重建主 grid 列；行数可能变了 → 重建行序 + 同步计数。
            RebuildGridColumns(state.MainGrid, state.Store);
            state.TotalRows = state.Store.RowCount;
            state.LoadedRows = state.Store.RowCount;
            RefreshMainViewAfterStructuralChange(state);
        }

        state.MainGrid.Items.Refresh();
        state.FrozenGrid?.Items.Refresh();
        MarkCurrentFileDirty();
    }

    /// <summary>
    /// 从剪贴板粘贴 Excel 多格数据（Tab 分分隔列，CRLF 分隔行）。
    /// </summary>
    private void OnPaste(object sender, RoutedEventArgs e)
    {
        if (CurrentSheetState is not { } state)
            return;
        PasteFromClipboard(state.MainGrid);
    }

    /// <summary>
    /// 复制选区到剪贴板。从 _selectionKind 元状态枚举全部行×列，用 RowView[colIndex] 数字索引（O(1)）。
    /// 整列复制 6.5 万行不卡。Tab 分列，CRLF 分行，可粘进 Excel。
    /// </summary>
    private void CopySelectionToClipboard(DataGrid grid)
    {
        var copyTimer = Stopwatch.StartNew();
        if (_selectionKind == SelectionKind.None)
            return;

        var (c1, c2) = (_selCol1 <= _selCol2) ? (_selCol1, _selCol2) : (_selCol2, _selCol1);
        var colCount = grid.Columns.Count;
        var rowCount = grid.Items.Count;

        // 整列选择复制所有行; 整行/范围/单格按 _selRow 范围
        var (r1, r2) =
            _selectionKind == SelectionKind.EntireColumn
                ? (0, rowCount - 1)
                : (_selRow1 <= _selRow2 ? (_selRow1, _selRow2) : (_selRow2, _selRow1));

        // 用 SortedDictionary 保持行/列顺序输出
        var rows = new SortedDictionary<int, SortedDictionary<int, string?>>();

        // 整行/整列从元状态枚举（大范围不逐格加入 SelectedCells）
        // 单格/范围/拖选从 grid.SelectedCells 读（DataGrid 原生多选管理）
        if (
            _selectionKind is SelectionKind.SingleCell or SelectionKind.Range
            && grid.SelectedCells.Count > 1
        )
        {
            // DataGrid 原生多选：从 SelectedCells 读
            foreach (var info in grid.SelectedCells)
            {
                if (info.Item is not RowView rv || info.Column is null)
                    continue;
                var r = rv.RowIndex;
                var c = info.Column.DisplayIndex;
                if (!rows.TryGetValue(r, out var cols))
                {
                    cols = [];
                    rows[r] = cols;
                }
                cols[c] = rv[c] ?? string.Empty;
            }
        }
        else
        {
            var view = grid.ItemsSource as VirtualizingSortableView;
            var store = CurrentSheetState?.Store;
            for (var r = r1; r <= r2 && r < rowCount; r++)
            {
                // 整行选择复制全部列; 整列选择只复制选中列范围; 范围/单格按 c1/c2
                var colStart = _selectionKind == SelectionKind.EntireRow ? 0 : c1;
                var colEnd = _selectionKind == SelectionKind.EntireRow ? colCount - 1 : c2;
                var cols = new SortedDictionary<int, string?>();

                if (
                    _selectionKind == SelectionKind.EntireColumn
                    && view is not null
                    && store is not null
                )
                {
                    // 整列: 用 _rowOrder 反查 store 行号, 直接读 ColumnStore, 不物化 RowView
                    var storeRow = view.GetStoreRowIndex(r);
                    for (var c = colStart; c <= colEnd; c++)
                    {
                        if (c < 0 || c >= colCount)
                            continue;
                        cols[c] = store.GetCell(storeRow, c) ?? string.Empty;
                    }
                }
                else
                {
                    // 整行/范围/单格: 行数少, 物化 RowView 可接受
                    if (grid.Items[r] is not RowView rv)
                        continue;
                    for (var c = colStart; c <= colEnd; c++)
                    {
                        if (c < 0 || c >= colCount)
                            continue;
                        cols[c] = rv[c] ?? string.Empty;
                    }
                }
                if (cols.Count > 0)
                    rows[r] = cols;
            }
        }

        if (rows.Count == 0)
            return;

        var sb = new StringBuilder();
        foreach (var row in rows.Values)
        {
            sb.Append(string.Join('\t', row.Values));
            sb.Append('\r');
            sb.Append('\n');
        }
        var text = sb.ToString().TrimEnd('\r', '\n');
        // WPF Clipboard.SetText/SetDataObject 在飞书等剪贴板监控进程存在时 COMException 每次约 1 秒
        // 直接用 Win32 API（OpenClipboard/SetClipboardData），PowerShell 测试瞬间成功
        try
        {
            Win32Clipboard.SetText(text);
            _hasCopiedSelection = true;
            _copiedKind = _selectionKind;
            _copiedR1 = _selRow1;
            _copiedR2 = _selRow2;
            _copiedC1 = _selCol1;
            _copiedC2 = _selCol2;
            ApplyMarqueeBorder();
        }
        catch (Exception ex)
        {
            System.Diagnostics.Debug.WriteLine(
                $"[xlsx-editor] clipboard copy failed: {ex.Message}"
            );
        }
    }

    private void PasteFromClipboard(DataGrid grid)
    {
        if (grid.SelectedItem is null && grid.CurrentCell.Item is null)
            return;
        var startCell = grid.CurrentCell;
        if (startCell.Column is null || startCell.Item is not RowView rowView)
            return;
        if (CurrentSheetState is not { } state)
            return;
        var colCount = state.Store.ColumnCount;
        var startViewIndex = grid.Items.IndexOf(rowView);
        var startCol = startCell.Column.DisplayIndex;

        string text;
        try
        {
            text = Clipboard.GetText() ?? string.Empty;
        }
        catch (Exception ex)
        {
            System.Diagnostics.Debug.WriteLine($"[Paste] Clipboard.GetText failed: {ex.Message}");
            StatusText.Text = "粘贴失败：无法读取剪贴板";
            return;
        }
        if (text is null)
            return; // 空字符串 "" 是合法的空值粘贴，不拦截

        // 按 \r\n 分行，不移除空行（空行=空值）。先按 \r\n split，再按 \n split 兼容
        var lines = text.Split(["\r\n"], StringSplitOptions.None);
        if (lines.Length == 1 && lines[0].Contains('\n'))
            lines = lines[0].Split(['\n'], StringSplitOptions.None);
        // 过滤末尾空行（复制时 TrimEnd('\n') 可能留一个空行）
        if (lines.Length > 1 && lines[^1] == "")
            lines = lines[..^1];
        // #6：把这次粘贴产生的所有格改动记为一个复合撤销单元（一次 Ctrl+Z 整体撤销这次粘贴）。
        var batch = new List<CellEditRecord>();
        for (var i = 0; i < lines.Length; i++)
        {
            var targetView = startViewIndex + i;
            if (targetView < 0 || targetView >= grid.Items.Count)
                break;
            if (grid.Items[targetView] is not RowView tv)
                continue;
            var cells = lines[i].Split('\t');
            for (var j = 0; j < cells.Length; j++)
            {
                var targetCol = startCol + j;
                if (targetCol >= colCount)
                    break;
                var oldValue = tv[targetCol];
                if (oldValue == cells[j])
                    continue; // 值未变不记录
                batch.Add(new CellEditRecord(tv.RowIndex, targetCol, oldValue, cells[j]));
                tv[targetCol] = cells[j]; // RowView 索引器 → SetCell 标脏
            }
        }
        // 粘贴绕过 CellEditEnding，得手动记撤销 + 标脏，否则 Ctrl+Z 撤不掉、关窗不提示保存=数据丢失
        if (batch.Count > 0)
        {
            state.UndoStack.Push(new CellBatchAction(batch));
            state.RedoStack.Clear();
            // RaiseIndexerChanged 已触发 PropertyChanged，WPF Binding 自动刷新 TextBlock.Text + 脏标
            // 不调 RefreshDirtyCellBackgrounds/InvalidateMeasure/RefreshDirtyState（任何重排都会导致行高变化）
        }
        MarkCurrentFileDirty();
    }

    private static void AddDirtyBackgroundTrigger(Style cellStyle)
    {
        var binding = new MultiBinding { Converter = DirtyCellConverter };
        binding.Bindings.Add(new Binding());
        binding.Bindings.Add(
            new Binding("Column.DisplayIndex")
            {
                RelativeSource = new RelativeSource(RelativeSourceMode.Self),
            }
        );
        binding.Bindings.Add(new Binding(nameof(RowView.DirtyState)));
        binding.Bindings.Add(
            new Binding(nameof(DataGridCell.IsSelected))
            {
                RelativeSource = new RelativeSource(RelativeSourceMode.Self),
            }
        );
        cellStyle.Triggers.Add(
            new DataTrigger
            {
                Binding = binding,
                Value = true,
                Setters = { new Setter(Control.BackgroundProperty, DirtyCellBrush) },
            }
        );
    }

    /// <summary>保存清脏后刷新可见容器的绑定；背景由数据触发器重新查询，不在容器上保留本地值。</summary>
    private static void RefreshDirtyCellBackgrounds(SheetState state)
    {
        state.MainGrid.Items.Refresh();
        state.FrozenGrid?.Items.Refresh();
    }

    private sealed class DirtyCellStateConverter : IMultiValueConverter
    {
        public object Convert(
            object[] values,
            Type targetType,
            object parameter,
            CultureInfo culture
        )
        {
            return values.Length >= 4
                && values[0] is RowView view
                && values[1] is int col
                && col >= 0
                && values[3] is false
                && view.IsColumnDirty(col);
        }

        public object[] ConvertBack(
            object value,
            Type[] targetTypes,
            object parameter,
            CultureInfo culture
        ) => throw new NotSupportedException();
    }

    // ── 冻结窗格 ──────────────────────────────────────────────────────────

    private void OnFreezeColumnClick(object sender, RoutedEventArgs e)
    {
        if (CurrentSheetState is not { } state)
            return;
        var grid = state.MainGrid;
        var colIndex = GetCurrentColumnIndex(grid);
        if (colIndex < 0)
        {
            StatusText.Text = "请先选中一列再冻结";
            return;
        }
        // 冻结到当前列左侧所有列（含当前列）
        var n = colIndex + 1;
        grid.FrozenColumnCount = n;
        state.FrozenColumns = n;
        if (state.FrozenGrid is not null)
            state.FrozenGrid.FrozenColumnCount = n;
        // #P9-3：一条独立贯穿 Border 画分界线（跨冻结行 grid + 主 grid），不再在两个 grid 各自列上画边框。
        ApplyFreezeColumnDivider(state, n);
        SaveFreeze(state);
        StatusText.Text = $"已冻结前 {n} 列";
    }

    // #P9-3：分界竖线颜色（亮灰），供独立贯穿 Border 使用。
    private static readonly Brush FreezeDividerBrush = ThemeBrushes.FreezeDivider;

    /// <summary>
    /// #P9-3：冻结列分界竖线——彻底改用【一条独立 Border，跨 panel 两行（冻结行 grid + 主 grid）贯穿绘制】，
    /// 取代 P7/P8 的"在两个 DataGrid 各自的列 CellStyle/HeaderStyle 里画右边框、再指望它们自然对齐"方案。
    /// 旧方案根因：列头分界线画在【冻结行 grid】的列上，数据区分界线画在【主 grid】的列上——两个 grid 是
    /// 不同控件，各自的冻结列实际宽度/行号头宽在布局时刻可能不一致（列宽同步是异步的 ActualWidth 事件驱动），
    /// 于是上下两段线 X 坐标错位、交界断层（P7/P8/本轮截图三次证实）。
    /// 现在只画一条 Border，X = 行号头宽 + 前 N 个冻结列实际宽之和，RowSpan 跨两行，物理上就是一条线，
    /// 不存在跨 grid 对齐问题。X 随列宽变化在 LayoutUpdated 里重算（冻结列被 FrozenColumnCount 钉住不随横滚移动）。
    /// n&lt;=0 或 n&gt;=列数时移除分界线。
    /// </summary>
    private void ApplyFreezeColumnDivider(SheetState state, int n)
    {
        var panel = state.Panel;
        if (panel is null)
            return;

        // 先移除旧分界线（含事件挂钩）
        if (state.FrozenDivider is { } old)
        {
            panel.Children.Remove(old);
            state.FrozenDivider = null;
        }

        if (n <= 0 || n >= state.MainGrid.Columns.Count)
            return;

        var divider = new Border
        {
            Width = 2,
            Background = FreezeDividerBrush,
            HorizontalAlignment = HorizontalAlignment.Left,
            VerticalAlignment = VerticalAlignment.Stretch,
            IsHitTestVisible = false, // 纯装饰，不拦截鼠标（拖选/编辑不受影响）
            SnapsToDevicePixels = true,
        };
        panel.Children.Add(divider);
        Grid.SetRow(divider, 0);
        Grid.SetRowSpan(divider, panel.RowDefinitions.Count); // 跨冻结行 grid + 主 grid 两行
        Panel.SetZIndex(divider, 100); // 压在两个 grid 之上，保证可见
        state.FrozenDivider = divider;

        // X 位置随布局/列宽变化重算：行号头宽 + 前 N 个冻结列实际宽之和。
        void Reposition()
        {
            if (state.FrozenDivider is not { } d)
                return;
            // 冻结列在冻结行 grid（若有）和主 grid 里宽度经 SyncFrozenColumnWidths 保持一致，取主 grid 为准。
            var grid = state.MainGrid;
            var x = grid.RowHeaderActualWidth;
            var take = Math.Min(n, grid.Columns.Count);
            for (var i = 0; i < take; i++)
            {
                var w = grid.Columns[i].ActualWidth;
                x += w > 0 ? w : grid.Columns[i].Width.DisplayValue;
            }
            // Border 用左对齐 + 左 Margin 定位到 X（减去自身一半宽让线压在列边界上）。
            d.Margin = new Thickness(x - 1, 0, 0, 0);
        }

        // 首次 + 后续布局变化时重算 X（列宽调整、字体等都会触发 LayoutUpdated）。
        panel.LayoutUpdated -= state.DividerLayoutHandler;
        state.DividerLayoutHandler = (_, _) => Reposition();
        panel.LayoutUpdated += state.DividerLayoutHandler;
        Reposition();
    }

    private void OnFreezeRowClick(object sender, RoutedEventArgs e)
    {
        if (CurrentSheetState is not { } state)
            return;
        var rowIndex = GetCurrentRowIndex(state.MainGrid);
        if (rowIndex < 0)
        {
            StatusText.Text = "请先选中一行再冻结到此行";
            return;
        }

        // 冻结 row 0..当前行（含），即前 N 行固定
        var n = rowIndex + 1;
        if (n >= state.Store.RowCount)
        {
            StatusText.Text = "不能冻结全部行";
            return;
        }

        state.FrozenRows = n;
        ApplyFreezeRows(state);
        SaveFreeze(state);
        StatusText.Text = $"已冻结前 {n} 行（冻结区固定表头；筛选作用于下方数据区）";
    }

    /// <summary>
    /// P4 冻结行重做 + #1 冻结与筛选共存：上下两个 DataGrid 共享同一 ColumnStore。
    /// 冻结 grid（顶部 row0）绑 <see cref="RowRangeView"/>(0, N) 且承载列头+浮动筛选行；
    /// 主 grid 绑可筛选的 <see cref="VirtualizingSortableView"/>，加基础谓词 row&gt;=N（只显示数据行区），
    /// 冻结 grid 的筛选路由到主区 View（BasePredicate AND 列筛选）。横向滚 + 列宽双向同步。两区都经 RowView 写回。
    /// </summary>
    private void ApplyFreezeRows(SheetState state)
    {
        var panel = state.Panel;
        if (panel is null)
            return;
        var n = state.FrozenRows;

        if (n <= 0 || n >= state.Store.RowCount)
        {
            RemoveFrozenRows(state);
            return;
        }

        // 建/复用冻结行 grid
        if (state.FrozenGrid is null)
        {
            var fg = BuildFrozenGrid(state);
            panel.Children.Add(fg);
            Grid.SetRow(fg, 0);
            state.FrozenGrid = fg;
            WireFreezeRowSync(state);
        }

        // 冻结 grid = 前 N 行（固定表头，RowRangeView 不筛不排，常驻可见）。
        state.FrozenGrid!.ItemsSource = new RowRangeView(state.Store, 0, n);

        // #1：主区仍绑可筛选的 VirtualizingSortableView，加"只显示第 N 行之后数据行"的基础谓词
        // （row>=n），与列头筛选 AND 组合——冻结与筛选共存。筛选框显示在冻结 grid 的浮动筛选行里
        // （主 grid 冻结时隐藏列头/筛选行，避免与冻结 grid 顶部列头重复）；冻结 grid 的筛选路由到主区 View。
        state.MainGrid.ItemsSource = state.View;
        DataGridExtensions.DataGridFilter.SetIsAutoFilterEnabled(state.MainGrid, false);
        if (state.Filter is { } filter)
        {
            filter.BasePredicate = row => row >= n;
            // 冻结 grid 的筛选行驱动主区筛选：其 DataContext 指向同一 adapter（filter 主区 View）。
            state.FrozenGrid.DataContext = filter;
            DataGridExtensions.DataGridFilter.SetIsAutoFilterEnabled(state.FrozenGrid, true);
            filter.Reapply(GetFilteredColumns(state.FrozenGrid));
        }
        else
        {
            state.View.ApplyFilter(row => row >= n);
        }

        // 主 grid 隐藏列头（冻结 grid 顶部已显示列头+筛选行，避免重复）
        state.MainGrid.HeadersVisibility = DataGridHeadersVisibility.Row;
        SyncFrozenColumnWidths(state, mainToFrozen: true);

        // #P9-3：冻结行 grid 建好后，冻结列分界线需要重建，让贯穿 Border 跨新增的冻结行 grid + 主 grid
        // 两行（此前若只冻结了列，分界线只跨主 grid 一行；现在两行都要覆盖）。
        if (state.FrozenColumns > 0)
            ApplyFreezeColumnDivider(state, state.FrozenColumns);
    }

    /// <summary>取一个 DataGrid 当前带激活筛选值的列（供 ColumnStoreFilterAdapter.Reapply）。</summary>
    private static IReadOnlyCollection<DataGridColumn> GetFilteredColumns(DataGrid grid) =>
        grid.Columns.Where(c => !string.IsNullOrEmpty(c.GetFilter()?.ToString())).ToList();

    /// <summary>拆冻结行：移除冻结 grid，主 grid 恢复全表 VirtualizingSortableView（清基础谓词，筛选/排序恢复）。</summary>
    private void RemoveFrozenRows(SheetState state)
    {
        if (state.Panel is { } panel && state.FrozenGrid is { } fg)
        {
            panel.Children.Remove(fg);
        }
        state.FrozenGrid = null;
        state.FrozenScroll = null;
        state.MainScroll = null;
        state.FrozenRows = 0;
        state.MainGrid.ItemsSource = state.View;
        state.MainGrid.HeadersVisibility = DataGridHeadersVisibility.All;
        // #1：清掉"row>=n"基础谓词，恢复全表筛选。
        if (state.Filter is { } filter)
        {
            filter.BasePredicate = null;
            filter.Reapply(GetFilteredColumns(state.MainGrid));
        }
        else
        {
            state.View.ClearFilter();
        }
        DataGridExtensions.DataGridFilter.SetIsAutoFilterEnabled(state.MainGrid, true);

        // #P9-3：冻结行 grid 已移除，若仍冻结着列，分界线需重建为只跨主 grid 一行（否则贯穿 Border 会
        // 悬在已折叠的 row0 空槽里）。若列也没冻结，ApplyFreezeColumnDivider(state,0) 会移除分界线。
        ApplyFreezeColumnDivider(state, state.FrozenColumns);
    }

    /// <summary>
    /// 构造冻结行 DataGrid：#8 视觉与主 grid 完全一致（同背景/字体/行高，无特殊装饰），
    /// 只靠底部一条加粗分割线与主区分界（在 ApplyFreezeRows 后由 grid 的 BorderThickness 体现）。
    /// 关纵向滚、隐藏横向滚（由主 grid 驱动），可编辑；显示列头（主 grid 冻结时隐藏列头）。
    /// </summary>
    private DataGrid BuildFrozenGrid(SheetState state)
    {
        var grid = new DataGrid
        {
            AutoGenerateColumns = false,
            CanUserAddRows = false,
            CanUserDeleteRows = false,
            CanUserSortColumns = false,
            CanUserReorderColumns = false,
            RowHeight = double.NaN,
            EnableRowVirtualization = false, // 仅 N 行（典型 4），关虚拟化保证行号头稳定
            SelectionUnit = DataGridSelectionUnit.Cell,
            HeadersVisibility = DataGridHeadersVisibility.All,
            GridLinesVisibility = DataGridGridLinesVisibility.All,
            HorizontalGridLinesBrush = GridLineBrush,
            VerticalGridLinesBrush = GridLineBrush,
            // #8：与主区分界处一条加粗亮线（底 3px 亮灰），其余边框与主 grid 一致（1px 暗灰）。
            BorderThickness = new Thickness(1, 1, 1, 3),
            HorizontalScrollBarVisibility = ScrollBarVisibility.Hidden,
            VerticalScrollBarVisibility = ScrollBarVisibility.Disabled,
            RowHeaderWidth = 50,
        };
        // #P8-1：冻结 grid 也用同一列头样式，保证冻结态下 Excel 字母坐标白色粗体可见。
        grid.ColumnHeaderStyle = BuildColumnHeaderStyle();
        VirtualizingPanel.SetScrollUnit(grid, ScrollUnit.Pixel);

        // #8：分界线——冻结 grid 底边框用加粗亮灰（与冻结列分界线同色 120,120,120），其余边框暗灰。
        // 用 BorderBrush 单一色 + 底部加粗厚度即可呈现"一条分割线"效果，且四周细边与主 grid 融为一体。
        grid.BorderBrush = new SolidColorBrush(Color.FromRgb(120, 120, 120));

        // 行号头：与主 grid 一致（白字、居中、加粗），显示绝对 Excel 行号
        var rowHeaderTemplate = new DataTemplate();
        var factory = new FrameworkElementFactory(typeof(TextBlock));
        factory.SetBinding(
            TextBlock.TextProperty,
            new Binding("Header")
            {
                RelativeSource = new RelativeSource(
                    RelativeSourceMode.FindAncestor,
                    typeof(DataGridRow),
                    1
                ),
            }
        );
        factory.SetValue(TextBlock.ForegroundProperty, ThemeBrushes.TextForeground);
        factory.SetValue(TextBlock.FontWeightProperty, FontWeights.Bold);
        factory.SetValue(FrameworkElement.HorizontalAlignmentProperty, HorizontalAlignment.Center);
        factory.SetValue(FrameworkElement.VerticalAlignmentProperty, VerticalAlignment.Center);
        factory.SetValue(TextBlock.MarginProperty, new Thickness(6, 0, 6, 0));
        rowHeaderTemplate.VisualTree = factory;
        grid.RowHeaderTemplate = rowHeaderTemplate;

        // #8：行头样式与主 grid 完全一致（同背景 GridLineBrush、白字、居中）——去掉之前的差异化。
        var rowHeaderStyle = new Style(typeof(DataGridRowHeader));
        rowHeaderStyle.Setters.Add(
            new Setter(Control.ForegroundProperty, ThemeBrushes.TextForeground)
        );
        rowHeaderStyle.Setters.Add(new Setter(Control.BackgroundProperty, GridLineBrush));
        rowHeaderStyle.Setters.Add(new Setter(Control.BorderBrushProperty, GridLineBrush));
        rowHeaderStyle.Setters.Add(new Setter(Control.BorderThicknessProperty, new Thickness(0.5)));
        rowHeaderStyle.Setters.Add(
            new Setter(Control.HorizontalContentAlignmentProperty, HorizontalAlignment.Center)
        );
        grid.RowHeaderStyle = rowHeaderStyle;

        // #8：行样式与主 grid 一致（同边框、白字，无特殊深色背景）。
        var rowStyle = new Style(typeof(DataGridRow));
        rowStyle.Setters.Add(new Setter(Control.BorderBrushProperty, GridLineBrush));
        rowStyle.Setters.Add(new Setter(Control.BorderThicknessProperty, new Thickness(0.5)));
        rowStyle.Setters.Add(new Setter(Control.ForegroundProperty, ThemeBrushes.TextForeground));
        grid.RowStyle = rowStyle;

        // 单元格样式与主 grid 一致（同边框），保证行高/字体/网格线完全统一。
        var cellStyle = new Style(typeof(DataGridCell));
        cellStyle.Setters.Add(new Setter(Control.BorderBrushProperty, GridLineBrush));
        cellStyle.Setters.Add(new Setter(Control.BorderThicknessProperty, new Thickness(0.5)));
        AddDirtyBackgroundTrigger(cellStyle);
        // P13-2：同主 grid，不再限高，避免悬空单元格残留多余横线。
        grid.CellStyle = cellStyle;

        // #1：冻结 grid 顶部承载列头 + DGX 浮动筛选行（主 grid 冻结时隐藏列头）。必须在加列前开启
        // 自动筛选（DGX 靠 Columns.CollectionChanged 给新列套筛选头模板，加列后再开启不回溯——P5 踩坑）。
        // #P9-2：先注入 DGX 筛选框深色样式资源（与主 grid 同一份），保证冻结 grid 的筛选框也深底白字
        // （此前冻结 grid 筛选框白底 = SetTemplate 路径在冻结 grid 上未生效；grid 级 Resources 覆盖稳定）。
        ApplyDarkFilterResources(grid);
        DataGridExtensions.DataGridFilter.SetIsAutoFilterEnabled(grid, true);
        // 列：与主 grid 同结构，带筛选框（withFilterBox=true）。编辑经 RowView 写回；筛选路由到主区 View
        // （在 ApplyFreezeRows 里把本 grid 的 DataContext 指向 state.Filter，带 BasePredicate=row>=n）。
        BuildDataColumns(grid, state.Store, withFilterBox: true);
        // #4：行号用绝对 store 行号 +1（冻结区 RowRangeView(0,n) → 1..n），与主区连续对齐。
        grid.LoadingRow += (_, args) =>
            args.Row.Header = RowHeaderNumber(args.Row.Item, args.Row.GetIndex());

        // #5：用户在冻结 grid 里调列宽 → 同步到主 grid（冻结时列头显示在冻结 grid，用户主要在这里拖列宽）。
        foreach (var col in grid.Columns)
        {
            System
                .ComponentModel.DependencyPropertyDescriptor.FromProperty(
                    DataGridColumn.ActualWidthProperty,
                    typeof(DataGridColumn)
                )
                .AddValueChanged(
                    col,
                    (_, _) =>
                    {
                        if (!_syncingColumnWidths)
                            SyncFrozenColumnWidths(state, mainToFrozen: false);
                    }
                );
        }

        // 编辑提交 → 写回 ColumnStore + 撤销栈（与主 grid 同一套逻辑）
        grid.CellEditEnding += (_, args) =>
        {
            if (
                args.EditAction != DataGridEditAction.Commit
                || args.Column is not DataGridBoundColumn
                || args.Row.Item is not RowView view
            )
                return;

            var colIndex = args.Column.DisplayIndex;
            var oldValue = view[colIndex];
            var newValue = (args.EditingElement as TextBox)?.Text ?? string.Empty;
            if (oldValue == newValue)
                return;
            view[colIndex] = newValue; // RowView → ColumnStore.SetCell（真实行号，标脏）
            state.UndoStack.Push(
                new CellBatchAction([
                    new CellEditRecord(view.RowIndex, colIndex, oldValue, newValue),
                ])
            );
            state.RedoStack.Clear();
            MarkEditedFileDirty(state);

            // P13：修复编辑态残留的 MaxHeight，强制重新测量行高
            _ = grid.Dispatcher.BeginInvoke(
                System.Windows.Threading.DispatcherPriority.Loaded,
                new Action(() =>
                {
                    args.Row.InvalidateMeasure();
                })
            );
        };

        return grid;
    }

    /// <summary>横向滚动同步（主 grid ↔ 冻结 grid 双向）：只转发横向偏移，不在滚动里同步列宽（#3：
    /// 编辑超长文本拖选会触发滚动，若此时同步 ActualWidth 会把编辑态的瞬时宽度写进列宽导致分界线偏移）。
    /// #P10：必须双向——冻结 grid 承载列头/筛选行，用户在冻结 grid 里点表头/筛选框或 DataGrid 自动
    /// BringIntoView 会让冻结 grid 独立横滚；旧的单向（主→冻结）不回传，导致冻结 grid 横滚偏移后
    /// 主区所有未冻结列相对冻结区整体水平错开一个恒定距离（=两 grid 横滚偏移差）。</summary>
    private void WireFreezeRowSync(SheetState state)
    {
        state.MainGrid.AddHandler(
            ScrollViewer.ScrollChangedEvent,
            new ScrollChangedEventHandler(
                (_, e) =>
                {
                    if (state.FrozenGrid is not { } fg)
                        return;
                    if (_syncingScroll)
                        return;
                    // 只在横向偏移真正变化时转发；不做列宽同步（列宽同步走 ActualWidth 变更事件，见 #3/#5）。
                    if (Math.Abs(e.HorizontalChange) > 0.01)
                    {
                        state.FrozenScroll ??= FindScrollViewer(fg);
                        if (state.FrozenScroll is { } fs)
                        {
                            _syncingScroll = true;
                            try
                            {
                                fs.ScrollToHorizontalOffset(e.HorizontalOffset);
                            }
                            finally
                            {
                                _syncingScroll = false;
                            }
                        }
                    }
                }
            )
        );

        // #P10：反向同步——冻结 grid 独立横滚（点表头/筛选框/自动 BringIntoView）时回传到主 grid，
        // 保证两 grid 未冻结列横向偏移始终一致（否则出现恒定水平错位，见方法注释）。
        state.FrozenGrid?.AddHandler(
            ScrollViewer.ScrollChangedEvent,
            new ScrollChangedEventHandler(
                (_, e) =>
                {
                    if (_syncingScroll)
                        return;
                    if (Math.Abs(e.HorizontalChange) > 0.01)
                    {
                        state.MainScroll ??= FindScrollViewer(state.MainGrid);
                        if (state.MainScroll is { } ms)
                        {
                            _syncingScroll = true;
                            try
                            {
                                ms.ScrollToHorizontalOffset(e.HorizontalOffset);
                            }
                            finally
                            {
                                _syncingScroll = false;
                            }
                        }
                    }
                }
            )
        );

        // #5：用户在主 grid 里调列宽 → 同步到冻结 grid。
        foreach (var col in state.MainGrid.Columns)
        {
            System
                .ComponentModel.DependencyPropertyDescriptor.FromProperty(
                    DataGridColumn.ActualWidthProperty,
                    typeof(DataGridColumn)
                )
                .AddValueChanged(
                    col,
                    (_, _) =>
                    {
                        if (!_syncingColumnWidths)
                            SyncFrozenColumnWidths(state, mainToFrozen: true);
                    }
                );
        }
    }

    // #3/#5：列宽同步的重入保护——同步时设 true，避免"设 A 宽→触发 A 的 ActualWidth 变更→又同步"死循环。
    private bool _syncingColumnWidths;

    // #P10：横滚双向同步的重入保护——一侧滚动写另一侧偏移会再触发对方 ScrollChanged，设 true 阻断回环。
    private bool _syncingScroll;

    /// <summary>
    /// #5：列宽双向同步。<paramref name="mainToFrozen"/>=true 时主→冻结，false 时冻结→主。
    /// 用 <see cref="_syncingColumnWidths"/> 防重入；只在宽度确有差异时写，避免抖动。
    /// </summary>
    private void SyncFrozenColumnWidths(SheetState state, bool mainToFrozen)
    {
        var main = state.MainGrid;
        if (state.FrozenGrid is not { } fg)
            return;
        if (_syncingColumnWidths)
            return;
        _syncingColumnWidths = true;
        try
        {
            var (src, dst) = mainToFrozen ? (main, fg) : (fg, main);
            for (var i = 0; i < src.Columns.Count && i < dst.Columns.Count; i++)
            {
                var w = src.Columns[i].ActualWidth;
                if (w > 0 && Math.Abs(dst.Columns[i].ActualWidth - w) > 0.5)
                {
                    dst.Columns[i].Width = new DataGridLength(w);
                }
            }
            if (fg.FrozenColumnCount != main.FrozenColumnCount)
                fg.FrozenColumnCount = main.FrozenColumnCount;
        }
        finally
        {
            _syncingColumnWidths = false;
        }
    }

    /// <summary>在 DataGrid 可视树里找内部 ScrollViewer（横滚同步用，结果缓存到 state.FrozenScroll）。</summary>
    private static ScrollViewer? FindScrollViewer(DependencyObject d)
    {
        if (d is ScrollViewer sv)
            return sv;
        for (var i = 0; i < VisualTreeHelper.GetChildrenCount(d); i++)
        {
            var found = FindScrollViewer(VisualTreeHelper.GetChild(d, i));
            if (found is not null)
                return found;
        }
        return null;
    }

    /// <summary>沿可视树向上找指定类型的祖先（DataGridCell/DataGridRow 等）。</summary>
    private static T? FindVisualAncestor<T>(DependencyObject d)
        where T : DependencyObject
    {
        var current = d;
        while (current is not null)
        {
            if (current is T target)
                return target;
            current = VisualTreeHelper.GetParent(current);
        }
        return null;
    }

    private void OnUnfreezeClick(object sender, RoutedEventArgs e)
    {
        if (CurrentSheetState is not { } state)
            return;
        state.MainGrid.FrozenColumnCount = 0;
        state.FrozenColumns = 0;
        ApplyFreezeColumnDivider(state, 0);
        RemoveFrozenRows(state); // 拆冻结行 grid + 主 grid 恢复 VirtualizingSortableView
        if (state.FilePath is not null)
            FreezeConfig.ClearFreeze(Path.GetFileName(state.FilePath), state.SheetName);
        StatusText.Text = "已取消冻结";
    }

    private static void SaveFreeze(SheetState state)
    {
        if (state.FilePath is null)
            return;
        FreezeConfig.SetFreeze(
            Path.GetFileName(state.FilePath),
            state.SheetName,
            state.FrozenColumns,
            state.FrozenRows
        );
    }

    // ── 选区高亮（独立于聚光灯） ────────────────────────────────────────
    // 只作用于可见容器，改 Background；不依赖 grid.SelectedCells，不受 SpotlightToggle 影响。
    // 任何 SelectionKind 都触发，整行/整列/矩形范围选中时永远可见。

    private DataGrid? _selectionGrid;

    /// <summary>从 _selectionKind + 范围给可见容器设 Background。每次选区变化时调用。</summary>
    private void ApplySelectionHighlight()
    {
        var grid = _selectionGrid ?? CurrentMainGrid;
        if (grid is null || _selectionKind == SelectionKind.None)
        {
            ClearSelectionHighlight();
            return;
        }

        ClearSelectionHighlight();
        // 选区变化时清除复制态虚线边框
        if (_hasCopiedSelection)
        {
            _hasCopiedSelection = false;
            ClearMarqueeBorder();
        }

        // 单格选择由聚光灯负责扩展行列；选区高亮不参与，避免同色叠加
        if (_selectionKind == SelectionKind.SingleCell)
            return;

        // 当前格所在位置（选区高亮跳过它，让 DataGrid 原生焦点边框可见）
        var currentRow = -1;
        var currentCol = -1;
        if (grid.CurrentCell.Item is RowView curRv && grid.CurrentCell.Column is { } curCol)
        {
            currentRow = grid.Items.IndexOf(curRv);
            currentCol = curCol.DisplayIndex;
        }

        var (r1, r2) = (_selRow1 <= _selRow2) ? (_selRow1, _selRow2) : (_selRow2, _selRow1);
        var (c1, c2) = (_selCol1 <= _selCol2) ? (_selCol1, _selCol2) : (_selCol2, _selCol1);

        // 只遍历可见行范围（虚拟化视口），不遍历全表 6.5万行
        var (visStart, visEnd) = GetVisibleRowRange(grid);
        for (var i = visStart; i <= visEnd; i++)
        {
            var rowMatch = _selectionKind switch
            {
                SelectionKind.EntireColumn => true,
                SelectionKind.EntireRow => i >= r1 && i <= r2,
                SelectionKind.Range => i >= r1 && i <= r2,
                SelectionKind.SingleCell => i == _selRow1,
                _ => false,
            };
            if (!rowMatch)
                continue;

            if (grid.ItemContainerGenerator.ContainerFromIndex(i) is not DataGridRow rowContainer)
                continue;

            foreach (var col in grid.Columns)
            {
                var colIdx = col.DisplayIndex;
                var colMatch = _selectionKind switch
                {
                    SelectionKind.EntireRow => true,
                    SelectionKind.EntireColumn => colIdx >= c1 && colIdx <= c2,
                    SelectionKind.Range => colIdx >= c1 && colIdx <= c2,
                    SelectionKind.SingleCell => colIdx == _selCol1,
                    _ => false,
                };
                if (!colMatch)
                    continue;

                // 单格选择时跳过当前格让原生焦点边框可见；整行/整列/范围选择时当前格也高亮
                if (
                    _selectionKind == SelectionKind.SingleCell
                    && i == currentRow
                    && colIdx == currentCol
                )
                    continue;

                if (
                    col.GetCellContent(rowContainer)?.Parent is DataGridCell cell
                    && cell.Background != DirtyCellBrush
                )
                {
                    cell.Background = SelectionBackgroundBrush;
                }
            }
        }

        // 冻结行 grid：只在整列/范围选择时同步列高亮，不同步行高亮（行索引不对应）
        if (
            CurrentSheetState?.FrozenGrid is { } frozenGrid
            && _selectionKind is SelectionKind.EntireColumn or SelectionKind.Range
        )
        {
            for (var i = 0; i < frozenGrid.Items.Count; i++)
            {
                if (frozenGrid.ItemContainerGenerator.ContainerFromIndex(i) is not DataGridRow fRow)
                    continue;
                foreach (var col in frozenGrid.Columns)
                {
                    var colIdx = col.DisplayIndex;
                    if (colIdx < c1 || colIdx > c2)
                        continue;
                    if (
                        col.GetCellContent(fRow)?.Parent is DataGridCell fCell
                        && fCell.Background != DirtyCellBrush
                    )
                    {
                        fCell.Background = SelectionBackgroundBrush;
                    }
                }
            }
        }
    }

    private void ClearSelectionHighlight()
    {
        var grid = _selectionGrid ?? CurrentMainGrid;
        if (grid is null)
            return;
        ClearSelectionHighlightInGrid(grid);
        if (CurrentSheetState?.FrozenGrid is { } frozenGrid)
            ClearSelectionHighlightInGrid(frozenGrid);
    }

    private static void ClearSelectionHighlightInGrid(DataGrid grid)
    {
        // 只遍历可见行范围（虚拟化视口），不遍历全表
        var (vs, ve) = GetVisibleRowRange(grid);
        for (var i = vs; i <= ve; i++)
        {
            if (grid.ItemContainerGenerator.ContainerFromIndex(i) is not DataGridRow rowContainer)
                continue;
            foreach (var col in grid.Columns)
            {
                if (col.GetCellContent(rowContainer)?.Parent is not DataGridCell cell)
                    continue;
                if (cell.Background == SelectionBackgroundBrush)
                    cell.ClearValue(DataGridCell.BackgroundProperty);
            }
        }
    }

    /// <summary>计算 grid 可见行范围（视口），虚拟化下只覆盖已生成容器所在行。</summary>
    /// <summary>渲染复制态虚线边框(marquee selection)。只作用于可见容器。</summary>
    private void ApplyMarqueeBorder()
    {
        try
        {
            var grid = _selectionGrid ?? CurrentMainGrid;
            if (grid is null)
            {
                return;
            }
            var (r1, r2) =
                (_copiedR1 <= _copiedR2) ? (_copiedR1, _copiedR2) : (_copiedR2, _copiedR1);
            var (c1, c2) =
                (_copiedC1 <= _copiedC2) ? (_copiedC1, _copiedC2) : (_copiedC2, _copiedC1);
            var (vs, ve) = GetVisibleRowRange(grid);
            var applied = 0;

            // 多选（grid.SelectedCells > 1）时从 SelectedCells 渲染 marquee，不用元状态
            if (
                _copiedKind is SelectionKind.SingleCell or SelectionKind.Range
                && grid.SelectedCells.Count > 1
            )
            {
                foreach (var info in grid.SelectedCells)
                {
                    if (info.Item is not RowView rv || info.Column is null)
                        continue;
                    var viewIdx = grid.Items.IndexOf(rv);
                    if (viewIdx < vs || viewIdx > ve)
                        continue;
                    if (
                        grid.ItemContainerGenerator.ContainerFromIndex(viewIdx)
                        is not DataGridRow rowContainer
                    )
                        continue;
                    if (info.Column.GetCellContent(rowContainer)?.Parent is DataGridCell cell)
                    {
                        cell.Foreground = MarqueeForegroundBrush;
                        applied++;
                    }
                }
                return;
            }

            // 整行/整列/单格从元状态渲染
            for (var i = vs; i <= ve; i++)
            {
                var rowMatch = _copiedKind switch
                {
                    SelectionKind.EntireColumn => true,
                    SelectionKind.EntireRow => i >= r1 && i <= r2,
                    SelectionKind.Range => i >= r1 && i <= r2,
                    SelectionKind.SingleCell => i == r1,
                    _ => false,
                };
                if (!rowMatch)
                    continue;
                if (
                    grid.ItemContainerGenerator.ContainerFromIndex(i)
                    is not DataGridRow rowContainer
                )
                    continue;
                foreach (var col in grid.Columns)
                {
                    var colIdx = col.DisplayIndex;
                    var colMatch = _copiedKind switch
                    {
                        SelectionKind.EntireRow => true,
                        SelectionKind.EntireColumn => colIdx >= c1 && colIdx <= c2,
                        SelectionKind.Range => colIdx >= c1 && colIdx <= c2,
                        SelectionKind.SingleCell => colIdx == c1,
                        _ => false,
                    };
                    if (!colMatch)
                        continue;
                    if (col.GetCellContent(rowContainer)?.Parent is DataGridCell cell)
                    {
                        cell.Foreground = MarqueeForegroundBrush;
                        applied++;
                    }
                }
            }
        }
        catch
        { /* marquee render failed, non-fatal */
        }
    }

    private void ClearMarqueeBorder()
    {
        var grid = _selectionGrid ?? CurrentMainGrid;
        if (grid is null)
            return;
        var (vs, ve) = GetVisibleRowRange(grid);
        for (var i = vs; i <= ve; i++)
        {
            if (grid.ItemContainerGenerator.ContainerFromIndex(i) is not DataGridRow rowContainer)
                continue;
            foreach (var col in grid.Columns)
            {
                if (col.GetCellContent(rowContainer)?.Parent is not DataGridCell cell)
                    continue;
                if (cell.Foreground == MarqueeForegroundBrush)
                {
                    cell.ClearValue(DataGridCell.ForegroundProperty);
                }
            }
        }
    }

    private static (int Start, int End) GetVisibleRowRange(DataGrid grid)
    {
        if (grid.Items.Count is 0)
            return (0, -1);
        var start = 0;
        var end = grid.Items.Count - 1;
        if (FindScrollViewer(grid) is { } sv)
        {
            var rowH = grid.RowHeight is double.NaN or <= 0 ? 20.0 : grid.RowHeight;
            start = Math.Max(0, (int)(sv.VerticalOffset / rowH));
            end = Math.Min(end, start + (int)(sv.ViewportHeight / rowH) + 5);
        }
        return (start, end);
    }

    // ── 聚光灯 ────────────────────────────────────────────────────────────

    private DataGrid? _spotlightGrid;

    private void OnSpotlightToggleChecked(object sender, RoutedEventArgs e)
    {
        ApplySpotlightToCurrentGrid();
    }

    private void OnSpotlightToggleUnchecked(object sender, RoutedEventArgs e)
    {
        ClearSpotlight();
        _spotlightGrid = null;
    }

    /// <summary>
    /// 切到当前选中 sheet 的 DataGrid，挂事件，立即高亮。
    /// </summary>
    private void ApplySpotlightToCurrentGrid()
    {
        if (_spotlightGrid is not null)
        {
            _spotlightGrid.SelectedCellsChanged -= OnSpotlightSelectionChanged;
            _spotlightGrid.RemoveHandler(
                ScrollViewer.ScrollChangedEvent,
                (ScrollChangedEventHandler)OnSpotlightScrollChanged
            );
        }
        ClearSpotlight();

        _spotlightGrid = CurrentMainGrid;
        if (_spotlightGrid is not null)
        {
            _spotlightGrid.SelectedCellsChanged += OnSpotlightSelectionChanged;
            _spotlightGrid.AddHandler(
                ScrollViewer.ScrollChangedEvent,
                (ScrollChangedEventHandler)OnSpotlightScrollChanged
            );
            ApplySpotlight();
        }
    }

    private void OnSpotlightScrollChanged(object sender, ScrollChangedEventArgs e)
    {
        ApplySpotlight();
    }

    private void OnSpotlightSelectionChanged(object sender, SelectedCellsChangedEventArgs e)
    {
        ApplySpotlight();
    }

    private void ApplySpotlight()
    {
        if (_spotlightGrid is null || SpotlightToggle.IsChecked is not true)
            return;
        // 聚光灯只在单元格级选择时触发；整行/整列/矩形范围不参与聚光灯可视化
        if (_selectionKind != SelectionKind.SingleCell)
            return;
        ClearSpotlight();

        // 从元状态取当前格行列（不再依赖 grid.SelectedCells，彻底解耦）
        var selectedRows = new HashSet<int> { _selRow1 };
        var selectedColumns = new HashSet<int> { _selCol1 };

        HighlightSpotlight(selectedRows, selectedColumns);
    }

    /// <summary>
    /// 高亮选中行 + 选中列（只处理可见行，虚拟化安全）。
    /// 冻结行模式下同时处理冻结行 grid 的列高亮。
    /// </summary>
    private void HighlightSpotlight(
        IReadOnlySet<int> selectedRows,
        IReadOnlySet<int> selectedColumns
    )
    {
        if (_spotlightGrid is null)
            return;

        // 主 grid 高亮
        HighlightSpotlightInGrid(_spotlightGrid, selectedRows, selectedColumns);

        // 冻结行 grid 同步列高亮（行高亮不需要，冻结行不参与选中）
        if (CurrentSheetState?.FrozenGrid is { } frozenGrid)
            HighlightSpotlightInGrid(frozenGrid, new HashSet<int>(), selectedColumns);
    }

    private static void HighlightSpotlightInGrid(
        DataGrid grid,
        IReadOnlySet<int> selectedRows,
        IReadOnlySet<int> selectedColumns
    )
    {
        if (selectedRows.Count is 0 || selectedColumns.Count is 0)
            return;

        var (visStart, visEnd) = GetVisibleRowRange(grid);
        for (var i = visStart; i <= visEnd; i++)
        {
            if (grid.ItemContainerGenerator.ContainerFromIndex(i) is not DataGridRow rowContainer)
                continue;

            foreach (var col in grid.Columns)
            {
                if (col.GetCellContent(rowContainer)?.Parent is not DataGridCell cell)
                    continue;

                var isSelRow = selectedRows.Contains(i);
                var isSelCol = selectedColumns.Contains(col.DisplayIndex);

                // 选中行/列的非选中格：半透明背景色（去掉边框效果，避免干扰编辑）
                if ((isSelRow || isSelCol) && cell.Background != DirtyCellBrush)
                    cell.Background = SpotlightRowColBrush;
            }
        }
    }

    private void ClearSpotlight()
    {
        if (_spotlightGrid is null)
            return;
        ClearSpotlightInGrid(_spotlightGrid);

        // 冻结行 grid 也清除
        if (CurrentSheetState?.FrozenGrid is { } frozenGrid)
            ClearSpotlightInGrid(frozenGrid);
    }

    private static void ClearSpotlightInGrid(DataGrid grid)
    {
        var (vs, ve) = GetVisibleRowRange(grid);
        for (var i = vs; i <= ve; i++)
        {
            if (grid.ItemContainerGenerator.ContainerFromIndex(i) is not DataGridRow rowContainer)
                continue;
            foreach (var col in grid.Columns)
            {
                if (col.GetCellContent(rowContainer)?.Parent is not DataGridCell cell)
                    continue;
                if (cell.Background == SpotlightRowColBrush)
                    cell.ClearValue(DataGridCell.BackgroundProperty);
            }
        }
    }

    // ── 查看完整值 ──────────────────────────────────────────────────────

    private void OnViewFullValueClick(object sender, RoutedEventArgs e)
    {
        if (CurrentSheetState is not { } state)
            return;
        var grid = state.MainGrid;
        // P3.2 后 grid 行项是 RowView（不再是 DataRowView）——旧的 DataRowView 判断恒失败使本功能失效，此处修正。
        if (grid.CurrentCell.Column is null || grid.CurrentCell.Item is not RowView view)
            return;
        var colIndex = grid.CurrentCell.Column.DisplayIndex;
        var value = view[colIndex] ?? string.Empty;
        // 列头现为纯列名字符串（BuildDataColumns 设 Header=columnName）。
        var header = grid.CurrentCell.Column.Header?.ToString() ?? "?";
        var rowIdx = view.RowIndex;
        var structureRevision = state.Store.StructureRevision;
        var win = new Window
        {
            Title = $"完整值（可编辑，关窗写回）— {header} 行 {rowIdx + 1}",
            Width = 600,
            Height = 400,
            Owner = FullValuePresenter is null ? this : null,
            WindowStartupLocation = WindowStartupLocation.CenterOwner,
        };
        var tb = new TextBox
        {
            Text = value,
            IsReadOnly = false, // 可编辑；关窗时若改了写回单元格 + 标脏
            AcceptsReturn = true,
            TextWrapping = TextWrapping.Wrap,
            VerticalScrollBarVisibility = ScrollBarVisibility.Auto,
            HorizontalScrollBarVisibility = ScrollBarVisibility.Auto,
            FontFamily = new FontFamily("Consolas"),
            FontSize = 14,
        };
        win.Content = tb;
        bool CommitFullValue(bool apply)
        {
            if (_windowClosed || !_sheets.Values.Any(s => ReferenceEquals(s, state)) || tb.Text == value)
                return true;
            if (state.Store.StructureRevision != structureRevision)
            {
                win.Title = "工作表结构已改变：请复制内容，或还原原文后关闭";
                return false;
            }
            var current = view[colIndex] ?? string.Empty;
            if (current != value && current != tb.Text)
            {
                win.Title = "单元格已被修改：请复制内容，或还原原文后关闭";
                return false;
            }
            if (apply)
            {
                if (current != tb.Text)
                {
                    view[colIndex] = tb.Text;
                    state.UndoStack.Push(new CellBatchAction([
                        new CellEditRecord(view.RowIndex, colIndex, current, tb.Text),
                    ]));
                    state.RedoStack.Clear();
                    MarkEditedFileDirty(state);
                }
                value = tb.Text;
            }
            return true;
        }
        var edit = new FullValueEdit(state, win, CommitFullValue);
        _fullValueEdits.Add(edit);
        win.Closing += (_, args) => args.Cancel |= !CommitFullValue(false);
        win.Closed += (_, _) =>
        {
            CommitFullValue(true);
            _fullValueEdits.Remove(edit);
        };
        if (FullValuePresenter is { } present)
            present(win);
        else
            win.Show();
    }

    // ── 搜索 ─────────────────────────────────────────────────────────────

    private void OnSearchBoxKeyDown(object sender, KeyEventArgs e)
    {
        if (e.Key == Key.Enter)
        {
            OnSearchClick(sender, e);
            e.Handled = true;
        }
    }

    private async void OnSearchClick(object sender, RoutedEventArgs e)
    {
        var generation = ++_searchGeneration;
        var keyword = SearchBox.Text.Trim();
        if (string.IsNullOrEmpty(keyword))
        {
            SearchResults.ItemsSource = null;
            SearchResults.Visibility = Visibility.Collapsed;
            SearchResultText.Text = "0 条结果";
            return;
        }

        var scope = ((ComboBoxItem)SearchScope.SelectedItem).Content?.ToString();

        // ponytail: 搜索必须在后台线程，不能在 UI 线程遍历 6 万行 DataTable。
        // 且不能把 DataTable 传进 Task.Run——它是 UI 绑定对象。先在 UI 线程拷成快照。
        var targets = new List<(string FileName, string SheetName, string[,] Data)>();
        var searchedSheets = new List<SheetState>();
        void AddTarget(SheetState sheet)
        {
            searchedSheets.Add(sheet);
            targets.Add(BuildSearchSnapshot(sheet));
        }
        switch (scope)
        {
            case "当前 Sheet":
                if (CurrentSheetState is { } cur)
                    AddTarget(cur);
                break;
            case "当前工作簿":
                // 当前工作簿的所有 sheet（不是全部打开文件）
                if (
                    CurrentWorkbookTab is TabItem wb
                    && _workbookSheets.TryGetValue(wb, out var sheetList)
                )
                    foreach (var t in sheetList)
                        if (_sheets.TryGetValue(t, out var s))
                            AddTarget(s);
                break;
            case "所有工作簿":
                foreach (var state in _sheets.Values)
                    AddTarget(state);
                break;
        }

        if (targets.Count == 0)
        {
            SearchResultText.Text = "0 条结果";
            return;
        }

        SearchResultText.Text = "搜索中…";
        var kw = keyword;
        var results = await Task.Run(() =>
        {
            BeforeSearchWork?.Invoke();
            return SearchSnapshots(targets, kw);
        });
        AfterSearchWork?.Invoke();
        if (_windowClosed || generation != _searchGeneration
            || searchedSheets.Any(sheet => !_sheets.Values.Contains(sheet)))
            return;

        SearchResults.ItemsSource = results;
        SearchResults.DisplayMemberPath = nameof(SearchResultItem.Display);
        SearchResults.Visibility = results.Count > 0 ? Visibility.Visible : Visibility.Collapsed;
        SearchResultText.Text = $"{results.Count} 条结果";
        if (results.Count > 0)
            SearchResults.SelectedIndex = 0;
    }

    /// <summary>
    /// 在 UI 线程从 ColumnStore 读出 string[,] 快照，供后台搜索（SearchSnapshots 保持纯 string[,] 逻辑不变）。
    /// </summary>
    private (string, string, string[,]) BuildSearchSnapshot(SheetState state)
    {
        var store = state.Store;
        var rows = store.RowCount;
        var cols = store.ColumnCount;
        var data = new string[rows, cols];
        for (var r = 0; r < rows; r++)
        for (var c = 0; c < cols; c++)
            data[r, c] = store.GetCell(r, c) ?? string.Empty;
        var fileName = state.FilePath is not null ? Path.GetFileName(state.FilePath) : "?";
        return (fileName, state.SheetName, data);
    }

    private static List<SearchResultItem> SearchSnapshots(
        List<(string FileName, string SheetName, string[,] Data)> targets,
        string keyword
    )
    {
        var results = new List<SearchResultItem>();
        foreach (var (fileName, sheetName, data) in targets)
        {
            var rows = data.GetLength(0);
            var cols = data.GetLength(1);
            for (var r = 0; r < rows; r++)
            {
                for (var c = 0; c < cols; c++)
                {
                    var val = data[r, c];
                    if (val.Contains(keyword, StringComparison.OrdinalIgnoreCase))
                    {
                        var colName = GetExcelColumnName(c + 1);
                        results.Add(
                            new SearchResultItem(fileName, sheetName, r + 1, c + 1, val, colName)
                        );
                        if (results.Count >= 500)
                            return results;
                    }
                }
            }
        }

        return results;
    }

    private void OnSearchResultSelected(object sender, SelectionChangedEventArgs e)
    {
        if (SearchResults.SelectedItem is not SearchResultItem item)
            return;
        // 按文件名找对应工作簿 tab（同名足够，路径通常唯一）
        var wbPair = _workbookByPath.FirstOrDefault(kv =>
            Path.GetFileName(kv.Key) == item.FileName
        );
        if (wbPair.Value is not TabItem wbTab)
            return;
        Tabs.SelectedItem = wbTab;
        if (GetSheetTabs(wbTab) is not { } sheetTabs)
            return;
        // 切到对应 sheet
        var sheetTab = sheetTabs
            .Items.OfType<TabItem>()
            .FirstOrDefault(t => t.Header?.ToString() == item.SheetName);
        if (sheetTab is null)
            return;
        sheetTabs.SelectedItem = sheetTab;
        if (!_sheets.TryGetValue(sheetTab, out var state))
            return;
        var grid = state.MainGrid;
        // 滚动到行并选中（item.Row 是 1-based 真实行号；冻结行模式下主 grid 视图索引 = 行号 - FrozenRows - 1）
        var viewIndex = item.Row - 1 - state.FrozenRows;
        if (viewIndex < 0)
            return; // 该行在冻结行区，主 grid 里选不到，跳过
        if (viewIndex < grid.Items.Count)
        {
            grid.Focus();
            grid.ScrollIntoView(grid.Items[viewIndex]);
            grid.SelectedIndex = viewIndex;
        }
    }

    private record SearchResultItem(
        string FileName,
        string SheetName,
        int Row,
        int Col,
        string Value,
        string ColumnName
    )
    {
        public string Display =>
            $"[{SheetName}] {ColumnName}{Row}: {Value[..Math.Min(60, Value.Length)]}…";
    }

    private void UpdateTitle()
    {
        var filePath = CurrentFilePath;
        var isDirty = filePath is not null && _dirtyFiles.Contains(filePath);
        var dirtyMark = isDirty ? " *" : string.Empty;
        Title = filePath is null
            ? "xlsx 轻量编辑器"
            : $"{Path.GetFileName(filePath)}{dirtyMark} - xlsx 轻量编辑器";
    }

    /// <summary>
    /// 标记当前 sheet 所属文件为脏（有未保存改动）。
    /// </summary>
    private void MarkCurrentFileDirty()
    {
        var fp = CurrentFilePath;
        if (fp is not null)
            _dirtyFiles.Add(fp);
        UpdateTitle();
    }

    /// <summary>
    /// tab 切换（工作簿级 + sheet 级，SelectionChanged 冒泡）时更新标题 + 重新应用聚光灯。
    /// </summary>
    private void OnTabsSelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        var selectedState = CurrentSheetState;
        if (_activeSheetState is not null && _activeSheetState != selectedState)
        {
            _activeSheetState.LoadCts?.Cancel();
        }

        _activeSheetState = selectedState;
        UpdateTitle();
        if (SpotlightToggle.IsChecked == true)
            ApplySpotlightToCurrentGrid();

        if (selectedState is not null)
        {
            StatusText.Text = $"已加载全部 {selectedState.TotalRows} 行";
        }
    }

    private async void OnClosing(object sender, System.ComponentModel.CancelEventArgs e)
    {
        if (_isSaving)
        {
            e.Cancel = true;
            return;
        }
        // A live TextBox edit has not raised CellEditEnding or _dirtyFiles yet.
        // Validate every closing grid before the clean/no-prompt decision or load cancellation.
        if (!TryCommitFullValueEdits(_sheets.Values) || !TryCommitClosingEdits(_sheets.Values))
        {
            e.Cancel = true;
            return;
        }

        foreach (var state in _sheets.Values)
        {
            state.LoadCts?.Cancel();
        }

        if (_dirtyFiles.Count == 0)
            return;
        e.Cancel = true; // 取消本次关闭，等用户确认后决定
        var files = string.Join(", ", _dirtyFiles.Select(Path.GetFileName));
        var result = AskToSaveChanges(
            $"以下文件有未保存的更改：\n{files}\n\n是否保存当前文件？",
            "未保存的更改"
        );
        switch (result)
        {
            // Yes: await 真正保存（旧版 async-void 不 await 致竞态/2-close），
            // 成功后再 Close()——await 之后已离开 closing 阶段，安全（触发新 OnClosing，
            // _dirtyFiles 空 → 放行）。不用 e.Cancel=false 是因为原始关闭早已被取消，
            // 只能靠重新 Close() 起一次。
            case MessageBoxResult.Yes:
            {
                var ok = await SaveCurrentFileAsync();
                if (!ok || _dirtyFiles.Count > 0)
                    return; // 保存失败，不关
                Close();
                break;
            }
            // No: 不调 Close()（那是崩溃根因——closing 期间 Close → VerifyNotClosing 抛），
            // 设 e.Cancel=false 让原始关闭走
            case MessageBoxResult.No:
                _dirtyFiles.Clear();
                e.Cancel = false;
                break;
            case MessageBoxResult.Cancel:
            default:
                break; // e.Cancel 保持 true，不关
        }
    }

    private sealed class SheetState(
        string sheetName,
        ColumnStore store,
        Dictionary<(int Row, int Col), string> comments,
        string? filePath,
        int totalRows
    )
    {
        public string SheetName { get; } = sheetName;

        // P3.2: 列式存储 + 虚拟化视图取代 DataTable。整表一次性加载进 Store（无后台逐行灌数据），
        // View 是 DataGrid 的 ItemsSource（按需物化 RowView，不预建整表对象树）。
        // 用 VirtualizingSortableView：支持 ApplyFilter/ClearFilter（列头筛选），不整表复制。
        public ColumnStore Store { get; } = store;
        public VirtualizingSortableView View { get; } = new(store);
        public Dictionary<(int Row, int Col), string> Comments { get; } = comments;
        public string? FilePath { get; set; } = filePath;

        // #1：主 grid 的 DataGridExtensions 筛选适配器（冻结时设 BasePredicate=row>=n 让主区数据行仍可筛）。
        public ColumnStoreFilterAdapter? Filter { get; set; }

        // Store 一次性全量加载，TotalRows == LoadedRows == Store.RowCount（保留字段供状态栏/兼容显示）。
        public int TotalRows { get; set; } = totalRows;
        public int LoadedRows { get; set; } = totalRows;
        public CancellationTokenSource? LoadCts { get; set; }

        // #6：撤销/重做单元 = IUndoableAction，覆盖单格编辑、多格粘贴、增删行、增删列。
        // 单格编辑/粘贴用 CellBatchAction（一批 CellEditRecord），结构操作用 InsertRow/DeleteRows/InsertColumn Action，
        // 一次 Ctrl+Z 整体撤销一次动作。重放逻辑在 MainWindowUndo（IUndoableAction 重载）。
        public Stack<IUndoableAction> UndoStack { get; } = new();
        public Stack<IUndoableAction> RedoStack { get; } = new();

        // ── 冻结窗格（P3.2 后 FrozenRows 双 grid 方案暂时退化，见 status.md；FrozenColumns 仍走原生 FrozenColumnCount）──
        public DataGrid MainGrid { get; set; } = null!;
        public Grid? Panel { get; set; }
        public DataGrid? FrozenGrid { get; set; }
        public ScrollViewer? FrozenScroll { get; set; }
        public ScrollViewer? MainScroll { get; set; }
        public int FrozenRows { get; set; }
        public int FrozenColumns { get; set; }

        // #P9-3：冻结列分界竖线——一条独立的 Border，跨 panel 两行（冻结行 grid + 主 grid）绘制，
        // X 位置 = 行号头宽 + 前 N 个冻结列实际宽之和。用单条贯穿线取代"在两个 grid 各自列上画边框
        // 再指望自然对齐"的旧方案（P7/P8 两轮都因跨 grid 坐标不一致而断层）。
        public Border? FrozenDivider { get; set; }

        // #P9-3：分界线 X 重定位的 LayoutUpdated 处理器（存字段以便重挂时先解绑，避免重复订阅）。
        public EventHandler? DividerLayoutHandler { get; set; }
    }

    /// <summary>
    /// Win32 剪贴板 API 兜底：WPF Clipboard.SetDataObject 在 IME 锁剪贴板时 COMException 10 秒，
    /// 直接调 OpenClipboard/SetClipboardData 绕过 WPF 的 COM 封装层。
    /// </summary>
    internal static class Win32Clipboard
    {
        [System.Runtime.InteropServices.DllImport("user32.dll", SetLastError = true)]
        [return: System.Runtime.InteropServices.MarshalAs(
            System.Runtime.InteropServices.UnmanagedType.Bool
        )]
        private static extern bool OpenClipboard(IntPtr hWndNewOwner);

        [System.Runtime.InteropServices.DllImport("user32.dll", SetLastError = true)]
        [return: System.Runtime.InteropServices.MarshalAs(
            System.Runtime.InteropServices.UnmanagedType.Bool
        )]
        private static extern bool CloseClipboard();

        [System.Runtime.InteropServices.DllImport("user32.dll", SetLastError = true)]
        [return: System.Runtime.InteropServices.MarshalAs(
            System.Runtime.InteropServices.UnmanagedType.Bool
        )]
        private static extern bool EmptyClipboard();

        [System.Runtime.InteropServices.DllImport("user32.dll", SetLastError = true)]
        private static extern IntPtr SetClipboardData(uint uFormat, IntPtr hMem);

        [System.Runtime.InteropServices.DllImport("kernel32.dll", SetLastError = true)]
        private static extern IntPtr GlobalAlloc(uint uFlags, UIntPtr dwBytes);

        [System.Runtime.InteropServices.DllImport("kernel32.dll", SetLastError = true)]
        private static extern IntPtr GlobalLock(IntPtr hMem);

        [System.Runtime.InteropServices.DllImport("kernel32.dll", SetLastError = true)]
        [return: System.Runtime.InteropServices.MarshalAs(
            System.Runtime.InteropServices.UnmanagedType.Bool
        )]
        private static extern bool GlobalUnlock(IntPtr hMem);

        private const uint CF_UNICODETEXT = 13;
        private const uint GMEM_MOVEABLE = 0x0002;

        public static void SetText(string text)
        {
            // 分配全局内存 + 写入 UTF-16 文本
            var bytes = System.Text.Encoding.Unicode.GetBytes(text + "\0");
            var hGlobal = GlobalAlloc(GMEM_MOVEABLE, (UIntPtr)bytes.Length);
            if (hGlobal == IntPtr.Zero)
                throw new System.ComponentModel.Win32Exception();
            try
            {
                var pLock = GlobalLock(hGlobal);
                if (pLock == IntPtr.Zero)
                    throw new System.ComponentModel.Win32Exception();
                try
                {
                    System.Runtime.InteropServices.Marshal.Copy(bytes, 0, pLock, bytes.Length);
                }
                finally
                {
                    GlobalUnlock(hGlobal);
                }
            }
            catch
            {
                System.Runtime.InteropServices.Marshal.FreeHGlobal(hGlobal);
                throw;
            }

            // OpenClipboard → EmptyClipboard → SetClipboardData → CloseClipboard
            // 重试 5 次（飞书等剪贴板监控进程可能短暂占用锁）
            for (var attempt = 0; attempt < 5; attempt++)
            {
                if (!OpenClipboard(IntPtr.Zero))
                {
                    System.Threading.Thread.Sleep(10);
                    continue;
                }
                try
                {
                    EmptyClipboard();
                    var result = SetClipboardData(CF_UNICODETEXT, hGlobal);
                    if (result != IntPtr.Zero)
                    {
                        // 成功：hGlobal 所有权转给系统，不需要 FreeHGlobal
                        return;
                    }
                }
                finally
                {
                    CloseClipboard();
                }
                System.Threading.Thread.Sleep(10);
            }
            // 全部失败：释放内存
            System.Runtime.InteropServices.Marshal.FreeHGlobal(hGlobal);
            throw new System.ComponentModel.Win32Exception(
                "Win32 OpenClipboard/SetClipboardData failed after 3 attempts"
            );
        }
    }
}
