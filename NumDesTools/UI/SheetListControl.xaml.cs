using System.Collections.ObjectModel;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Media;
using Binding = System.Windows.Data.Binding;
using ListBox = System.Windows.Controls.ListBox;
using MenuItem = System.Windows.Controls.MenuItem;
using MessageBox = System.Windows.MessageBox;
using Style = System.Windows.Style;
using UserControl = System.Windows.Controls.UserControl;

namespace NumDesTools.UI
{
    /// <summary>
    /// SheetListControl.xaml 的交互逻辑
    /// </summary>
    // ReSharper disable once RedundantExtendsListEntry
    public partial class SheetListControl : UserControl
    {
        public static Application ExcelApp = AppServices.App;
        public ObservableCollection<SelfComSheetCollect> Sheets { get; } = [];

        public SheetListControl()
        {
            InitializeComponent();
            LogResolvedColors("ctor");
            // ElementHost 树内 DynamicResource 不随 Application.Resources 变更自动重求值，
            // 主题切换时手动重新解析各动态资源（见 ReapplyThemeResources）。
            ThemeService.ModeChanged += () =>
            {
                if (Dispatcher.CheckAccess())
                    ReapplyThemeResources();
                else
                    Dispatcher.Invoke(ReapplyThemeResources);
            };
            var worksheets = ExcelApp
                .ActiveWorkbook.Sheets.Cast<Worksheet>()
                .Select(x => new SelfComSheetCollect
                {
                    Name = x.Name,
                    IsHidden = x.Visible == XlSheetVisibility.xlSheetHidden,
                    DetailInfo = (x.Cells[1, 2] as Range)?.Value2?.ToString(),
                    UsedRangeSize = new Tuple<int, int>(
                        x.UsedRange.Rows.Count,
                        x.UsedRange.Columns.Count
                    ),
                });

            foreach (var worksheet in worksheets)
            {
                Sheets.Add(worksheet);
            }
            ListBoxSheet.ItemsSource = Sheets;
            ListBoxSheet.DisplayMemberPath = "Name";

            SetListBoxItemStyle(ListBoxSheet);
        }

        private void ListBoxSheet_PreviewMouseRightButtonDown(object sender, MouseButtonEventArgs e)
        {
            var source = e.OriginalSource as DependencyObject;
            while (source is { } and not ListBoxItem)
            {
                source = VisualTreeHelper.GetParent(source);
            }

            if (source is not ListBoxItem listBoxItem)
            {
                return;
            }

            listBoxItem.IsSelected = true;

            var contextMenu = new ContextMenu();
            var showItem = new MenuItem { Header = "显示" };
            showItem.Click += (_, _) =>
            {
                foreach (SelfComSheetCollect item in ListBoxSheet.SelectedItems)
                {
                    var sheet = ExcelApp.ActiveWorkbook.Sheets[item.Name];
                    sheet.Visible = XlSheetVisibility.xlSheetVisible;
                    item.IsHidden = false;
                }
            };
            var hideItem = new MenuItem { Header = "隐藏" };
            hideItem.Click += (_, _) =>
            {
                int visibleSheetsCount = 0;
                foreach (Worksheet sheet in ExcelApp.ActiveWorkbook.Sheets)
                {
                    if (sheet.Visible == XlSheetVisibility.xlSheetVisible)
                        visibleSheetsCount++;
                }

                if (ListBoxSheet.SelectedItems.Count >= visibleSheetsCount)
                {
                    MessageBox.Show("无法隐藏全部表格，至少需要显示【1】表格");
                    return;
                }

                foreach (SelfComSheetCollect item in ListBoxSheet.SelectedItems)
                {
                    var sheet = ExcelApp.ActiveWorkbook.Sheets[item.Name];
                    sheet.Visible = XlSheetVisibility.xlSheetHidden;
                    item.IsHidden = true;
                }
            };
            contextMenu.Items.Add(showItem);
            contextMenu.Items.Add(hideItem);

            listBoxItem.ContextMenu = contextMenu;
            listBoxItem.ContextMenu.IsOpen = true;

            e.Handled = true;
        }

        private void ListBoxSheet_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            var listBox = (ListBox)sender;
            if (listBox.SelectedItem != null)
            {
                var selectedSheetName = ((SelfComSheetCollect)listBox.SelectedItem).Name;
                var selectedSheet = ExcelApp.ActiveWorkbook.Sheets[selectedSheetName];
                selectedSheet.Activate();
                // 更新 StatusBar
                UpdateStatusBar((SelfComSheetCollect)listBox.SelectedItem);
            }
            //// 手动清空 SelectedItem，支持重复点击
            //listBox.SelectedItem = null;
        }

        public void SetListBoxItemStyle(ListBox listBox)
        {
            Style itemContainerStyle = new Style(typeof(ListBoxItem));

            DataTrigger trigger = new DataTrigger
            {
                Binding = new Binding("IsHidden"),
                Value = true,
            };

            trigger.Setters.Add(new Setter(FontStyleProperty, FontStyles.Italic));
            // AccentTextFillColorPrimaryBrush跟着系统强调色走，用户强调色偏暗/偏灰时亮色主题下会
            // 跟正文几乎同色（见2026-08调研）。改用手调的双主题固定色，保证两个主题下都有区分度。
            trigger.Setters.Add(new Setter(ForegroundProperty, HiddenSheetForegroundBrush()));

            itemContainerStyle.Triggers.Add(trigger);

            // 添加 ToolTip
            itemContainerStyle.Setters.Add(new Setter(ToolTipProperty, new Binding("DetailInfo")));

            listBox.ItemContainerStyle = itemContainerStyle;
        }

        // 暗色主题偏亮的琥珀色，亮色主题偏深的琥珀色——不跟随系统强调色，保证两个主题下都跟正文黑/白有明显区分
        private static SolidColorBrush HiddenSheetForegroundBrush()
        {
            var isDark =
                Wpf.Ui.Appearance.ApplicationThemeManager.GetAppTheme()
                == Wpf.Ui.Appearance.ApplicationTheme.Dark;
            var hex = isDark ? "#FFC466" : "#A0680D";
            var color = (System.Windows.Media.Color)
                System.Windows.Media.ColorConverter.ConvertFromString(hex);
            return new SolidColorBrush(color);
        }

        // 更新 StatusBar 的方法
        private void UpdateStatusBar(SelfComSheetCollect item)
        {
            StatusBar.Items.Clear();
            var statusBarItem = new StatusBarItem
            {
                Content =
                    "区域：" + item.UsedRangeSize.Item1 + "行 ," + item.UsedRangeSize.Item2 + "列",
            };
            statusBarItem.ToolTip = statusBarItem.Content; // 设置 ToolTip
            StatusBar.Items.Add(statusBarItem);
        }

        /// <summary>输出 ListBox/StatusBar 实际解析的背景色，定位 ElementHost 树主题刷新问题。</summary>
        private void LogResolvedColors(string where)
        {
            var appBg = (
                System.Windows.Application.Current?.Resources["ApplicationBackgroundBrush"]
                as SolidColorBrush
            )?.Color;
            var listBg = (ListBoxSheet.Background as SolidColorBrush)?.Color;
            var statusBg = (StatusBar.Background as SolidColorBrush)?.Color;
            PluginLog.Verbose(
                $"[SheetList] {where}: listBg={listBg} statusBg={statusBg} appDictBg={appBg}"
            );
        }

        /// <summary>
        /// ElementHost 树内 DynamicResource 不随 Application.Resources 变更自动重求值，
        /// 主题切换后手动 SetResourceReference 重新解析各动态资源并重建 ItemContainerStyle。
        /// </summary>
        private void ReapplyThemeResources()
        {
            // RootGrid 是 Panel，需用 Panel.BackgroundProperty（Control.BackgroundProperty 对 Grid 无效）
            RootGrid.SetResourceReference(
                System.Windows.Controls.Panel.BackgroundProperty,
                "ApplicationBackgroundBrush"
            );
            ListBoxSheet.SetResourceReference(
                System.Windows.Controls.Control.BackgroundProperty,
                "ApplicationBackgroundBrush"
            );
            ListBoxSheet.SetResourceReference(
                System.Windows.Controls.Control.BorderBrushProperty,
                "ControlElevationBorderBrush"
            );
            ListBoxSheet.SetResourceReference(
                System.Windows.Controls.Control.ForegroundProperty,
                "TextFillColorPrimaryBrush"
            );
            StatusBar.SetResourceReference(
                System.Windows.Controls.Control.BackgroundProperty,
                "ApplicationBackgroundBrush"
            );
            StatusBar.SetResourceReference(
                System.Windows.Controls.Control.ForegroundProperty,
                "TextFillColorPrimaryBrush"
            );
            SetListBoxItemStyle(ListBoxSheet);
            LogResolvedColors("ModeChanged");
        }
    }
}
