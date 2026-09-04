using System.Collections.ObjectModel;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using Wpf.Ui.Controls;
using Button = System.Windows.Controls.Button;
using KeyEventArgs = System.Windows.Input.KeyEventArgs;
using Style = System.Windows.Style;

namespace NumDesTools.UI;

public partial class GitHistoryPickerWindow : FluentWindow
{
    /// <summary>
    /// 提交条目模型：Detail 非空才有可展开的详情行；Detail 支持外部更新（INPC 自动刷新）。
    /// IsExpanded 支持点击切换（INPC）。
    /// </summary>
    public sealed class CommitEntry : System.ComponentModel.INotifyPropertyChanged
    {
        public CommitEntry(string sha, string display, string author = "", string detail = "")
        {
            Sha = sha;
            Display = display;
            Author = author;
            Detail = detail;
        }

        public string Sha { get; }
        public string Display { get; }
        public string Author { get; }

        private string _detail = "";

        /// <summary>详情文本；空字符串表示该条目没有详情行。</summary>
        public string Detail
        {
            get => _detail;
            set
            {
                if (_detail == value)
                    return;
                _detail = value ?? string.Empty;
                PropertyChanged?.Invoke(this, new(nameof(Detail)));
                PropertyChanged?.Invoke(this, new(nameof(HasDetail)));
            }
        }

        /// <summary>详情行是否可展开（无详情的条目永远收起）。</summary>
        public bool HasDetail => !string.IsNullOrEmpty(Detail);

        /// <summary>异常条目标记（如丢弃型合并）：列表以红色前景突出显示。</summary>
        public bool IsHighlighted { get; init; }

        private bool _isExpanded;

        /// <summary>详情是否展开；由窗口在用户点击/键选时设置，不做任何 Git 操作。</summary>
        public bool IsExpanded
        {
            get => _isExpanded;
            set
            {
                if (_isExpanded == value)
                    return;
                _isExpanded = value;
                PropertyChanged?.Invoke(this, new(nameof(IsExpanded)));
            }
        }

        public event System.ComponentModel.PropertyChangedEventHandler? PropertyChanged;
    }

    /// <summary>分页加载结果：条目 + 是否已扫到历史尽头（Done=true 后不再提供更多页）。</summary>
    public sealed record LoadPageResult(IReadOnlyList<CommitEntry> Entries, bool Done);

    private readonly Func<int, int, LoadPageResult> _loadPage;
    private readonly List<CommitEntry> _allItems = [];
    private readonly ObservableCollection<CommitEntry> _displayItems = [];
    private int _loadedCount;
    private bool _isLoading;
    private bool _hasMore = true;
    private bool _filterLoading;
    private readonly int _pageSize;
    private readonly bool _buttonDrivenLoading;
    private Button? _loadMoreButton;

    // 调用方读结果
    public string? SelectedSha { get; private set; }
    public string? SelectedMode { get; private set; }

    // 当前展开详情的条目 Sha；null=全部收起
    private string? _expandedSha;

    /// <summary>拼接在状态栏后的列表操作提示（如"点击条目展开详情；再点一次收起"）。</summary>
    public string? ListHint { get; set; }

    // mode: "working" | "another" | "ok"（仅第二个选择器用）
    private readonly IReadOnlyList<string> _modes;

    public GitHistoryPickerWindow(
        string title,
        Func<int, int, LoadPageResult> loadPage,
        IReadOnlyList<string> modes,
        IReadOnlyList<CommitEntry>? preloaded = null,
        int initialIndex = 0,
        int pageSize = 30,
        string? listHint = null,
        bool buttonDrivenLoading = false
    )
    {
        MahAppsHelper.EnsureInitialized();
        MahAppsHelper.SetExcelOwner(this);
        InitializeComponent();

        Title = title;
        _loadPage = loadPage;
        _modes = modes;
        _pageSize = pageSize;
        ListHint = listHint;
        _buttonDrivenLoading = buttonDrivenLoading;

        var screen = System.Windows.SystemParameters.WorkArea;
        Width = screen.Width * 0.65;
        Height = screen.Height * 0.72;

        CommitList.ItemsSource = _displayItems;
        CommitList.SelectionChanged += CommitList_SelectionChanged;
        CommitList.PreviewMouseLeftButtonDown += CommitList_PreviewMouseLeftButtonDown;

        BuildButtons();

        if (preloaded is { Count: > 0 })
        {
            foreach (var e in preloaded)
                _allItems.Add(e);
            _loadedCount = preloaded.Count;
            // 首屏条数少于分页大小时仍可能有更多数据：起步 true，
            // 由滚动触底的 LoadNextPage 实际拉取结果（不足一页→false）收敛
            _hasMore = true;
            ApplyFilter();
            if (initialIndex >= 0 && initialIndex < _displayItems.Count)
            {
                CommitList.SelectedIndex = initialIndex;
                CommitList.ScrollIntoView(_displayItems[initialIndex]);
                // 开场默认选中首条并展开其详情（lazygit 行为：选中谁展开谁）
                if (_displayItems[initialIndex] is { HasDetail: true } first)
                    SetExpanded(first.Sha);
            }
        }

        Loaded += (_, _) =>
        {
            // 空列表直接加载；有首屏条目但不满一屏（如重新合并首屏 5 条）时自动续载，
            // 直到列表可滚动（ScrollChanged 接管触底加载）或没有更多。
            // 按钮驱动加载模式跳过（用户点「加载更多」推进）
            if (_allItems.Count == 0)
                LoadNextPage();
            else if (_hasMore && !_isLoading && !_buttonDrivenLoading)
            {
                var sv = FindScrollViewer(CommitList);
                if (sv == null || sv.ScrollableHeight <= 0)
                    LoadNextPage();
            }
            CommitList.Focus();
        };
    }

    private static ScrollViewer? FindScrollViewer(System.Windows.DependencyObject root)
    {
        if (root is ScrollViewer sv)
            return sv;
        var count = System.Windows.Media.VisualTreeHelper.GetChildrenCount(root);
        for (var i = 0; i < count; i++)
        {
            var found = FindScrollViewer(System.Windows.Media.VisualTreeHelper.GetChild(root, i));
            if (found != null)
                return found;
        }
        return null;
    }

    private void BuildButtons()
    {
        // 按钮驱动加载模式（如「重新合并」）：加载不靠滚动触底，靠这个按钮每次推进一批
        if (_buttonDrivenLoading)
        {
            var loadBtn = new Button
            {
                Content = "加载更多",
                Margin = new Thickness(0, 0, 8, 0),
                Padding = new Thickness(14, 6, 14, 6),
                Style = TryFindResource("MahApps.Styles.Button.Square") as Style,
            };
            loadBtn.Click += (_, _) => LoadNextPage();
            ButtonPanel.Children.Add(loadBtn);
            _loadMoreButton = loadBtn;
        }

        foreach (var mode in _modes)
        {
            var m = mode;
            var btn = new Button
            {
                Content = ModeLabel(m),
                Margin = new Thickness(0, 0, 8, 0),
                Padding = new Thickness(14, 6, 14, 6),
            };
            if (m == _modes[0])
                btn.Style = TryFindResource("MahApps.Styles.Button.Square.Accent") as Style;
            else
                btn.Style = TryFindResource("MahApps.Styles.Button.Square") as Style;
            btn.Click += (_, _) => Confirm(m);
            ButtonPanel.Children.Add(btn);
        }

        var cancelBtn = new Button
        {
            Content = "取消",
            Padding = new Thickness(14, 6, 14, 6),
            Style = TryFindResource("MahApps.Styles.Button.Square") as Style,
        };
        cancelBtn.Click += (_, _) => Close();
        ButtonPanel.Children.Add(cancelBtn);
    }

    private static string ModeLabel(string mode) =>
        mode switch
        {
            "working" => "与当前工作区对比",
            "another" => "与另一历史版本对比",
            "ok" => "开始对比",
            _ => mode,
        };

    private void Confirm(string mode)
    {
        if (CommitList.SelectedItem is not CommitEntry entry)
            return;
        SelectedSha = entry.Sha;
        SelectedMode = mode;
        DialogResult = true;
        Close();
    }

    private void LoadNextPage()
    {
        if (_isLoading || !_hasMore)
            return;
        _isLoading = true;
        StatusText.Text = "加载中…";
        if (_loadMoreButton != null)
            _loadMoreButton.IsEnabled = false;

        int skip = _loadedCount;
        System.Threading.ThreadPool.QueueUserWorkItem(_ =>
        {
            LoadPageResult result;
            try
            {
                result = _loadPage(skip, _pageSize);
            }
            catch
            {
                result = new LoadPageResult([], true);
            }

            Dispatcher.BeginInvoke(
                System.Windows.Threading.DispatcherPriority.Background,
                (System.Action)(
                    () =>
                    {
                        foreach (var e in result.Entries)
                            _allItems.Add(e);
                        _loadedCount += result.Entries.Count;
                        // Done（扫到历史尽头/数据到底）→ 按钮驱动模式下也会停，
                        // "加载更多"按钮同步禁用；中途异常（result.Done=true+空）同停
                        _hasMore = !result.Done;
                        _isLoading = false;
                        if (_loadMoreButton != null)
                        {
                            _loadMoreButton.IsEnabled = _hasMore;
                            if (!_hasMore)
                                _loadMoreButton.Content = "已扫到尽头";
                        }
                        ApplyFilter();
                    }
                )
            );
        });
    }

    private void CommitList_ScrollChanged(object sender, ScrollChangedEventArgs e)
    {
        // 按钮驱动加载模式：不做自动触底加载（用户点"加载更多"推进）
        if (_buttonDrivenLoading)
            return;
        if (e.VerticalOffset + e.ViewportHeight >= e.ExtentHeight - 3)
            LoadNextPage();
    }

    private void CommitList_KeyDown(object sender, KeyEventArgs e)
    {
        if (e.Key == Key.Enter && _modes.Count > 0)
        {
            Confirm(_modes[0]);
            e.Handled = true;
        }
    }

    // 用户点击/键选新条目 → 展开新条目详情、收起旧的（无详情的条目全收）
    private void CommitList_SelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        if (CommitList.SelectedItem is not CommitEntry entry)
            return;
        SetExpanded(entry.HasDetail ? entry.Sha : null);
    }

    // 点击已选中条目 → 切换详情开/关（toggle）；点击未选中条目走默认选择流程
    private void CommitList_PreviewMouseLeftButtonDown(object sender, MouseButtonEventArgs e)
    {
        var source = e.OriginalSource as DependencyObject;
        while (source != null && source is not ListBoxItem)
            source = System.Windows.Media.VisualTreeHelper.GetParent(source);
        if (source is not ListBoxItem listBoxItem || listBoxItem.Content is not CommitEntry entry)
            return;

        if (!listBoxItem.IsSelected)
            return; // 未选中：让默认选择流程走，SelectionChanged 里展开

        SetExpanded(entry.IsExpanded ? null : entry.Sha);
        e.Handled = true;
    }

    private void SetExpanded(string? sha)
    {
        _expandedSha = sha;
        foreach (var item in _allItems)
            item.IsExpanded = item.HasDetail && item.Sha == sha;
    }

    private void CommitList_MouseDoubleClick(object sender, MouseButtonEventArgs e)
    {
        if (_modes.Count > 0)
            Confirm(_modes[0]);
    }

    private void Window_KeyDown(object sender, KeyEventArgs e)
    {
        if (e.Key == Key.Escape)
            Close();
    }

    private void ApplyFilter()
    {
        var author = AuthorFilterBox.SelectedItem as string;
        var filtered =
            string.IsNullOrEmpty(author) || author == "(全部)"
                ? _allItems
                : _allItems.Where(c => c.Author == author).ToList();

        _displayItems.Clear();
        foreach (var e in filtered)
            _displayItems.Add(e);

        if (CommitList.SelectedIndex < 0 && _displayItems.Count > 0)
            CommitList.SelectedIndex = 0;

        // 追加新出现的作者到 ComboBox（保留当前选中）
        var existing = AuthorFilterBox.Items.Cast<string>().ToHashSet();
        var newAuthors = _allItems
            .Select(c => c.Author)
            .Where(a => !string.IsNullOrEmpty(a) && !existing.Contains(a))
            .Distinct()
            .OrderBy(a => a)
            .ToList();
        if (newAuthors.Count > 0)
        {
            var prev = AuthorFilterBox.SelectedItem as string;
            _filterLoading = true;
            if (AuthorFilterBox.Items.Count == 0)
                AuthorFilterBox.Items.Add("(全部)");
            // 重建排序后的完整列表
            var allAuthors = existing
                .Where(a => a != "(全部)")
                .Concat(newAuthors)
                .Distinct()
                .OrderBy(a => a)
                .ToList();
            AuthorFilterBox.Items.Clear();
            AuthorFilterBox.Items.Add("(全部)");
            foreach (var a in allAuthors)
                AuthorFilterBox.Items.Add(a);
            AuthorFilterBox.SelectedItem =
                prev != null && AuthorFilterBox.Items.Contains(prev) ? prev : "(全部)";
            _filterLoading = false;
        }
        else if (AuthorFilterBox.Items.Count == 0)
        {
            _filterLoading = true;
            AuthorFilterBox.Items.Add("(全部)");
            AuthorFilterBox.SelectedIndex = 0;
            _filterLoading = false;
        }

        var suffix = filtered.Count < _allItems.Count ? $"，筛选后 {filtered.Count} 条" : "";
        var loadHint = _buttonDrivenLoading ? "，点「加载更多」继续扫描" : "，滚动到底加载更多";
        var baseText = _hasMore
            ? $"已加载 {_loadedCount} 条{suffix}{loadHint}"
            : $"共 {_loadedCount} 条{suffix}，已全部加载";
        StatusText.Text = string.IsNullOrEmpty(ListHint) ? baseText : $"{baseText}。 {ListHint}";
    }

    private void AuthorFilter_Changed(object sender, SelectionChangedEventArgs e)
    {
        if (_filterLoading)
            return;
        ApplyFilter();
    }

    public IReadOnlyList<CommitEntry> LoadedEntries => _allItems;
    public int LoadedCount => _loadedCount;
    public bool HasMore => _hasMore;
}
