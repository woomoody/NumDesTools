using System.Collections.ObjectModel;
using System.Threading;
using System.Windows;
using System.Windows.Input;
using System.Windows.Threading;
using NumDesTools.Core.GitLog;
using Wpf.Ui.Controls;

namespace NumDesTools.UI;

public partial class GitLogWindow : FluentWindow
{
    private readonly GitLogService _service;
    private readonly string _repositoryRoot;
    private readonly ObservableCollection<GitLogCommit> _visibleCommits = [];
    private readonly ObservableCollection<GitLogChangedFile> _changedFiles = [];
    private readonly ObservableCollection<string> _availableRefs = ["全部 Ref"];
    private GitLogSnapshot? _snapshot;
    private CancellationTokenSource? _refreshCancellation;
    private CancellationTokenSource? _selectionCancellation;
    private int _generation;
    private int _selectionGeneration;

    public GitLogWindow(string repositoryRoot, GitLogService? service = null)
    {
        MahAppsHelper.EnsureInitialized();
        MahAppsHelper.SetExcelOwner(this);
        InitializeComponent();
        _repositoryRoot = repositoryRoot;
        _service =
            service
            ?? new GitLogService(new GitProcessRunner(ConflictResolver.ExcelConflictEntry.GitExe));
        CommitList.ItemsSource = _visibleCommits;
        ChangedFilesList.ItemsSource = _changedFiles;
        RefSelector.ItemsSource = _availableRefs;
        LoadingPlaceholderText.Text = $"正在加载 GitLog\n仓库：{_repositoryRoot}";
        Loaded += (_, _) =>
            Dispatcher.BeginInvoke(
                DispatcherPriority.ContextIdle,
                new System.Action(() =>
                {
                    if (IsVisible && _generation == 0)
                        Refresh();
                })
            );
        Closed += (_, _) =>
        {
            _refreshCancellation?.Cancel();
            _selectionCancellation?.Cancel();
        };
    }

    private void Refresh_Click(object sender, RoutedEventArgs e) => Refresh();

    private async void Refresh()
    {
        _refreshCancellation?.Cancel();
        _refreshCancellation?.Dispose();
        _refreshCancellation = new CancellationTokenSource();
        var cancellationToken = _refreshCancellation.Token;
        var generation = ++_generation;
        _snapshot = null;
        _visibleCommits.Clear();
        _changedFiles.Clear();
        ChangedFilesStatusText.Text = "选择提交以加载变更文件";
        _availableRefs.Clear();
        _availableRefs.Add("全部 Ref");
        RefSelector.SelectedIndex = 0;
        StatusText.Text = "正在加载 GitLog…";
        LoadingPlaceholder.Visibility = Visibility.Visible;
        try
        {
            await foreach (var update in _service.LoadAsync(_repositoryRoot, cancellationToken))
            {
                if (generation != _generation || cancellationToken.IsCancellationRequested)
                    return;
                await Dispatcher.InvokeAsync(
                    () => ApplyUpdate(update, generation),
                    DispatcherPriority.Background
                );
            }
        }
        catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested) { }
        catch (Exception ex)
        {
            if (generation == _generation)
            {
                LoadingPlaceholder.Visibility = Visibility.Collapsed;
                StatusText.Text = $"加载失败：{ex.Message}";
            }
        }
    }

    private void ApplyUpdate(GitLogLoadUpdate update, int generation)
    {
        if (generation != _generation)
            return;
        LoadingPlaceholder.Visibility = Visibility.Collapsed;
        _snapshot = update.Snapshot with
        {
            CurrentBranch = update.Snapshot.CurrentBranch ?? _snapshot?.CurrentBranch,
        };
        UpdateRefOptions(_snapshot.Commits);
        ApplyFilter();
        StatusText.Text =
            $"{_snapshot.Commits.Count} 个提交 · {update.Phase} · 当前分支：{_snapshot.CurrentBranch ?? "分离 HEAD"}";
        if (_snapshot.Warnings.Count > 0)
            StatusText.Text += " · " + string.Join("；", _snapshot.Warnings);
    }

    private void FilterChanged(object sender, RoutedEventArgs e) => ApplyFilter();

    private void FilterChanged(object sender, System.Windows.Controls.TextChangedEventArgs e) =>
        ApplyFilter();

    private void RefSelectionChanged(
        object sender,
        System.Windows.Controls.SelectionChangedEventArgs e
    ) => ApplyFilter();

    private void UpdateRefOptions(IEnumerable<GitLogCommit> commits)
    {
        foreach (
            var reference in commits
                .SelectMany(commit => commit.Refs)
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .Order()
        )
            if (!_availableRefs.Contains(reference, StringComparer.OrdinalIgnoreCase))
                _availableRefs.Add(reference);
    }

    private void ApplyFilter()
    {
        if (_snapshot is null)
            return;
        var enabled = new HashSet<GitLogSource>();
        if (CurrentToggle.IsChecked == true)
            enabled.Add(GitLogSource.Current);
        if (LocalToggle.IsChecked == true)
            enabled.Add(GitLogSource.Local);
        if (RemoteToggle.IsChecked == true)
            enabled.Add(GitLogSource.Remote);
        if (ReflogToggle.IsChecked == true)
            enabled.Add(GitLogSource.Reflog);
        if (UnreachableToggle.IsChecked == true)
            enabled.Add(GitLogSource.Unreachable);
        var text = FilterBox.Text.Trim();
        var selectedRef = RefSelector.SelectedItem as string;
        var filtered = _snapshot
            .Commits.Where(commit =>
                commit.Sources.Any(enabled.Contains)
                && (
                    selectedRef is null
                    || selectedRef == "全部 Ref"
                    || commit.Refs.Contains(selectedRef, StringComparer.OrdinalIgnoreCase)
                )
            )
            .Where(commit =>
                text.Length == 0
                || string.Join(
                        ' ',
                        commit.Sha,
                        commit.Author,
                        commit.Subject,
                        string.Join(' ', commit.Refs)
                    )
                    .Contains(text, StringComparison.OrdinalIgnoreCase)
            )
            .ToArray();
        _visibleCommits.Clear();
        foreach (var commit in filtered)
            _visibleCommits.Add(commit);
    }

    private async void CommitList_SelectionChanged(
        object sender,
        System.Windows.Controls.SelectionChangedEventArgs e
    )
    {
        if (CommitList.SelectedItem is not GitLogCommit commit)
            return;
        DetailsBox.Text =
            $"SHA: {commit.Sha}\n作者: {commit.Author} <{commit.Email}>\n时间: {commit.AuthorDate}\n来源: {commit.SourceText}\nrefs: {string.Join(", ", commit.Refs)}\n父提交: {string.Join(", ", commit.Parents)}\n{commit.ProvenanceText}\n\n{commit.Subject}";
        _selectionCancellation?.Cancel();
        _selectionCancellation?.Dispose();
        _selectionCancellation = new CancellationTokenSource();
        var cancellationToken = _selectionCancellation.Token;
        var generation = ++_selectionGeneration;
        _changedFiles.Clear();
        ChangedFilesStatusText.Text = "正在加载变更文件…";
        try
        {
            var files = await _service.LoadChangedFilesAsync(
                _repositoryRoot,
                commit.Sha,
                cancellationToken
            );
            if (generation != _selectionGeneration || cancellationToken.IsCancellationRequested)
                return;
            foreach (var file in files)
                _changedFiles.Add(file);
            ChangedFilesStatusText.Text =
                files.Count == 0 ? "没有变更文件" : $"变更文件（{files.Count}）";
        }
        catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested) { }
        catch (Exception ex)
        {
            if (generation == _selectionGeneration)
                ChangedFilesStatusText.Text = $"变更文件加载失败：{ex.Message}";
        }
    }

    private void CopySha_Click(object sender, RoutedEventArgs e)
    {
        if (CommitList.SelectedItem is GitLogCommit commit)
            System.Windows.Clipboard.SetText(commit.Sha);
    }

    private void CreateBranch_Click(object sender, RoutedEventArgs e)
    {
        if (CommitList.SelectedItem is not GitLogCommit commit)
            return;
        var branchName = InputDialog.ShowText(
            "创建恢复分支",
            "恢复分支名",
            $"recovery/{commit.ShortSha}"
        );
        if (string.IsNullOrWhiteSpace(branchName))
            return;
        try
        {
            _service.CreateRecoveryBranch(_repositoryRoot, branchName, commit.Sha);
            StatusText.Text = $"已创建分支 {branchName}（未切换当前分支）。";
        }
        catch (Exception ex)
        {
            System.Windows.MessageBox.Show(
                ex.Message,
                "创建恢复分支失败",
                System.Windows.MessageBoxButton.OK,
                System.Windows.MessageBoxImage.Error
            );
        }
    }

    private void CherryPick_Click(object sender, RoutedEventArgs e)
    {
        if (CommitList.SelectedItem is not GitLogCommit commit)
            return;
        try
        {
            int? mainline = null;
            if (commit.IsMerge)
            {
                var selected = InputDialog.ShowText(
                    "选择 merge 主线",
                    $"提交 {commit.ShortSha} 有 {commit.Parents.Count} 个父提交，请输入主线编号（1-{commit.Parents.Count}）。",
                    "1"
                );
                if (!int.TryParse(selected, out var parsed))
                    return;
                mainline = parsed;
            }
            var result = _service.CherryPick(_repositoryRoot, commit.Sha, mainline);
            if (result.ExitCode == 0)
            {
                System.Windows.MessageBox.Show("Cherry-pick 已完成，请检查并提交。", "GitLog");
                Refresh();
                return;
            }
            HandleCherryPickFailure(result);
        }
        catch (Exception ex)
        {
            System.Windows.MessageBox.Show(
                ex.Message,
                "Cherry-pick 已阻止",
                System.Windows.MessageBoxButton.OK,
                System.Windows.MessageBoxImage.Warning
            );
        }
    }

    private void HandleCherryPickFailure(GitCommandResult result)
    {
        var message = result.StandardOutput + "\n" + result.StandardError;
        var unresolvedXlsx = result
            .UnresolvedFiles.Where(path =>
                path.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase)
            )
            .ToArray();
        if (unresolvedXlsx.Length > 0)
        {
            if (
                System.Windows.MessageBox.Show(
                    message
                        + $"\n\n未解决 xlsx：{string.Join(", ", unresolvedXlsx)}\n是否打开现有 xlsx 冲突管理器？不会自动 abort/continue。",
                    "Cherry-pick 冲突",
                    System.Windows.MessageBoxButton.YesNo,
                    System.Windows.MessageBoxImage.Warning
                ) == System.Windows.MessageBoxResult.Yes
            )
                ConflictResolver.ExcelConflictEntry.RunConflictManager(_repositoryRoot);
            return;
        }
        System.Windows.MessageBox.Show(
            message,
            "Cherry-pick 冲突",
            System.Windows.MessageBoxButton.OK,
            System.Windows.MessageBoxImage.Warning
        );
    }

    private void Window_KeyDown(object sender, System.Windows.Input.KeyEventArgs e)
    {
        if (e.Key is Key.Escape)
        {
            Close();
            e.Handled = true;
        }
        else if (e.Key is Key.F5)
        {
            Refresh();
            e.Handled = true;
        }
    }
}
