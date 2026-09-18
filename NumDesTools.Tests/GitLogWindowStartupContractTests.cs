using Xunit;

namespace NumDesTools.Tests;

public sealed class GitLogWindowStartupContractTests
{
    [Fact]
    public void GitLogWindow_DefersRefreshUntilAfterLoadedRender()
    {
        var source = ReadRepositoryFile("NumDesTools", "UI", "GitLogWindow.xaml.cs");

        // 行尾无关匹配（worktree/主仓 checkout 的 CRLF/LF 差异不应影响契约断言）
        var normalized = source.Replace("\r\n", "\n");

        Assert.Contains(
            "Dispatcher.BeginInvoke(\n                DispatcherPriority.ContextIdle",
            normalized,
            StringComparison.Ordinal
        );
        Assert.DoesNotContain("Loaded += (_, _) => Refresh();", normalized, StringComparison.Ordinal);
    }

    [Fact]
    public void GitLogWindow_LoadingPlaceholderUsesExplicitVisibleColors()
    {
        var source = ReadRepositoryFile("NumDesTools", "UI", "GitLogWindow.xaml");

        Assert.Contains("x:Name=\"LoadingPlaceholder\"", source, StringComparison.Ordinal);
        Assert.Contains("Background=\"#FF1E1E1E\"", source, StringComparison.Ordinal);
        Assert.Contains("Foreground=\"#FFFFFFFF\"", source, StringComparison.Ordinal);
        Assert.Contains("x:Name=\"LoadingPlaceholderText\"", source, StringComparison.Ordinal);

        var codeBehind = ReadRepositoryFile("NumDesTools", "UI", "GitLogWindow.xaml.cs");
        Assert.Contains("LoadingPlaceholderText.Text", codeBehind, StringComparison.Ordinal);
        Assert.Contains("_repositoryRoot", codeBehind, StringComparison.Ordinal);
        Assert.Contains(
            "LoadingPlaceholder.Visibility = Visibility.Collapsed",
            codeBehind,
            StringComparison.Ordinal
        );
    }

    [Fact]
    public void GitLogWindow_UsesWpfUiTitleBarWithMicaBackdrop()
    {
        var source = ReadRepositoryFile("NumDesTools", "UI", "GitLogWindow.xaml");

        Assert.Contains("WindowBackdropType=\"Mica\"", source, StringComparison.Ordinal);
        Assert.Contains("ExtendsContentIntoTitleBar=\"True\"", source, StringComparison.Ordinal);
        Assert.Contains(
            "<ui:TitleBar Grid.Row=\"0\" Title=\"GitLog\" />",
            source,
            StringComparison.Ordinal
        );
    }

    [Fact]
    public void OpenGitLog_ReusesAndActivatesExistingWindow()
    {
        var source = ReadRepositoryFile("NumDesTools", "NumDesAddIn.cs");

        Assert.Contains("GitLogWindow? _gitLogWindow", source, StringComparison.Ordinal);
        Assert.Contains("existingWindow.Activate()", source, StringComparison.Ordinal);
        Assert.Contains("_gitLogWindow.Closed", source, StringComparison.Ordinal);
        Assert.Contains("_gitLogWindow = null", source, StringComparison.Ordinal);
        Assert.Contains(
            "if (_gitLogWindow is { } existingWindow)",
            source,
            StringComparison.Ordinal
        );
        Assert.DoesNotContain(
            "new NumDesTools.UI.GitLogWindow(root).Show();",
            source,
            StringComparison.Ordinal
        );
    }

    private static string ReadRepositoryFile(params string[] parts)
    {
        var directory = new DirectoryInfo(AppContext.BaseDirectory);
        while (directory is not null)
        {
            var path = Path.Combine([directory.FullName, .. parts]);
            if (File.Exists(path))
                return File.ReadAllText(path);
            directory = directory.Parent;
        }

        throw new FileNotFoundException($"Could not locate repository file: {Path.Combine(parts)}");
    }
}
