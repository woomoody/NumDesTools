namespace NumDesTools;

public partial class NumDesAddIn
{
    internal static Action<string>? SearchReportForTest;
    internal static Action<List<(string, string, int, int)>>? SearchPresentForTest;
    private object? _searchEpochLock;
    private string? _searchProject;
    private long _searchEpoch;

    private object SearchEpochLock => System.Threading.LazyInitializer.EnsureInitialized(ref _searchEpochLock)!;

    private static string SearchProjectForPath(string path)
    {
        var directory = new DirectoryInfo(path);
        for (var current = directory; current != null; current = current.Parent)
            if (string.Equals(current.Name, "Excels", StringComparison.OrdinalIgnoreCase))
                return current.FullName;
        return directory.FullName;
    }

    private void NoteSearchProjectActivation(string path)
    {
        var project = SearchProjectForPath(path);
        lock (SearchEpochLock)
        {
            if (string.Equals(_searchProject, project, StringComparison.OrdinalIgnoreCase)) return;
            _searchProject = project;
            _searchEpoch++;
        }
    }

    private long BeginDisplaySearch(string path)
    {
        var project = SearchProjectForPath(path);
        lock (SearchEpochLock)
        {
            _searchProject ??= project;
            if (!string.Equals(_searchProject, project, StringComparison.OrdinalIgnoreCase)) return 0;
            return ++_searchEpoch;
        }
    }

    private bool IsDisplaySearchCurrent(long epoch)
    {
        lock (SearchEpochLock) return epoch != 0 && epoch == _searchEpoch;
    }

    private void RetireDisplaySearches()
    {
        lock (SearchEpochLock) { _searchProject = null; _searchEpoch++; }
    }

    internal static bool TrySearchForDisplay(
        Func<List<(string, string, int, int)>> search,
        out List<(string, string, int, int)> matches,
        Action<string>? report = null,
        Func<bool>? isCurrent = null
    )
    {
        report ??= SearchReportForTest ?? (message => System.Windows.MessageBox.Show(message, "搜索提示"));
        try
        {
            if (isCurrent?.Invoke() == false) { matches = []; return false; }
            matches = search();
            if (isCurrent?.Invoke() == false) { matches = []; return false; }
            return true;
        }
        catch (IndexSearchCancelledException)
        {
            matches = [];
            return false;
        }
        catch (ExcelIndex.IncompleteIndexException error)
        {
            if (isCurrent?.Invoke() == false) { matches = []; return false; }
            PluginLog.Write(error.Message);
            report(error.Message);
            if (isCurrent?.Invoke() == false) { matches = []; return false; }
            matches = error.Matches;
            // Empty partial results must not reach the caller's normal "no match" message.
            return matches.Count > 0;
        }
        catch (InvalidOperationException error)
        {
            if (isCurrent?.Invoke() == false) { matches = []; return false; }
            PluginLog.Write(error.Message);
            report(error.Message);
            matches = [];
            return false;
        }
    }
}
