using NumDesTools.Activity;

namespace NumDesTools;

/// <summary>
/// 负责正式表（Type/Icon/Item.xlsx）按 id 查值时的本地优先 + backup 兜底。
/// 本地命中时不碰备份目录，只有本地确实没找到才按备份修改时间倒序试 backup。
/// </summary>
internal static class FormalTableLookupFallback
{
    private static readonly Func<
        string,
        string,
        IReadOnlyList<string>
    > DefaultBackupCandidatesProvider = (backupRoot, liveFileName) =>
        ActivityDataBackupTool.FindAllBackups(backupRoot, liveFileName);

    internal static int FindKeyCol(
        string activeWorkbookPath,
        string targetWorkbook,
        int row,
        string searchValue,
        string targetSheet = "Sheet1",
        Func<(string BackupRoot, string LiveRoot)>? rootsProvider = null,
        Func<string, string, string?>? liveFileFinder = null,
        Func<string, string, IReadOnlyList<string>>? backupCandidatesProvider = null
    ) =>
        Lookup(
            activeWorkbookPath,
            targetWorkbook,
            path =>
                LookupQueryCache.FindKeyCol(
                    activeWorkbookPath,
                    path,
                    row,
                    searchValue,
                    targetSheet
                ),
            -1,
            rootsProvider,
            liveFileFinder,
            backupCandidatesProvider
        );

    internal static int FindKeyRow(
        string activeWorkbookPath,
        string targetWorkbook,
        int col,
        string searchValue,
        string targetSheet = "Sheet1",
        Func<(string BackupRoot, string LiveRoot)>? rootsProvider = null,
        Func<string, string, string?>? liveFileFinder = null,
        Func<string, string, IReadOnlyList<string>>? backupCandidatesProvider = null
    ) =>
        Lookup(
            activeWorkbookPath,
            targetWorkbook,
            path =>
                LookupQueryCache.FindKeyRow(
                    activeWorkbookPath,
                    path,
                    col,
                    searchValue,
                    targetSheet
                ),
            -1,
            rootsProvider,
            liveFileFinder,
            backupCandidatesProvider
        );

    internal static string FindKeyColToRow(
        string activeWorkbookPath,
        string targetWorkbook,
        int row,
        int rowOut,
        string searchValue,
        string targetSheet = "Sheet1",
        Func<(string BackupRoot, string LiveRoot)>? rootsProvider = null,
        Func<string, string, string?>? liveFileFinder = null,
        Func<string, string, IReadOnlyList<string>>? backupCandidatesProvider = null
    ) =>
        Lookup(
            activeWorkbookPath,
            targetWorkbook,
            path =>
                LookupQueryCache.FindKeyColToRow(
                    activeWorkbookPath,
                    path,
                    row,
                    rowOut,
                    searchValue,
                    targetSheet
                ),
            "Error未找到",
            rootsProvider,
            liveFileFinder,
            backupCandidatesProvider
        );

    internal static string FindKeyRowToCol(
        string activeWorkbookPath,
        string targetWorkbook,
        int col,
        int outCol,
        string searchValue,
        string targetSheet = "Sheet1",
        Func<(string BackupRoot, string LiveRoot)>? rootsProvider = null,
        Func<string, string, string?>? liveFileFinder = null,
        Func<string, string, IReadOnlyList<string>>? backupCandidatesProvider = null
    ) =>
        Lookup(
            activeWorkbookPath,
            targetWorkbook,
            path =>
                LookupQueryCache.FindKeyRowToCol(
                    activeWorkbookPath,
                    path,
                    col,
                    outCol,
                    searchValue,
                    targetSheet
                ),
            "Error未找到",
            rootsProvider,
            liveFileFinder,
            backupCandidatesProvider
        );

    internal static void ResetBackupCandidateCache() => LookupQueryCache.Clear();

    private static TResult Lookup<TResult>(
        string activeWorkbookPath,
        string targetWorkbook,
        Func<string, TResult> workbookQuery,
        TResult notFound,
        Func<(string BackupRoot, string LiveRoot)>? rootsProvider,
        Func<string, string, string?>? liveFileFinder,
        Func<string, string, IReadOnlyList<string>>? backupCandidatesProvider
    )
    {
        rootsProvider ??= ActivityDataBackupTool.LoadRoots;
        liveFileFinder ??= ActivityDataBackupTool.FindFileUnder;
        backupCandidatesProvider ??= DefaultBackupCandidatesProvider;

        var workbookName = Path.GetFileName(targetWorkbook);
        var isTrackedTable = ActivityDataBackupTool.IsTrackedTableFile(workbookName);

        foreach (
            var candidate in BuildPrimaryCandidates(
                activeWorkbookPath,
                targetWorkbook,
                workbookName,
                isTrackedTable,
                rootsProvider,
                liveFileFinder
            )
        )
        {
            if (
                TryQueryWorkbook(candidate, workbookQuery, out var result)
                && !EqualityComparer<TResult>.Default.Equals(result, notFound)
            )
                return result;
        }

        if (!isTrackedTable)
            return notFound;

        var (backupRoot, _) = rootsProvider();
        if (string.IsNullOrWhiteSpace(backupRoot))
            return notFound;

        foreach (
            var backupPath in GetBackupCandidates(
                backupRoot,
                workbookName,
                backupCandidatesProvider
            )
        )
        {
            if (
                TryQueryWorkbook(backupPath, workbookQuery, out var result)
                && !EqualityComparer<TResult>.Default.Equals(result, notFound)
            )
                return result;
        }

        return notFound;
    }

    private static List<string> BuildPrimaryCandidates(
        string activeWorkbookPath,
        string targetWorkbook,
        string workbookName,
        bool isTrackedTable,
        Func<(string BackupRoot, string LiveRoot)> rootsProvider,
        Func<string, string, string?> liveFileFinder
    )
    {
        var candidates = new List<string>();
        if (isTrackedTable)
        {
            var (_, liveRoot) = rootsProvider();
            if (!string.IsNullOrWhiteSpace(liveRoot))
            {
                var livePath = liveFileFinder(liveRoot, workbookName);
                AddCandidate(candidates, livePath);
            }
        }

        AddCandidate(candidates, Path.Combine(activeWorkbookPath, targetWorkbook));
        return candidates;
    }

    private static IReadOnlyList<string> GetBackupCandidates(
        string backupRoot,
        string liveFileName,
        Func<string, string, IReadOnlyList<string>> backupCandidatesProvider
    )
    {
        // Always resolve the current ordered candidates after a primary miss: newly created
        // backups must not be hidden by an unbounded process-lifetime path-list cache.
        return backupCandidatesProvider(backupRoot, liveFileName);
    }

    private static void AddCandidate(List<string> candidates, string? candidate)
    {
        if (string.IsNullOrWhiteSpace(candidate))
            return;
        if (!candidates.Contains(candidate, StringComparer.OrdinalIgnoreCase))
            candidates.Add(candidate);
    }

    private static bool TryQueryWorkbook<TResult>(
        string workbookPath,
        Func<string, TResult> workbookQuery,
        out TResult result
    )
    {
        result = default!;
        if (!File.Exists(workbookPath))
            return false;

        try
        {
            result = workbookQuery(workbookPath);
            return true;
        }
        catch
        {
            return false;
        }
    }
}
