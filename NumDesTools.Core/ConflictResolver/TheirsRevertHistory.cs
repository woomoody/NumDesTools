using LibGit2Sharp;
using OfficeOpenXml;

namespace NumDesTools.ConflictResolver;

/// <summary>只核查合入侧在共同祖先之后是否曾把指定格改离 base、最终又回到 base。</summary>
public sealed class TheirsRevertHistory : IDisposable
{
    private readonly Repository _repo;
    private readonly List<Commit> _commits = [];
    private readonly string _relativePath;

    /// <summary>批量核查 Diff 中的可疑格子：每个历史版本最多打开一次，避免每格重读整本 xlsx。</summary>
    public int FlagReverts(FileDiff diff)
    {
        var probes = diff
            .Sheets.SelectMany(sheet =>
                sheet
                    .Rows.Where(row => row.DiffType == RowDiffType.Modified)
                    .SelectMany(row =>
                        row.Cells.Where(cell =>
                                cell.Choice == ConflictChoice.Ours
                                && cell.IsExplicit
                                && cell.BaseValue != null
                                && (cell.TheirsValue?.ToString() ?? string.Empty) == cell.BaseValue
                            )
                            .Select(cell => (sheet: sheet.SheetName, row: row.RowKey, cell))
                    )
            )
            .ToList();
        if (probes.Count == 0)
            return 0;

        var bySheet = probes
            .GroupBy(p => p.sheet)
            .ToDictionary(
                g => g.Key,
                g => g.GroupBy(p => p.row).ToDictionary(r => r.Key, r => r.ToList())
            );
        // LibGit2Sharp 对象不保证线程安全：先在本线程取出各版本的字节，再并行解析
        var seen = new HashSet<string>(StringComparer.Ordinal);
        var versions = new List<byte[]>();
        foreach (var commit in _commits)
        {
            if (commit[_relativePath]?.Target is not Blob blob || !seen.Add(blob.Id.Sha))
                continue;
            using var src = blob.GetContentStream();
            using var buf = new MemoryStream();
            src.CopyTo(buf);
            versions.Add(buf.ToArray());
        }

        // 大表每个版本 EPPlus 解析约 6s、内存数百 MB：并行但限 3 路，避免把内存吃满
        var gate = new object();
        var options = new ParallelOptions
        {
            MaxDegreeOfParallelism = Math.Min(3, Environment.ProcessorCount),
        };
        Parallel.ForEach(
            versions,
            options,
            (bytes, state) =>
            {
                try
                {
                    using var stream = new MemoryStream(bytes, writable: false);
                    using var pkg = new ExcelPackage(stream);
                    foreach (var (sheetName, rows) in bySheet)
                    {
                        var ws = pkg.Workbook.Worksheets[sheetName];
                        if (ws?.Dimension == null)
                            continue;
                        var headers = new Dictionary<string, int>(StringComparer.Ordinal);
                        for (var c = 1; c <= ws.Dimension.End.Column; c++)
                            headers[CellString(ws, 2, c)] = c;
                        for (var r = 5; r <= ws.Dimension.End.Row; r++)
                        {
                            if (!rows.TryGetValue(CellString(ws, r, 2), out var cells))
                                continue;
                            foreach (var probe in cells)
                            {
                                if (!headers.TryGetValue(probe.cell.ColName, out var col))
                                    continue;
                                if (
                                    string.Equals(
                                        CellString(ws, r, col),
                                        probe.cell.BaseValue,
                                        StringComparison.Ordinal
                                    )
                                )
                                    continue;
                                lock (gate)
                                {
                                    probe.cell.IsRevertSuspect = true;
                                    probe.cell.IsExplicit = false;
                                }
                            }
                        }
                    }
                }
                catch
                {
                    // 无法读取的版本不作为已证实回退的证据。
                }
                lock (gate)
                {
                    if (probes.All(p => p.cell.IsRevertSuspect))
                        state.Stop();
                }
            }
        );
        return probes.Count(p => p.cell.IsRevertSuspect);
    }

    // 必须与 Differ 的原始值 ToString() 同口径（两边都是 EPPlus Value）；.Text 是按数字格式渲染的显示文本。
    private static string CellString(ExcelWorksheet ws, int row, int col) =>
        ws.Cells[row, col].Value?.ToString() ?? string.Empty;

    private TheirsRevertHistory(
        Repository repo,
        string relativePath,
        Commit theirs,
        Commit ancestor
    )
    {
        _repo = repo;
        _relativePath = relativePath.Replace('\\', '/');
        var current = theirs;
        while (current.Sha != ancestor.Sha)
        {
            _commits.Add(current);
            current =
                current.Parents.FirstOrDefault()
                ?? throw new InvalidOperationException(
                    "合入分支的 first-parent 历史未到达共同祖先"
                );
        }
    }

    /// <summary>不能确定提交身份或 first-parent 历史不完整时返回 null；调用方仍按普通三方合并处理。</summary>
    public static TheirsRevertHistory? TryCreate(
        string gitRoot,
        string relativePath,
        string? theirsRevision = null,
        string? ancestorRevision = null
    )
    {
        Repository? repo = null;
        try
        {
            repo = new Repository(gitRoot);
            var gitDir = repo.Info.Path;
            var rev =
                theirsRevision
                ?? ReadRevision(gitDir, "MERGE_HEAD")
                ?? ReadRevision(gitDir, "CHERRY_PICK_HEAD");
            var theirs = rev == null ? null : repo.Lookup<Commit>(rev);
            var ancestor =
                ancestorRevision == null
                    ? (
                        theirs == null || repo.Head.Tip == null
                            ? null
                            : repo.ObjectDatabase.FindMergeBase(repo.Head.Tip, theirs)
                    )
                    : repo.Lookup<Commit>(ancestorRevision);
            if (theirs == null || ancestor == null)
            {
                repo.Dispose();
                return null;
            }
            var history = new TheirsRevertHistory(repo, relativePath, theirs, ancestor);
            repo = null;
            return history;
        }
        catch
        {
            repo?.Dispose();
            return null;
        }
    }

    private static string? ReadRevision(string gitDir, string name)
    {
        var path = Path.Combine(gitDir, name);
        return File.Exists(path) ? File.ReadAllText(path).Split('\n')[0].Trim() : null;
    }

    public void Dispose() => _repo.Dispose();
}
