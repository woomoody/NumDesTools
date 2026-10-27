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

        // 每个版本只单遍扫一次可疑格所在 sheet，且只留下表头、key 列和可疑列（Item.xlsx 约 2.5s/版本）
        var gate = new object();
        Parallel.ForEach(
            versions,
            new ParallelOptions
            {
                // 流式扫描内存很小，版本数通常个位数：一轮并行跑完，不分批
                MaxDegreeOfParallelism = Environment.ProcessorCount,
            },
            (bytes, state) =>
            {
                var tmp = Path.Combine(Path.GetTempPath(), $"revert_{Guid.NewGuid():N}.xlsx");
                try
                {
                    File.WriteAllBytes(tmp, bytes);
                    foreach (var (sheetName, cells) in ScanVersion(tmp, bySheet))
                    foreach (var (rowKey, rowCells) in cells)
                    {
                        if (!bySheet[sheetName].TryGetValue(rowKey, out var rowProbes))
                            continue;
                        foreach (var probe in rowProbes)
                        {
                            if (!rowCells.TryGetValue(probe.cell.ColName, out var actual))
                                continue; // 该版本里没有这一列：不作为回退证据
                            if (
                                string.Equals(
                                    actual,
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
                catch
                {
                    // 无法读取的版本不作为已证实回退的证据。
                }
                finally
                {
                    try
                    {
                        File.Delete(tmp);
                    }
                    catch (IOException)
                    {
                        // 临时文件被占用不影响结果
                    }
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

    /// <summary>
    /// 返回 sheet → 每个数据行（第 5 行起）的 (key, 列名→值)；只含被探查的列，缺格视为空串。
    /// 取值与 Differ 同源（FastIndexScan），保证 BaseValue 与历史版本可直接按字符串比较。
    /// 同一 key 出现多行时逐行产出，与旧实现逐行检查一致。
    /// </summary>
    private static IEnumerable<(
        string Sheet,
        List<(string Key, Dictionary<string, string> Cells)>
    )> ScanVersion(
        string path,
        Dictionary<
            string,
            Dictionary<string, List<(string sheet, string row, CellConflict cell)>>
        > bySheet
    )
    {
        try
        {
            return ScanVersionFast(path, bySheet).ToList();
        }
        catch (NotSupportedException)
        {
            // 快读没把握的结构（缺 r、无 dimension 等）回退 EPPlus：漏查回退比慢更危险
            return ScanVersionEpplus(path, bySheet);
        }
    }

    private static List<(
        string Sheet,
        List<(string Key, Dictionary<string, string> Cells)>
    )> ScanVersionEpplus(
        string path,
        Dictionary<
            string,
            Dictionary<string, List<(string sheet, string row, CellConflict cell)>>
        > bySheet
    )
    {
        using var pkg = new ExcelPackage(new FileInfo(path));
        var result = new List<(string, List<(string, Dictionary<string, string>)>)>();
        foreach (var (sheetName, rowsByKey) in bySheet)
        {
            var ws = pkg.Workbook.Worksheets[sheetName];
            if (ws?.Dimension == null)
                continue;
            var wanted = rowsByKey
                .Values.SelectMany(p => p)
                .Select(p => p.cell.ColName)
                .ToHashSet(StringComparer.Ordinal);
            var cols = new List<(string Name, int Col)>();
            for (var c = 1; c <= ws.Dimension.End.Column; c++)
                if (wanted.Contains(CellString(ws, 2, c)))
                    cols.Add((CellString(ws, 2, c), c));
            var list = new List<(string, Dictionary<string, string>)>();
            for (var r = 5; r <= ws.Dimension.End.Row; r++)
                list.Add(
                    (
                        CellString(ws, r, 2),
                        cols.ToDictionary(
                            x => x.Name,
                            x => CellString(ws, r, x.Col),
                            StringComparer.Ordinal
                        )
                    )
                );
            result.Add((sheetName, list));
        }
        return result;
    }

    // 与 FastIndexScan 同口径（二者已对 475 张真实表逐格对拍一致）；.Text 是按数字格式渲染的显示文本，不能用
    private static string CellString(ExcelWorksheet ws, int row, int col) =>
        ws.Cells[row, col].Value?.ToString() ?? string.Empty;

    private static IEnumerable<(
        string Sheet,
        List<(string Key, Dictionary<string, string> Cells)>
    )> ScanVersionFast(
        string path,
        Dictionary<
            string,
            Dictionary<string, List<(string sheet, string row, CellConflict cell)>>
        > bySheet
    )
    {
        var wantedCols = bySheet.ToDictionary(
            s => s.Key,
            s =>
                s.Value.Values.SelectMany(p => p)
                    .Select(p => p.cell.ColName)
                    .ToHashSet(StringComparer.Ordinal)
        );
        var headers = bySheet.Keys.ToDictionary(s => s, _ => new Dictionary<int, string>());
        var rows = bySheet.Keys.ToDictionary(
            s => s,
            _ => new SortedDictionary<int, Dictionary<int, string>>()
        );
        ExcelIndex.FastIndexScan.Scan(
            path,
            bySheet.ContainsKey,
            (sheet, value, row, col) =>
            {
                if (row == 2)
                {
                    headers[sheet][col] = value;
                    return;
                }
                if (row < 5)
                    return;
                var h = headers[sheet];
                if (
                    col != 2
                    && !(h.TryGetValue(col, out var name) && wantedCols[sheet].Contains(name))
                )
                    return;
                if (!rows[sheet].TryGetValue(row, out var r))
                    rows[sheet][row] = r = new Dictionary<int, string>();
                r[col] = value;
            }
        );
        foreach (var sheet in bySheet.Keys)
        {
            var h = headers[sheet];
            var probedCols = h.Where(kv => wantedCols[sheet].Contains(kv.Value)).ToList();
            var list = new List<(string, Dictionary<string, string>)>();
            foreach (var (_, cells) in rows[sheet])
            {
                var key = cells.GetValueOrDefault(2, string.Empty);
                var byName = probedCols.ToDictionary(
                    kv => kv.Value,
                    kv => cells.GetValueOrDefault(kv.Key, string.Empty),
                    StringComparer.Ordinal
                );
                list.Add((key, byName));
            }
            yield return (sheet, list);
        }
    }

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
