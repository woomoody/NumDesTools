using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using MiniExcelLibs;
using MiniExcelLibs.OpenXml;

namespace NumDesTools.ExcelIndex;

/// <summary>并行构建/增量更新搜索索引</summary>
internal class ExcelIndexBuilder
{
    private readonly string _excelsRoot;
    private readonly OpenXmlConfiguration _miniExcelConfig;

    /// <summary>
    /// 测试用 seam：覆盖文件列表收集，返回绝对路径数组。
    /// 生产代码保持 null，走真实 SelfExcelFileCollector 路径。
    /// </summary>
    internal Func<string[]>? FileListOverride;

    /// <summary>
    /// 测试用 seam：覆盖真实文件扫描。
    /// 签名：(absPath, bag) → 向 bag 写入命中记录。
    /// 生产代码保持 null，走真实 MiniExcel 路径。
    /// </summary>
    internal Action<
        string,
        ConcurrentBag<(string relPath, string sheet, string val, int row, int col, string md5)>
    >? ScanOverride;

    /// <summary>测试观察点：只计数真实 MD5 读取，不能替换摘要或跳过文件 IO。</summary>
    internal Action<string>? HashingFile;

    public ExcelIndexBuilder(string excelsRoot, OpenXmlConfiguration? miniExcelConfig = null)
    {
        _excelsRoot = Path.GetFullPath(excelsRoot);
        _miniExcelConfig =
            miniExcelConfig ?? new OpenXmlConfiguration { EnableSharedStringCache = false };
    }

    /// <summary>
    /// 构建或增量更新索引。
    /// existing != null 时只重扫 MD5 变化的文件，其余从 existing 迁移。
    /// </summary>
    public ExcelSearchIndex Build(
        ExcelSearchIndex? existing = null,
        IProgress<(int done, int total)>? progress = null,
        CancellationToken ct = default
    )
    {
        ct.ThrowIfCancellationRequested();
        if (existing != null && !existing.MatchesRoot(_excelsRoot))
            existing = null;
        var files =
            FileListOverride != null
                ? FileListOverride()
                : new SelfExcelFileCollector(_excelsRoot).GetAllExcelFilesPath();
        return BuildFiles(existing, files, progress, ct, retryOnly: false);
    }

    /// <summary>后台失败重试只触碰失败文件，不枚举/计算整个项目的 MD5。</summary>
    public ExcelSearchIndex RetryFailedFiles(
        ExcelSearchIndex existing,
        CancellationToken ct = default
    )
    {
        ct.ThrowIfCancellationRequested();
        if (!existing.MatchesRoot(_excelsRoot))
            throw new ArgumentException("Index belongs to another project.", nameof(existing));
        var files = existing
            .FileMd5.Keys.Concat(existing.FailedFiles.Keys)
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .Select(rel => Path.Combine(_excelsRoot, rel.Replace('/', Path.DirectorySeparatorChar)))
            .ToArray();
        return BuildFiles(existing, files, null, ct, retryOnly: true);
    }

    private ExcelSearchIndex BuildFiles(
        ExcelSearchIndex? existing,
        string[] files,
        IProgress<(int done, int total)>? progress,
        CancellationToken ct,
        bool retryOnly
    )
    {
        var total = files.Length;
        var done = 0;

        // 定时重试跳过健康文件，正常构建仍验证整个项目的完整 MD5。
        // 发现变化时保留该完整版本作为扫描前版本，避免同一文件连续 hash 两次。
        var beforeScan = new Dictionary<string, (long Length, DateTime LastWriteUtc, string Md5)>(
            StringComparer.OrdinalIgnoreCase
        );
        var toRebuild = files
            .Where(f =>
                retryOnly
                    ? existing!.FailedFiles.ContainsKey(ToRelative(f))
                    : NeedsRebuild(f, existing, beforeScan, ct)
            )
            .ToArray();

        ct.ThrowIfCancellationRequested();
        // 内容都没变（Excel 启动、只是保存/touch、git 切回同一内容）时直接复用旧索引，
        // 省掉 178 万 key 的全量迁移、排序和 70MB 磁盘缓存重写（合计约 3s，峰值内存翻倍）
        if (
            existing is { IsComplete: true }
            && toRebuild.Length == 0
            && existing.FileMd5.Count == files.Length
        )
            return existing;

        var newIndex = new ExcelSearchIndex { BuiltAt = DateTime.UtcNow, ExcelsRoot = _excelsRoot };

        // 并行扫需要重建的文件
        var failedFiles = new ConcurrentDictionary<string, IndexFileFailure>(
            StringComparer.OrdinalIgnoreCase
        );
        var successfulFiles = new ConcurrentDictionary<string, FileScanResult>(
            StringComparer.OrdinalIgnoreCase
        );
        Parallel.ForEach(
            toRebuild,
            new ParallelOptions
            {
                MaxDegreeOfParallelism = 4, // 实测：491个小文件场景下文件打开开销主导，核心数(28)反而比4慢58%
                CancellationToken = ct,
            },
            file =>
            {
                var fileHits = new ConcurrentBag<(string, string, string, int, int, string)>();
                try
                {
                    var before = beforeScan.TryGetValue(file, out var discovered)
                        ? discovered
                        : FileVersion(file);
                    // Sheet metadata is independent of cell eligibility and must retain
                    // workbook order, including empty, filtered and # sheets.
                    var sheets = ScanOverride == null ? MiniExcel.GetSheetNames(file).ToArray() : null;
                    if (ScanOverride != null)
                        ScanOverride(file, fileHits);
                    else
                        ScanFileCore(file, fileHits, before.Md5, ct);
                    ct.ThrowIfCancellationRequested();
                    if (before != FileVersion(file))
                        throw new IOException("文件在索引扫描期间发生变化，已丢弃本次结果");
                    var rel = ToRelative(file);
                    successfulFiles[rel] = new FileScanResult(before.Md5, fileHits,
                        sheets ?? fileHits.Select(hit => hit.Item2).Distinct().ToArray());
                }
                catch (Exception ex)
                    when (ex is not OperationCanceledException and not OutOfMemoryException)
                {
                    // 单文件是提交边界：任何 sheet 失败都丢弃本次临时命中。
                    failedFiles[file] = new IndexFileFailure(
                        existing?.FileMd5.ContainsKey(ToRelative(file)) == true,
                        ex.GetType().Name,
                        ex.Message,
                        DateTime.UtcNow
                    );
                }
                var cur = Interlocked.Increment(ref done);
                progress?.Report((cur, total));
            }
        );

        // 发布后命中列表只读；只复制字典，未受影响的列表结构共享。
        // 成功重扫的文件整体替换，失败文件仍保留上次完整结果。
        if (existing != null)
            IndexSnapshotReuse.CopyUnchanged(
                existing,
                newIndex,
                files.Select(ToRelative).ToHashSet(StringComparer.OrdinalIgnoreCase),
                files
                    .Where(f => !successfulFiles.ContainsKey(ToRelative(f)))
                    .Select(ToRelative)
                    .ToHashSet(StringComparer.OrdinalIgnoreCase),
                ct
            );
        foreach (var (file, failure) in failedFiles)
            newIndex.FailedFiles[ToRelative(file)] = failure;

        // 单线程按完整文件提交命中和指纹；空文件同样提交，不复制第二份全局 bag。
        var knownPairs = new HashSet<(int, int)>(newIndex.AllSheets);
        foreach (var (relPath, scanned) in successfulFiles)
        {
            ct.ThrowIfCancellationRequested();
            if (!newIndex.FileIds.TryGetValue(relPath, out var fileId))
            {
                fileId = newIndex.Files.Count;
                newIndex.Files.Add(relPath);
                newIndex.FileIds[relPath] = fileId;
            }
            foreach (var sheet in scanned.Sheets)
            {
                if (!newIndex.SheetIds.TryGetValue(sheet, out var sheetId))
                {
                    sheetId = newIndex.Sheets.Count;
                    newIndex.Sheets.Add(sheet);
                    newIndex.SheetIds[sheet] = sheetId;
                }
                var pair = (fileId, sheetId);
                if (knownPairs.Add(pair))
                    newIndex.AllSheets.Add(pair);
            }
            foreach (var (_, sheet, val, row, col, _) in scanned.Hits)
            {
                AddHit(newIndex, relPath, sheet, val, row, col, existing);
                var pair = (newIndex.FileIds[relPath], newIndex.SheetIds[sheet]);
                if (knownPairs.Add(pair))
                    newIndex.AllSheets.Add(pair);
            }
            newIndex.FileMd5[relPath] = scanned.Md5;
            // 边提交边释放扫描缓冲，排序/序列化阶段不再保留另一整份命中 tuple。
            scanned.Hits.Clear();
            successfulFiles.TryRemove(relPath, out _);
        }

        ct.ThrowIfCancellationRequested();
        if (existing != null)
            newIndex.ReuseSortedKeys(existing);
        ct.ThrowIfCancellationRequested();
        return newIndex;
    }

    private sealed record FileScanResult(
        string Md5,
        ConcurrentBag<(string, string, string, int, int, string)> Hits,
        string[] Sheets
    );

    // ── 私有方法 ─────────────────────────────────────────────────────────────

    private bool NeedsRebuild(
        string absPath,
        ExcelSearchIndex? existing,
        Dictionary<string, (long Length, DateTime LastWriteUtc, string Md5)> beforeScan,
        CancellationToken ct
    )
    {
        ct.ThrowIfCancellationRequested();
        if (existing == null)
            return true;
        var rel = ToRelative(absPath);
        if (
            existing.FailedFiles.ContainsKey(rel)
            || !existing.FileMd5.TryGetValue(rel, out var oldMd5)
        )
            return true;
        try
        {
            var version = FileVersion(absPath);
            if (version.Md5 == oldMd5)
                return false;
            beforeScan[absPath] = version;
            return true;
        }
        catch
        {
            return true;
        }
    }

    private static bool IncludeSheet(string sheetName) =>
        !sheetName.Contains('#') && !(sheetName.Contains("Sheet") && sheetName != "Sheet1");

    private void ScanFile(
        string absPath,
        ConcurrentBag<(string, string, string, int, int, string)> bag
    ) => ScanFileCore(absPath, bag, ComputeMd5(absPath), CancellationToken.None);

    private void ScanFileCore(
        string absPath,
        ConcurrentBag<(string, string, string, int, int, string)> bag,
        string md5,
        CancellationToken ct
    )
    {
        // 快速扫描与 MiniExcel 逐格一致（FastIndexScanParityTests 覆盖全部配置表）；
        // 它不支持的文件整份交回 MiniExcel，保证结果只多快、不多变
        var relPath = ToRelative(absPath);
        try
        {
            FastIndexScan.Scan(
                absPath,
                IncludeSheet,
                (sheet, val, row, col) =>
                {
                    ct.ThrowIfCancellationRequested();
                    if (row >= 4 && col >= 2)
                        bag.Add((relPath, sheet, val, row, col, md5));
                }
            );
        }
        catch (Exception ex)
            when (ex is not OperationCanceledException and not OutOfMemoryException)
        {
            bag.Clear(); // 快速扫描的半份记录不能与 fallback 混用。
            ScanFileMiniExcelCore(absPath, bag, md5, ct);
            return;
        }
    }

    internal void ScanFileMiniExcel(
        string absPath,
        ConcurrentBag<(string, string, string, int, int, string)> bag
    ) => ScanFileMiniExcelCore(absPath, bag, ComputeMd5(absPath), CancellationToken.None);

    private void ScanFileMiniExcelCore(
        string absPath,
        ConcurrentBag<(string, string, string, int, int, string)> bag,
        string md5,
        CancellationToken ct
    )
    {
        var relPath = ToRelative(absPath);
        var sheetNames = MiniExcel.GetSheetNames(absPath);

        foreach (var sheetName in sheetNames)
        {
            ct.ThrowIfCancellationRequested();
            if (!IncludeSheet(sheetName))
                continue;

            var rows = MiniExcel.Query(
                absPath,
                sheetName: sheetName,
                configuration: _miniExcelConfig
            );

            int rowIdx = 1;
            foreach (IDictionary<string, object> row in rows)
            {
                ct.ThrowIfCancellationRequested();
                if (rowIdx >= 4) // 跳过前3行标题
                {
                    int colIdx = 1;
                    foreach (var cell in row)
                    {
                        if (colIdx >= 2) // 跳过第1列注释列
                        {
                            var val = cell.Value?.ToString();
                            if (!string.IsNullOrEmpty(val))
                                bag.Add((relPath, sheetName, val, rowIdx, colIdx, md5));
                        }
                        colIdx++;
                    }
                }
                rowIdx++;
            }
        }
    }

    private static void AddHit(
        ExcelSearchIndex idx,
        string relPath,
        string sheet,
        string val,
        int row,
        int col,
        ExcelSearchIndex? previous = null
    )
    {
        if (!idx.FileIds.TryGetValue(relPath, out var fid))
        {
            fid = idx.Files.Count;
            idx.Files.Add(relPath);
            idx.FileIds[relPath] = fid;
        }
        if (!idx.SheetIds.TryGetValue(sheet, out var sid))
        {
            sid = idx.Sheets.Count;
            idx.Sheets.Add(sheet);
            idx.SheetIds[sheet] = sid;
        }
        var hit = new CellHit(fid, sid, row, col);
        if (!idx.Exact.TryGetValue(val, out var list))
        {
            list = new List<CellHit>(2);
            idx.Exact[val] = list;
        }
        else if (
            previous != null
            && previous.Exact.TryGetValue(val, out var shared)
            && ReferenceEquals(shared, list)
        )
        {
            // 新文件也可能写入未变化文件的 key；绝不能向共享的旧快照追加。
            list = new List<CellHit>(list);
            idx.Exact[val] = list;
        }
        list.Add(hit);
    }

    private string ToRelative(string absPath)
    {
        var root = _excelsRoot.TrimEnd(Path.DirectorySeparatorChar) + Path.DirectorySeparatorChar;
        return absPath.StartsWith(root, StringComparison.OrdinalIgnoreCase)
            ? absPath[root.Length..].Replace('\\', '/')
            : absPath;
    }

    private (long Length, DateTime LastWriteUtc, string Md5) FileVersion(string path)
    {
        var info = new FileInfo(path);
        return (info.Length, info.LastWriteTimeUtc, ComputeMd5(path));
    }

    private string ComputeMd5(string path)
    {
        HashingFile?.Invoke(path);
        using var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        using var md5 = System.Security.Cryptography.MD5.Create();
        return BitConverter.ToString(md5.ComputeHash(fs)).Replace("-", "");
    }
}
