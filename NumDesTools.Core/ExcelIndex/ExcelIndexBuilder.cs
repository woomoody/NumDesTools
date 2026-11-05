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

    public ExcelIndexBuilder(string excelsRoot, OpenXmlConfiguration? miniExcelConfig = null)
    {
        _excelsRoot = excelsRoot;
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

        // 定时重试跳过健康文件，正常构建仍验证整个项目的变化。
        var toRebuild = files
            .Where(f =>
                retryOnly
                    ? existing!.FailedFiles.ContainsKey(ToRelative(f))
                    : NeedsRebuild(f, existing)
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
                    var before = FileVersion(file);
                    if (ScanOverride != null)
                        ScanOverride(file, fileHits);
                    else
                        ScanFileCore(file, fileHits, before.Md5, ct);
                    ct.ThrowIfCancellationRequested();
                    if (before != FileVersion(file))
                        throw new IOException("文件在索引扫描期间发生变化，已丢弃本次结果");
                    var rel = ToRelative(file);
                    successfulFiles[rel] = new FileScanResult(before.Md5, fileHits);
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

        // 一次迁移未改变及失败文件，避免每个失败都遍历整份大索引。
        if (existing != null)
            MergeUnchanged(
                existing,
                files.Where(f => !successfulFiles.ContainsKey(ToRelative(f))),
                newIndex
            );
        foreach (var (file, failure) in failedFiles)
            newIndex.FailedFiles[ToRelative(file)] = failure;

        // 单线程按完整文件提交命中和指纹；空文件同样提交，不复制第二份全局 bag。
        var knownPairs = new HashSet<(int, int)>(newIndex.AllSheets);
        foreach (var (relPath, scanned) in successfulFiles)
        {
            ct.ThrowIfCancellationRequested();
            foreach (var (_, sheet, val, row, col, _) in scanned.Hits)
            {
                AddHit(newIndex, relPath, sheet, val, row, col);
                var pair = (newIndex.FileIds[relPath], newIndex.SheetIds[sheet]);
                if (knownPairs.Add(pair))
                    newIndex.AllSheets.Add(pair);
            }
            newIndex.FileMd5[relPath] = scanned.Md5;
        }

        ct.ThrowIfCancellationRequested();
        return newIndex;
    }

    private sealed record FileScanResult(
        string Md5,
        ConcurrentBag<(string, string, string, int, int, string)> Hits
    );

    // ── 私有方法 ─────────────────────────────────────────────────────────────

    private bool NeedsRebuild(string absPath, ExcelSearchIndex? existing)
    {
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
            return ComputeMd5(absPath) != oldMd5;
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

    private void MergeUnchanged(
        ExcelSearchIndex existing,
        IEnumerable<string> unchangedAbs,
        ExcelSearchIndex target
    )
    {
        var unchangedRels = unchangedAbs
            .Select(ToRelative)
            .ToHashSet(StringComparer.OrdinalIgnoreCase);

        // 预先把 rel→fileId 转成 int set，内循环只做 int 比较，无 GC
        var unchangedFileIds = unchangedRels
            .Select(rel => existing.FileIds.TryGetValue(rel, out var id) ? id : -1)
            .Where(id => id >= 0)
            .ToHashSet();

        // 把 existing 中属于未变化文件的命中迁移到 target
        foreach (var (val, hits) in existing.Exact)
        {
            foreach (var hit in hits)
            {
                if (!unchangedFileIds.Contains(hit.FileId))
                    continue;

                var rel = hit.FileId < existing.Files.Count ? existing.Files[hit.FileId] : "";
                var sheet = hit.SheetId < existing.Sheets.Count ? existing.Sheets[hit.SheetId] : "";
                AddHit(target, rel, sheet, val, hit.Row, hit.Col);
            }
        }

        // 迁移 MD5 快照
        foreach (var rel in unchangedRels)
            if (existing.FileMd5.TryGetValue(rel, out var md5))
                target.FileMd5[rel] = md5;

        // 迁移 AllSheets（搜索 Sheet 名依赖此字段，缺失导致未变化文件的 Sheet 搜不到）
        var knownPairs = new HashSet<(int, int)>(target.AllSheets);
        foreach (var (fid, sid) in existing.AllSheets)
        {
            if (fid >= existing.Files.Count || sid >= existing.Sheets.Count)
                continue;
            var rel = existing.Files[fid];
            var sheet = existing.Sheets[sid];
            if (!unchangedRels.Contains(rel))
                continue;
            if (!target.FileIds.TryGetValue(rel, out var newFid))
                continue;
            if (!target.SheetIds.TryGetValue(sheet, out var newSid))
                continue;
            if (knownPairs.Add((newFid, newSid)))
                target.AllSheets.Add((newFid, newSid));
        }
    }

    private static void AddHit(
        ExcelSearchIndex idx,
        string relPath,
        string sheet,
        string val,
        int row,
        int col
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
        list.Add(hit);
    }

    private string ToRelative(string absPath)
    {
        var root = _excelsRoot.TrimEnd(Path.DirectorySeparatorChar) + Path.DirectorySeparatorChar;
        return absPath.StartsWith(root, StringComparison.OrdinalIgnoreCase)
            ? absPath[root.Length..].Replace('\\', '/')
            : absPath;
    }

    private static (long Length, DateTime LastWriteUtc, string Md5) FileVersion(string path)
    {
        var info = new FileInfo(path);
        return (info.Length, info.LastWriteTimeUtc, ComputeMd5(path));
    }

    private static string ComputeMd5(string path)
    {
        using var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        using var md5 = System.Security.Cryptography.MD5.Create();
        return BitConverter.ToString(md5.ComputeHash(fs)).Replace("-", "");
    }
}
