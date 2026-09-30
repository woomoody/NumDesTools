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
        var files =
            FileListOverride != null
                ? FileListOverride()
                : new SelfExcelFileCollector(_excelsRoot).GetAllExcelFilesPath();
        var total = files.Length;
        var done = 0;

        // 确定需要重扫的文件（MD5 变化或新增）
        var toRebuild = files.Where(f => NeedsRebuild(f, existing)).ToArray();

        // 内容都没变（Excel 启动、只是保存/touch、git 切回同一内容）时直接复用旧索引，
        // 省掉 178 万 key 的全量迁移、排序和 70MB 磁盘缓存重写（合计约 3s，峰值内存翻倍）
        if (existing != null && toRebuild.Length == 0 && existing.FileMd5.Count == files.Length)
            return existing;

        var newIndex = new ExcelSearchIndex { BuiltAt = DateTime.UtcNow, ExcelsRoot = _excelsRoot };

        // 把未变化文件的命中从 existing 迁移进 newIndex
        if (existing != null)
            MergeUnchanged(
                existing,
                files.Except(toRebuild, StringComparer.OrdinalIgnoreCase),
                newIndex
            );

        // 并行扫需要重建的文件
        var bag =
            new ConcurrentBag<(
                string relPath,
                string sheet,
                string val,
                int row,
                int col,
                string md5
            )>();
        var scanFunc = ScanOverride ?? ((f, b) => ScanFile(f, b));
        Parallel.ForEach(
            toRebuild,
            new ParallelOptions
            {
                MaxDegreeOfParallelism = 4, // 实测：491个小文件场景下文件打开开销主导，核心数(28)反而比4慢58%
                CancellationToken = ct,
            },
            file =>
            {
                scanFunc(file, bag);
                var cur = Interlocked.Increment(ref done);
                progress?.Report((cur, total));
            }
        );

        // 单线程合并 bag → newIndex（避免 Dictionary 并发写）
        var knownPairs = new HashSet<(int, int)>();
        foreach (var (relPath, sheet, val, row, col, md5) in bag)
        {
            AddHit(newIndex, relPath, sheet, val, row, col);
            newIndex.FileMd5[relPath] = md5;
            if (
                newIndex.FileIds.TryGetValue(relPath, out var fid)
                && newIndex.SheetIds.TryGetValue(sheet, out var sid)
                && knownPairs.Add((fid, sid))
            )
                newIndex.AllSheets.Add((fid, sid));
        }

        return newIndex;
    }

    // ── 私有方法 ─────────────────────────────────────────────────────────────

    private bool NeedsRebuild(string absPath, ExcelSearchIndex? existing)
    {
        if (existing == null)
            return true;
        var rel = ToRelative(absPath);
        if (!existing.FileMd5.TryGetValue(rel, out var oldMd5))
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
    )
    {
        // 快速扫描与 MiniExcel 逐格一致（FastIndexScanParityTests 覆盖全部配置表）；
        // 它不支持的文件整份交回 MiniExcel，保证结果只多快、不多变
        List<(string Sheet, string Val, int Row, int Col)> hits = [];
        try
        {
            FastIndexScan.Scan(
                absPath,
                IncludeSheet,
                (sheet, val, row, col) =>
                {
                    if (row >= 4 && col >= 2)
                        hits.Add((sheet, val, row, col));
                }
            );
        }
        catch
        {
            ScanFileMiniExcel(absPath, bag);
            return;
        }
        try
        {
            var relPath = ToRelative(absPath);
            var md5 = ComputeMd5(absPath);
            foreach (var (sheet, val, row, col) in hits)
                bag.Add((relPath, sheet, val, row, col, md5));
        }
        catch
        { /* 单文件失败不中断整体 */
        }
    }

    internal void ScanFileMiniExcel(
        string absPath,
        ConcurrentBag<(string, string, string, int, int, string)> bag
    )
    {
        try
        {
            var relPath = ToRelative(absPath);
            var md5 = ComputeMd5(absPath);
            var sheetNames = MiniExcel.GetSheetNames(absPath);

            foreach (var sheetName in sheetNames)
            {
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
        catch
        { /* 单文件失败不中断整体 */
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

    private static string ComputeMd5(string path)
    {
        using var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        using var md5 = System.Security.Cryptography.MD5.Create();
        return BitConverter.ToString(md5.ComputeHash(fs)).Replace("-", "");
    }
}
