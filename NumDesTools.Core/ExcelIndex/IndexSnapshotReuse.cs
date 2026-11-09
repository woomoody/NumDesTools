namespace NumDesTools.ExcelIndex;

/// <summary>
/// 保持旧快照不可变的按值列表结构共享。不缓存工作簿、不增加磁盘格式或第二套查询。
/// 压紧不再使用的路径/Sheet 名池；只有包含被删除/重扫文件或 ID 被重排的列表需要复制。
/// </summary>
internal static class IndexSnapshotReuse
{
    internal static void CopyUnchanged(
        ExcelSearchIndex previous,
        ExcelSearchIndex target,
        HashSet<string> currentFiles,
        HashSet<string> retainedFiles,
        CancellationToken ct
    )
    {
        target.Files = previous.Files.Where(currentFiles.Contains).ToList();
        target.RebuildLookups();
        var remap = new int[previous.Files.Count];
        for (var i = 0; i < remap.Length; i++)
            remap[i] =
                retainedFiles.Contains(previous.Files[i])
                && target.FileIds.TryGetValue(previous.Files[i], out var id)
                    ? id
                    : -1;

        // 从保留文件的元数据标记活跃名称，包含没有命中的空 sheet；不能整池继承旧名称。
        var sheetRemap = new int[previous.Sheets.Count];
        Array.Fill(sheetRemap, -1);
        foreach (var (fid, sid) in previous.AllSheets)
        {
            ct.ThrowIfCancellationRequested();
            if ((uint)fid < (uint)remap.Length && remap[fid] >= 0 && (uint)sid < (uint)sheetRemap.Length)
                sheetRemap[sid] = sid;
        }
        for (var sid = 0; sid < sheetRemap.Length; sid++)
            if (sheetRemap[sid] >= 0)
            {
                sheetRemap[sid] = target.Sheets.Count;
                target.SheetIds[previous.Sheets[sid]] = target.Sheets.Count;
                target.Sheets.Add(previous.Sheets[sid]);
            }

        var knownPairs = new HashSet<(int, int)>();
        foreach (var (fid, sid) in previous.AllSheets)
            if ((uint)fid < (uint)remap.Length && remap[fid] >= 0 && (uint)sid < (uint)sheetRemap.Length)
            {
                var pair = (remap[fid], sheetRemap[sid]);
                if (knownPairs.Add(pair))
                    target.AllSheets.Add(pair);
            }

        int MapHitSheet(CellHit hit)
        {
            var sid = sheetRemap[hit.SheetId];
            if (sid < 0)
            {
                // 公开/旧缓存的 AllSheets 可能缺项：在已有命中遍历中修复，不额外全扫命中。
                sid = sheetRemap[hit.SheetId] = target.Sheets.Count;
                target.SheetIds[previous.Sheets[hit.SheetId]] = sid;
                target.Sheets.Add(previous.Sheets[hit.SheetId]);
            }
            var pair = (remap[hit.FileId], sid);
            if (knownPairs.Add(pair))
                target.AllSheets.Add(pair);
            return sid;
        }

        target.Exact = new Dictionary<string, List<CellHit>>(
            previous.Exact.Count,
            StringComparer.Ordinal
        );
        foreach (var (value, hits) in previous.Exact)
        {
            ct.ThrowIfCancellationRequested();
            var share = true;
            foreach (var hit in hits)
            {
                if (
                    (uint)hit.FileId >= (uint)remap.Length
                    || remap[hit.FileId] != hit.FileId
                    || (uint)hit.SheetId >= (uint)sheetRemap.Length
                    || MapHitSheet(hit) != hit.SheetId
                )
                {
                    share = false;
                    break;
                }
            }
            if (share)
            {
                target.Exact[value] = hits;
                continue;
            }
            List<CellHit>? copied = null;
            foreach (var hit in hits)
            {
                if (
                    (uint)hit.FileId >= (uint)remap.Length
                    || remap[hit.FileId] < 0
                    || (uint)hit.SheetId >= (uint)sheetRemap.Length
                )
                    continue;
                copied ??= new List<CellHit>();
                copied.Add(hit with { FileId = remap[hit.FileId], SheetId = MapHitSheet(hit) });
            }
            if (copied != null)
                target.Exact[value] = copied;
        }
        foreach (var rel in retainedFiles)
            if (previous.FileMd5.TryGetValue(rel, out var md5))
                target.FileMd5[rel] = md5;
    }
}
