using LibGit2Sharp;
using NumDesTools.Editing;
using OfficeOpenXml;

namespace NumDesTools.ConflictResolver;

/// <summary>
/// 将用户的选择写回目标文件，保留原文件所有格式。
/// 写回策略：以 OURS 文件为基础，按冲突选择定向修改单元格 / 追加行 / 标记删除行。
/// 不重建文件——直接用 EPPlus 在原文件上操作，样式/公式/列宽完整保留。
/// </summary>
public static class ConflictApplier
{
    /// <summary>
    /// Resolves an xlsx conflict when SOURCE's table semantics are already in TARGET.
    /// The TARGET index blob is copied byte-for-byte; EPPlus is never used to save it.
    /// </summary>
    public static bool TryResolveSemanticNoOp(string repoRoot, string relativePath)
    {
        if (!ConflictFileTypes.IsDiffableTable(relativePath))
            return false;

        var normalizedPath = relativePath.Replace('\\', '/');
        using var repo = new Repository(repoRoot);
        var conflict = repo.Index.Conflicts[normalizedPath];
        if (conflict?.Ancestor is null || conflict.Ours is null || conflict.Theirs is null)
            return false;

        var tempDirectory = Path.Combine(
            Path.GetTempPath(),
            "NumDesSemanticNoOp",
            Guid.NewGuid().ToString("N")
        );
        Directory.CreateDirectory(tempDirectory);
        var basePath = Path.Combine(tempDirectory, "base.xlsx");
        var sourcePath = Path.Combine(tempDirectory, "source.xlsx");
        var targetPath = Path.Combine(tempDirectory, "target.xlsx");
        var workingPath = Path.Combine(
            repoRoot,
            relativePath.Replace('/', Path.DirectorySeparatorChar)
        );

        try
        {
            var targetVersion = FileVersionSnapshot.Capture(workingPath);
            WriteBlob(repo, conflict.Ancestor, basePath);
            WriteBlob(repo, conflict.Theirs, sourcePath);
            WriteBlob(repo, conflict.Ours, targetPath);

            if (!ExcelConflictDiffer.IsSemanticNoOp(basePath, sourcePath, targetPath))
                return false;

            var write = XlsxEditor.AtomicFileWriter.Write(
                workingPath,
                temp => File.Copy(targetPath, temp),
                targetVersion
            );
            if (!write.Succeeded)
                return false;
            repo.Index.Add(normalizedPath);
            repo.Index.Write();
            AppendMergeMsg(repoRoot, Path.GetFileName(relativePath));
            return true;
        }
        finally
        {
            try
            {
                Directory.Delete(tempDirectory, recursive: true);
            }
            catch { }
        }
    }

    public static void Apply(FileDiff diff, string outPath, bool gitAdd = true)
    {
        if (diff.HasUnsafeKeyConflicts)
            throw new InvalidOperationException(
                "存在重复主键，必须先修复源表并重新比对；已阻止写回和 git add。\n"
                    + string.Join("\n", diff.StructuralConflicts.Take(10))
            );
        // 未决 sheet 属于配置冲突；任何入口均不得写回或 git add。
        if (diff.HasUnresolved)
            throw new InvalidOperationException(
                "仍有未确认的行或 sheet 决策，已阻止写回和 git add。"
            );

        if (
            !diff.SourceVersions.Any(v => v.Exists && v.IsFor(diff.OursPath))
            || !diff.SourceVersions.Any(v => v.Exists && v.IsFor(diff.TheirsPath))
        )
            throw new InvalidOperationException("缺少比对时的来源版本，请重新比对。");
        var targetVersion =
            diff.TargetVersion?.IsFor(outPath) == true
                ? diff.TargetVersion
                : FileVersionSnapshot.ExpectAbsent(outPath);
        foreach (var version in diff.SourceVersions)
            version.EnsureUnchanged("来源");
        targetVersion.EnsureUnchanged("目标");

        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        using var pkg = new ExcelPackage(new FileInfo(diff.OursPath));

        foreach (var sheetDiff in diff.Sheets)
        {
            if (!sheetDiff.HasConflict)
                continue;

            var sheet = pkg.Workbook.Worksheets[sheetDiff.SheetName];
            if (sheet?.Dimension == null)
                continue;

            // 建立 key → 行号 映射（表头在第2行，数据从第3行起）
            var keyColIdx = FindKeyColIndex(sheet);
            var keyToRow = BuildKeyRowMap(sheet, keyColIdx);

            var allCols = sheetDiff.AllColumns;

            // 1. 先处理 Modified（只改单元格值，不影响行号）
            foreach (var rc in sheetDiff.Rows)
            {
                if (rc.DiffType == RowDiffType.Modified)
                    ApplyModifiedRow(sheet, rc, keyToRow, allCols);
            }

            // 2. 按 THEIRS 顺序插入 OnlyTheirs 行（保留行间相对位置）
            InsertTheirsRowsInOrder(sheet, sheetDiff, keyToRow, allCols);

            // 3. 确保新增列的 row3(type) / row4(label) 从 THEIRS 文件元数据补全
            EnsureNewColsMeta(sheet, sheetDiff);

            // 4. 最后处理删除行（从大行号到小行号，避免移位影响前面的行号）
            var deleteRows = sheetDiff
                .Rows.Where(rc =>
                    rc.DiffType == RowDiffType.OnlyOurs && rc.RowChoice == ConflictChoice.Theirs
                )
                .Select(rc => keyToRow.TryGetValue(rc.RowKey, out var r) ? r : -1)
                .Where(r => r > 0)
                .OrderByDescending(r => r)
                .ToList();
            foreach (var delRow in deleteRows)
                sheet.DeleteRow(delRow);
        }

        // sheet 级最终决定。只允许明确的保留、复制或删除，不能用一个 bool 混淆方向。
        foreach (var sc in diff.SheetChanges)
        {
            switch (sc.Decision)
            {
                case SheetDecision.KeepOurs:
                    if (pkg.Workbook.Worksheets[sc.SheetName] == null)
                        throw new InvalidOperationException(
                            $"我方没有 sheet「{sc.SheetName}」，无法保留我方。"
                        );
                    break;
                case SheetDecision.KeepTheirs:
                {
                    using var theirsPkg = new ExcelPackage(new FileInfo(diff.TheirsPath));
                    var srcSheet =
                        theirsPkg.Workbook.Worksheets[sc.SheetName]
                        ?? throw new InvalidOperationException(
                            $"对方没有 sheet「{sc.SheetName}」。"
                        );
                    if (pkg.Workbook.Worksheets[sc.SheetName] != null)
                        pkg.Workbook.Worksheets.Delete(sc.SheetName);
                    pkg.Workbook.Worksheets.Add(sc.SheetName, srcSheet);
                    break;
                }
                case SheetDecision.Delete:
                    if (pkg.Workbook.Worksheets[sc.SheetName] != null)
                        pkg.Workbook.Worksheets.Delete(sc.SheetName);
                    break;
                default:
                    throw new InvalidOperationException(
                        $"sheet「{sc.SheetName}」尚未决定，不能写回。"
                    );
            }
        }

        // Normalization can collapse incoming keys (for example " 1 " becomes 1).
        // Check the whole result before publishing, not just rows changed in ours.
        foreach (var sheet in pkg.Workbook.Worksheets)
            if (sheet.Dimension != null && ExcelConflictDiffer.IsConflictSheet(sheet.Name))
                BuildKeyRowMap(sheet, FindKeyColIndex(sheet));

        var write = XlsxEditor.AtomicFileWriter.Write(
            outPath,
            temp =>
            {
                pkg.SaveAs(new FileInfo(temp));
                Xlsx.EpplusStyleRepair.FixDanglingNamedStyles(temp);
                foreach (var version in diff.SourceVersions)
                    version.EnsureUnchanged("来源");
            },
            targetVersion
        );
        if (!write.Succeeded)
            throw new InvalidOperationException(
                "安全写回失败，目标文件未替换，未执行 git add。",
                write.Error
            );

        if (gitAdd)
            GitAdd(outPath);
    }

    // ── 定向修改 Modified 行 ────────────────────────────────────────────────

    private static void ApplyModifiedRow(
        ExcelWorksheet sheet,
        RowConflict rc,
        Dictionary<string, int> keyToRow,
        List<string> allColumns
    )
    {
        if (!keyToRow.TryGetValue(rc.RowKey, out var rowIdx))
            return;

        foreach (var cell in rc.Cells)
        {
            if (cell.Choice != ConflictChoice.Theirs)
                continue;

            var colIdx = FindOrCreateHeaderCol(sheet, cell.ColName, allColumns);
            // 冲突 diff 引擎内部按 string 比较，数字也会被读成字符串；写回时归一化一次，
            // 避免把本该是数字的值(如 id)固化成 sharedStrings 里的文本。
            CellValueNormalizer.ApplyTo(sheet.Cells[rowIdx, colIdx], cell.TheirsValue?.ToString());
        }
    }

    // ── 按 THEIRS 顺序在正确位置插入 OnlyTheirs 行 ───────────────────────────

    /// <summary>
    /// 按 THEIRS 原始顺序将 OnlyTheirs 行插入到正确位置，而不是追加到末尾。
    /// 使用 EPPlus InsertRow：物理插入新行，下方行整体下移，现有格式完整保留。
    /// 算法：沿 THEIRS 顺序聚合连续新增；统一映射原始物理行，最后一次更新 keyToRow。
    /// </summary>
    private static void InsertTheirsRowsInOrder(
        ExcelWorksheet sheet,
        SheetDiff sheetDiff,
        Dictionary<string, int> keyToRow,
        List<string> allCols
    )
    {
        // 按 THEIRS 原始行索引排序（TheirsRowIndex >= 0 的行）
        var theirsOrdered = sheetDiff
            .Rows.Where(r => r.TheirsRowIndex >= 0)
            .OrderBy(r => r.TheirsRowIndex)
            .ToList();

        if (theirsOrdered.Count == 0)
            return;

        // 如果所有 OnlyTheirs 行都没有 TheirsRowIndex（旧数据兼容）则退回追加末尾
        if (theirsOrdered.All(r => r.DiffType == RowDiffType.OnlyTheirs && r.TheirsRowIndex < 0))
        {
            foreach (
                var rc in sheetDiff.Rows.Where(r =>
                    r.DiffType == RowDiffType.OnlyTheirs && r.RowChoice == ConflictChoice.Theirs
                )
            )
                LegacyAppendTheirsRow(sheet, rc, allCols);
            return;
        }

        var rowMap = new PhysicalRowMap(Math.Max(4, sheet.Dimension.End.Row));
        var anchor = 4;
        var pending = new List<RowConflict>();

        void Flush()
        {
            if (pending.Count == 0)
                return;
            var at = WorksheetRowBatches.InsertAfter(sheet, rowMap, anchor, pending.Count, false);
            foreach (var row in pending)
            {
                // Value normalization can alter NumberFormat. The next inserted row
                // inherits the just-written predecessor, exactly like the old loop.
                for (var col = 1; col <= sheet.Dimension.End.Column; col++)
                    sheet.Cells[at, col].StyleID = sheet.Cells[at - 1, col].StyleID;
                foreach (var (header, val) in row.TheirsFullRow!)
                {
                    if (string.IsNullOrEmpty(header))
                        continue;
                    var col = FindOrCreateHeaderCol(sheet, header, allCols);
                    CellValueNormalizer.ApplyTo(sheet.Cells[at, col], val?.ToString());
                }
                at++;
            }
            pending.Clear();
        }

        // THEIRS can reorder shared rows. Do not reorder physical anchors.
        foreach (var row in theirsOrdered)
        {
            if (row.DiffType != RowDiffType.OnlyTheirs)
            {
                Flush();
                if (keyToRow.TryGetValue(row.RowKey, out var originalRow))
                    anchor = originalRow;
            }
            else if (row.RowChoice == ConflictChoice.Theirs && row.TheirsFullRow != null)
                pending.Add(row);
        }
        Flush();
        // Deletion consumes the same dictionary, remapped only once.
        foreach (var key in keyToRow.Keys.ToArray())
            keyToRow[key] = rowMap.Current(keyToRow[key]);
    }

    // 旧版追加到末尾（仅用于无 TheirsRowIndex 数据的旧 diff 兼容）
    private static void LegacyAppendTheirsRow(
        ExcelWorksheet sheet,
        RowConflict rc,
        List<string> allColumns
    )
    {
        if (rc.TheirsFullRow == null)
            return;

        var lastRow = sheet.Dimension.End.Row + 1;

        foreach (var (header, val) in rc.TheirsFullRow)
        {
            if (string.IsNullOrEmpty(header))
                continue;
            var colIdx = FindOrCreateHeaderCol(sheet, header, allColumns);
            CellValueNormalizer.ApplyTo(sheet.Cells[lastRow, colIdx], val?.ToString());
        }

        var srcRow = lastRow - 1;
        var colCount = sheet.Dimension.End.Column;
        if (srcRow >= 3)
            for (int col = 1; col <= colCount; col++)
                sheet.Cells[lastRow, col].StyleID = sheet.Cells[srcRow, col].StyleID;
    }

    // 补全新增列的 row3(type) / row4(label)
    private static void EnsureNewColsMeta(ExcelWorksheet sheet, SheetDiff sheetDiff)
    {
        var end = sheet.Dimension.End.Column;
        for (int col = 1; col <= end; col++)
        {
            var colName = sheet.Cells[2, col].Value?.ToString() ?? string.Empty;
            if (string.IsNullOrEmpty(colName))
                continue;

            if (
                sheet.Cells[3, col].Value == null
                && sheetDiff.TypeRow.TryGetValue(colName, out var t)
                && !string.IsNullOrEmpty(t)
            )
                sheet.Cells[3, col].Value = t;
            if (
                sheet.Cells[4, col].Value == null
                && sheetDiff.LabelRow.TryGetValue(colName, out var l)
                && !string.IsNullOrEmpty(l)
            )
                sheet.Cells[4, col].Value = l;
        }
    }

    // 在 row2 查找列名，找不到则按 SheetDiff.AllColumns 顺序插入到正确位置
    private static int FindOrCreateHeaderCol(
        ExcelWorksheet sheet,
        string colName,
        List<string>? allColumns = null
    )
    {
        var end = sheet.Dimension.End.Column;
        for (int col = 1; col <= end; col++)
            if (sheet.Cells[2, col].Value?.ToString() is { } header
                && ExcelConflictDiffer.CanonicalHeader(header) == colName)
                return col;

        // 找插入位置：在 allColumns 中找到此列左侧最近的已存在列
        int insertAfterCol = end; // 默认追加到末尾
        if (allColumns != null)
        {
            var idx = allColumns.IndexOf(colName);
            if (idx > 0)
            {
                // 向左找最近已存在于 sheet 的列
                for (int i = idx - 1; i >= 0; i--)
                {
                    var anchor = allColumns[i];
                    for (int c = 1; c <= end; c++)
                    {
                        if (sheet.Cells[2, c].Value?.ToString() is { } header
                            && ExcelConflictDiffer.CanonicalHeader(header) == anchor)
                        {
                            insertAfterCol = c;
                            goto found;
                        }
                    }
                }
                found:
                ;
            }
        }

        // 在 insertAfterCol 之后插入一列
        var newCol = insertAfterCol + 1;
        if (newCol <= sheet.Dimension.End.Column)
            sheet.InsertColumn(newCol, 1);

        sheet.Cells[2, newCol].Value = colName;

        // 复制左侧相邻列的列宽和所有行样式，使新列格式与其他列一致
        var srcCol = insertAfterCol;
        if (srcCol >= 1)
        {
            sheet.Column(newCol).Width = sheet.Column(srcCol).Width;
            var rowEnd = sheet.Dimension.End.Row;
            for (int r = 1; r <= rowEnd; r++)
                sheet.Cells[r, newCol].StyleID = sheet.Cells[r, srcCol].StyleID;
        }

        return newCol;
    }

    // ── 辅助：找 key 列（标准 B 列，或 B 列为注释时用 id 列）─────────────────

    private static int FindKeyColIndex(ExcelWorksheet sheet)
    {
        return ConflictKeyColumn.FindWorksheetColumnIndex(sheet);
    }

    private static Dictionary<string, int> BuildKeyRowMap(ExcelWorksheet sheet, int keyCol)
    {
        var map = new Dictionary<string, int>(StringComparer.Ordinal);
        var duplicates = new HashSet<string>(StringComparer.Ordinal);
        // 与 Differ.dataStartRow 保持一致：行2=header，行3=type，行4=label，行5起=数据
        for (int row = 5; row <= sheet.Dimension.End.Row; row++)
        {
            var key = sheet.Cells[row, keyCol].Value?.ToString();
            if (string.IsNullOrEmpty(key))
                continue;
            if (!map.TryAdd(key, row))
                duplicates.Add(key);
        }
        if (duplicates.Count > 0)
            throw new InvalidOperationException(
                $"冲突文件存在重复 key，禁止自动写回：{string.Join(", ", duplicates.Take(20))}"
            );
        return map;
    }

    // ── Git ─────────────────────────────────────────────────────────────────

    private static void GitAdd(string filePath)
    {
        var repoRoot = SvnGitTools.FindGitRoot(filePath);
        if (repoRoot == null)
            return;
        using var repo = new LibGit2Sharp.Repository(repoRoot);
        var relativePath = Path.GetRelativePath(repoRoot, filePath).Replace('\\', '/');
        repo.Index.Add(relativePath);
        repo.Index.Write();
        AppendMergeMsg(repoRoot, Path.GetFileName(filePath));
    }

    private static void WriteBlob(Repository repo, IndexEntry entry, string outputPath)
    {
        Directory.CreateDirectory(Path.GetDirectoryName(outputPath)!);
        var blob =
            repo.Lookup<Blob>(entry.Id) ?? throw new InvalidOperationException("找不到冲突 blob");
        using var source = blob.GetContentStream();
        using var target = new FileStream(outputPath, FileMode.Create, FileAccess.Write);
        source.CopyTo(target);
    }

    // 把解决的文件名写入当前 git 操作对应的消息文件，确保所有冲突解决场景都有日志
    public static void AppendMergeMsgPublic(string repoRoot, string fileName) =>
        AppendMergeMsg(repoRoot, fileName);

    private static void AppendMergeMsg(string repoRoot, string fileName)
    {
        try
        {
            var line = $"解决冲突（NumDesTools）: {fileName}";
            var git = Path.Combine(repoRoot, ".git");

            // 按 git 操作类型找对应的消息文件：
            //   merge / cherry-pick → MERGE_MSG
            //   rebase (merge mode) → rebase-merge/message
            //   rebase (apply mode) → rebase-apply/msg
            //   其他（兜底）        → 创建 MERGE_MSG
            var candidates = new[]
            {
                Path.Combine(git, "MERGE_MSG"),
                Path.Combine(git, "rebase-merge", "message"),
                Path.Combine(git, "rebase-apply", "msg"),
            };
            var target = candidates.FirstOrDefault(File.Exists) ?? candidates[0]; // 兜底：建 MERGE_MSG

            var existing = File.Exists(target) ? File.ReadAllText(target) : "";
            if (existing.Contains(line))
                return;

            string updated;
            if (!File.Exists(target))
            {
                updated = line;
            }
            else
            {
                // 插到第一个 "# " 注释行之前（# Conflicts: 块），让解决记录出现在输入框可见区
                var insertAt = existing.IndexOf("\n# ", StringComparison.Ordinal);
                updated =
                    insertAt >= 0 ? existing.Insert(insertAt, $"\n{line}") : existing + $"\n{line}";
            }
            File.WriteAllText(target, updated);

            PluginLog.Verbose($"[ConflictApplier] 冲突日志 → {Path.GetFileName(target)}: {line}");
        }
        catch (Exception ex)
        {
            PluginLog.Write($"[ConflictApplier] AppendMergeMsg 失败（非致命）: {ex.Message}");
        }
    }
}
