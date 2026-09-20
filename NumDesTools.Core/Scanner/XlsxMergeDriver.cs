using System.Text;
using OfficeOpenXml;
using NumDesTools.Scanner;

namespace NumDesTools.Scanner;

/// <summary>
/// xlsx 三方合并（git merge driver 核心）。
///
/// git 调用协议（.gitattributes: *.xlsx merge=xlsx）：
///   Scanner --merge-driver %O %A %B %P
///     %O = ancestor（共同祖先版本）临时文件
///     %A = current（ours，合并结果要写回的文件）
///     %B = other（theirs）临时文件
///     %P = 仓库内相对路径（用于日志/按表名选策略）
///   退出码 0   = 合并成功，%A 已被写为合并结果
///   退出码非 0 = 放弃，git 回退 binary 冲突（走现有 ConflictResolver 流程）
///
/// 合并语义（按 key 列，key 列 = ExcelReader.FindKeyColIdx 规则：row2 第一个非 # 列）：
///   - 按 key 行对齐三方；单元格级三方比较
///   - 一边改一边没改 → 取改动边（自动合并，不产生冲突）
///   - 两边改成一样 → 取该值
///   - 两边改成不同 → 冲突；默认策略 fail-fast 整体放弃（exit 1），
///     --union 时文本类单元格取 ours 并记录警告（保守）
///   - 一边删行一边改行 → 冲突（fail-fast）
///   - 两边新增同 key 行 → 单元格级合并，冲突规则同上
/// 写回：只改数据区单元格文本，不动表头/样式/公式列以外结构（EPPlus 定点写）。
/// </summary>
public static class XlsxMergeDriver
{
    public sealed class MergeResult
    {
        public bool Success;
        public int AutoMergedCells;
        public int BothSameCells;
        public int ConflictCells;
        public readonly List<string> Conflicts = new();
        public readonly List<string> Warnings = new();
    }

    private static readonly string KeyColumn = "id";

    public static int Run(string[] args)
    {
        // --merge-driver %O %A %B %P
        int idx = Array.IndexOf(args, "--merge-driver");
        var rest = args[(idx + 1)..];
        var positional = rest.Where(a => !a.StartsWith("--")).ToList();
        if (positional.Count < 3)
        {
            Console.Error.WriteLine("[merge-driver] 用法: --merge-driver %O %A %B %P [--union]");
            return 2;
        }
        var ancestorPath = positional[0];
        var oursPath = positional[1];
        var theirsPath = positional[2];
        var repoPath = positional.Count > 3 ? positional[3] : "(unknown)";

        bool union = args.Contains("--union");

        foreach (var p in new[] { ancestorPath, oursPath, theirsPath })
        {
            if (!File.Exists(p))
            {
                Console.Error.WriteLine($"[merge-driver] 文件不存在: {p}");
                return 2;
            }
        }

        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");

        var result = Merge(ancestorPath, oursPath, theirsPath, union);

        foreach (var w in result.Warnings)
            Console.WriteLine($"[merge-driver] warn: {w}");

        if (!result.Success)
        {
            // 对齐 git merge 日志风格：CONFLICT 行让人一眼看出"这个文件没自动合掉"
            Console.Error.WriteLine(
                $"CONFLICT (xlsx content): Merge conflict in {repoPath}"
            );
            Console.Error.WriteLine(
                $"[merge-driver] {repoPath}: {result.ConflictCells} 处冲突无法自动合并，回退人工解决"
            );
            foreach (var c in result.Conflicts.Take(20))
                Console.Error.WriteLine($"  conflict: {c}");
            PluginLog.Write(
                $"[MergeDriver] {repoPath}: 自动合并失败，回退人工（{result.ConflictCells} 处冲突）"
            );
            return 1;
        }

        // 对齐 git merge 日志风格：明确标识"git 视为二进制必冲突的文件被按内容自动合并了"
        Console.WriteLine($"Auto-merging {repoPath}");
        Console.WriteLine(
            $"[merge-driver] {repoPath}: 二进制冲突已按内容自动合并"
                + $"（{result.AutoMergedCells} 处采纳单边改动，{result.BothSameCells} 处两边一致）"
        );
        PluginLog.Write(
            $"[MergeDriver] {repoPath}: 二进制冲突自动解决（{result.AutoMergedCells} 处单边采纳，"
                + $"{result.BothSameCells} 处双边一致）"
        );

        AppendRepoLog(repoPath, result);
        return 0;
    }

    /// <summary>执行三方合并并写回 oursPath。失败时不动 ours 文件。</summary>
    public static MergeResult Merge(string ancestorPath, string oursPath, string theirsPath, bool union)
    {
        var result = new MergeResult();

        var ancestor = ExcelReader.Read(ancestorPath);
        var ours = ExcelReader.Read(oursPath);
        var theirs = ExcelReader.Read(theirsPath);

        // key 列必须存在且一致，否则无法按行对齐 → 放弃
        var oursKey = FindKeyField(ours.Fields);
        var theirsKey = FindKeyField(theirs.Fields);
        var ancestorKey = FindKeyField(ancestor.Fields);
        if (oursKey == null || theirsKey == null || ancestorKey != oursKey || theirsKey != oursKey)
        {
            result.Conflicts.Add("key 列缺失或三方不一致，无法按行对齐");
            result.ConflictCells = 1;
            return result;
        }

        // 列结构对齐：以 ours 列为基准；theirs 有 ours 没有的列 → b→a 结构同步语义太复杂，放弃
        var theirsNewCols = theirs.Fields.Except(ours.Fields).ToList();
        if (theirsNewCols.Count > 0)
        {
            result.Conflicts.Add($"theirs 新增列无法自动合入: {string.Join(",", theirsNewCols)}");
            result.ConflictCells = 1;
            return result;
        }
        var oursNewCols = ours.Fields.Except(theirs.Fields).Except(ancestor.Fields).ToList();
        if (oursNewCols.Count > 0)
            result.Warnings.Add($"ours 新增列 {string.Join(",", oursNewCols)} 保留（theirs 侧无此列）");

        var ancRows = IndexByKey(ancestor, ancestorKey!);
        var ourRows = IndexByKey(ours, oursKey!);
        var theirRows = IndexByKey(theirs, theirsKey!);

        // 行级差异分类
        var allKeys = ourRows.Keys.Union(theirRows.Keys).ToList();
        var deletedInOurs = ancRows.Keys.Except(ourRows.Keys).ToList();
        var deletedInTheirs = ancRows.Keys.Except(theirRows.Keys).ToList();

        foreach (var k in deletedInOurs.Intersect(theirRows.Keys))
        {
            // ours 删了，theirs 还在：theirs 若改过这行 → 冲突；没改过 → 删生效（ours 已删，无需动作）
            if (RowChanged(ancRows, theirRows, k, ours.Fields))
            {
                result.Conflicts.Add($"行 {k}: ours 删除但 theirs 修改");
                result.ConflictCells++;
            }
        }
        foreach (var k in deletedInTheirs.Intersect(ourRows.Keys))
        {
            if (RowChanged(ancRows, ourRows, k, ours.Fields))
            {
                result.Conflicts.Add($"行 {k}: theirs 删除但 ours 修改");
                result.ConflictCells++;
            }
        }

        // 单元格级三方合并
        var merged = new Dictionary<string, Dictionary<string, string>>();
        foreach (var k in allKeys)
        {
            bool ourHas = ourRows.TryGetValue(k, out var ourRow);
            bool theirHas = theirRows.TryGetValue(k, out var theirRow);
            ancRows.TryGetValue(k, out var ancRow);

            if (ourHas && theirHas)
            {
                var mergedRow = new Dictionary<string, string>();
                foreach (var f in ours.Fields)
                {
                    var o = ourRow[f];
                    var t = theirRow.TryGetValue(f, out var tv) ? tv : "";
                    var a = ancRow != null && ancRow.TryGetValue(f, out var av) ? av : "";

                    if (o == t)
                    {
                        mergedRow[f] = o; // 一致（含都改一样）
                        if (o != a) result.BothSameCells++; // 两边改成一样
                    }
                    else if (o == a)
                    {
                        var theirsVal = t ?? "";
                        mergedRow[f] = theirsVal; // 只有 theirs 改 → 采纳
                        result.AutoMergedCells++;
                    }
                    else if (t == a)
                    {
                        var oursVal = o ?? "";
                        mergedRow[f] = oursVal; // 只有 ours 改 → 保留
                        result.AutoMergedCells++;
                    }
                    else
                    {
                        // 真冲突
                        result.Conflicts.Add($"行 {k} 列 {f}: ours=\"{Trunc(o)}\" theirs=\"{Trunc(t)}\"");
                        result.ConflictCells++;
                        mergedRow[f] = union ? o : o; // fail-fast 时值无所谓；union 保守取 ours
                    }
                }
                merged[k] = mergedRow;
            }
            else if (ourHas)
            {
                merged[k] = new Dictionary<string, string>(ourRow!); // theirs 删除且未改 / 新增仅 ours
            }
            else if (theirHas)
            {
                // theirs 有 ours 没有：祖先也没有 = theirs 新增行 → 采纳；祖先有 = ours 删行（已在上面判过冲突）
                if (ancRow == null)
                {
                    merged[k] = new Dictionary<string, string>(theirRow!);
                    result.AutoMergedCells++;
                }
            }
            // 两边都没有 = 都删了，自然消失
        }

        if (result.Conflicts.Count > 0)
        {
            result.Success = false;
            return result; // fail-fast：不写 ours，交回 git 走冲突流程
        }

        WriteMerged(oursPath, ours, merged, oursKey!);
        result.Success = true;
        return result;
    }

    private static string? FindKeyField(List<string> fields)
    {
        // 优先列名 id；否则 row2 第一个非 # 列（与 CellHistoryXlsxReader.FindKeyColIdx 语义一致）
        if (fields.Contains(KeyColumn, StringComparer.Ordinal))
            return KeyColumn;
        return fields.FirstOrDefault();
    }

    private static Dictionary<string, Dictionary<string, string>> IndexByKey(
        (List<string> Fields, List<(int Row, Dictionary<string, string> Data)> Rows) table,
        string keyField)
    {
        var dict = new Dictionary<string, Dictionary<string, string>>(StringComparer.Ordinal);
        foreach (var (_, data) in table.Rows)
        {
            if (data.TryGetValue(keyField, out var k) && !string.IsNullOrWhiteSpace(k))
                dict[k] = data;
        }
        return dict;
    }

    private static bool RowChanged(
        Dictionary<string, Dictionary<string, string>> anc,
        Dictionary<string, Dictionary<string, string>> side,
        string key,
        List<string> fields)
    {
        if (!anc.TryGetValue(key, out var a) || !side.TryGetValue(key, out var s))
            return true;
        return fields.Any(f =>
            (s.TryGetValue(f, out var sv) ? sv : "") != (a.TryGetValue(f, out var av) ? av : ""));
    }

    /// <summary>把合并结果写回 ours 的 xlsx：按 key 找到物理行，定点更新单元格文本；新 key 追加到末尾。</summary>
    private static void WriteMerged(
        string oursPath,
        (List<string> Fields, List<(int Row, Dictionary<string, string> Data)> Rows) ours,
        Dictionary<string, Dictionary<string, string>> merged,
        string keyField)
    {
        using var pkg = new ExcelPackage(new FileInfo(oursPath));
        var ws = pkg.Workbook.Worksheets[0];
        if (ws == null) throw new InvalidOperationException("no worksheet");

        // 物理列位置（1-based）：row2 表头匹配字段名
        var colOf = new Dictionary<string, int>(StringComparer.Ordinal);
        int colCount = ws.Dimension?.Columns ?? 0;
        for (int c = 1; c <= colCount; c++)
        {
            var name = ws.Cells[ExcelReader.HeaderRow, c].Text?.Trim() ?? "";
            if (!string.IsNullOrEmpty(name))
                colOf[name] = c;
        }

        // key → 物理行
        var rowOf = new Dictionary<string, int>(StringComparer.Ordinal);
        if (!colOf.TryGetValue(keyField, out var keyCol))
            throw new InvalidOperationException($"key 列 {keyField} 不在物理表头中");
        int rowCount = ws.Dimension?.Rows ?? 0;
        for (int r = ExcelReader.DataStartRow; r <= rowCount; r++)
        {
            var k = ws.Cells[r, keyCol].Text?.Trim() ?? "";
            if (!string.IsNullOrWhiteSpace(k))
                rowOf[k] = r;
        }

        int nextRow = rowCount + 1;
        foreach (var (key, rowData) in merged)
        {
            if (!rowOf.TryGetValue(key, out var r))
            {
                r = nextRow++; // 新增行
                ws.Cells[r, keyCol].Value = key;
            }
            foreach (var (field, value) in rowData)
            {
                if (!colOf.TryGetValue(field, out var c))
                    continue;
                var current = ws.Cells[r, c].Text?.Trim() ?? "";
                if (current != value)
                    ws.Cells[r, c].Value = value;
            }
        }

        pkg.Save();
    }

    /// <summary>
    /// 把自动合并记录追加到仓库根 .xlsx-merge-log（随 merge commit 入库，git log 可查）。
    /// 该文件应在 .gitattributes 里配 merge=union（行追加永不冲突）。
    /// 任何失败静默吞掉——日志只是附属品，绝不能影响合并结果。
    /// </summary>
    private static void AppendRepoLog(string repoPath, MergeResult result)
    {
        try
        {
            // git 调 driver 时 cwd = 仓库顶层
            var repoRoot = Directory.GetCurrentDirectory();
            if (!Directory.Exists(Path.Combine(repoRoot, ".git")))
                return; // 不在仓库顶层（罕见），跳过
            var logPath = Path.Combine(repoRoot, ".xlsx-merge-log");
            var line =
                $"{DateTime.Now:yyyy-MM-dd HH:mm:ss}  {repoPath,-40} "
                + $"单边采纳 {result.AutoMergedCells}, 双边一致 {result.BothSameCells}";
            File.AppendAllText(logPath, line + Environment.NewLine, Encoding.UTF8);
            GitSilentAdd(".xlsx-merge-log");
        }
        catch
        {
            // 日志失败不影响合并
        }
    }

    private static void GitSilentAdd(string path)
    {
        try
        {
            using var p = System.Diagnostics.Process.Start(
                new System.Diagnostics.ProcessStartInfo("git", $"add -- {path}")
                {
                    CreateNoWindow = true,
                    UseShellExecute = false,
                }
            );
            p?.WaitForExit(5000);
        }
        catch { }
    }

    private static string Trunc(string s) => s.Length <= 40 ? s : s[..40] + "…";
}
