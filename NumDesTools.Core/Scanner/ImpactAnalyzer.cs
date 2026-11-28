using NumDesTools.ExcelIndex;
using Spectre.Console;

namespace NumDesTools.Scanner;

/// <summary>
/// 配表影响面分析器：给定一个 ID（如 12040101），扫描索引中所有出现位置，
/// 按表/列归类，标注列名是否为 *_id 引用列，输出引用矩阵。
///
/// 用法：NumDesTools.Scanner.exe --impact <id> [--root <excels-root-dir>]
/// 索引不存在时提示先用 --build-index 构建。
/// </summary>
internal static class ImpactAnalyzer
{
    // 这些列名前缀/后缀模式标记"这是引用列"（指向其他表的 id）
    private static bool IsRefColumn(string header)
    {
        if (string.IsNullOrWhiteSpace(header))
            return false;
        var h = header.Trim();
        return h.EndsWith("_id", StringComparison.OrdinalIgnoreCase)
            || h.EndsWith("编号", StringComparison.Ordinal)
            || h.StartsWith("kitchenHelp", StringComparison.OrdinalIgnoreCase)
            || h.Equals("handBook_id", StringComparison.OrdinalIgnoreCase);
    }

    public static int Run(string[] args) => Run(args, null);

    internal static int Run(string[] args, string? indexPath)
    {
        try { return RunCore(args, indexPath); }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            AnsiConsole.MarkupLine($"[red]索引读取失败，已停止影响面分析：[/] {Markup.Escape(ex.Message)}");
            return 1;
        }
    }

    private static int RunCore(string[] args, string? indexPath)
    {
        int idx = Array.IndexOf(args, "--impact");
        if (idx < 0 || idx + 1 >= args.Length || args[idx + 1].StartsWith("--"))
        {
            AnsiConsole.MarkupLine("[red]用法:[/] --impact <id> [--root <excels-root-dir>]");
            return 1;
        }
        var targetId = args[idx + 1].Trim();

        // root 解析：--root 显式给 > 默认 M1Work/Public/Excels
        int rootIdx = Array.IndexOf(args, "--root");
        var excelsRoot =
            rootIdx >= 0 && rootIdx + 1 < args.Length
                ? args[rootIdx + 1]
                : @"C:\M1Work\Public\Excels";

        indexPath ??= ExcelSearchIndex.GetIndexPath(excelsRoot);
        var index = ExcelSearchIndex.LoadFromDisk(indexPath);
        if (index == null)
        {
            AnsiConsole.MarkupLine(
                $"[red]索引不存在:[/] {Markup.Escape(indexPath)}\n"
                    + "[yellow]先构建索引:[/] NumDesTools.Scanner.exe --build-index <excels-root-dir>"
            );
            return 1;
        }

        IndexCachePending.EnsureClean(indexPath);
        if (!index.MatchesRoot(excelsRoot))
        {
            AnsiConsole.MarkupLine("[red]索引所属项目与指定根目录不匹配，请重新构建索引。[/]");
            return 1;
        }

        if (!index.IsComplete)
        {
            AnsiConsole.MarkupLine(IndexBuilder.IncompleteIndexMessage(index));
            AnsiConsole.MarkupLine("[red]已停止影响面分析，不能据此判断命中或无匹配。[/]");
            return 1;
        }

        IndexCacheFreshness.EnsureCurrent(index);

        var root = index.ExcelsRoot.TrimEnd(Path.DirectorySeparatorChar)
            + Path.DirectorySeparatorChar;

        AnsiConsole.MarkupLine(
            $"[dim]索引: {Markup.Escape(indexPath)}  构建于 {index.BuiltAt:yyyy-MM-dd HH:mm}[/]"
        );
        AnsiConsole.MarkupLine($"[bold]目标 ID:[/] {Markup.Escape(targetId)}\n");

        // 精确命中 + 表头识别
        var hits = index.Exact.TryGetValue(targetId, out var list)
            ? list
            : new List<CellHit>();

        if (hits.Count == 0)
        {
            // 前缀命中提示（如输入 120401 想看 12040101/12040102...）
            var prefixKeys = PrefixMatches(index, targetId);
            if (prefixKeys.Count > 0)
            {
                AnsiConsole.MarkupLine(
                    $"[yellow]无精确命中。存在 {prefixKeys.Count} 个以 {Markup.Escape(targetId)} 开头的值：[/]"
                );
                foreach (var k in prefixKeys.Take(15))
                    AnsiConsole.MarkupLine($"  {Markup.Escape(k)}");
                if (prefixKeys.Count > 15)
                    AnsiConsole.MarkupLine($"  [dim]... 其余 {prefixKeys.Count - 15} 个省略[/]");
                AnsiConsole.MarkupLine("[dim]用完整 ID 重试可查引用矩阵。[/]");
            }
            else
            {
                AnsiConsole.MarkupLine("[yellow]索引中无精确命中，也无同前缀值。[/]");
            }
            return 0;
        }

        // 读每张命中表的表头行（row 2 是列名行，M1Work 表约定），标注是否引用列
        var table = new Table().Border(TableBorder.Rounded);
        table.AddColumn("文件");
        table.AddColumn("Sheet");
        table.AddColumn("位置");
        table.AddColumn("列名");
        table.AddColumn("引用列?");

        // 按文件分组缓存表头，避免同一文件重复打开
        var headerCache = new Dictionary<string, Dictionary<int, string>>(
            StringComparer.OrdinalIgnoreCase
        );

        int refCols = 0;
        foreach (var hit in hits.OrderBy(h => h.FileId).ThenBy(h => h.SheetId).ThenBy(h => h.Row))
        {
            var relPath = hit.FileId < index.Files.Count ? index.Files[hit.FileId] : "?";
            var sheetName = hit.SheetId < index.Sheets.Count ? index.Sheets[hit.SheetId] : "?";
            var absPath = root + relPath.Replace('/', Path.DirectorySeparatorChar);

            if (!headerCache.TryGetValue(absPath, out var headers))
            {
                headers = ReadHeaderRow(absPath, sheetName);
                headerCache[absPath] = headers;
            }

            var colName = headers.TryGetValue(hit.Col, out var cn) ? cn : $"列{hit.Col + 1}";
            var isRef = IsRefColumn(colName);
            if (isRef)
                refCols++;

            table.AddRow(
                Markup.Escape(Path.GetFileNameWithoutExtension(absPath)),
                Markup.Escape(sheetName),
                $"{hit.Row},{hit.Col + 1}",
                Markup.Escape(colName),
                isRef ? "[green]✓[/]" : "[dim]-[/]"
            );
        }

        AnsiConsole.Write(table);
        AnsiConsole.MarkupLine(
            $"\n[bold]汇总:[/] {hits.Count} 处命中，{hits.Count(h => h.Row > 4)} 处在数据区（前4行为表头），"
                + $"{refCols} 处位于引用列"
        );
        AnsiConsole.MarkupLine(
            "[dim]说明: 引用列(✓)中的出现通常意味着\"此ID被该表引用\"；非引用列出现可能是本表自身的 id 或无关数值。[/]"
        );

        // 同前缀提示（家族 ID）
        var family = PrefixMatches(index, targetId.Length >= 6 ? targetId[..6] : targetId);
        var others = family.Where(k => k != targetId).ToList();
        if (others.Count > 0)
        {
            AnsiConsole.MarkupLine(
                $"\n[dim]同族 ID（同前 {Math.Min(6, targetId.Length)} 位，共 {others.Count} 个）:[/] "
                    + Markup.Escape(string.Join(", ", others.Take(12)))
                    + (others.Count > 12 ? " ..." : "")
            );
        }

        return 0;
    }

    private static List<string> PrefixMatches(ExcelSearchIndex index, string prefix)
    {
        if (index.SortedKeys == null)
            index.BuildSortedKeys();
        var result = new List<string>();
        var keys = index.SortedKeys!;
        int lo = 0, hi = keys.Length;
        while (lo < hi)
        {
            var mid = (lo + hi) / 2;
            if (string.CompareOrdinal(keys[mid], prefix) < 0)
                lo = mid + 1;
            else
                hi = mid;
        }
        for (int i = lo; i < keys.Length && keys[i].StartsWith(prefix, StringComparison.Ordinal); i++)
        {
            result.Add(keys[i]);
            if (result.Count > 500)
                break;
        }
        return result;
    }

    /// <summary>读表头行（row=2 的列名），返回 col(0-based) → 列名。M1Work 表约定 row1 大标题，row2 字段名。</summary>
    private static Dictionary<int, string> ReadHeaderRow(string absPath, string sheetName)
    {
        var dict = new Dictionary<int, string>();
        try
        {
            using var wb = new OfficeOpenXml.ExcelPackage(new FileInfo(absPath));
            var ws = wb.Workbook.Worksheets[sheetName] ?? wb.Workbook.Worksheets[0];
            // 表头最多扫 60 列，第 2 行
            for (int c = 1; c <= 60; c++)
            {
                var v = ws.Cells[2, c].Value?.ToString();
                if (!string.IsNullOrWhiteSpace(v))
                    dict[c - 1] = v.Trim();
            }
        }
        catch (Exception ex)
        {
            PluginLog.Write($"[ImpactAnalyzer] read header failed {absPath}/{sheetName}: {ex.Message}");
            // 读不到表头时尝试 row=1
            try
            {
                using var wb2 = new OfficeOpenXml.ExcelPackage(new FileInfo(absPath));
                var ws2 = wb2.Workbook.Worksheets[sheetName] ?? wb2.Workbook.Worksheets[0];
                for (int c = 1; c <= 60; c++)
                {
                    var v = ws2.Cells[1, c].Value?.ToString();
                    if (!string.IsNullOrWhiteSpace(v))
                        dict[c - 1] = v.Trim();
                }
            }
            catch { }
        }
        return dict;
    }
}
