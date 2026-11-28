using System.Diagnostics;
using System.Runtime.CompilerServices;
using System.Text;
using NumDesTools.ExcelIndex;
using Spectre.Console;

[assembly: InternalsVisibleTo("NumDesTools.Tests")]

namespace NumDesTools.Scanner;

/// <summary>
/// 终端交互式 Excel 索引搜索（ratatui 风格美化版）。
/// 用法：NumDesTools.Scanner --search [--index &lt;path.json.gz&gt;]
///
/// 工作流：
///   1. 加载 excel_index_*.json（自动发现 Documents\NumDesTools 下的索引文件）
///   2. 用户实时输入关键词 → 动态过滤命中项
///   3. 上下键选择结果，o 打开文件（默认在 lazyxlsx 里定位到命中单元格；NDT_XLSX_VIEWER=excel 回退 Excel），Tab 切换前缀/包含模式，Esc 退出
/// </summary>
internal static class SearchTui
{
    private const int MaxDisplayRows = 20;
    private static int PageSize
    {
        get
        {
            try { return Math.Max(5, Math.Min(MaxDisplayRows, Console.WindowHeight - 6)); }
            catch { return MaxDisplayRows; }
        }
    }

    // ── 配色（对齐 ratatui Rust TUI 的 Catppuccin Mocha 调色板）──────────────
    private static readonly Color Blue = new(137, 180, 250);   // #89b4fa — 文件路径
    private static readonly Color Yellow = new(249, 226, 175); // #f9e2af — 值
    private static readonly Color Green = new(166, 227, 161);  // #a6e3a1 — 光标/选中
    private static readonly Color Cyan = new(148, 226, 213);   // #94e2d5 — Sheet 名
    private static readonly Color Red = new(243, 139, 168);    // #f38ba8 — 错误
    private static readonly Color Dim = new(88, 91, 112);      // #585b70 — 次要文本
    private static readonly Color Border = new(69, 71, 90);    // #45475a — 边框
    private static readonly Color Bg = new(30, 30, 46);        // #1e1e2e — 背景

    public static int Run(string[] args) => Run(args, null, null);

    internal static int Run(string[] args, string? startDirectory, string? indexDirectory) =>
        Run(args, startDirectory, indexDirectory, () => Console.ReadKey(intercept: true));

    internal static int Run(string[] args, string? startDirectory, string? indexDirectory,
        Func<ConsoleKeyInfo> readKey,
        Action<string, List<SearchResult>, int, bool, string?, bool>? render = null,
        Action? clear = null)
    {
        try { return RunCore(args, startDirectory, indexDirectory, readKey, render ?? Render, clear ?? AnsiConsole.Clear); }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            AnsiConsole.MarkupLine($"[red]索引读取或保存失败，已停止搜索：[/] {Markup.Escape(ex.Message)}");
            return 1;
        }
    }

    private static int RunCore(string[] args, string? startDirectory, string? indexDirectory,
        Func<ConsoleKeyInfo> readKey, Action<string, List<SearchResult>, int, bool, string?, bool> render, Action clear)
    {
        // ── 参数解析 ─────────────────────────────────────────────────────────
        string? indexPath = null;
        string? expectedRoot = null;
        int idxFlag = Array.IndexOf(args, "--index");
        if (idxFlag >= 0 && idxFlag + 1 < args.Length)
            indexPath = args[idxFlag + 1];

        // ── 自动发现索引 ─────────────────────────────────────────────────────
        string[] indexFiles;
        if (indexPath != null)
        {
            if (!File.Exists(indexPath))
            {
                AnsiConsole.MarkupLine($"[red]索引文件不存在：[/]{indexPath}");
                return 1;
            }
            indexFiles = [indexPath];
        }
        else
        {
            // 1. 从 cwd 向上找 Excels 目录，找到则按需构建索引
            var excelsRoot = FindExcelsRoot(startDirectory ?? Environment.CurrentDirectory);
            if (excelsRoot != null)
            {
                expectedRoot = excelsRoot;
                var autoIndexPath = ExcelSearchIndex.GetIndexPath(excelsRoot);
                if (indexDirectory != null)
                    autoIndexPath = Path.Combine(indexDirectory, Path.GetFileName(autoIndexPath));
                var existing = ExcelSearchIndex.LoadFromDisk(autoIndexPath);
                if (existing is { IsComplete: true })
                    IndexCachePending.EnsureClean(autoIndexPath);
                if (existing != null && !existing.MatchesRoot(excelsRoot))
                {
                    AnsiConsole.MarkupLine("[red]索引所属项目与当前根目录不匹配，请重新构建索引。[/]");
                    return 1;
                }
                if (existing == null)
                {
                    using var buildLock = IndexCachePending.AcquireBuildLock(autoIndexPath);
                    if (IndexCachePending.CaptureForRecovery(autoIndexPath, excelsRoot).Length != 0)
                        throw new IOException("索引不完整：存在未完成事务，请显式运行 --build-index 恢复。");
                    var ownMarker = IndexCachePending.Begin(autoIndexPath, excelsRoot);
                    AnsiConsole.MarkupLine(
                        "[yellow]旧版索引可能跨项目碰撞；如存在旧缓存，将保留但不自动使用，现为当前项目重建。[/]"
                    );
                    AnsiConsole.MarkupLine(
                        $"[yellow]首次使用，正在构建索引...[/] ({Markup.Escape(excelsRoot)})"
                    );
                    ExcelSearchIndex? built = null;
                    AnsiConsole
                        .Progress()
                        .AutoClear(false)
                        .HideCompleted(false)
                        .Start(ctx =>
                        {
                            var task = ctx.AddTask("[green]扫描文件[/]", maxValue: 100);
                            var builder = new ExcelIndexBuilder(excelsRoot);
                            built = builder.Build(
                                existing,
                                new Progress<(int done, int total)>(p =>
                                {
                                    if (p.total > 0)
                                        task.Value = (double)p.done / p.total * 100;
                                })
                            );
                            task.Value = 100;
                        });
                    built!.BuildSortedKeys();
                    if (!built.SaveToDisk(autoIndexPath, null))
                    {
                        AnsiConsole.MarkupLine("[red]索引保存失败，已停止搜索。[/]");
                        return 1;
                    }
                    if (!built.IsComplete)
                    {
                        AnsiConsole.MarkupLine(IndexBuilder.IncompleteIndexMessage(built));
                        AnsiConsole.MarkupLine(
                            $"[yellow]不完整索引已保存，已停止搜索：[/] {Markup.Escape(autoIndexPath)}"
                        );
                        return 1;
                    }
                    File.Delete(ownMarker);
                    AnsiConsole.MarkupLine(
                        $"[green]✓ 索引构建完成[/]  {built.Exact.Count} 个值  {built.Files.Count} 个文件"
                    );
                }
                indexFiles = [autoIndexPath];
            }
            else
            {
                // 2. fallback：扫 Documents\NumDesTools 下已有索引
                var dir = indexDirectory ?? Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments),
                    "NumDesTools"
                );
                indexFiles = Directory.Exists(dir)
                    ? Directory.GetFiles(dir, "excel_index_*.json", SearchOption.TopDirectoryOnly)
                    : [];
                if (indexFiles.Length == 0)
                {
                    AnsiConsole.MarkupLine(
                        "[red]未找到索引文件，且当前目录下也没有 Excels 子目录。[/]"
                    );
                    AnsiConsole.MarkupLine(
                        "[dim]请在含 Excels/ 的 git 仓库目录下运行，或先在 Excel 插件里执行「构建搜索索引」[/]"
                    );
                    return 1;
                }
            }
        }

        // ── 加载索引 ──────────────────────────────────────────────────────────
        ExcelSearchIndex? idx = null;
        string? loadError = null;
        var validationSources = new List<ExcelSearchIndex>();
        AnsiConsole
            .Status()
            .Start(
                "加载索引...",
                ctx =>
                {
                    ctx.Spinner(Spinner.Known.Dots);
                    var loaded = indexFiles.Select(f => (Path: f, Index: ExcelSearchIndex.LoadFromDisk(f))).ToArray();
                    foreach (var (path, index) in loaded)
                        if (index is { IsComplete: true })
                        {
                            IndexCachePending.EnsureClean(path);
                            IndexCacheFreshness.EnsureCurrent(index);
                            validationSources.Add(index);
                        }
                    (idx, loadError) = MergeIndexes(loaded, expectedRoot);
                }
            );

        if (idx == null)
        {
            AnsiConsole.MarkupLine(loadError ?? "[red]索引加载失败。[/]");
            return 1;
        }

        AnsiConsole.MarkupLine(
            $"[green]索引就绪[/]  {idx.Exact.Count:N0} 个值 · {idx.Files.Count} 个文件  "
                + $"[dim](构建于 {idx.BuiltAt:yyyy-MM-dd HH:mm})[/]"
        );
        AnsiConsole.MarkupLine(
            "[dim]输入关键词后按 Enter 搜索 | ↑↓/PgUp/PgDn 翻页 | o 打开文件 | Tab 切换模式 | Esc 退出[/]"
        );
        AnsiConsole.WriteLine();

        // ── 主循环 ────────────────────────────────────────────────────────────
        var query = string.Empty;
        var selectedIdx = 0;
        var usePrefix = false;
        List<SearchResult> results = [];
        string? statusMsg = null;
        var dirty = true; // query 变更后置 true，Enter 时才真正搜索

        while (true)
        {
            render(query, results, selectedIdx, usePrefix, statusMsg, dirty);
            statusMsg = null;

            var key = readKey();

            switch (key.Key)
            {
                case ConsoleKey.Escape:
                    clear();
                    AnsiConsole.MarkupLine("[dim]已退出搜索。[/]");
                    return 0;

                case ConsoleKey.Enter:
                    if (dirty)
                    {
                        foreach (var path in indexFiles)
                            IndexCachePending.EnsureClean(path);
                        foreach (var source in validationSources)
                            IndexCacheFreshness.EnsureCurrent(source);
                        selectedIdx = 0;
                        results = DoSearch(idx, query, usePrefix);
                        dirty = false;
                        statusMsg =
                            results.Count > 0
                                ? $"[dim]搜索完成，命中 {results.Count} 条，按 o 打开选中项[/]"
                                : "[dim]无结果[/]";
                    }
                    continue;

                case ConsoleKey.O:
                    if (!dirty && results.Count > 0 && selectedIdx < results.Count)
                    {
                        foreach (var path in indexFiles)
                            IndexCachePending.EnsureClean(path);
                        foreach (var source in validationSources)
                            IndexCacheFreshness.EnsureCurrent(source);
                        statusMsg = OpenFile(idx, results[selectedIdx]);
                    }
                    continue;

                case ConsoleKey.Tab:
                    foreach (var path in indexFiles)
                        IndexCachePending.EnsureClean(path);
                    foreach (var source in validationSources)
                        IndexCacheFreshness.EnsureCurrent(source);
                    usePrefix = !usePrefix;
                    selectedIdx = 0;
                    results = DoSearch(idx, query, usePrefix);
                    dirty = false;
                    continue;

                case ConsoleKey.UpArrow:
                    if (selectedIdx > 0)
                        selectedIdx--;
                    continue;

                case ConsoleKey.DownArrow:
                    if (selectedIdx < results.Count - 1)
                        selectedIdx++;
                    continue;

                case ConsoleKey.PageUp:
                    selectedIdx = Math.Max(0, selectedIdx - PageSize);
                    continue;

                case ConsoleKey.PageDown:
                    selectedIdx = Math.Min(results.Count - 1, selectedIdx + PageSize);
                    continue;

                case ConsoleKey.Backspace:
                    if (query.Length > 0)
                    {
                        query = query[..^1];
                        dirty = true;
                    }
                    break;

                default:
                    if (!char.IsControl(key.KeyChar))
                    {
                        query += key.KeyChar;
                        dirty = true;
                    }
                    break;
            }
        }
    }

    // 加载后的验证/合并不涉及控制台输入，便于在进入 ReadKey 前验证失败路径。
    internal static (ExcelSearchIndex? Index, string? Error) MergeIndexes(
        IEnumerable<(string Path, ExcelSearchIndex? Index)> indexes,
        string? expectedRoot = null
    )
    {
        var candidates = indexes.ToArray();
        var first = candidates.Select(x => x.Index).FirstOrDefault(x => x != null);
        if (first != null && candidates.Count(x => x.Index != null) > 1
            && candidates.Any(x => x.Index != null && !x.Index.MatchesRoot(first.ExcelsRoot)))
            return (null, "[red]发现多个不同项目的索引，请用 --index 指定一个索引。[/]");
        ExcelSearchIndex? idx = null;
        foreach (var (path, loaded) in candidates)
        {
            if (loaded == null)
                continue;
            if (expectedRoot != null && !loaded.MatchesRoot(expectedRoot))
                return (null, "[red]索引所属项目与当前根目录不匹配，请重新构建索引。[/]");
            if (!loaded.IsComplete)
                return (
                    null,
                    $"[red]已停止搜索，索引不完整：[/] {Markup.Escape(path)}\n"
                        + IndexBuilder.IncompleteIndexMessage(loaded)
                );
            if (idx == null)
            {
                idx = loaded;
            }
            else
            {
                foreach (var (k, hits) in loaded.Exact)
                {
                    if (!idx.Exact.TryGetValue(k, out var list))
                        idx.Exact[k] = hits;
                    else
                        list.AddRange(hits);
                }
                int fileOffset = idx.Files.Count;
                int sheetOffset = idx.Sheets.Count;
                idx.Files.AddRange(loaded.Files);
                idx.Sheets.AddRange(loaded.Sheets);
                foreach (var (fid, sid) in loaded.AllSheets)
                    idx.AllSheets.Add((fid + fileOffset, sid + sheetOffset));
            }
        }
        idx?.RebuildLookups();
        idx?.BuildSortedKeys();
        return (idx, null);
    }

    // ── 打开文件 ──────────────────────────────────────────────────────────────

    /// <summary>
    /// 构造 lazyxlsx 的打开命令（纯函数，便于单测）。
    /// 用新 WT 标签：Scanner 自己占着当前控制台，原地起 TUI 会「画得出来但按键进不去」。
    /// </summary>
    internal static string BuildLazyxlsxArguments(string absPath, string sheet, string cellAddr)
    {
        var title = $"lazyxlsx - {Path.GetFileName(absPath)}";
        return $"new-tab --title \"{title}\" cmd /c lazyxlsx \"{absPath}\" --goto \"{sheet}!{cellAddr}\"";
    }

    private static string OpenFile(ExcelSearchIndex idx, SearchResult r)
    {
        var root = idx.ExcelsRoot;
        if (string.IsNullOrEmpty(root))
            return "[red]索引未含根目录信息，请在 Excel 插件里重新「构建搜索索引」后再试。[/]";

        var absPath = Path.Combine(root, r.RelPath.Replace('/', Path.DirectorySeparatorChar));

        if (!File.Exists(absPath))
            return $"[red]文件不存在：[/]{Markup.Escape(absPath)}";

        var cellAddr = $"{ColToLetter(r.Col)}{r.Row}";
        var viewer = (Environment.GetEnvironmentVariable("NDT_XLSX_VIEWER") ?? string.Empty)
            .Trim()
            .ToLowerInvariant();

        // 默认走 lazyxlsx：直接定位到命中的工作表+单元格（NDT_XLSX_VIEWER=excel 可回到 Excel）
        if (viewer is "" or "lazyxlsx" or "default")
        {
            try
            {
                Process.Start(
                    new ProcessStartInfo("wt.exe", BuildLazyxlsxArguments(absPath, r.Sheet, cellAddr))
                    {
                        UseShellExecute = false,
                        CreateNoWindow = true,
                    }
                );
                return $"[green]已在 lazyxlsx 打开[/] {Markup.Escape(Path.GetFileName(absPath))}  "
                    + $"Sheet:[cyan]{Markup.Escape(r.Sheet)}[/]  "
                    + $"[yellow]{cellAddr}[/]  "
                    + $"值:[yellow]{Markup.Escape(r.Value)}[/]";
            }
            catch (Exception ex)
            {
                return $"[red]lazyxlsx 启动失败：[/]{Markup.Escape(ex.Message)}"
                    + "（可设 NDT_XLSX_VIEWER=excel 临时回退到 Excel）";
            }
        }

        try
        {
            var safePath = absPath.Replace("'", "''");
            var safeSheet = r.Sheet.Replace("'", "''");
            var ps =
                $"$xl = New-Object -ComObject Excel.Application; "
                + "$xl.Visible = $true; "
                + $"$wb = $xl.Workbooks.Open('{safePath}'); "
                + "try { "
                + $"$ws = $wb.Sheets.Item('{safeSheet}'); "
                + "$ws.Activate(); "
                + $"$ws.Range('{cellAddr}').Select(); "
                + $"$xl.ActiveWindow.ScrollRow = $ws.Range('{cellAddr}').Row "
                + "} catch {}";
            Process.Start(
                new ProcessStartInfo("pwsh", $"-NoProfile -WindowStyle Hidden -Command \"{ps}\"")
                {
                    UseShellExecute = false,
                    CreateNoWindow = true,
                }
            );
            return $"[green]已打开[/] {Markup.Escape(Path.GetFileName(absPath))}  "
                + $"Sheet:[cyan]{Markup.Escape(r.Sheet)}[/]  "
                + $"[yellow]{cellAddr}[/]  "
                + $"值:[yellow]{Markup.Escape(r.Value)}[/]";
        }
        catch (Exception ex)
        {
            return $"[red]打开失败：[/]{Markup.Escape(ex.Message)}";
        }
    }

    private static string ColToLetter(int col)
    {
        var result = string.Empty;
        while (col > 0)
        {
            col--;
            result = (char)('A' + col % 26) + result;
            col /= 26;
        }
        return result;
    }

    // ── 搜索 ──────────────────────────────────────────────────────────────────

    internal static List<SearchResult> DoSearch(ExcelSearchIndex idx, string query, bool usePrefix)
    {
        if (string.IsNullOrEmpty(query))
            return [];

        List<CellHit> hits;

        if (usePrefix)
        {
            var sorted = idx.SortedKeys;
            hits = [];
            if (sorted != null)
            {
                int lo = 0,
                    hi = sorted.Length;
                while (lo < hi)
                {
                    int mid = (lo + hi) / 2;
                    if (string.Compare(sorted[mid], query, StringComparison.OrdinalIgnoreCase) < 0)
                        lo = mid + 1;
                    else
                        hi = mid;
                }
                for (int i = lo; i < sorted.Length && hits.Count < 500; i++)
                {
                    if (!sorted[i].StartsWith(query, StringComparison.OrdinalIgnoreCase))
                        break;
                    if (idx.Exact.TryGetValue(sorted[i], out var h))
                        hits.AddRange(h);
                }
            }
        }
        else
        {
            hits = idx.SearchByContains(query, StringComparison.OrdinalIgnoreCase, maxCap: 500);
        }

        var seen = new HashSet<(int, int, int)>();
        var results = new List<SearchResult>(Math.Min(hits.Count, 300));
        foreach (var h in hits)
        {
            if (!seen.Add((h.FileId, h.SheetId, h.Row)))
                continue;
            var file = h.FileId < idx.Files.Count ? idx.Files[h.FileId] : "?";
            var sheet = h.SheetId < idx.Sheets.Count ? idx.Sheets[h.SheetId] : "?";
            var val = FindValueForHit(idx, h);
            results.Add(new SearchResult(file, sheet, h.Row, h.Col, val));
            if (results.Count >= 300)
                break;
        }
        return results;
    }

    private static string FindValueForHit(ExcelSearchIndex idx, CellHit h)
    {
        int scanned = 0;
        foreach (var (k, hits) in idx.Exact)
        {
            foreach (var hit in hits)
            {
                if (hit.FileId == h.FileId && hit.Row == h.Row && hit.Col == h.Col)
                    return k;
            }
            if (++scanned > 1000)
                break;
        }
        return "";
    }

    // ── 渲染 ──────────────────────────────────────────────────────────────────

    /// <summary>
    /// 构建 Spectre markup 渲染文本（保留测试兼容性）。
    /// 返回的字符串含 Spectre markup，供测试断言。
    /// </summary>
    internal static string BuildRenderText(
        string query,
        List<SearchResult> results,
        int selectedIdx,
        bool usePrefix,
        string? statusMsg,
        bool dirty = false,
        int pageSize = 0
    )
    {
        if (pageSize <= 0)
            pageSize = PageSize;

        var sb = new StringBuilder(2048);

        var modeTag = usePrefix ? "[dim][[前缀]][/]" : "[dim][[包含]][/]";
        sb.AppendLine($"搜索 {modeTag} > [bold]{Markup.Escape(query)}[/]▌");

        if (!string.IsNullOrEmpty(statusMsg))
            sb.AppendLine(statusMsg);
        else if (string.IsNullOrEmpty(query))
            sb.AppendLine("[dim]等待输入...[/]");
        else if (dirty)
            sb.AppendLine("[dim]输入完成按 Enter 搜索[/]");
        else
            sb.AppendLine($"[dim]命中 {results.Count} 条[/]");

        sb.AppendLine();

        if (dirty)
        {
            sb.AppendLine("[dim]  （等待 Enter 确认搜索）[/]");
            sb.AppendLine();
            sb.AppendLine("[dim]↑↓/PgUp/PgDn 翻页  Enter 搜索  o 打开  Tab 切换模式  Esc 退出[/]");
            return sb.ToString();
        }

        if (results.Count == 0)
        {
            if (!string.IsNullOrEmpty(query))
                sb.AppendLine("[dim]  无结果[/]");
            sb.AppendLine();
            sb.AppendLine("[dim]↑↓/PgUp/PgDn 翻页  Enter 搜索  o 打开  Tab 切换模式  Esc 退出[/]");
            return sb.ToString();
        }

        pageSize = Math.Max(5, pageSize);
        int pageStart = (selectedIdx / pageSize) * pageSize;
        int pageEnd = Math.Min(pageStart + pageSize, results.Count);
        int totalPages = (results.Count + pageSize - 1) / pageSize;
        int curPage = selectedIdx / pageSize + 1;

        // ── 表头 ──────────────────────────────────────────────────────────────
        sb.AppendLine("[dim]#  文件 / Sheet / 值 / 位置[/]");

        for (int i = pageStart; i < pageEnd; i++)
        {
            var r = results[i];
            var isSel = i == selectedIdx;

            var parts = r.RelPath.Replace('\\', '/').Split('/');
            var shortPath = parts.Length > 2 ? string.Join("/", parts[^2], parts[^1]) : r.RelPath;

            if (isSel)
            {
                sb.AppendLine(
                    $"[green]▶[/] [bold]{Markup.Escape(shortPath)}[/]  "
                        + $"[cyan bold]{Markup.Escape(r.Sheet)}[/]  "
                        + $"[yellow bold]{Markup.Escape(r.Value)}[/]  "
                        + $"[bold]{ColToLetter(r.Col)}{r.Row}[/]"
                );
            }
            else
            {
                sb.AppendLine(
                    $"[dim]  {Markup.Escape(shortPath)}  "
                        + $"{Markup.Escape(r.Sheet)}  "
                        + $"{Markup.Escape(r.Value)}  "
                        + $"{ColToLetter(r.Col)}{r.Row}[/]"
                );
            }
        }

        if (totalPages > 1)
            sb.AppendLine(
                $"[dim]  第 {curPage}/{totalPages} 页（共 {results.Count} 条）  PgUp/PgDn 翻页[/]"
            );

        sb.AppendLine();
        sb.AppendLine("[dim]↑↓/PgUp/PgDn 翻页  Enter 搜索  o 打开  Tab 切换模式  Esc 退出[/]");

        return sb.ToString();
    }

    private static void Render(
        string query,
        List<SearchResult> results,
        int selectedIdx,
        bool usePrefix,
        string? statusMsg,
        bool dirty
    )
    {
        AnsiConsole.Clear();

        // ── 如果已有结果且非 dirty，用 Table 渲染（ratatui 风格）────────────────
        if (!dirty && results.Count > 0)
        {
            RenderTable(query, results, selectedIdx, usePrefix, statusMsg);
            return;
        }

        // ── 否则用纯文本渲染（输入中 / 无结果）─────────────────────────────────
        AnsiConsole.Markup(BuildRenderText(query, results, selectedIdx, usePrefix, statusMsg, dirty));
    }

    /// <summary>
    /// 使用 Spectre.Console Table 渲染搜索结果（ratatui 风格）。
    /// </summary>
    private static void RenderTable(
        string query,
        List<SearchResult> results,
        int selectedIdx,
        bool usePrefix,
        string? statusMsg
    )
    {
        int pageSize = PageSize;
        int pageStart = (selectedIdx / pageSize) * pageSize;
        int pageEnd = Math.Min(pageStart + pageSize, results.Count);
        int totalPages = (results.Count + pageSize - 1) / pageSize;
        int curPage = selectedIdx / pageSize + 1;

        // ── 顶部搜索栏 ────────────────────────────────────────────────────────
        var modeTag = usePrefix ? "前缀" : "包含";

        // ── 状态行 ────────────────────────────────────────────────────────────
        var statusLine = !string.IsNullOrEmpty(statusMsg)
            ? new Markup(statusMsg)
            : new Markup($"[dim]命中 {results.Count} 条[/]");

        // ── 表格 ───────────────────────────────────────────────────────────────
        var table = new Table()
            .Border(TableBorder.Rounded)
            .BorderColor(Border)
            .AddColumn(new TableColumn("#").RightAligned().Width(3))
            .AddColumn(new TableColumn("文件").LeftAligned())
            .AddColumn(new TableColumn("Sheet").LeftAligned())
            .AddColumn(new TableColumn("值").LeftAligned())
            .AddColumn(new TableColumn("位置").RightAligned().Width(5));

        for (int i = pageStart; i < pageEnd; i++)
        {
            var r = results[i];
            var isSel = i == selectedIdx;

            var parts = r.RelPath.Replace('\\', '/').Split('/');
            var shortPath = parts.Length > 2 ? string.Join("/", parts[^2], parts[^1]) : r.RelPath;
            var cellAddr = $"{ColToLetter(r.Col)}{r.Row}";

            if (isSel)
            {
                table.AddRow(
                    new Markup($"[green bold]▶[/]"),
                    new Markup($"[bold]{Markup.Escape(shortPath)}[/]"),
                    new Markup($"[cyan bold]{Markup.Escape(r.Sheet)}[/]"),
                    new Markup($"[yellow bold]{Markup.Escape(r.Value)}[/]"),
                    new Markup($"[bold]{cellAddr}[/]")
                );
            }
            else
            {
                table.AddRow(
                    new Markup("[dim] [/]"),
                    new Markup($"[dim]{Markup.Escape(shortPath)}[/]"),
                    new Markup($"[dim]{Markup.Escape(r.Sheet)}[/]"),
                    new Markup($"[dim]{Markup.Escape(r.Value)}[/]"),
                    new Markup($"[dim]{cellAddr}[/]")
                );
            }
        }

        // ── 底栏 ───────────────────────────────────────────────────────────────
        var pageInfo = totalPages > 1
            ? $"[dim]第 {curPage}/{totalPages} 页 · 共 {results.Count} 条  |  [/]"
            : "";
        var footer = new Markup(
            $"{pageInfo}[dim]↑↓翻页  Enter搜索  o打开  Tab切换模式  Esc退出[/]"
        );

        // ── 组装布局 ──────────────────────────────────────────────────────────
        // Header 字符串会被按 markup 解析：modeTag 的 [包含]/[前缀] 必须转义成 [[..]]，
        // query 同样要转义（值里常见 [Season]、[26001001,...] 等方括号），否则抛 MarkupException
        var panel = new Panel(table)
            .Header($"搜索 [[{modeTag}]] > {Markup.Escape(query)}▌")
            .BorderColor(Border);

        AnsiConsole.Write(panel);
        AnsiConsole.WriteLine();
        AnsiConsole.Write(statusLine);
        AnsiConsole.WriteLine();
        AnsiConsole.Write(footer);
    }

    internal readonly record struct SearchResult(
        string RelPath,
        string Sheet,
        int Row,
        int Col,
        string Value
    );

    /// <summary>
    /// 从 startDir 向上查找含 Excels 子目录的根，返回 Excels 目录绝对路径；找不到返回 null。
    /// </summary>
    private static string? FindExcelsRoot(string startDir)
    {
        var current = startDir;
        while (current != null)
        {
            var excels = Path.Combine(current, "Excels");
            if (Directory.Exists(excels))
                return excels;
            var parent = Path.GetDirectoryName(current);
            if (parent == current)
                break;
            current = parent;
        }
        return null;
    }
}