using System.Text;
using System.Threading.Tasks;
using LibGit2Sharp;
using NumDesTools.UI;

namespace NumDesTools.ConflictResolver;

/// <summary>
/// Ribbon 按钮的两个入口：Git 冲突解决 + 手动双文件对比。
/// </summary>
public static class ExcelConflictEntry
{
    /// <summary>
    /// 自动检测当前 Git 仓库中处于冲突状态（UU）的 xlsx 文件，
    /// 让用户选择一个，提取 ORIG_HEAD/MERGE_HEAD 两版本，打开对比窗口。
    /// </summary>
    public static void OpenGitConflict()
    {
        var gitRoot = ResolveGitRootForRibbon();
        if (gitRoot is null)
            return;
        RunConflictManager(gitRoot, AppServices.Config.Git.SkipHashFiles);
    }

    private static string? ResolveGitRootForRibbon()
    {
        var workbookRoot = ResolveGitRootFromActiveWorkbook();
        if (!string.IsNullOrWhiteSpace(workbookRoot) && Directory.Exists(workbookRoot))
            return workbookRoot;

        var configuredRoot = AppServices.Config.Git.RootPath?.Trim();
        if (!string.IsNullOrWhiteSpace(configuredRoot) && Directory.Exists(configuredRoot))
            return configuredRoot;

        var initialPath = GetActiveWorkbookDirectory();
        if (!Directory.Exists(initialPath))
            initialPath = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);

        using var dialog = new System.Windows.Forms.FolderBrowserDialog
        {
            Description =
                "当前工作簿不在 Git 仓库中，或配置路径在本机无效。请选择本机仓库中的任意文件夹。",
            ShowNewFolderButton = false,
        };
        if (Directory.Exists(initialPath))
            dialog.SelectedPath = initialPath;

        if (dialog.ShowDialog() != System.Windows.Forms.DialogResult.OK)
            return null;

        string? selectedRoot;
        try
        {
            selectedRoot = SvnGitTools.FindGitRoot(dialog.SelectedPath);
        }
        catch (Exception ex)
        {
            System.Windows.MessageBox.Show($"读取所选 Git 仓库失败：{ex.Message}", "错误");
            return null;
        }

        if (string.IsNullOrWhiteSpace(selectedRoot) || !Directory.Exists(selectedRoot))
        {
            System.Windows.MessageBox.Show(
                $"所选目录不属于可访问的 Git 仓库：\n{dialog.SelectedPath}",
                "提示"
            );
            return null;
        }

        // GitRootPath is machine-local: persist the selected local path in this user's config.
        AppServices.GlobalValue.SaveValue("GitRootPath", selectedRoot);
        NumDesAddIn.GitRootPath = selectedRoot;
        return selectedRoot;
    }

    private static string? GetActiveWorkbookDirectory()
    {
        try
        {
            var workbookPath = (string)AppServices.App.ActiveWorkbook.FullName;
            var directory = Path.GetDirectoryName(workbookPath);
            return Directory.Exists(directory) ? directory : null;
        }
        catch
        {
            return null;
        }
    }

    /// <summary>
    /// Scanner --conflict-manager 入口：全功能冲突管理器，不依赖 AppServices。
    /// gitRoot 由调用方从 cwd 向上找 .git 目录后传入。
    /// </summary>
    public static void RunConflictManager(string gitRoot, bool skipHash = true)
    {
        string? lastSelected = null;

        while (true)
        {
            // 每次循环重新读取最新冲突列表（上一次 git add 后列表会缩短）
            List<string> allXlsx;
            List<string> allHashFiles = [];
            try
            {
                using var repo = new Repository(gitRoot);
                var allConflicted = repo
                    .Index.Conflicts.Select(c => c.Ours?.Path ?? c.Theirs?.Path ?? string.Empty)
                    .Where(p => !string.IsNullOrEmpty(p))
                    .Distinct()
                    .OrderBy(p => p)
                    .ToList();

                allXlsx = allConflicted.Where(ConflictFileTypes.IsDiffableTable).ToList();

                // .xll 是插件构建产物，始终自动以对方版本为准，不进 picker
                var xllFiles = allConflicted
                    .Where(p => p.EndsWith(".xll", StringComparison.OrdinalIgnoreCase))
                    .ToList();
                allHashFiles.AddRange(xllFiles.Where(p => !allHashFiles.Contains(p)));

                // 收集所有带 # 的冲突文件（不限扩展名：xlsm/txt 都要）
                if (skipHash)
                    allHashFiles.AddRange(
                        allConflicted.Where(p =>
                            Path.GetFileName(p).Contains('#') && !allHashFiles.Contains(p)
                        )
                    );
            }
            catch (Exception ex)
            {
                System.Windows.MessageBox.Show($"读取 Git 状态失败：{ex.Message}", "错误");
                break;
            }

            List<string> conflictedFiles;
            {
                // allHashFiles（# 文件 + .xll）全部以对方版本为准，不进 picker
                using var repo = new Repository(gitRoot);
                var autoErrors = new List<string>();
                foreach (var p in allHashFiles)
                {
                    var error = AutoAcceptTheirs(repo, gitRoot, p);
                    if (error != null) autoErrors.Add($"{p}: {error}");
                }
                if (autoErrors.Count > 0)
                {
                    System.Windows.MessageBox.Show(
                        "自动接受失败，冲突仍需处理：\n" + string.Join("\n", autoErrors), "错误");
                    break;
                }

                conflictedFiles = skipHash
                    ? allXlsx.Where(p => !Path.GetFileName(p).Contains('#')).ToList()
                    : allXlsx;
            }

            if (conflictedFiles.Count == 0)
            {
                System.Windows.MessageBox.Show("所有 xlsx 冲突已全部解决。", "完成");
                break;
            }

            // 每次都 new，避免 ShowDialog 在已关闭窗口上重复调用；始终显示 picker 确保用户可返回上层
            var picker = new GitConflictPickerWindow(conflictedFiles, skipHash, gitRoot);
            picker.RefreshList(conflictedFiles, lastSelected);
            skipHash = picker.SkipHash;
            if (picker.ShowDialog() != true)
                break;
            var chosen = picker.SelectedFile!;
            lastSelected = chosen;
            skipHash = picker.SkipHash;
            var oursBranch = picker.SelectedBranch;

            var workingFilePath = Path.Combine(
                gitRoot,
                chosen.Replace('/', Path.DirectorySeparatorChar)
            );
            var applied = ExtractAndOpen(
                gitRoot,
                chosen,
                workingFilePath,
                autoGitAdd: true,
                oursBranchHint: oursBranch
            );
            if (!applied)
                continue;
        }
    }

    // ── 重新合并（lazygit「重新合并」Shift+R 的 ribbon 入口）──────────────────

    /// <summary>diff-tree 状态字母转中文标记（未知字母原样返回）。</summary>
    private static string StatusLabel(string status) =>
        status switch
        {
            "M" => "改",
            "A" => "增",
            "D" => "删",
            "R" => "移",
            _ => status,
        };

    /// <summary>
    /// Ribbon「重新合并」入口：扫描当前分支的 merge commits，只列出"值得重放"的
    /// 异常合并（丢弃型：结果==主分支侧，来源变更被全部丢弃；以及有手改的部分采纳型），
    /// 完全采纳来源变更的正常合并（重放必然无效果）不列出。
    /// 后续处理与 lazygit Shift+R 脚本一致：成功只留在暂存区不自动提交；
    /// 产生冲突则保留 MERGE_HEAD 交人工解决。
    /// </summary>
    public static void OpenGitReapplyMerge()
    {
        var gitRoot = ResolveGitRootForRibbon();
        if (gitRoot is null)
            return;

        // 流式：首屏同步扫最多 50 条合并找异常条目（1-3 秒），秒开窗口；
        // 滚动触底后后台继续扫描（每批 20 条、每次最多扫 200 条）
        var scanner = new MergeCommitScanner(gitRoot);
        var sw = Stopwatch.StartNew();
        var entries = scanner.ScanAbnormalMerges(want: FirstPageSize, maxScan: FirstScanLimit);
        PluginLog.Write(
            $"[Timing] 重新合并首屏扫描: {sw.ElapsedMilliseconds}ms scanned={scanner.ScannedCount} hit={entries.Count}"
        );
        if (entries.Count == 0 && scanner.ScanDone && scanner.ScannedCount == 0)
        {
            System.Windows.MessageBox.Show("当前分支找不到任何 merge commit。", "重新合并");
            return;
        }

        var picker = new GitHistoryPickerWindow(
            "选择要重新合并的 merge commit",
            (skip, size) =>
            {
                // 按钮驱动：每次点击扫 100 条合并，Done=已扫到历史尽头
                var r = scanner.ScanAbnormalMerges(want: size, maxScan: 100);
                return new GitHistoryPickerWindow.LoadPageResult(r, scanner.ScanDone);
            },
            ["ok"],
            entries,
            pageSize: MergePageSize,
            listHint: "列表只显示丢弃型合并（来源变更被全部丢弃、重放可找回）；点击条目展开详情，再点一次收起",
            buttonDrivenLoading: true
        );
        if (picker.ShowDialog() != true || picker.SelectedSha == null)
            return;

        (MergeReapplyStatus Status, string Message) result;
        try
        {
            sw.Restart();
            result = MergeReapply.Reapply(gitRoot, picker.SelectedSha);
            PluginLog.Write($"[Timing] 重新合并执行: {sw.ElapsedMilliseconds}ms");
        }
        catch (Exception ex)
        {
            System.Windows.MessageBox.Show($"重新合并失败：{ex.Message}", "错误");
            return;
        }

        switch (result.Status)
        {
            case MergeReapplyStatus.ReappliedClean:
                System.Windows.MessageBox.Show(
                    result.Message
                        + "\n\n完成检查后手动 git commit；若包含 xlsx 冲突，请使用菜单里的「解决Git冲突」。",
                    "重新合并"
                );
                break;
            case MergeReapplyStatus.Conflicts:
                // 与 lazygit Shift+R 一致：冲突状态保留（MERGE_HEAD/index），交人工解决
                if (
                    System.Windows.MessageBox.Show(
                        result.Message + "\n\n是否立即打开冲突解决管理器？",
                        "重新合并",
                        System.Windows.MessageBoxButton.YesNo,
                        System.Windows.MessageBoxImage.Question
                    ) == System.Windows.MessageBoxResult.Yes
                )
                    RunConflictManager(gitRoot, AppServices.Config.Git.SkipHashFiles);
                break;
            default:
                System.Windows.MessageBox.Show(result.Message, "重新合并");
                break;
        }
    }

    // 「重新合并」列表的流式参数：首屏扫 50 条合并找异常条目（秒开窗口），
    // 滚动触底后台继续扫描（每批 20 条合并、最多攒 10 条异常返回）
    private const int FirstPageSize = 5;
    private const int MergePageSize = 10;
    private const int FirstScanLimit = 50;
    private const int ScanBatchSize = 20;

    /// <summary>
    /// merge commit 扫描器：按批次扫描 merge commits，批量解析双父 tree 后内存判定
    /// 是否"值得重放"（丢弃型/部分采纳型），完全采纳来源变更的正常合并被剔除。
    /// 每批仅 2 次 git 进程（log + log --no-walk），异常条目另加 2 次（merge-base+diff-tree）。
    /// 窗口保证串行调用（LoadNextPage 的 _isLoading 防重入），无需加锁。
    /// </summary>
    private sealed class MergeCommitScanner(string gitRoot)
    {
        private int _scanCursor;
        private bool _scanDone;

        public int ScannedCount => _scanCursor;

        public bool ScanDone => _scanDone;

        /// <summary>扫描至多 maxScan 条合并，返回其中"值得重放"的异常条目（可能不足 want 或为 0）。</summary>
        public List<GitHistoryPickerWindow.CommitEntry> ScanAbnormalMerges(int want, int maxScan)
        {
            var found = new List<GitHistoryPickerWindow.CommitEntry>();
            var scanned = 0;
            while (found.Count < want && scanned < maxScan && !_scanDone)
            {
                var batch = MergeReapply.ListMergeCommits(gitRoot, _scanCursor, ScanBatchSize);
                if (batch.Count == 0)
                {
                    _scanDone = true;
                    break;
                }
                _scanCursor += batch.Count;
                scanned += batch.Count;

                // 批量解析全部双父的 tree 与说明（单次 log --no-walk）
                var parents = MergeReapply.ResolveParents(
                    gitRoot,
                    batch.SelectMany(m => new[] { m.Parent1Sha, m.Parent2Sha })
                );

                foreach (var m in batch)
                {
                    if (
                        !parents.TryGetValue(m.Parent1Sha, out var p1)
                        || !parents.TryGetValue(m.Parent2Sha, out var p2)
                    )
                        continue;
                    var relation = MergeReapply.JudgeMergeRelation(
                        m.TreeSha,
                        p1.TreeSha,
                        p2.TreeSha
                    );
                    // 只保留丢弃型（结果==M¹，来源变更被全部丢弃、值得重放）；
                    // 完全采纳（重放无效果）与部分采纳（共享分支上冲突解决手改是常态，全是噪音）都不列
                    if (relation != MergeReapply.MergeTreeRelation.SameAsFirstParent)
                        continue;
                    var files = MergeReapply.GetSourceSideFiles(
                        gitRoot,
                        m.Parent1Sha,
                        m.Parent2Sha
                    );
                    found.Add(
                        new GitHistoryPickerWindow.CommitEntry(
                            m.Sha,
                            $"{m.ShortSha}  {m.Date}  {m.Author, -16}  {m.Message}",
                            m.Author,
                            BuildMergeDetail(m, p1, p2, relation, files)
                        )
                        {
                            // 丢弃型（结果==主分支侧）整条标红，一眼识别
                            IsHighlighted = true,
                        }
                    );
                }
                if (batch.Count < ScanBatchSize)
                    _scanDone = true;
            }
            return found;
        }
    }

    /// <summary>
    /// 拼接某 merge commit 的详情文本：丢弃型警示 + 合并双方 M1/M2 +
    /// 来源侧真实变更（merge-base..M²，即「重新合并」实际重放的内容，
    /// 与 git show 的结合 diff 语义不同，后者对丢弃型合并显示为空）。
    /// </summary>
    private static string BuildMergeDetail(
        MergeReapply.MergeCommitInfo merge,
        MergeReapply.ParentInfo parent1,
        MergeReapply.ParentInfo parent2,
        MergeReapply.MergeTreeRelation relation,
        List<(string Status, string Path)> files
    )
    {
        var lines = new List<string>();
        if (relation == MergeReapply.MergeTreeRelation.SameAsFirstParent)
            lines.Add(
                "⚠ 丢弃型合并：结果与主分支侧完全一致，来源变更当时被全部丢弃——重新合并会把它们带回来"
            );

        lines.Add($"M1  {parent1.Sha[..8]}  {parent1.Subject}");
        lines.Add($"M2  {parent2.Sha[..8]}  {parent2.Subject}");
        if (files.Count > 0)
        {
            lines.Add($"── 将被重放的来源变更（{files.Count} 个文件）");
            lines.AddRange(files.Select(f => $"{StatusLabel(f.Status)}  {f.Path}"));
        }
        if (files.Count == 0)
            lines.Add("来源侧无文件变更。");
        lines.Add("· 再次点击本条目可收起详情");
        return string.Join("\n", lines);
    }

    /// 从当前活动工作簿路径或 GitRootPath 推算 Excel 文件扫描根目录。
    /// 策略：沿当前工作簿路径向上找名为 "Excels" 的祖先目录；
    ///       若找不到，则沿 GitRootPath 向上找；
    ///       都找不到则用 GitRootPath 本身。
    private static string ResolveExcelRoot(string gitRoot)
    {
        // 1. 从当前活动工作簿路径推算
        try
        {
            var wbPath = (string)AppServices.App.ActiveWorkbook.FullName;
            if (!string.IsNullOrEmpty(wbPath))
            {
                var dir = Path.GetDirectoryName(wbPath);
                while (!string.IsNullOrEmpty(dir))
                {
                    if (Path.GetFileName(dir).Equals("Excels", StringComparison.OrdinalIgnoreCase))
                        return dir;
                    dir = Path.GetDirectoryName(dir);
                }
            }
        }
        catch { }

        // 2. 从 GitRootPath 向上找 Excels
        {
            var dir = gitRoot;
            while (!string.IsNullOrEmpty(dir))
            {
                if (Path.GetFileName(dir).Equals("Excels", StringComparison.OrdinalIgnoreCase))
                    return dir;
                dir = Path.GetDirectoryName(dir);
            }
        }

        // 3. 退回 GitRootPath
        return gitRoot;
    }

    /// <summary>
    /// 从当前活动工作簿路径推算 Git 仓库根目录（ribbon 入口专用）。
    /// Scanner / Rust-TUI 从项目上下文（--git-root / cwd / 文件路径）拿仓库根，天然知道项目路径；
    /// ribbon 在 Excel.exe 里跑、cwd 不是仓库，只能靠当前打开的工作簿路径向上找 .git。
    /// 找不到返回 null，由调用方回退到 GitRootPath 配置槽（避免被首次存盘的单一仓库锁死）。
    /// </summary>
    private static string? ResolveGitRootFromActiveWorkbook()
    {
        try
        {
            var wbPath = (string)AppServices.App.ActiveWorkbook.FullName;
            return string.IsNullOrEmpty(wbPath) ? null : SvnGitTools.FindGitRoot(wbPath);
        }
        catch
        {
            return null;
        }
    }

    /// <summary>
    /// 让用户选择一个 xlsx 文件，浏览其 Git 提交历史，
    /// 可选 "历史版本 vs 工作区"（支持写回 + git add）
    /// 或 "任意两个历史版本对比"（不写回）。
    /// 提交历史分页加载：初始 30 条，滚动到底自动追加。
    /// </summary>
    public static void OpenGitHistory()
    {
        var gitRoot = ResolveGitRootForRibbon();
        if (gitRoot is null)
            return;

        AppServices.GlobalValue.Value.TryGetValue("HistoryFileLastDir", out var lastDir);

        while (true)
        {
            var pickRoot = ResolveExcelRoot(gitRoot);
            var filePicker = new NumDesTools.UI.ExcelFilePickerWindow(pickRoot);
            if (filePicker.ShowDialog() != true || filePicker.SelectedFile == null)
                return;
            AppServices.GlobalValue.SaveValue(
                "HistoryFileLastDir",
                Path.GetDirectoryName(filePicker.SelectedFile) ?? gitRoot
            );
            lastDir = Path.GetDirectoryName(filePicker.SelectedFile) ?? gitRoot;

            var absPath = filePicker.SelectedFile;
            var relativePath = Path.GetRelativePath(gitRoot, absPath).Replace('\\', '/');
            var fileName = Path.GetFileName(absPath);

            var tmpDir = Path.Combine(Path.GetTempPath(), "NumDesExcelDiff");
            Directory.CreateDirectory(tmpDir);

            GitHistoryPickerWindow.CommitEntry ToEntry(
                (string sha, string shortSha, string date, string author, string message) c
            ) => new(c.sha, $"{c.shortSha}  {c.date}  {c.author, -16}  {c.message}", c.author);

            GitHistoryPickerWindow.LoadPageResult LoadPage(int skip, int size)
            {
                var entries = ReadGitLogForFile(gitRoot, relativePath, skip, size)
                    .Select(ToEntry)
                    .ToList();
                // 返回不足一页 = 该文件的提交历史已到底
                return new GitHistoryPickerWindow.LoadPageResult(entries, entries.Count < size);
            }

            // 循环：对比窗口取消后回到历史选择器
            while (true)
            {
                var picker = new GitHistoryPickerWindow(
                    $"选择历史版本 — {fileName}",
                    LoadPage,
                    ["working", "another"]
                );
                if (picker.ShowDialog() != true)
                    break;

                var selectedSha = picker.SelectedSha!;
                var selectedShortSha = selectedSha[..Math.Min(7, selectedSha.Length)];
                var mode = picker.SelectedMode!;
                var snapshot = picker.LoadedEntries.ToList();

                if (mode == "working")
                {
                    var histPath = Path.Combine(tmpDir, $"hist_{selectedShortSha}_{fileName}");
                    try
                    {
                        GitShowBySha(gitRoot, selectedSha, relativePath, histPath);
                    }
                    catch (Exception ex)
                    {
                        System.Windows.MessageBox.Show($"提取历史版本失败：{ex.Message}", "错误");
                        continue;
                    }
                    OpenWindow(
                        histPath,
                        absPath,
                        outPath: absPath,
                        autoGitAdd: true,
                        oursLabel: selectedShortSha,
                        theirsLabel: "工作区"
                    );
                }
                else
                {
                    var firstIdx = snapshot.FindIndex(e => e.Sha == selectedSha);
                    var picker2 = new GitHistoryPickerWindow(
                        $"选择第二个历史版本 — {fileName}（第一个：{selectedShortSha}）",
                        LoadPage,
                        ["ok"],
                        snapshot,
                        Math.Min(firstIdx + 1, snapshot.Count - 1)
                    );
                    if (picker2.ShowDialog() != true)
                        continue;

                    var sha2 = picker2.SelectedSha!;
                    var shortSha2 = sha2[..Math.Min(7, sha2.Length)];
                    var histPath = Path.Combine(tmpDir, $"hist_{selectedShortSha}_{fileName}");
                    var histPath2 = Path.Combine(tmpDir, $"hist_{shortSha2}_{fileName}");
                    try
                    {
                        GitShowBySha(gitRoot, selectedSha, relativePath, histPath);
                        GitShowBySha(gitRoot, sha2, relativePath, histPath2);
                    }
                    catch (Exception ex)
                    {
                        System.Windows.MessageBox.Show($"提取历史版本失败：{ex.Message}", "错误");
                        continue;
                    }
                    OpenWindow(
                        histPath,
                        histPath2,
                        outPath: null,
                        autoGitAdd: false,
                        oursLabel: selectedShortSha,
                        theirsLabel: shortSha2
                    );
                }
            }
            // 历史窗口关闭后回到文件选择器
        } // end while(true)
    }

    /// <summary>
    /// 让用户分别选择两个 xlsx 文件，打开对比/合并窗口。
    /// 写回时弹另存为对话框（不执行 git add）。
    /// </summary>
    public static void OpenManualCompare()
    {
        using var dlgA = new OpenFileDialog
        {
            Title = "选择【我的】文件（OURS / 基础版本）",
            Filter = ConflictFileTypes.DialogFilter,
        };
        if (dlgA.ShowDialog() != DialogResult.OK)
            return;

        using var dlgB = new OpenFileDialog
        {
            Title = "选择【他的】文件（THEIRS / 对比版本）",
            Filter = ConflictFileTypes.DialogFilter,
            InitialDirectory = Path.GetDirectoryName(dlgA.FileName),
        };
        if (dlgB.ShowDialog() != DialogResult.OK)
            return;

        OpenWindow(dlgA.FileName, dlgB.FileName, outPath: null, autoGitAdd: false);
    }

    // ── 批量自动解决 ──────────────────────────────────────────────────────────

    /// <summary>
    /// 对列表中所有 xlsx 冲突文件尝试自动解决：
    /// 三方预选后所有 Modified 格均有默认选项 → 直接 apply + git add；
    /// 有任意格双方都改了（需人工选择）→ 保留在返回列表。
    /// </summary>
    /// <param name="gitRoot">Git 仓库根目录</param>
    /// <param name="conflictFiles">相对路径列表</param>
    /// <param name="progress">进度回调（每处理一个文件调用一次）</param>
    /// <returns>(手动处理文件列表, 报错文件+原因列表)</returns>
    public static (List<string> manual, List<string> errors) BatchAutoResolve(
        string gitRoot,
        IReadOnlyList<string> conflictFiles,
        IProgress<(int done, int total, string file)>? progress = null
    )
    {
        var result = BatchAutoResolveDetailed(gitRoot, conflictFiles, progress);
        return (result.Manual, result.Errors);
    }

    public sealed record BatchAutoResolveResult(
        List<string> Resolved, List<string> Manual, List<string> Errors, List<string> Skipped
    );

    public static BatchAutoResolveResult BatchAutoResolveDetailed(
        string gitRoot,
        IReadOnlyList<string> conflictFiles,
        IProgress<(int done, int total, string file)>? progress = null
    )
    {
        var tmpDir = Path.Combine(Path.GetTempPath(), "NumDesExcelDiff");
        Directory.CreateDirectory(tmpDir);

        // ── 阶段一：并行 Diff（纯读，MiniExcel + libgit2 读取，无写操作）──────────
        // 每线程独立 Repository 实例（libgit2 非线程安全），临时文件名含 index 防碰撞
        // ours 临时文件留到 Phase 2 Apply 之后再删（ConflictApplier.Apply 内部用 diff.OursPath）
        var diffResults = new System.Collections.Concurrent.ConcurrentDictionary<string, FileDiff>(
            StringComparer.Ordinal
        );
        var diffErrors = new System.Collections.Concurrent.ConcurrentBag<(
            string relPath,
            string msg
        )>();
        int parallelDone = 0;

        Parallel.ForEach(
            conflictFiles.Select((p, i) => (p, i)),
            new ParallelOptions
            {
                MaxDegreeOfParallelism = Math.Max(1, Environment.ProcessorCount - 1),
            },
            item =>
            {
                var (relPath, idx) = item;
                var normPath = relPath.Replace('\\', '/');
                var fileName = Path.GetFileName(relPath);
                // index 后缀防止不同路径同名文件碰撞
                var oursPath = Path.Combine(tmpDir, $"batch_{idx}_ours_{fileName}");
                var theirsPath = Path.Combine(tmpDir, $"batch_{idx}_theirs_{fileName}");
                var basePath = Path.Combine(tmpDir, $"batch_{idx}_base_{fileName}");

                try
                {
                    string? resolvedBase = null;
                    // 每线程独立 Repository 实例，blob 提取后立即释放
                    using (var repo = new Repository(gitRoot))
                    {
                        var conflict = repo.Index.Conflicts[normPath];
                        if (conflict == null)
                            return; // 冲突已被其他操作解决，跳过

                        void WriteBlob(IndexEntry? entry, string outFile)
                        {
                            if (entry == null)
                                return;
                            var blob = repo.Lookup<Blob>(entry.Id);
                            using var src = blob.GetContentStream();
                            using var dst = new FileStream(
                                outFile,
                                FileMode.Create,
                                FileAccess.Write
                            );
                            src.CopyTo(dst);
                        }

                        WriteBlob(conflict.Ours, oursPath);
                        WriteBlob(conflict.Theirs, theirsPath);
                        if (conflict.Ancestor != null)
                        {
                            try
                            {
                                WriteBlob(conflict.Ancestor, basePath);
                                resolvedBase = basePath;
                            }
                            catch { }
                        }
                    }

                    // 同一仓库内已确认的 theirs 历史才影响自动选边；无法定位历史时维持普通三方规则。
                    using var history = TheirsRevertHistory.TryCreate(gitRoot, relPath);
                    var diff = ExcelConflictDiffer.Diff(
                        oursPath,
                        theirsPath,
                        resolvedBase,
                        requireManual: false,
                        logicalFileName: fileName,
                        targetPath: Path.Combine(gitRoot, relPath.Replace('/', Path.DirectorySeparatorChar))
                    );
                    history?.FlagReverts(diff);
                    diffResults[relPath] = diff;
                }
                catch (Exception ex)
                {
                    diffErrors.Add((relPath, ex.Message));
                    PluginLog.Write($"[BatchAutoResolve] Diff 失败 {fileName}: {ex}");
                }
                finally
                {
                    // All three source snapshots remain verifiable until Phase 2 completes.
                    if (!diffResults.ContainsKey(relPath))
                    {
                        TryDelete(oursPath);
                        TryDelete(theirsPath);
                        TryDelete(basePath);
                    }
                    System.Threading.Interlocked.Increment(ref parallelDone);
                    progress?.Report((parallelDone, conflictFiles.Count, relPath));
                }
            }
        );

        // ── 阶段二：串行 Apply + git-add（Index.Write 文件级互斥，必须串行）──────
        var manual = new List<string>();
        var resolved = new List<string>();
        var skipped = new List<string>();
        var errors = diffErrors.Select(e => $"{Path.GetFileName(e.relPath)}: {e.msg}").ToList();
        int done = 0;

        foreach (var relPath in conflictFiles)
        {
            // Diff 阶段已报错的文件，直接列入手动处理
            if (diffErrors.Any(e => e.relPath == relPath))
            {
                manual.Add(relPath);
                done++;
                continue;
            }

            if (!diffResults.TryGetValue(relPath, out var diff))
            {
                // 未在 diffResults 中 = 冲突已解决或无需处理，跳过
                skipped.Add(relPath);
                done++;
                continue;
            }

            if (diff.HasUnresolved)
            {
                manual.Add(relPath);
                foreach (var source in diff.SourceVersions) TryDelete(source.FullPath);
                done++;
                continue;
            }

            try
            {
                var workingPath = Path.Combine(
                    gitRoot,
                    relPath.Replace('/', Path.DirectorySeparatorChar)
                );
                ConflictApplier.Apply(diff, workingPath, gitAdd: true);
                resolved.Add(relPath);
            }
            catch (Exception ex)
            {
                manual.Add(relPath);
                errors.Add($"{Path.GetFileName(relPath)}: {ex.Message}");
                PluginLog.Write($"[BatchAutoResolve] Apply 失败 {Path.GetFileName(relPath)}: {ex}");
            }
            finally
            {
                // Apply 已完成来源版本检查后才清理三方临时文件。
                foreach (var source in diff.SourceVersions) TryDelete(source.FullPath);
            }
            done++;
        }

        progress?.Report((done, conflictFiles.Count, string.Empty));

        if (errors.Count > 0)
            PluginLog.Write(
                $"[BatchAutoResolve] {errors.Count} 个文件处理报错:\n" + string.Join("\n", errors)
            );

        return new BatchAutoResolveResult(resolved, manual, errors, skipped);
    }

    // ── 内部 ─────────────────────────────────────────────────────────────────

    // 文件名含 # 或扩展名为 .xll：直接用对方版本覆盖工作区并 git add。
    // 非正式 # sheet 的忽略规则属于 Differ，不是这个整文件规则。
    internal static string? AutoAcceptTheirs(Repository repo, string gitRoot, string relativePath)
    {
        try
        {
            var workingPath = Path.Combine(
                gitRoot,
                relativePath.Replace('/', Path.DirectorySeparatorChar)
            );
            var targetVersion = FileVersionSnapshot.Capture(workingPath);
            var gitDir = repo.Info.Path;
            var theirsSha =
                ReadGitHeadFile(gitDir, "CHERRY_PICK_HEAD")
                ?? ReadGitHeadFile(gitDir, "MERGE_HEAD");
            if (theirsSha == null)
                return "无法确定对方提交（没有 MERGE_HEAD 或 CHERRY_PICK_HEAD）。";
            var commit = repo.Lookup<Commit>(theirsSha);
            if (commit == null)
                return "无法读取对方提交。";
            var entry = commit[relativePath.Replace('\\', '/')];
            if (entry == null)
                return "对方提交中不存在此文件，未自动接受。";

            var blob = (Blob)entry.Target;
            Directory.CreateDirectory(Path.GetDirectoryName(workingPath)!);
            // Keep an owned copy until staging finishes. A failed index write must not
            // silently leave the newly accepted file presented as the old conflict.
            string? backup = null;
            var retainBackup = false;
            try
            {
                if (targetVersion.Exists)
                {
                    backup = workingPath + "." + Guid.NewGuid().ToString("N") + ".autoaccept-backup";
                    File.Copy(workingPath, backup, overwrite: false);
                    targetVersion.EnsureUnchanged("目标");
                }
                var write = XlsxEditor.AtomicFileWriter.Write(workingPath, temp =>
                {
                    using (var src = blob.GetContentStream())
                    using (var dst = new FileStream(temp, FileMode.CreateNew, FileAccess.Write))
                        src.CopyTo(dst);
                    if (!ConflictFileTypes.IsDiffableTable(relativePath)) return;
                    if (ExcelConflictDiffer.GetStructuralConflicts(temp).Count > 0)
                        throw new InvalidOperationException("对方文件存在重复主键，禁止自动接受。");
                    var conflict = repo.Index.Conflicts[relativePath.Replace('\\', '/')];
                    foreach (var stage in new[] { conflict?.Ancestor, conflict?.Ours, conflict?.Theirs })
                    {
                        if (stage == null) continue;
                        var stagePath = temp + ".stage";
                        try
                        {
                            using (var src = repo.Lookup<Blob>(stage.Id).GetContentStream())
                            using (var dst = File.Create(stagePath)) src.CopyTo(dst);
                            if (ExcelConflictDiffer.GetStructuralConflicts(stagePath).Count > 0)
                                throw new InvalidOperationException("冲突来源存在重复主键，禁止自动接受。");
                        }
                        finally { File.Delete(stagePath); }
                    }
                }, targetVersion);
                if (!write.Succeeded)
                    throw new InvalidOperationException("自动接受失败；目标未替换，未执行 git add。", write.Error);

                try
                {
                    repo.Index.Add(relativePath.Replace('\\', '/'));
                    repo.Index.Write();
                }
                catch (Exception stageError)
                {
                    try
                    {
                        var published = FileVersionSnapshot.Capture(workingPath);
                        using var expected = blob.GetContentStream();
                        using var current = new FileStream(workingPath, FileMode.Open, FileAccess.Read, FileShare.Read);
                        if (!System.Security.Cryptography.SHA256.HashData(expected).SequenceEqual(
                                System.Security.Cryptography.SHA256.HashData(current)))
                            throw new InvalidOperationException("文件在暂存失败后被外部修改，拒绝覆盖。");
                        current.Dispose();
                        published.EnsureUnchanged("自动接受结果");
                        if (backup != null)
                        {
                            var restored = XlsxEditor.AtomicFileWriter.Write(workingPath,
                                temp => File.Copy(backup, temp), published);
                            if (!restored.Succeeded)
                                throw new IOException("恢复原文件失败。", restored.Error);
                        }
                        else
                        {
                            published.EnsureUnchanged("自动接受结果");
                            File.Delete(workingPath);
                        }
                    }
                    catch (Exception restoreError)
                    {
                        retainBackup = backup != null;
                        throw new InvalidOperationException(
                            $"git 暂存失败：{stageError.Message}；恢复失败：{restoreError.Message}。原文件备份：{backup ?? "无"}", stageError);
                    }
                    throw new InvalidOperationException($"git 暂存失败，已恢复原文件：{stageError.Message}", stageError);
                }
            }
            finally
            {
                if (backup != null && !retainBackup) TryDelete(backup);
            }

            var sha8 = theirsSha.Length >= 8 ? theirsSha[..8] : theirsSha;
            PluginLog.Verbose(
                $"[SkipHash] 跳过 # 文件，以对方版本为准: {Path.GetFileName(relativePath)}  (theirs={sha8})"
            );
            // 同步追加到 merge 消息文件，与手动解决冲突保持一致
            try
            {
                ConflictApplier.AppendMergeMsgPublic(gitRoot, Path.GetFileName(relativePath));
            }
            catch { }
            return null;
        }
        catch (Exception ex)
        {
            PluginLog.Write(
                $"[SkipHash] {Path.GetFileName(relativePath)} 自动接受对方版本失败: {ex.Message}"
            );
            return ex.Message;
        }
    }

    /// <summary>从 git index 提取的冲突三方文件路径 + UI 展示用的分支标签，WPF/TUI 两条路径共用。</summary>
    internal readonly record struct ConflictBlobResult(
        string OursPath,
        string TheirsPath,
        string? BasePath,
        string? OursLabel,
        string? TheirsLabel,
        string? HeadBranch
    );

    // knownTheirsSha：cherry-pick --no-commit 不写 CHERRY_PICK_HEAD，调用方直接传 commit SHA
    // oursBranchHint / theirsBranchHint：调用方已知的分支名，省去反向推导
    // 返回 null=Index 中找不到该冲突条目；不依赖任何 UI，供 WPF（ExtractAndOpen）和 TUI（ConflictManagerTui）共用
    internal static ConflictBlobResult? ExtractConflictBlobs(
        string gitRoot,
        string relativePath,
        string? knownTheirsSha = null,
        string? oursBranchHint = null,
        string? theirsBranchHint = null
    )
    {
        var tmpDir = Path.Combine(Path.GetTempPath(), "NumDesExcelDiff");
        Directory.CreateDirectory(tmpDir);

        var normPath = relativePath.Replace('\\', '/');
        var oursPath = Path.Combine(tmpDir, "ours_" + Path.GetFileName(relativePath));
        var theirsPath = Path.Combine(tmpDir, "theirs_" + Path.GetFileName(relativePath));
        var basePath = Path.Combine(tmpDir, "base_" + Path.GetFileName(relativePath));

        // 优先从 Index conflict blob 直接提取：不依赖任何 HEAD 文件，merge 和 cherry-pick 均适用
        using var repo = new Repository(gitRoot);
        var conflict = repo.Index.Conflicts[normPath];
        if (conflict == null)
            return null;

        string? oursLabel,
            theirsLabel;
        var gitDir = repo.Info.Path;
        // rebase 下 stage 语义反转：conflict.Ours(stage2)=upstream 基线，
        // conflict.Theirs(stage3)=本地重放。两侧均存在时对调 blob 提取目标 + label，
        // 让 UI"我的=本地、他的=upstream"与 merge 直觉一致；三方合并内容对称，
        // 以"我的"(本地) 为基写回结果仍正确。
        bool isRebase =
            File.Exists(Path.Combine(gitDir, "REBASE_HEAD"))
            || Directory.Exists(Path.Combine(gitDir, "rebase-merge"));
        bool canSwap = isRebase && conflict.Ours != null && conflict.Theirs != null;

        if (canSwap)
        {
            var rebaseHeadSha = ReadGitHeadFile(gitDir, "REBASE_HEAD");
            var ontoRef = ReadRebaseFile(gitDir, "onto");
            var headName = ReadRebaseFile(gitDir, "head-name");
            var localBranch = headName?.Replace("refs/heads/", string.Empty) ?? "(nobranch)";

            var mySha8 = rebaseHeadSha != null ? ShortSha(rebaseHeadSha) : "?";
            oursLabel = $"{localBranch}  ({mySha8})  rebase";

            string? theirSha = null;
            var theirDesc = "(upstream)";
            if (ontoRef != null)
            {
                var ontoCommit = repo.Lookup<Commit>(ontoRef) ?? repo.Branches[ontoRef]?.Tip;
                if (ontoCommit != null)
                {
                    theirSha = ontoCommit.Sha;
                    var ontoBranch = repo
                        .Branches.Where(b => !b.IsRemote && b.Tip?.Sha == ontoCommit.Sha)
                        .Select(b => b.FriendlyName)
                        .FirstOrDefault();
                    theirDesc = ontoBranch ?? ShortSha(ontoCommit.Sha);
                }
            }
            theirsLabel = $"{theirDesc}  ({(theirSha != null ? ShortSha(theirSha) : "?")})";
        }
        else
        {
            try
            {
                var oursBranch = oursBranchHint ?? repo.Head.FriendlyName;
                var oursSha = repo.Head.Tip?.Sha[..8] ?? "?";
                oursLabel = $"{oursBranch}  ({oursSha})";

                var theirsSha =
                    knownTheirsSha
                    ?? ReadGitHeadFile(gitDir, "CHERRY_PICK_HEAD")
                    ?? ReadGitHeadFile(gitDir, "MERGE_HEAD");
                if (theirsSha != null)
                {
                    var sha8 = theirsSha.Length >= 8 ? theirsSha[..8] : theirsSha;
                    if (theirsBranchHint != null)
                    {
                        theirsLabel = $"{theirsBranchHint}  ({sha8})";
                    }
                    else
                    {
                        var theirsBranch = repo
                            .Branches.Where(b => b.Tip?.Sha == theirsSha)
                            .OrderBy(b => b.IsRemote)
                            .Select(b => b.FriendlyName)
                            .FirstOrDefault();
                        theirsLabel = theirsBranch != null ? $"{theirsBranch}  ({sha8})" : sha8;
                    }
                }
                else
                {
                    theirsLabel = theirsBranchHint;
                }
            }
            catch
            {
                oursLabel = oursBranchHint;
                theirsLabel = theirsBranchHint;
            }
        }

        void WriteBlob(IndexEntry? entry, string outFile)
        {
            if (entry == null)
                return;
            var blob = repo.Lookup<Blob>(entry.Id);
            using var src = blob.GetContentStream();
            using var dst = new FileStream(outFile, FileMode.Create, FileAccess.Write);
            src.CopyTo(dst);
        }

        if (canSwap)
        {
            // rebase 对调：我的(oursPath) ← 本地重放(stage3=Theirs)，
            // 他的(theirsPath) ← upstream 基线(stage2=Ours)
            WriteBlob(conflict.Theirs!, oursPath);
            WriteBlob(conflict.Ours!, theirsPath);
        }
        else
        {
            WriteBlob(conflict.Ours, oursPath);

            // Theirs：优先用 Index conflict blob，fallback 到 knownTheirsSha / HEAD 文件
            if (conflict.Theirs != null)
            {
                WriteBlob(conflict.Theirs, theirsPath);
            }
            else if (knownTheirsSha != null)
            {
                GitShowBySha(gitRoot, knownTheirsSha, relativePath, theirsPath);
            }
            else
            {
                var theirsSha =
                    ReadGitHeadFile(repo.Info.Path, "CHERRY_PICK_HEAD")
                    ?? ReadGitHeadFile(repo.Info.Path, "MERGE_HEAD");
                if (theirsSha == null)
                    throw new InvalidOperationException("找不到 theirs 版本");
                GitShowBySha(gitRoot, theirsSha, relativePath, theirsPath);
            }
        }

        // merge-base（失败不影响主流程）
        string? resolvedBasePath = null;
        if (conflict.Ancestor != null)
        {
            try
            {
                WriteBlob(conflict.Ancestor, basePath);
                resolvedBasePath = basePath;
            }
            catch { }
        }

        // rebase 下工作区分支用 head-name（branchB）使"我的"标 [当前]；否则用 HEAD 分支名
        var headBranchForUi = canSwap
            ? ReadRebaseFile(gitDir, "head-name")?.Replace("refs/heads/", string.Empty)
            : repo.Head.FriendlyName;

        return new ConflictBlobResult(
            oursPath,
            theirsPath,
            resolvedBasePath,
            oursLabel,
            theirsLabel,
            headBranchForUi
        );
    }

    /// 兼容旧调用方的收尾检查。无 FileDiff/目标版本证据时绝不能补做 git add。
    internal static void FinishGitAdd(string gitRoot, string relativePath)
    {
        try
        {
            using var repo = new Repository(gitRoot);
            var normPath = relativePath.Replace('\\', '/');
            if (repo.Index.Conflicts[normPath] != null)
            {
                PluginLog.Write($"[FinishGitAdd] {relativePath} 仍有冲突；没有预览版本证据，拒绝补做 git add。");
            }
        }
        catch (Exception ex)
        {
            // 失败时冲突仍留在 Index，用户会看到"已解决"却提交不了
            PluginLog.Write($"[FinishGitAdd] git add 失败 {relativePath}: {ex.Message}");
        }
    }

    // 返回 true=已应用/完成，false=用户取消
    private static bool ExtractAndOpen(
        string gitRoot,
        string relativePath,
        string workingFilePath,
        bool autoGitAdd,
        string? knownTheirsSha = null,
        string? oursBranchHint = null,
        string? theirsBranchHint = null
    )
    {
        ConflictBlobResult? blobs;
        try
        {
            blobs = ExtractConflictBlobs(
                gitRoot,
                relativePath,
                knownTheirsSha,
                oursBranchHint,
                theirsBranchHint
            );
        }
        catch (Exception ex)
        {
            System.Windows.MessageBox.Show($"提取冲突版本失败：{ex.Message}", "错误");
            return false;
        }

        if (blobs == null)
        {
            System.Windows.MessageBox.Show($"在 Index 中找不到冲突条目：{relativePath}", "错误");
            return false;
        }

        var result = OpenWindow(
            blobs.Value.OursPath,
            blobs.Value.TheirsPath,
            outPath: workingFilePath,
            autoGitAdd: autoGitAdd,
            basePath: blobs.Value.BasePath,
            oursLabel: blobs.Value.OursLabel,
            theirsLabel: blobs.Value.TheirsLabel,
            headBranch: blobs.Value.HeadBranch,
            gitRoot: gitRoot,
            relativePath: relativePath,
            knownTheirsSha: knownTheirsSha
        );

        // "无差异"时 OpenWindow 返回 true 但不做 git add，冲突仍在 Index → 补做
        if (result && autoGitAdd)
            FinishGitAdd(gitRoot, relativePath);

        return result;
    }

    // 直接读 gitDir（.git/ 路径）下的 HEAD 文件
    private static string? ReadGitHeadFile(string gitDir, string name)
    {
        var path = Path.Combine(gitDir, name);
        if (!File.Exists(path))
            return null;
        var sha = File.ReadAllText(path).Trim();
        return string.IsNullOrEmpty(sha) ? null : sha;
    }

    // 读 .git/rebase-merge/ 下的状态文件（onto / head-name / orig-head 等）
    private static string? ReadRebaseFile(string gitDir, string name) =>
        File.Exists(Path.Combine(gitDir, "rebase-merge", name))
            ? File.ReadAllText(Path.Combine(gitDir, "rebase-merge", name)).Trim()
            : null;

    private static string ShortSha(string sha) => sha.Length >= 8 ? sha[..8] : sha;

    // 通过 gitRoot 工作区路径定位 .git/ 目录后读取 HEAD 文件
    private static string? ResolveHeadFileSha(string gitRoot, string name)
    {
        try
        {
            using var repo = new Repository(gitRoot);
            return ReadGitHeadFile(repo.Info.Path, name);
        }
        catch
        {
            return null;
        }
    }

    private static void GitShowBySha(
        string gitRoot,
        string sha,
        string relativePath,
        string outFile
    )
    {
        Directory.CreateDirectory(Path.GetDirectoryName(outFile)!);
        using var repo = new Repository(gitRoot);
        var commit =
            repo.Lookup<Commit>(sha)
            ?? throw new InvalidOperationException($"找不到提交：{sha[..8]}");
        var entry =
            commit[relativePath.Replace('\\', '/')]
            ?? throw new InvalidOperationException($"提交 {sha[..8]} 中找不到文件：{relativePath}");
        var blob = (Blob)entry.Target;
        using var src = blob.GetContentStream();
        using var dst = new FileStream(outFile, FileMode.Create, FileAccess.Write);
        src.CopyTo(dst);
    }

    // git 可执行文件路径（延迟查找，缓存结果）；MergeReapply 共用
    private static string? _gitExe;
    internal static string GitExe => _gitExe ??= FindGitExe();

    private static string FindGitExe()
    {
        // 1. PATH 中的 git
        foreach (var dir in (Environment.GetEnvironmentVariable("PATH") ?? string.Empty).Split(';'))
        {
            try
            {
                var p = Path.Combine(dir.Trim(), "git.exe");
                if (File.Exists(p))
                    return p;
            }
            catch { }
        }
        // 2. 常见安装位置
        var candidates = new[]
        {
            @"C:\Program Files\Git\bin\git.exe",
            @"C:\Program Files (x86)\Git\bin\git.exe",
        };
        foreach (var c in candidates)
            if (File.Exists(c))
                return c;
        // 3. SourceTree 内置 git（按已知路径搜索）
        var appData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
        var stGit = Path.Combine(
            appData,
            "Atlassian",
            "SourceTree",
            "git_local",
            "mingw32",
            "bin",
            "git.exe"
        );
        if (File.Exists(stGit))
            return stGit;
        return "git"; // 最后回退，让 OS 去找
    }

    private static void TryDelete(string path)
    {
        try
        {
            if (File.Exists(path))
                File.Delete(path);
        }
        catch { }
    }

    private static string RunGit(string gitRoot, string arguments)
    {
        using var proc = new System.Diagnostics.Process
        {
            StartInfo = new System.Diagnostics.ProcessStartInfo
            {
                FileName = GitExe,
                Arguments = arguments,
                WorkingDirectory = gitRoot,
                RedirectStandardOutput = true,
                RedirectStandardError = true,
                UseShellExecute = false,
                CreateNoWindow = true,
                StandardOutputEncoding = Encoding.UTF8,
                StandardErrorEncoding = Encoding.UTF8,
            },
        };
        proc.Start();
        // 同时读取 stdout/stderr，避免缓冲区满导致死锁
        var stdout = proc.StandardOutput.ReadToEnd();
        var stderr = proc.StandardError.ReadToEnd();
        var exited = proc.WaitForExit(30_000);
        if (!exited)
        {
            proc.Kill();
            throw new InvalidOperationException(
                $"git {arguments[..Math.Min(40, arguments.Length)]}… 超时（30s）"
            );
        }
        if (proc.ExitCode != 0)
            throw new InvalidOperationException($"git 返回 {proc.ExitCode}：{stderr.Trim()}");
        return stdout;
    }

    /// <summary>
    /// 读取文件的 git log，支持分页（skip/limit）。
    /// 使用 git 命令行替代 LibGit2Sharp，避免 pack 损坏崩溃且速度更快。
    /// </summary>
    private static List<(
        string sha,
        string shortSha,
        string date,
        string author,
        string message
    )> ReadGitLogForFile(string gitRoot, string relativePath, int skip = 0, int limit = 30)
    {
        // --format=<sha>|<date>|<author>|<subject>，用 | 分隔，避免空格歧义
        var args =
            $"log --follow --format=\"%H|%ai|%an|%s\" --skip={skip} --max-count={limit} -- \"{relativePath.Replace('/', '\\')}\"";
        var output = RunGit(gitRoot, args);

        var result = new List<(string, string, string, string, string)>();
        foreach (var line in output.Split('\n', StringSplitOptions.RemoveEmptyEntries))
        {
            var parts = line.Trim('"').Split('|', 4);
            if (parts.Length < 4)
                continue;
            var sha = parts[0].Trim();
            var dateRaw = parts[1].Trim();
            var author = parts[2].Trim();
            var subject = parts[3].Trim();
            if (sha.Length < 8)
                continue;

            // 解析 ISO 8601 日期（"2024-01-15 09:30:00 +0800"）
            var datePart = dateRaw.Length >= 16 ? dateRaw[..16] : dateRaw;
            result.Add((sha, sha[..8], datePart, author, subject));
        }
        return result;
    }

    // 返回 true=已应用，false=用户取消
    private static bool OpenWindow(
        string oursPath,
        string theirsPath,
        string? outPath,
        bool autoGitAdd,
        string? basePath = null,
        string? oursLabel = null,
        string? theirsLabel = null,
        string? headBranch = null,
        string? gitRoot = null,
        string? relativePath = null,
        string? knownTheirsSha = null
    )
    {
        FileDiff? diff = null;
        Exception? diffEx = null;

        var waitWin = new DiffProgressWindow();
        var thread = new System.Threading.Thread(() =>
        {
            // Ribbon 总耗时含用户操作窗口的时间，这里单独记机器计算部分
            var sw = Stopwatch.StartNew();
            try
            {
                using var history =
                    gitRoot == null || relativePath == null
                        ? null
                        : TheirsRevertHistory.TryCreate(gitRoot, relativePath, knownTheirsSha);
                diff = ExcelConflictDiffer.Diff(
                    oursPath,
                    theirsPath,
                    basePath,
                    requireManual: true,
                    logicalFileName: relativePath == null ? null : Path.GetFileName(relativePath),
                    targetPath: outPath ?? oursPath
                );
                history?.FlagReverts(diff);
            }
            catch (Exception ex)
            {
                diffEx = ex;
            }
            finally
            {
                PluginLog.Write(
                    $"[Timing] 冲突 diff {Path.GetFileName(relativePath ?? oursPath)}: {sw.ElapsedMilliseconds}ms"
                );
                SafeClose(waitWin);
            }
        })
        {
            IsBackground = true,
        };
        waitWin.Loaded += (_, _) => thread.Start();
        waitWin.ShowDialog();

        if (diffEx != null)
        {
            System.Windows.MessageBox.Show($"解析文件失败：{diffEx.Message}", "错误");
            return false;
        }

        if (!diff.HasChanges)
        {
            if (autoGitAdd)
            {
                try { ConflictApplier.Apply(diff, outPath ?? oursPath, gitAdd: true); }
                catch (Exception ex)
                {
                    System.Windows.MessageBox.Show($"写回失败：{ex.Message}", "错误");
                    return false;
                }
            }
            System.Windows.MessageBox.Show("两个文件内容完全一致，没有需要解决的冲突。", "无差异");
            return true;
        }

        var win = new ExcelConflictWindow(
            diff,
            outPath,
            autoGitAdd,
            oursLabel,
            theirsLabel,
            headBranch
        );
        return win.ShowDialog() == true;
    }

    // 安全派发：Dispatcher 已关闭时静默忽略，catch 内异常不逃逸到后台线程
    private static void SafeClose(System.Windows.Window win)
    {
        try
        {
            if (!win.Dispatcher.HasShutdownStarted)
                win.Dispatcher.BeginInvoke(
                    (System.Action)(
                        () =>
                        {
                            try
                            {
                                win.Close();
                            }
                            catch { }
                        }
                    )
                );
        }
        catch { }
    }
}
