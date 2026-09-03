using System.Text;

namespace NumDesTools.ConflictResolver;

/// <summary>「重新合并」的执行结果状态。</summary>
internal enum MergeReapplyStatus
{
    /// <summary>来源差异成功合入并保留在暂存区，未自动提交，merge bookkeeping 已清理。</summary>
    ReappliedClean,

    /// <summary>产生冲突：MERGE_HEAD 与 index 冲突状态保留，交给既有 xlsx 解决流程。</summary>
    Conflicts,

    /// <summary>来源差异已存在于当前分支，无需操作。</summary>
    UpToDate,

    /// <summary>前置校验未过（非 merge commit / 脏工作区 / 进行中操作 / 不在分支历史），未执行任何 Git 写操作。</summary>
    Rejected,
}

/// <summary>
/// 「重新合并」：把选中的双父 merge commit 的来源边变更（parent1..parent2 的差异）
/// 以 merge-base 为公共祖先重新合并到当前分支，不自动提交。
/// lazygit「重新合并」脚本（tools/lazygit/reapply_merge_source_diff.ps1）的 C# 移植，
/// 供冲突管理器在干净工作区直接发起，产生的冲突原地流入既有解决流程。
/// 全程 git CLI（与已验证脚本行为 1:1，非 0 退出码是预期分支），LibGit2Sharp 只用于读 .git 目录路径。
/// </summary>
internal static class MergeReapply
{
    public static (MergeReapplyStatus Status, string Message) Reapply(string gitRoot, string hash)
    {
        // ── 只读校验阶段：任何一步不过都直接拒绝，不留任何状态 ──────────────────
        var branch = RunGit(gitRoot, "symbolic-ref --quiet --short HEAD", out var code).Trim();
        if (code != 0 || string.IsNullOrWhiteSpace(branch))
            return (MergeReapplyStatus.Rejected, "当前处于 detached HEAD，必须先切换到本地分支。");

        var status = RunGit(gitRoot, "status --porcelain=v1 --untracked-files=all", out code);
        if (code != 0)
            return (MergeReapplyStatus.Rejected, "无法读取当前工作区状态。");
        if (status.Split('\n', StringSplitOptions.RemoveEmptyEntries).Length > 0)
            return (
                MergeReapplyStatus.Rejected,
                "工作区不干净；请先提交或暂存外部改动后再重新合并。"
            );

        string gitDir;
        try
        {
            using var repo = new LibGit2Sharp.Repository(gitRoot);
            gitDir = repo.Info.Path;
        }
        catch (Exception ex)
        {
            return (MergeReapplyStatus.Rejected, $"无法读取 Git 目录：{ex.Message}");
        }

        foreach (
            var marker in new[]
            {
                "MERGE_HEAD",
                "CHERRY_PICK_HEAD",
                "REVERT_HEAD",
                "BISECT_HEAD",
                "rebase-merge",
                "rebase-apply",
            }
        )
        {
            if (
                File.Exists(Path.Combine(gitDir, marker))
                || Directory.Exists(Path.Combine(gitDir, marker))
            )
                return (
                    MergeReapplyStatus.Rejected,
                    $"已有 Git 操作进行中（{marker}）；请先手动完成或取消它。"
                );
        }

        var mergeCommit = RunGit(gitRoot, $"rev-parse --verify \"{hash}^{{commit}}\"", out code)
            .Trim();
        if (code != 0)
            return (MergeReapplyStatus.Rejected, $"选中的对象不是有效 commit：{hash}");

        var parents = RunGit(gitRoot, $"rev-list --parents -n 1 {mergeCommit}", out code)
            .Trim()
            .Split([' ', '\t'], StringSplitOptions.RemoveEmptyEntries);
        if (code != 0)
            return (MergeReapplyStatus.Rejected, $"无法读取提交父节点：{mergeCommit}");
        if (parents.Length != 3)
            return (
                MergeReapplyStatus.Rejected,
                $"选中的提交不是 merge commit，未执行任何操作：{mergeCommit}"
            );
        var parent1 = parents[1];
        var parent2 = parents[2];

        var mergeBase = RunGit(gitRoot, $"merge-base {parent1} {parent2}", out code).Trim();
        if (code != 0)
            return (MergeReapplyStatus.Rejected, "无法计算 merge commit 两个父节点的公共祖先。");

        RunGit(gitRoot, $"merge-base --is-ancestor {mergeCommit} HEAD", out code);
        if (code != 0)
            return (MergeReapplyStatus.Rejected, "选中的 merge commit 不在当前分支历史中。");

        var sourceTree = RunGit(gitRoot, $"rev-parse \"{parent2}^{{tree}}\"", out code).Trim();
        if (code != 0)
            return (MergeReapplyStatus.Rejected, "无法读取 source parent 的 tree。");

        // ── 写操作阶段：临时 ref 在 finally 里按 expected hash 清理 ──────────────
        var shortSha = mergeCommit.Length >= 8 ? mergeCommit[..8] : mergeCommit;
        var temporaryRef = $"refs/lazygit/reapply-merge-source/{Guid.NewGuid():N}";
        string? temporaryCommit = null;
        try
        {
            var commitTreeArgs =
                $"commit-tree {sourceTree} -p {mergeBase} -m \"Temporary source tree for reapplying merge {mergeCommit}\"";
            temporaryCommit = RunGit(gitRoot, commitTreeArgs, out code).Trim();
            if (code != 0 || string.IsNullOrWhiteSpace(temporaryCommit))
                return (MergeReapplyStatus.Rejected, "无法创建临时 source commit。");

            RunGit(gitRoot, $"update-ref {temporaryRef} {temporaryCommit}", out code);
            if (code != 0)
                return (MergeReapplyStatus.Rejected, "无法创建临时 ref。");

            // 预检：来源差异是否已经全部存在于当前分支（merge-tree 有冲突时非 0，属预期）
            var currentTree = RunGit(gitRoot, "rev-parse \"HEAD^{tree}\"", out code).Trim();
            if (code == 0)
            {
                var plannedTree = RunGit(
                        gitRoot,
                        $"merge-tree --write-tree HEAD {temporaryRef}",
                        out var treeCode
                    )
                    .Trim();
                if (treeCode == 0 && plannedTree == currentTree)
                    return (
                        MergeReapplyStatus.UpToDate,
                        "来源边差异已存在于当前分支；无需重新合并。"
                    );
            }

            RunGitRaw(
                gitRoot,
                $"merge --no-commit --no-ff --no-edit {temporaryRef}",
                out code,
                out _,
                out _
            );
            var mergeWasStarted = File.Exists(Path.Combine(gitDir, "MERGE_HEAD"));

            if (code == 0)
            {
                if (mergeWasStarted)
                {
                    RunGit(gitRoot, "merge --quit", out var quitCode);
                    if (quitCode != 0)
                        return (
                            MergeReapplyStatus.Rejected,
                            "来源差异已应用，但无法清除 merge bookkeeping；请检查 MERGE_HEAD。"
                        );
                }
                return (
                    MergeReapplyStatus.ReappliedClean,
                    "来源差异已应用并保留在暂存区，未自动提交。检查后请手动提交。"
                );
            }

            if (mergeWasStarted)
            {
                // 冲突：保留 MERGE_HEAD/index 冲突状态，写入可读的 merge 消息供自动提交使用
                File.WriteAllText(
                    Path.Combine(gitDir, "MERGE_MSG"),
                    $"重新合并 {shortSha} 的来源变更（NumDesTools 冲突管理器）\n",
                    Encoding.UTF8
                );
                return (
                    MergeReapplyStatus.Conflicts,
                    $"重新合并 {shortSha} 产生冲突，已进入冲突状态，请继续解决。"
                );
            }

            return (
                MergeReapplyStatus.Rejected,
                "merge 未完成，且没有检测到 MERGE_HEAD；请检查 git status。"
            );
        }
        finally
        {
            if (temporaryCommit != null)
            {
                RunGitRaw(
                    gitRoot,
                    $"update-ref -d {temporaryRef} {temporaryCommit}",
                    out _,
                    out _,
                    out _
                );
            }
        }
    }

    /// <summary>
    /// 分页列出当前分支的 merge commits（跳过 skip 条、取 limit 条），
    /// 供「重新合并」选择列表流式加载；读取失败返回空列表。
    /// </summary>
    public static List<(
        string Sha,
        string ShortSha,
        string Date,
        string Author,
        string Message
    )> ListMergeCommits(string gitRoot, int skip, int limit)
    {
        var output = RunGit(
            gitRoot,
            $"log --merges --first-parent --format=\"%H|%ai|%an|%s\" --skip={skip} --max-count={limit}",
            out var code
        );
        if (code != 0)
            return [];
        var result = new List<(string, string, string, string, string)>();
        foreach (var line in output.Split('\n', StringSplitOptions.RemoveEmptyEntries))
        {
            var parts = line.Trim().Split('|', 4);
            if (parts.Length < 4 || parts[0].Length < 8)
                continue;
            var sha = parts[0].Trim();
            var date = parts[1].Trim();
            var author = parts[2].Trim();
            var message = parts[3].Trim();
            result.Add((sha, sha[..8], date.Length >= 16 ? date[..16] : date, author, message));
        }
        return result;
    }

    /// <summary>
    /// 列出 merge commit 的两个父提交（[0]=第一父=主分支侧合并前提交，
    /// [1]=第二父=被合并侧提交，即重放的来源），供选择列表展示合并双方；
    /// 非 merge commit 或读取失败返回空列表。
    /// </summary>
    public static List<(string Sha, string ShortSha, string Subject)> ListMergeParents(
        string gitRoot,
        string sha
    )
    {
        var parentsLine = RunGit(gitRoot, $"rev-list --parents -n 1 {sha}", out var code);
        if (code != 0)
            return [];
        var tokens = parentsLine.Trim().Split([' ', '\t'], StringSplitOptions.RemoveEmptyEntries);
        if (tokens.Length != 3)
            return [];

        var output = RunGit(
            gitRoot,
            $"log --no-walk --format=\"%H|%s\" {tokens[1]} {tokens[2]}",
            out code
        );
        if (code != 0)
            return [];
        var result = new List<(string, string, string)>();
        foreach (var line in output.Split('\n', StringSplitOptions.RemoveEmptyEntries))
        {
            var parts = line.Trim().Split('|', 2);
            if (parts.Length < 2 || parts[0].Length < 8)
                continue;
            var parentSha = parts[0].Trim();
            result.Add((parentSha, parentSha[..8], parts[1].Trim()));
        }
        // rev-list 顺序为 sha P1 P2；log --no-walk 输出顺序与传入顺序一致，按传入顺序对齐
        return result;
    }

    /// <summary>
    /// 列出 merge commit 来源侧的真实变更（merge-base..M² 的 diff），
    /// 即「重新合并」实际重放的内容——注意不能用 diff-tree -m：它对 merge 输出的是
    /// 与各父的对比，对"丢弃型合并"（M==M¹）会混入反向标记与主分支自身的变更。
    /// 非 merge commit 或读取失败返回空列表。
    /// </summary>
    public static List<(string Status, string Path)> ListMergeCommitFiles(
        string gitRoot,
        string sha
    )
    {
        var parentsLine = RunGit(gitRoot, $"rev-list --parents -n 1 {sha}", out var code);
        if (code != 0)
            return [];
        var tokens = parentsLine.Trim().Split([' ', '\t'], StringSplitOptions.RemoveEmptyEntries);
        if (tokens.Length != 3)
            return []; // 非双父 merge，无来源侧变更可列

        var baseOutput = RunGit(gitRoot, $"merge-base {tokens[1]} {tokens[2]}", out code);
        if (code != 0)
            return [];
        var mergeBase = baseOutput.Trim();

        var output = RunGit(
            gitRoot,
            $"diff-tree --no-commit-id --name-status -r {mergeBase} {tokens[2]}",
            out code
        );
        if (code != 0)
            return [];
        var result = new List<(string, string)>();
        foreach (var line in output.Split('\n', StringSplitOptions.RemoveEmptyEntries))
        {
            var parts = line.Trim().Split('\t', 2);
            if (parts.Length < 2)
                continue;
            result.Add((parts[0].Trim(), parts[1].Trim()));
        }
        return result;
    }

    /// <summary>merge 结果与两个父的 tree 关系，用于识别"丢弃型/完全采纳型"合并。</summary>
    public enum MergeTreeRelation
    {
        /// <summary>结果与第一父（主分支侧）一致：来源变更当时被全部丢弃。</summary>
        SameAsFirstParent,

        /// <summary>结果与第二父（来源侧）一致：完全采纳来源变更。</summary>
        SameAsSecondParent,

        /// <summary>结果不等于任何一个父：有冲突解决手改（正常合并）。</summary>
        CustomMerge,

        /// <summary>无法判定（读取失败）。</summary>
        Unknown,
    }

    /// <summary>判定 merge 结果 tree 与两个父 tree 的关系（丢弃型合并识别用）。</summary>
    public static MergeTreeRelation GetMergeTreeRelation(string gitRoot, string sha)
    {
        var parentsLine = RunGit(gitRoot, $"rev-list --parents -n 1 {sha}", out var code);
        if (code != 0)
            return MergeTreeRelation.Unknown;
        var tokens = parentsLine.Trim().Split([' ', '\t'], StringSplitOptions.RemoveEmptyEntries);
        if (tokens.Length != 3)
            return MergeTreeRelation.Unknown;

        var mergeTree = RunGit(gitRoot, $"rev-parse \"{sha}^{{tree}}\"", out code).Trim();
        if (code != 0)
            return MergeTreeRelation.Unknown;
        var parent1Tree = RunGit(gitRoot, $"rev-parse \"{tokens[1]}^{{tree}}\"", out code).Trim();
        var parent2Tree = RunGit(gitRoot, $"rev-parse \"{tokens[2]}^{{tree}}\"", out code).Trim();
        if (code != 0)
            return MergeTreeRelation.Unknown;

        if (mergeTree == parent1Tree)
            return MergeTreeRelation.SameAsFirstParent;
        if (mergeTree == parent2Tree)
            return MergeTreeRelation.SameAsSecondParent;
        return MergeTreeRelation.CustomMerge;
    }

    // ── git CLI 封装 ─────────────────────────────────────────────────────────

    /// <summary>
    /// 跑 git 命令并原样返回退出码与输出；非 0 退出码由调用方按预期分支处理。
    /// </summary>
    private static string RunGit(string gitRoot, string arguments, out int exitCode)
    {
        RunGitRaw(gitRoot, arguments, out exitCode, out var stdout, out var stderr);
        return stdout + stderr;
    }

    private static void RunGitRaw(
        string gitRoot,
        string arguments,
        out int exitCode,
        out string stdout,
        out string stderr
    )
    {
        using var proc = new System.Diagnostics.Process
        {
            StartInfo = new System.Diagnostics.ProcessStartInfo
            {
                FileName = ExcelConflictEntry.GitExe,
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
        stdout = proc.StandardOutput.ReadToEnd();
        stderr = proc.StandardError.ReadToEnd();
        var exited = proc.WaitForExit(30_000);
        if (!exited)
        {
            proc.Kill();
            throw new InvalidOperationException(
                $"git {arguments[..Math.Min(40, arguments.Length)]}… 超时（30s）"
            );
        }
        exitCode = proc.ExitCode;
    }
}
