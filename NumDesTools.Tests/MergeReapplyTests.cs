using NumDesTools.ConflictResolver;

namespace NumDesTools.Tests;

/// <summary>
/// 「重新合并」（MergeReapply）核心逻辑测试：临时 git 仓库构造真实 merge 场景，
/// 验证四种结果状态与工作区副作用（MERGE_HEAD / index / 暂存区）。
/// </summary>
public class MergeReapplyTests : IDisposable
{
    private readonly string _repoPath;

    public MergeReapplyTests()
    {
        _repoPath = Path.Combine(Path.GetTempPath(), $"MergeReapplyTests_{Guid.NewGuid():N}");
        Directory.CreateDirectory(_repoPath);
        Git("init -b main");
        Git("config user.name test");
        Git("config user.email test@test.local");
    }

    public void Dispose()
    {
        try
        {
            Directory.Delete(_repoPath, true);
        }
        catch
        {
            // 临时目录残留不影响测试结果
        }
    }

    [Fact]
    public void Reapply_AfterMergeClean_ReportsUpToDate()
    {
        var mergeSha = BuildMergedHistory(FeatureLine: "feature", LineAfterMerge: null);

        var (status, _) = MergeReapply.Reapply(_repoPath, mergeSha);

        Assert.Equal(MergeReapplyStatus.UpToDate, status);
        Assert.False(File.Exists(Path.Combine(_repoPath, ".git", "MERGE_HEAD")));
    }

    [Fact]
    public void Reapply_WhenSourceDiffOverwrittenByMain_ReportsConflicts()
    {
        // merge 之后 main 覆盖了 feature 改的同一行 → 重放来源差异必然冲突
        var mergeSha = BuildMergedHistory(FeatureLine: "feature", LineAfterMerge: "main-override");
        var headBefore = Git("rev-parse HEAD").Trim();

        var (status, message) = MergeReapply.Reapply(_repoPath, mergeSha);

        Assert.Equal(MergeReapplyStatus.Conflicts, status);
        Assert.Contains(mergeSha[..8], message);

        // 冲突状态保留：MERGE_HEAD 在，index 里 a.txt 是冲突条目，HEAD 未动
        Assert.True(File.Exists(Path.Combine(_repoPath, ".git", "MERGE_HEAD")));
        using var repo = new LibGit2Sharp.Repository(_repoPath);
        Assert.NotNull(repo.Index.Conflicts["a.txt"]);
        Assert.Equal(headBefore, Git("rev-parse HEAD").Trim());
    }

    [Fact]
    public void Reapply_WhenSourceDiffRevertedOnMain_ReappliesCleanlyWithoutCommit()
    {
        // merge 之后 main 把 a.txt 手动改回 base 原文 → 重放把 feature 变更干净地带回来
        var mergeSha = BuildMergedHistory(FeatureLine: "feature", LineAfterMerge: "base");
        var headBefore = Git("rev-parse HEAD").Trim();

        var (status, _) = MergeReapply.Reapply(_repoPath, mergeSha);

        Assert.Equal(MergeReapplyStatus.ReappliedClean, status);

        // 工作区文件恢复 feature 内容，变更留暂存区，未产生新提交，MERGE_HEAD 已清理
        Assert.Equal("feature", File.ReadAllText(Path.Combine(_repoPath, "a.txt")).Trim());
        Assert.Contains("a.txt", Git("diff --cached --name-only"));
        Assert.False(File.Exists(Path.Combine(_repoPath, ".git", "MERGE_HEAD")));
        Assert.Equal(headBefore, Git("rev-parse HEAD").Trim());
    }

    [Fact]
    public void Reapply_WithNonMergeCommitHash_IsRejectedWithoutSideEffects()
    {
        Commit("a.txt", "base", "initial");
        var plainSha = Commit("a.txt", "changed", "plain commit");

        var (status, message) = MergeReapply.Reapply(_repoPath, plainSha);

        Assert.Equal(MergeReapplyStatus.Rejected, status);
        Assert.Contains("不是 merge commit", message);
        Assert.False(File.Exists(Path.Combine(_repoPath, ".git", "MERGE_HEAD")));
        Assert.Equal(plainSha, Git("rev-parse HEAD").Trim());
    }

    [Fact]
    public void Reapply_WithDirtyWorktree_IsRejected()
    {
        var mergeSha = BuildMergedHistory(FeatureLine: "feature", LineAfterMerge: null);
        File.WriteAllText(Path.Combine(_repoPath, "untracked.tmp"), "dirty");

        var (status, message) = MergeReapply.Reapply(_repoPath, mergeSha);

        Assert.Equal(MergeReapplyStatus.Rejected, status);
        Assert.Contains("工作区不干净", message);
        Assert.False(File.Exists(Path.Combine(_repoPath, ".git", "MERGE_HEAD")));
    }

    [Fact]
    public void ListMergeCommits_ReturnsMergesOnly()
    {
        var mergeSha = BuildMergedHistory(FeatureLine: "feature", LineAfterMerge: null);
        Commit("a.txt", "after-merge", "plain after merge");

        var merges = MergeReapply.ListMergeCommits(_repoPath, skip: 0, limit: 30);

        Assert.Contains(merges, m => m.Sha == mergeSha);
    }

    [Fact]
    public void ListMergeCommits_Skip_PaginatesWithoutOverlap()
    {
        // 两轮 merge：最新的是 merge feature2，更早的是 merge feature
        var firstMergeSha = BuildMergedHistory(FeatureLine: "feature1", LineAfterMerge: null);
        Git("checkout -b feature2");
        Commit("c.txt", "c-content", "feature2 adds c");
        Git("checkout main");
        Git("merge --no-ff --no-edit -m \"merge feature2\" feature2");
        var secondMergeSha = Git("rev-parse HEAD").Trim();
        Assert.NotEqual(firstMergeSha, secondMergeSha);

        var page0 = MergeReapply.ListMergeCommits(_repoPath, skip: 0, limit: 1);
        var page1 = MergeReapply.ListMergeCommits(_repoPath, skip: 1, limit: 1);

        Assert.Single(page0);
        Assert.Single(page1);
        Assert.Equal(secondMergeSha, page0[0].Sha); // --skip=0 取最新的 merge feature2
        Assert.Equal(firstMergeSha, page1[0].Sha); // --skip=1 取更早的 merge feature1
    }

    [Fact]
    public void JudgeMergeRelation_MapsTreeEqualityToRelation()
    {
        // 纯内存判定：结果 tree 与哪个父一致就是哪种关系
        Assert.Equal(
            MergeReapply.MergeTreeRelation.SameAsFirstParent,
            MergeReapply.JudgeMergeRelation("treeA", "treeA", "treeB")
        );
        Assert.Equal(
            MergeReapply.MergeTreeRelation.SameAsSecondParent,
            MergeReapply.JudgeMergeRelation("treeB", "treeA", "treeB")
        );
        Assert.Equal(
            MergeReapply.MergeTreeRelation.CustomMerge,
            MergeReapply.JudgeMergeRelation("treeC", "treeA", "treeB")
        );
    }

    [Fact]
    public void GetMergeTreeRelation_CleanMerge_ReportsSameAsSecondParent()
    {
        // 干净合入（无冲突解决手改）：结果 tree == M² 的 tree → 完全采纳
        var mergeSha = BuildMergedHistory(FeatureLine: "feature", LineAfterMerge: null);

        var info = Assert.Single(MergeReapply.ListMergeCommits(_repoPath, skip: 0, limit: 10));
        Assert.Equal(mergeSha, info.Sha);
        var parents = MergeReapply.ResolveParents(
            _repoPath,
            new[] { info.Parent1Sha, info.Parent2Sha }
        );

        var relation = MergeReapply.JudgeMergeRelation(
            info.TreeSha,
            parents[info.Parent1Sha].TreeSha,
            parents[info.Parent2Sha].TreeSha
        );

        Assert.Equal(MergeReapply.MergeTreeRelation.SameAsSecondParent, relation);
    }

    [Fact]
    public void GetMergeTreeRelation_DiscardMerge_ReportsSameAsFirstParent()
    {
        // 冲突合并且 -X ours 保留主分支侧 → 结果 tree 与第一父一致 → 丢弃型。
        // feature 只改冲突文件 a.txt（否则非冲突变更会进入 M，tree 就不等于 M¹ 了）
        Commit("a.txt", "base", "initial a");
        Commit("b.txt", "b-content", "initial b");
        Git("checkout -b feature");
        Commit("a.txt", "feature", "feature changes a");
        Git("checkout main");
        Commit("a.txt", "main-overwrite", "main changes a (conflict source)");
        Git("merge --no-ff --no-edit -X ours -m \"merge feature keeping ours\" feature");
        var mergeSha = Git("rev-parse HEAD").Trim();

        var info = Assert.Single(MergeReapply.ListMergeCommits(_repoPath, skip: 0, limit: 10));
        Assert.Equal(mergeSha, info.Sha);
        var parents = MergeReapply.ResolveParents(
            _repoPath,
            new[] { info.Parent1Sha, info.Parent2Sha }
        );

        var relation = MergeReapply.JudgeMergeRelation(
            info.TreeSha,
            parents[info.Parent1Sha].TreeSha,
            parents[info.Parent2Sha].TreeSha
        );

        Assert.Equal(MergeReapply.MergeTreeRelation.SameAsFirstParent, relation);
    }

    [Fact]
    public void GetSourceSideFiles_DiscardMerge_ListsOnlySourceSideChanges()
    {
        // 丢弃型场景 + 来源侧多文件：列表必须只列 merge-base..M² 的来源变更，
        // 不混入主分支自己的变更（bomb.txt）与反向标记
        Commit("a.txt", "base", "initial a");
        Commit("Item.txt", "base-item", "initial item");
        Commit("b.txt", "b-content", "initial b");
        Git("checkout -b feature");
        Commit("a.txt", "feature", "feature changes a");
        Commit("Item.txt", "feature-item", "feature changes item");
        Git("checkout main");
        Commit("a.txt", "main-overwrite", "main changes a (conflict source)");
        Commit("bomb.txt", "bomb", "main adds bomb");
        Git("merge --no-ff --no-edit -X ours -m \"merge feature keeping ours\" feature");
        var parent1 = Git("rev-parse HEAD^1").Trim();
        var parent2 = Git("rev-parse HEAD^2").Trim();

        var files = MergeReapply.GetSourceSideFiles(_repoPath, parent1, parent2);

        // 来源侧真实变更 = merge-base..M²：a.txt 与 Item.txt；
        // 主分支自己的 bomb.txt 不出现
        var paths = files.Select(f => f.Path).ToList();
        Assert.Contains("a.txt", paths);
        Assert.Contains("Item.txt", paths);
        Assert.Equal(2, paths.Count);
    }

    [Fact]
    public void GetSourceSideFiles_CleanMerge_ListsSourceSideChanges()
    {
        BuildMergedHistory(FeatureLine: "feature", LineAfterMerge: null);
        var parent1 = Git("rev-parse HEAD^1").Trim();
        var parent2 = Git("rev-parse HEAD^2").Trim();

        var files = MergeReapply.GetSourceSideFiles(_repoPath, parent1, parent2);

        Assert.Contains(files, f => f.Path == "a.txt" && f.Status == "M");
    }

    // ── 场景构造 ─────────────────────────────────────────────────────────────

    /// <summary>
    /// 构造：base 提交（a.txt=BaseLine + b.txt）→ feature 分支改 a.txt=FeatureLine
    /// → main merge --no-ff（产生双父 merge commit）→ main 可选把 a.txt 写成 LineAfterMerge。
    /// 返回 merge commit 的 SHA（必在当前分支历史中）。
    /// </summary>
    private string BuildMergedHistory(string FeatureLine, string? LineAfterMerge)
    {
        Commit("a.txt", "base", "initial a");
        Commit("b.txt", "b-content", "initial b");

        Git("checkout -b feature");
        Commit("a.txt", FeatureLine, "feature changes a");

        Git("checkout main");
        var mergeSha = CommitMerge("merge feature");

        if (LineAfterMerge != null)
            Commit("a.txt", LineAfterMerge, "main rewrites a after merge");

        return mergeSha;
    }

    /// <summary>写入文件后 git add + commit，返回 commit SHA。</summary>
    private string Commit(string file, string content, string message)
    {
        File.WriteAllText(Path.Combine(_repoPath, file), content + Environment.NewLine);
        Git($"add \"{file}\"");
        Git($"commit -m \"{message}\"");
        return Git("rev-parse HEAD").Trim();
    }

    /// <summary>merge --no-ff 产生双父提交（当前分支为 main，合并 feature）。</summary>
    private string CommitMerge(string message)
    {
        Git($"merge --no-ff --no-edit -m \"{message}\" feature");
        return Git("rev-parse HEAD").Trim();
    }

    private string Git(string arguments) => RunGitText(arguments);

    private string RunGitText(string arguments)
    {
        var (exitCode, stdout, stderr) = RunGit(arguments);
        if (exitCode != 0)
            throw new InvalidOperationException(
                $"git {arguments} 失败（{exitCode}）：{stderr.Trim()}"
            );
        return stdout;
    }

    private (int ExitCode, string Stdout, string Stderr) RunGit(string arguments)
    {
        using var proc = new System.Diagnostics.Process
        {
            StartInfo = new System.Diagnostics.ProcessStartInfo
            {
                FileName = "git",
                Arguments = arguments,
                WorkingDirectory = _repoPath,
                RedirectStandardOutput = true,
                RedirectStandardError = true,
                UseShellExecute = false,
                CreateNoWindow = true,
                StandardOutputEncoding = System.Text.Encoding.UTF8,
                StandardErrorEncoding = System.Text.Encoding.UTF8,
            },
        };
        proc.Start();
        var stdout = proc.StandardOutput.ReadToEnd();
        var stderr = proc.StandardError.ReadToEnd();
        proc.WaitForExit(30_000);
        return (proc.ExitCode, stdout, stderr);
    }
}
