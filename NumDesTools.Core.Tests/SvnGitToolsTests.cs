using LibGit2Sharp;

namespace NumDesTools.Tests;

public class SvnGitToolsTests
{
    // 回归测试：Repository.Discover 固定返回带尾部分隔符的 ".git" 路径，Directory.GetParent
    // 对带尾部分隔符的路径不会真的往上一级——曾经导致 FindGitRoot 返回 "...\.git" 而不是
    // 仓库根目录，Lua 导出时拼路径变成 "...\.git\Excels\Tables\xxx.xlsx"，找不到文件。
    [Fact]
    public void FindGitRoot_ReturnsRepoRoot_NotGitDirItself()
    {
        // 自建仓库与子目录，不要求测试程序集输出位于源码仓库内。
        // 直接放在显式 TEMP 下，避免嵌套测试根目录超过 libgit2 的 Windows 路径上限。
        var expectedRoot = Path.Combine(Path.GetTempPath(), "fgr-" + Guid.NewGuid().ToString("N"));
        try
        {
            Repository.Init(expectedRoot);
            var nested = Path.Combine(expectedRoot, "nested", "tables");
            Directory.CreateDirectory(nested);
            var root = SvnGitTools.FindGitRoot(nested);

            Assert.NotNull(root);
            Assert.Equal(Path.GetFullPath(expectedRoot), root);
            Assert.False(root!.EndsWith(".git", StringComparison.OrdinalIgnoreCase));
            // worktree 里 .git 是文件（gitdir: 指针），主仓是目录——两者都合法
            var gitPath = Path.Combine(root, ".git");
            Assert.True(Directory.Exists(gitPath) || File.Exists(gitPath));
        }
        finally
        {
            Directory.Delete(expectedRoot, recursive: true);
        }
    }

    [Fact]
    public void FindGitRoot_InLinkedWorktree_ReturnsWorktreeDirectory()
    {
        var main = Path.Combine(Path.GetTempPath(), "fgr-" + Guid.NewGuid().ToString("N"));
        var wt = main + "-wt";
        try
        {
            Repository.Init(main);
            using (var repo = new Repository(main))
            {
                var sig = new Signature("t", "t@example.invalid", DateTimeOffset.UtcNow);
                repo.Commit("init", sig, sig, new CommitOptions { AllowEmptyCommit = true });
                repo.Worktrees.Add("wt", wt, false);
            }

            Assert.Equal(Path.GetFullPath(wt), SvnGitTools.FindGitRoot(wt));
            Assert.Equal(Path.GetFullPath(main), SvnGitTools.FindGitRoot(main));
        }
        finally
        {
            foreach (var d in new[] { wt, main })
                try
                {
                    Directory.Delete(d, recursive: true);
                }
                catch { }
        }
    }
}
