using NumDesTools.Core.GitLog;

namespace NumDesTools.Core.Tests;

public sealed class GitLogTests
{
    [Fact]
    public void Parser_HandlesUnicodeAndParents()
    {
        var sha = new string('a', 40);
        var parent = new string('b', 40);
        var output = string.Join(
            GitLogParser.RecordSeparator,
            $"{sha}{GitLogParser.FieldSeparator}{parent}{GitLogParser.FieldSeparator}2026-01-02T03:04:05+08:00{GitLogParser.FieldSeparator}作者{GitLogParser.FieldSeparator}a@example.com{GitLogParser.FieldSeparator}修复冲突"
        );

        var result = GitLogParser.ParseRecords(
            output,
            GitLogSource.Current,
            new Dictionary<string, IReadOnlyList<string>>()
        );

        Assert.Single(result);
        Assert.Equal("修复冲突", result[0].Subject);
        Assert.Equal(parent, result[0].Parents[0]);
    }

    [Fact]
    public void Parser_HandlesNulChangedFilesAndRenames()
    {
        var output = "M\0src/changed.cs\0R100\0src/old.cs\0src/new.cs\0D\0src/deleted.cs\0";

        var result = GitLogParser.ParseChangedFiles(output);

        Assert.Equal(3, result.Count);
        Assert.Equal(
            ("M", "src/changed.cs", null),
            (result[0].Status, result[0].Path, result[0].OldPath)
        );
        Assert.Equal(
            ("R100", "src/new.cs", "src/old.cs"),
            (result[1].Status, result[1].Path, result[1].OldPath)
        );
        Assert.Equal("src/old.cs → src/new.cs", result[1].DisplayPath);
        Assert.Equal(
            ("D", "src/deleted.cs", null),
            (result[2].Status, result[2].Path, result[2].OldPath)
        );
    }

    [Fact]
    public async Task LoadAsync_FiltersNotesReflogEntries()
    {
        var runner = new NotesReflogGitRunner();
        var shas = new List<string>();

        await foreach (var update in new GitLogService(runner).LoadAsync("."))
            shas.AddRange(update.Snapshot.Commits.Select(commit => commit.Sha));

        Assert.Contains(new string('a', 40), shas);
        Assert.DoesNotContain(new string('b', 40), shas);
    }

    [Fact]
    public async Task LoadAsync_FsckTimeoutSkipsUnreachableWithWarning()
    {
        var runner = new FailingFsckGitRunner();
        var updates = new List<GitLogLoadUpdate>();
        var shas = new List<string>();

        await foreach (var update in new GitLogService(runner).LoadAsync("."))
        {
            updates.Add(update);
            shas.AddRange(update.Snapshot.Commits.Select(commit => commit.Sha));
        }

        Assert.Contains(new string('a', 40), shas);
        Assert.Contains(updates, update => update.Phase is GitLogLoadPhase.Completed);
        Assert.Contains(
            updates,
            update => update.Snapshot.Warnings.Any(warning => warning.Contains("不可达"))
        );
    }

    [Fact]
    public void Layout_DeduplicatesAndMergesSources()
    {
        var sha = new string('a', 40);
        var record = new GitLogRecord(
            sha,
            [],
            DateTimeOffset.UtcNow,
            "a",
            "e",
            "subject",
            GitLogSource.Current,
            ["HEAD"],
            []
        );
        var duplicate = record with { Source = GitLogSource.Reflog, Refs = [] };

        var result = GitLogCommitListLayout.Layout([record, duplicate]);

        Assert.Single(result);
        Assert.Contains(GitLogSource.Current, result[0].Sources);
        Assert.Contains(GitLogSource.Reflog, result[0].Sources);
        Assert.Contains("HEAD", result[0].Refs);
    }

    [Fact]
    public void Layout_OrdersCommitsByAuthorDateDescending()
    {
        var child = new string('a', 40);
        var parent = new string('b', 40);
        var old = new DateTimeOffset(2026, 1, 1, 0, 0, 0, TimeSpan.FromHours(8));
        var newer = old.AddDays(1);
        var childRecord = new GitLogRecord(
            child,
            [parent],
            old,
            "a",
            "e",
            "child",
            GitLogSource.Current,
            [],
            []
        );
        var parentRecord = new GitLogRecord(
            parent,
            [],
            newer,
            "a",
            "e",
            "parent",
            GitLogSource.Current,
            [],
            []
        );

        var result = GitLogCommitListLayout.Layout([childRecord, parentRecord]);

        Assert.Equal(2, result.Count);
        Assert.Equal(2, result.Select(commit => commit.Sha).Distinct().Count());
        Assert.Equal([parent, child], result.Select(commit => commit.Sha));
    }

    [Theory]
    [InlineData("feature/recovery", true)]
    [InlineData("bad name", false)]
    [InlineData("bad..name", false)]
    [InlineData("-bad", false)]
    public void BranchNameValidator_RejectsUnsafeNames(string name, bool expected)
    {
        Assert.Equal(expected, GitLogBranchNameValidator.IsValid(name));
    }

    [Fact]
    public void CherryPick_BlocksDirtyWorktree()
    {
        var runner = new FakeGitRunner(" M data.xlsx\n");
        var service = new GitLogService(runner);

        var error = Assert.Throws<InvalidOperationException>(() =>
            service.CherryPick(".", new string('a', 40))
        );

        Assert.Contains("不会自动", error.Message);
        Assert.DoesNotContain("cherry-pick", runner.Commands.Last());
    }

    [Fact]
    public void Parser_HandlesFsckUnreachableAndDangling()
    {
        var unreachable = new string('a', 40);
        var dangling = new string('b', 40);

        var result = GitLogParser.ParseUnreachableShas(
            $"unreachable commit {unreachable}\ndangling commit {dangling}"
        );

        Assert.Equal([unreachable, dangling], result);
    }

    [Fact]
    public void Parser_PreservesReflogProvenance()
    {
        var sha = new string('a', 40);
        var output =
            $"{sha}{GitLogParser.FieldSeparator}{GitLogParser.FieldSeparator}2026-01-02T03:04:05+08:00{GitLogParser.FieldSeparator}作者{GitLogParser.FieldSeparator}a@example.com{GitLogParser.FieldSeparator}消息";

        var result = GitLogParser.ParseRecords(
            output,
            GitLogSource.Reflog,
            new Dictionary<string, IReadOnlyList<string>>(),
            new Dictionary<string, IReadOnlyList<string>> { [sha] = ["HEAD@{1}: reset: moving"] }
        );

        Assert.Equal("HEAD@{1}: reset: moving", result[0].Provenance[0]);
    }

    [Fact]
    public async Task LoadAsync_YieldsReachableBeforeMetadata()
    {
        var runner = new AsyncFakeGitRunner();
        var updates = new List<GitLogLoadUpdate>();

        await foreach (var update in new GitLogService(runner).LoadAsync("."))
            updates.Add(update);

        Assert.Equal(GitLogLoadPhase.Reachable, updates[0].Phase);
        Assert.Contains(updates, update => update.Phase is GitLogLoadPhase.Reflog);
        Assert.Contains(updates, update => update.Phase is GitLogLoadPhase.Unreachable);
        Assert.Equal(GitLogLoadPhase.Completed, updates[^1].Phase);
    }

    [Fact]
    public void CherryPick_RequiresMainlineForMerge()
    {
        var runner = new FakeGitRunner(string.Empty, ["a b c"]);
        var service = new GitLogService(runner);

        var error = Assert.Throws<InvalidOperationException>(() =>
            service.CherryPick(".", new string('a', 40))
        );

        Assert.Contains("主线", error.Message);
        Assert.DoesNotContain(
            runner.Commands,
            command => command.StartsWith("cherry-pick", StringComparison.Ordinal)
        );
    }

    [Fact]
    public void CherryPick_ExposesUnresolvedFilesAfterFailure()
    {
        var runner = new FakeGitRunner(string.Empty, ["a b"], ["conflict.xlsx", "notes.txt"]);
        var service = new GitLogService(runner);

        var result = service.CherryPick(".", new string('a', 40));

        Assert.Equal(["conflict.xlsx", "notes.txt"], result.UnresolvedFiles);
    }

    [Fact]
    public async Task LoadChangedFilesAsync_UsesRootFirstParentDiffTree()
    {
        var runner = new ChangedFileGitRunner("M\0src/changed.cs\0R100\0src/old.cs\0src/new.cs\0");
        var service = new GitLogService(runner);

        var result = await service.LoadChangedFilesAsync(".", new string('a', 40));

        Assert.Equal(
            ["M src/changed.cs", "R100 src/old.cs → src/new.cs"],
            result.Select(file => file.Status + " " + file.DisplayPath)
        );
        Assert.Equal(
            [
                "diff-tree",
                "--root",
                "--first-parent",
                "-r",
                "--name-status",
                "-z",
                "--find-renames",
                "--no-commit-id",
                new string('a', 40),
            ],
            runner.Commands.Single()
        );
    }

    private sealed class FakeGitRunner(
        string status,
        IReadOnlyList<string>? parents = null,
        IReadOnlyList<string>? unresolved = null
    ) : IGitCommandRunner
    {
        public List<string> Commands { get; } = [];

        public Task<GitCommandResult> RunAsync(
            string repositoryRoot,
            IReadOnlyList<string> arguments,
            TimeSpan timeout,
            CancellationToken cancellationToken = default
        )
        {
            Commands.Add(string.Join(' ', arguments));
            return Task.FromResult<GitCommandResult>(
                arguments[0] switch
                {
                    "status" => new(0, status, string.Empty),
                    "rev-list" => new(0, string.Join(' ', parents ?? []), string.Empty),
                    "cherry-pick" => new(1, string.Empty, "conflict"),
                    "diff" => new(0, string.Join('\n', unresolved ?? []), string.Empty),
                    _ => new(0, string.Empty, string.Empty),
                }
            );
        }
    }

    private sealed class AsyncFakeGitRunner : IGitCommandRunner
    {
        public List<IReadOnlyList<string>> Commands { get; } = [];

        public Task<GitCommandResult> RunAsync(
            string repositoryRoot,
            IReadOnlyList<string> arguments,
            TimeSpan timeout,
            CancellationToken cancellationToken = default
        )
        {
            Commands.Add(arguments);
            var sha = new string('a', 40);
            var record =
                $"{sha}{GitLogParser.FieldSeparator}{GitLogParser.FieldSeparator}2026-01-02T03:04:05+08:00{GitLogParser.FieldSeparator}作者{GitLogParser.FieldSeparator}a@example.com{GitLogParser.FieldSeparator}提交{GitLogParser.RecordSeparator}";
            var output = arguments[0] switch
            {
                "for-each-ref" => $"{sha}{GitLogParser.FieldSeparator}HEAD",
                "log" => record,
                "symbolic-ref" => "main",
                "reflog" =>
                    $"{sha}{GitLogParser.FieldSeparator}HEAD@{{1}}{GitLogParser.FieldSeparator}reset",
                "fsck" => $"unreachable commit {sha}",
                "show" => record,
                _ => string.Empty,
            };
            return Task.FromResult(new GitCommandResult(0, output, string.Empty));
        }
    }

    private sealed class NotesReflogGitRunner : IGitCommandRunner
    {
        private static string Record(string sha) =>
            $"{sha}{GitLogParser.FieldSeparator}{GitLogParser.FieldSeparator}2026-01-02T03:04:05+08:00{GitLogParser.FieldSeparator}作者{GitLogParser.FieldSeparator}a@example.com{GitLogParser.FieldSeparator}提交{GitLogParser.RecordSeparator}";

        public List<IReadOnlyList<string>> Commands { get; } = [];

        public Task<GitCommandResult> RunAsync(
            string repositoryRoot,
            IReadOnlyList<string> arguments,
            TimeSpan timeout,
            CancellationToken cancellationToken = default
        )
        {
            Commands.Add(arguments);
            var output = arguments[0] switch
            {
                "for-each-ref" => $"{new string('a', 40)}{GitLogParser.FieldSeparator}HEAD",
                "log" => Record(new string('a', 40)),
                "symbolic-ref" => "main",
                "reflog" => string.Join(
                    "\n",
                    $"{new string('a', 40)}{GitLogParser.FieldSeparator}HEAD@{{0}}{GitLogParser.FieldSeparator}commit: real work",
                    $"{new string('b', 40)}{GitLogParser.FieldSeparator}refs/notes/textconv/xlsx@{{1}}{GitLogParser.FieldSeparator}update notes cache"
                ),
                "show" => string.Join(
                    GitLogParser.RecordSeparator,
                    arguments.Skip(4).Select(Record)
                ),
                _ => string.Empty,
            };
            return Task.FromResult(new GitCommandResult(0, output, string.Empty));
        }
    }

    private sealed class FailingFsckGitRunner : IGitCommandRunner
    {
        private static string Record(string sha) =>
            $"{sha}{GitLogParser.FieldSeparator}{GitLogParser.FieldSeparator}2026-01-02T03:04:05+08:00{GitLogParser.FieldSeparator}作者{GitLogParser.FieldSeparator}a@example.com{GitLogParser.FieldSeparator}提交{GitLogParser.RecordSeparator}";

        public List<IReadOnlyList<string>> Commands { get; } = [];

        public Task<GitCommandResult> RunAsync(
            string repositoryRoot,
            IReadOnlyList<string> arguments,
            TimeSpan timeout,
            CancellationToken cancellationToken = default
        )
        {
            Commands.Add(arguments);
            if (arguments[0] is "fsck")
                throw new TimeoutException("Git 操作超时。");
            var output = arguments[0] switch
            {
                "for-each-ref" => $"{new string('a', 40)}{GitLogParser.FieldSeparator}HEAD",
                "log" => Record(new string('a', 40)),
                "symbolic-ref" => "main",
                "reflog" =>
                    $"{new string('a', 40)}{GitLogParser.FieldSeparator}HEAD@{{0}}{GitLogParser.FieldSeparator}commit: real work",
                "show" => string.Join(
                    GitLogParser.RecordSeparator,
                    arguments.Skip(4).Select(Record)
                ),
                _ => string.Empty,
            };
            return Task.FromResult(new GitCommandResult(0, output, string.Empty));
        }
    }

    private sealed class ChangedFileGitRunner(string output) : IGitCommandRunner
    {
        public List<IReadOnlyList<string>> Commands { get; } = [];

        public Task<GitCommandResult> RunAsync(
            string repositoryRoot,
            IReadOnlyList<string> arguments,
            TimeSpan timeout,
            CancellationToken cancellationToken = default
        )
        {
            Commands.Add(arguments);
            return Task.FromResult(new GitCommandResult(0, output, string.Empty));
        }
    }
}
