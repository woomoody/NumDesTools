using System.Diagnostics;
using System.Runtime.CompilerServices;
using System.Text;

namespace NumDesTools.Core.GitLog;

public sealed record GitCommandResult(int ExitCode, string StandardOutput, string StandardError)
{
    public IReadOnlyList<string> UnresolvedFiles { get; init; } = [];
}

public interface IGitCommandRunner
{
    Task<GitCommandResult> RunAsync(
        string repositoryRoot,
        IReadOnlyList<string> arguments,
        TimeSpan timeout,
        CancellationToken cancellationToken = default
    );
}

public sealed class GitProcessRunner(string gitExecutable = "git") : IGitCommandRunner
{
    public async Task<GitCommandResult> RunAsync(
        string repositoryRoot,
        IReadOnlyList<string> arguments,
        TimeSpan timeout,
        CancellationToken cancellationToken = default
    )
    {
        using var process = new Process
        {
            StartInfo = new ProcessStartInfo
            {
                FileName = gitExecutable,
                WorkingDirectory = repositoryRoot,
                UseShellExecute = false,
                CreateNoWindow = true,
                RedirectStandardOutput = true,
                RedirectStandardError = true,
                StandardOutputEncoding = Encoding.UTF8,
                StandardErrorEncoding = Encoding.UTF8,
            },
        };
        foreach (var argument in arguments)
            process.StartInfo.ArgumentList.Add(argument);

        if (!process.Start())
            throw new InvalidOperationException("无法启动 Git。");
        using var timeoutSource = CancellationTokenSource.CreateLinkedTokenSource(
            cancellationToken
        );
        timeoutSource.CancelAfter(timeout);
        try
        {
            var stdout = process.StandardOutput.ReadToEndAsync(timeoutSource.Token);
            var stderr = process.StandardError.ReadToEndAsync(timeoutSource.Token);
            await process.WaitForExitAsync(timeoutSource.Token).ConfigureAwait(false);
            return new GitCommandResult(
                process.ExitCode,
                await stdout.ConfigureAwait(false),
                await stderr.ConfigureAwait(false)
            );
        }
        catch (OperationCanceledException) when (!cancellationToken.IsCancellationRequested)
        {
            Kill(process);
            throw new TimeoutException("Git 操作超时。");
        }
        catch
        {
            Kill(process);
            throw;
        }
    }

    private static void Kill(Process process)
    {
        if (!process.HasExited)
            process.Kill(true);
    }
}

public sealed class GitLogService(IGitCommandRunner runner)
{
    private static readonly TimeSpan CommandTimeout = TimeSpan.FromSeconds(30);

    // fsck --unreachable 在大仓库（如 M1Work/Public）可达数分钟，单独放宽；
    // 超时只降级为警告，不中断加载（实测该仓库 >600s 未完成）。
    private static readonly TimeSpan FsckTimeout = TimeSpan.FromMinutes(10);
    private const string LogFormat = "%H%x1f%P%x1f%aI%x1f%an%x1f%ae%x1f%s%x1e";

    public GitLogSnapshot Load(string repositoryRoot)
    {
        var updates = LoadAsync(repositoryRoot).GetAsyncEnumerator();
        try
        {
            while (updates.MoveNextAsync().AsTask().GetAwaiter().GetResult())
            {
                var update = updates.Current;
                if (update.Phase is GitLogLoadPhase.Completed)
                    return update.Snapshot;
            }
        }
        finally
        {
            updates.DisposeAsync().AsTask().GetAwaiter().GetResult();
        }
        throw new InvalidOperationException("GitLog 加载未产生结果。");
    }

    public async IAsyncEnumerable<GitLogLoadUpdate> LoadAsync(
        string repositoryRoot,
        [EnumeratorCancellation] CancellationToken cancellationToken = default
    )
    {
        var warnings = new List<string>();
        var refsBySha = await LoadRefsAsync(repositoryRoot, warnings, cancellationToken);
        var records = new List<GitLogRecord>();
        await AddLogAsync(
            repositoryRoot,
            ["log", "refs/heads", $"--pretty=format:{LogFormat}", "--date=iso-strict"],
            GitLogSource.Local,
            refsBySha,
            records,
            warnings,
            cancellationToken
        );
        await AddLogAsync(
            repositoryRoot,
            ["log", "refs/remotes", $"--pretty=format:{LogFormat}", "--date=iso-strict"],
            GitLogSource.Remote,
            refsBySha,
            records,
            warnings,
            cancellationToken
        );
        await AddLogAsync(
            repositoryRoot,
            ["log", "refs/tags", $"--pretty=format:{LogFormat}", "--date=iso-strict"],
            GitLogSource.Local,
            refsBySha,
            records,
            warnings,
            cancellationToken
        );

        await AddLogAsync(
            repositoryRoot,
            ["log", "-1", "HEAD", $"--pretty=format:{LogFormat}", "--date=iso-strict"],
            GitLogSource.Current,
            refsBySha,
            records,
            warnings,
            cancellationToken
        );
        var branch = await RunAsync(
            repositoryRoot,
            ["symbolic-ref", "--quiet", "--short", "HEAD"],
            warnings,
            cancellationToken
        );
        yield return CreateUpdate(
            repositoryRoot,
            branch,
            records,
            warnings,
            GitLogLoadPhase.Reachable
        );
        await foreach (
            var update in AddReflogAsync(
                repositoryRoot,
                refsBySha,
                records,
                warnings,
                cancellationToken
            )
        )
            yield return update;
        await foreach (
            var update in AddUnreachableAsync(
                repositoryRoot,
                refsBySha,
                records,
                warnings,
                cancellationToken
            )
        )
            yield return update;
        yield return CreateUpdate(
            repositoryRoot,
            branch,
            records,
            warnings,
            GitLogLoadPhase.Completed
        );
    }

    public async Task<IReadOnlyList<GitLogChangedFile>> LoadChangedFilesAsync(
        string repositoryRoot,
        string sha,
        CancellationToken cancellationToken = default
    )
    {
        RequireSha(sha);
        var result = await runner
            .RunAsync(
                repositoryRoot,
                [
                    "diff-tree",
                    "--root",
                    "--first-parent",
                    "-r",
                    "--name-status",
                    "-z",
                    "--find-renames",
                    "--no-commit-id",
                    sha,
                ],
                CommandTimeout,
                cancellationToken
            )
            .ConfigureAwait(false);
        if (result.ExitCode != 0)
            throw new InvalidOperationException(result.StandardError.Trim());
        return GitLogParser.ParseChangedFiles(result.StandardOutput);
    }

    public GitWorktreeState GetWorktreeState(string repositoryRoot)
    {
        var status = RunSync(repositoryRoot, ["status", "--porcelain=v1", "--untracked-files=all"]);
        var gitPath = Path.Combine(repositoryRoot, ".git");
        var operation =
            Directory.Exists(gitPath)
            && Directory
                .EnumerateFileSystemEntries(gitPath, "*", SearchOption.TopDirectoryOnly)
                .Select(Path.GetFileName)
                .Any(name =>
                    name
                        is "MERGE_HEAD"
                            or "CHERRY_PICK_HEAD"
                            or "REVERT_HEAD"
                            or "rebase-apply"
                            or "rebase-merge"
                );
        var lines = status.StandardOutput.Split(
            ['\r', '\n'],
            StringSplitOptions.RemoveEmptyEntries
        );
        var hasUntracked = lines.Any(line => line.StartsWith("??", StringComparison.Ordinal));
        var hasChanges = lines.Any(line => !line.StartsWith("??", StringComparison.Ordinal));
        return new GitWorktreeState(
            hasChanges,
            hasUntracked,
            operation,
            status.StandardOutput.Trim()
        );
    }

    public void CreateRecoveryBranch(string repositoryRoot, string branchName, string sha)
    {
        if (!GitLogBranchNameValidator.IsValid(branchName))
            throw new ArgumentException("分支名不符合 Git 规则。", nameof(branchName));
        RequireSha(sha);
        RequireSuccess(RunSync(repositoryRoot, ["branch", branchName, sha]));
    }

    public GitCommandResult CherryPick(string repositoryRoot, string sha, int? mainline = null)
    {
        RequireSha(sha);
        var state = GetWorktreeState(repositoryRoot);
        if (!state.IsSafeForCherryPick)
            throw new InvalidOperationException(
                "当前工作区、暂存区或 Git 操作状态不干净，已阻止 cherry-pick；不会自动 stash、reset、abort 或 continue。\n"
                    + state.StatusText
            );
        var parents = GetParents(repositoryRoot, sha);
        if (parents.Count > 1 && mainline is null)
            throw new InvalidOperationException(
                $"提交 {sha[..8]} 是 merge commit，必须明确选择主线父提交（1-{parents.Count}）。"
            );
        if (mainline is not null && (mainline < 1 || mainline > parents.Count))
            throw new ArgumentOutOfRangeException(
                nameof(mainline),
                $"主线父提交必须是 1-{parents.Count}。"
            );

        var arguments = new List<string> { "cherry-pick", "--no-edit" };
        if (mainline is not null)
        {
            arguments.Add("-m");
            arguments.Add(mainline.Value.ToString());
        }
        arguments.Add(sha);
        var result = RunSync(repositoryRoot, arguments);
        if (result.ExitCode == 0)
            return result;
        var unresolved = RunSync(repositoryRoot, ["diff", "--name-only", "--diff-filter=U"]);
        return result with
        {
            UnresolvedFiles =
                unresolved.ExitCode == 0
                    ? unresolved.StandardOutput.Split(
                        ['\r', '\n'],
                        StringSplitOptions.RemoveEmptyEntries
                    )
                    : [],
        };
    }

    private async Task<Dictionary<string, IReadOnlyList<string>>> LoadRefsAsync(
        string root,
        List<string> warnings,
        CancellationToken cancellationToken
    )
    {
        var result = new Dictionary<string, List<string>>(StringComparer.OrdinalIgnoreCase);
        var output = await RunAsync(
            root,
            [
                "for-each-ref",
                $"--format=%(objectname){GitLogParser.FieldSeparator}%(refname:short)",
                "refs/heads",
                "refs/remotes",
                "refs/tags",
            ],
            warnings,
            cancellationToken
        );
        foreach (
            var line in output?.Split(['\r', '\n'], StringSplitOptions.RemoveEmptyEntries) ?? []
        )
        {
            var fields = line.Split(GitLogParser.FieldSeparator, 2);
            if (fields.Length == 2)
                result.GetValueOrAdd(fields[0]).Add(fields[1]);
        }
        return result.ToDictionary(
            pair => pair.Key,
            pair => (IReadOnlyList<string>)pair.Value,
            StringComparer.OrdinalIgnoreCase
        );
    }

    private async IAsyncEnumerable<GitLogLoadUpdate> AddReflogAsync(
        string root,
        IReadOnlyDictionary<string, IReadOnlyList<string>> refs,
        List<GitLogRecord> records,
        List<string> warnings,
        [EnumeratorCancellation] CancellationToken cancellationToken
    )
    {
        var output = await RunAsync(
            root,
            [
                "reflog",
                "show",
                "--all",
                $"--format=%H{GitLogParser.FieldSeparator}%gD{GitLogParser.FieldSeparator}%gs",
            ],
            warnings,
            cancellationToken
        );
        var entries =
            output
                ?.Split(['\r', '\n'], StringSplitOptions.RemoveEmptyEntries)
                .Select(line => line.Split(GitLogParser.FieldSeparator, 3))
                .Where(fields => fields.Length == 3)
                .Select(fields => new GitLogReflogEntry(fields[0], fields[1], fields[2]))
                .Where(entry => entry.Sha.Length >= 8)
                .Where(entry =>
                    !entry.Selector.StartsWith("refs/notes/", StringComparison.OrdinalIgnoreCase)
                )
                .ToArray()
            ?? [];
        var provenance = entries
            .GroupBy(entry => entry.Sha, StringComparer.OrdinalIgnoreCase)
            .ToDictionary(
                group => group.Key,
                group =>
                    (IReadOnlyList<string>)
                        group
                            .Select(entry => $"{entry.Selector}: {entry.Subject}")
                            .Distinct()
                            .ToArray(),
                StringComparer.OrdinalIgnoreCase
            );
        foreach (var batch in BatchShas(entries.Select(entry => entry.Sha), "show"))
        {
            await AddLogAsync(
                root,
                batch,
                GitLogSource.Reflog,
                refs,
                records,
                warnings,
                cancellationToken,
                provenance
            );
            yield return CreateUpdate(root, null, records, warnings, GitLogLoadPhase.Reflog);
        }
    }

    private async IAsyncEnumerable<GitLogLoadUpdate> AddUnreachableAsync(
        string root,
        IReadOnlyDictionary<string, IReadOnlyList<string>> refs,
        List<GitLogRecord> records,
        List<string> warnings,
        [EnumeratorCancellation] CancellationToken cancellationToken
    )
    {
        string? output;
        try
        {
            output = await RunAsync(
                root,
                ["fsck", "--no-reflogs", "--unreachable", "--no-progress"],
                warnings,
                cancellationToken,
                FsckTimeout
            );
        }
        catch (TimeoutException)
        {
            warnings.Add("不可达扫描超时，已跳过该来源；不影响已加载的提交");
            yield break;
        }
        if (output is null)
            yield break;
        var shas = GitLogParser.ParseUnreachableShas(output ?? string.Empty);
        foreach (var batch in BatchShas(shas, "show"))
        {
            await AddLogAsync(
                root,
                batch,
                GitLogSource.Unreachable,
                refs,
                records,
                warnings,
                cancellationToken
            );
            yield return CreateUpdate(root, null, records, warnings, GitLogLoadPhase.Unreachable);
        }
    }

    private async Task AddLogAsync(
        string root,
        IReadOnlyList<string> arguments,
        GitLogSource source,
        IReadOnlyDictionary<string, IReadOnlyList<string>> refs,
        List<GitLogRecord> records,
        List<string> warnings,
        CancellationToken cancellationToken,
        IReadOnlyDictionary<string, IReadOnlyList<string>>? provenance = null
    )
    {
        var output = await RunAsync(root, arguments, warnings, cancellationToken);
        if (output is not null)
            records.AddRange(GitLogParser.ParseRecords(output, source, refs, provenance));
    }

    private async Task<string?> RunAsync(
        string root,
        IReadOnlyList<string> arguments,
        List<string> warnings,
        CancellationToken cancellationToken,
        TimeSpan? timeout = null
    )
    {
        var result = await runner.RunAsync(
            root,
            arguments,
            timeout ?? CommandTimeout,
            cancellationToken
        );
        if (result.ExitCode != 0)
        {
            warnings.Add($"git {arguments[0]}：{result.StandardError.Trim()}");
            return null;
        }
        return result.StandardOutput;
    }

    private GitCommandResult RunSync(string root, IReadOnlyList<string> arguments) =>
        runner.RunAsync(root, arguments, CommandTimeout).GetAwaiter().GetResult();

    private static GitLogLoadUpdate CreateUpdate(
        string root,
        string? branch,
        List<GitLogRecord> records,
        List<string> warnings,
        GitLogLoadPhase phase
    ) =>
        new(
            new GitLogSnapshot(
                root,
                branch?.Trim(),
                GitLogCommitListLayout.Layout(records),
                [.. warnings]
            ),
            phase
        );

    private static IEnumerable<IReadOnlyList<string>> BatchShas(
        IEnumerable<string> shas,
        string command
    )
    {
        const int budget = 8 * 1024;
        var prefix = $"{command} -s --pretty=format:{LogFormat} --date=iso-strict";
        var batch = new List<string>
        {
            command,
            "-s",
            $"--pretty=format:{LogFormat}",
            "--date=iso-strict",
        };
        var length = prefix.Length;
        foreach (var sha in shas.Distinct(StringComparer.OrdinalIgnoreCase))
        {
            if (batch.Count > 4 && length + sha.Length + 1 > budget)
            {
                yield return batch;
                batch = new List<string>
                {
                    command,
                    "-s",
                    $"--pretty=format:{LogFormat}",
                    "--date=iso-strict",
                };
                length = prefix.Length;
            }
            batch.Add(sha);
            length += sha.Length + 1;
        }
        if (batch.Count > 4)
            yield return batch;
    }

    private static void RequireSuccess(GitCommandResult result)
    {
        if (result.ExitCode != 0)
            throw new InvalidOperationException(result.StandardError.Trim());
    }

    private static void RequireSha(string sha)
    {
        if (sha.Length < 8 || sha.Any(c => !Uri.IsHexDigit(c)))
            throw new ArgumentException("提交 SHA 无效。", nameof(sha));
    }

    private List<string> GetParents(string root, string sha)
    {
        var result = RunSync(root, ["rev-list", "--parents", "-n", "1", sha]);
        if (result.ExitCode != 0)
            throw new InvalidOperationException(result.StandardError.Trim());
        return result
            .StandardOutput.Trim()
            .Split(' ', StringSplitOptions.RemoveEmptyEntries)
            .Skip(1)
            .ToList();
    }
}

internal static class DictionaryExtensions
{
    public static List<string> GetValueOrAdd(
        this Dictionary<string, List<string>> dictionary,
        string key
    )
    {
        if (!dictionary.TryGetValue(key, out var value))
            dictionary[key] = value = [];
        return value;
    }
}
