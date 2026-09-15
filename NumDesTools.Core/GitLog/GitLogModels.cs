namespace NumDesTools.Core.GitLog;

public enum GitLogSource
{
    Current,
    Local,
    Remote,
    Reflog,
    Unreachable,
}

public sealed record GitLogRecord(
    string Sha,
    IReadOnlyList<string> Parents,
    DateTimeOffset AuthorDate,
    string Author,
    string Email,
    string Subject,
    GitLogSource Source,
    IReadOnlyList<string> Refs,
    IReadOnlyList<string> Provenance
);

public sealed record GitLogReflogEntry(string Sha, string Selector, string Subject);

public sealed record GitLogChangedFile(string Status, string Path, string? OldPath)
{
    public bool IsRename => OldPath is not null;

    public string DisplayPath => OldPath is null ? Path : $"{OldPath} → {Path}";
}

public sealed record GitLogCommit(
    string Sha,
    IReadOnlyList<string> Parents,
    DateTimeOffset AuthorDate,
    string Author,
    string Email,
    string Subject,
    IReadOnlySet<GitLogSource> Sources,
    IReadOnlyList<string> Refs,
    IReadOnlyList<string> Provenance
)
{
    public string ShortSha => Sha.Length > 8 ? Sha[..8] : Sha;

    public string SourceText => string.Join(", ", Sources.Select(SourceLabel));

    public string RefText => string.Join(", ", Refs);

    public bool IsMerge => Parents.Count > 1;

    public string ProvenanceText => string.Join("\n", Provenance);

    private static string SourceLabel(GitLogSource source) =>
        source switch
        {
            GitLogSource.Current => "当前",
            GitLogSource.Local => "本地",
            GitLogSource.Remote => "远程",
            GitLogSource.Reflog => "reflog",
            GitLogSource.Unreachable => "不可达",
            _ => source.ToString(),
        };
}

public sealed record GitLogSnapshot(
    string RepositoryRoot,
    string? CurrentBranch,
    IReadOnlyList<GitLogCommit> Commits,
    IReadOnlyList<string> Warnings
);

public enum GitLogLoadPhase
{
    Reachable,
    Reflog,
    Unreachable,
    Completed,
}

public sealed record GitLogLoadUpdate(GitLogSnapshot Snapshot, GitLogLoadPhase Phase);

public sealed record GitWorktreeState(
    bool HasChanges,
    bool HasUntracked,
    bool HasInProgressOperation,
    string StatusText
)
{
    public bool IsSafeForCherryPick => !HasChanges && !HasUntracked && !HasInProgressOperation;
}

public static class GitLogBranchNameValidator
{
    public static bool IsValid(string? name) =>
        !string.IsNullOrWhiteSpace(name)
        && !name.Any(char.IsWhiteSpace)
        && !name.StartsWith('-')
        && !name.EndsWith('.')
        && !name.Contains("..", StringComparison.Ordinal)
        && !name.Contains("//", StringComparison.Ordinal)
        && !name.Contains("@{", StringComparison.Ordinal)
        && !name.Any(c => "~^:?*[\\".Contains(c));
}
