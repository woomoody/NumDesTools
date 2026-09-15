namespace NumDesTools.Core.GitLog;

internal static class GitLogCommitListLayout
{
    public static IReadOnlyList<GitLogCommit> Layout(IEnumerable<GitLogRecord> records) =>
        records
            .GroupBy(record => record.Sha, StringComparer.OrdinalIgnoreCase)
            .Select(group =>
            {
                var first = group.First();
                return new GitLogCommit(
                    first.Sha,
                    group.SelectMany(record => record.Parents).Distinct().ToArray(),
                    group.Min(record => record.AuthorDate),
                    first.Author,
                    first.Email,
                    first.Subject,
                    group.Select(record => record.Source).ToHashSet(),
                    group
                        .SelectMany(record => record.Refs)
                        .Distinct()
                        .OrderBy(value => value)
                        .ToArray(),
                    group.SelectMany(record => record.Provenance).Distinct().ToArray()
                );
            })
            .OrderByDescending(commit => commit.AuthorDate)
            .ToArray();
}
