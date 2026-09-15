namespace NumDesTools.Core.GitLog;

public static class GitLogParser
{
    public const char FieldSeparator = '\u001f';
    public const char RecordSeparator = '\u001e';

    public static IReadOnlyList<GitLogRecord> ParseRecords(
        string output,
        GitLogSource source,
        IReadOnlyDictionary<string, IReadOnlyList<string>> refsBySha,
        IReadOnlyDictionary<string, IReadOnlyList<string>>? provenanceBySha = null
    )
    {
        var records = new List<GitLogRecord>();
        foreach (var record in output.Split(RecordSeparator, StringSplitOptions.RemoveEmptyEntries))
        {
            var fields = record.Trim('\r', '\n').Split(FieldSeparator);
            if (fields.Length < 6 || !IsSha(fields[0]))
                continue;
            if (!DateTimeOffset.TryParse(fields[2], out var date))
                continue;

            var sha = fields[0].Trim();
            records.Add(
                new GitLogRecord(
                    sha,
                    fields[1].Split(' ', StringSplitOptions.RemoveEmptyEntries),
                    date,
                    fields[3],
                    fields[4],
                    fields[5],
                    source,
                    refsBySha.TryGetValue(sha, out var refs) ? refs : [],
                    provenanceBySha is not null
                    && provenanceBySha.TryGetValue(sha, out var provenance)
                        ? provenance
                        : []
                )
            );
        }
        return records;
    }

    public static IReadOnlyList<string> ParseUnreachableShas(string output) =>
        output
            .Split(['\r', '\n'], StringSplitOptions.RemoveEmptyEntries)
            .Select(line => line.Trim().Split(' ', StringSplitOptions.RemoveEmptyEntries))
            .Where(parts =>
                parts.Length >= 3
                && parts[0] is "unreachable" or "dangling"
                && parts[1] is "commit"
                && IsSha(parts[2])
            )
            .Select(parts => parts[2])
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .ToArray();

    public static IReadOnlyList<GitLogChangedFile> ParseChangedFiles(string output)
    {
        var tokens = output.Split('\0', StringSplitOptions.RemoveEmptyEntries);
        var files = new List<GitLogChangedFile>();
        for (var index = 0; index < tokens.Length; index++)
        {
            var status = tokens[index];
            var isRename = status.StartsWith('R') || status.StartsWith('C');
            if (index + (isRename ? 2 : 1) >= tokens.Length)
                break;

            if (isRename)
            {
                files.Add(new GitLogChangedFile(status, tokens[index + 2], tokens[index + 1]));
                index += 2;
                continue;
            }

            files.Add(new GitLogChangedFile(status, tokens[index + 1], null));
            index++;
        }
        return files;
    }

    private static bool IsSha(string value) =>
        value.Length >= 8
        && value.All(c => c is >= '0' and <= '9' or >= 'a' and <= 'f' or >= 'A' and <= 'F');
}
