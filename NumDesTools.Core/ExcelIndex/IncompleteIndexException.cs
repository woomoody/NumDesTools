namespace NumDesTools.ExcelIndex;

/// <summary>
/// A list-only consumer cannot silently label an incomplete result as empty/successful.
/// Interactive callers may display Matches after showing this warning; writers must stop.
/// </summary>
public sealed class IncompleteIndexException : InvalidOperationException
{
    public IncompleteIndexException(
        IReadOnlyDictionary<string, IndexFileFailure> failedFiles,
        List<(string file, string sheet, int row, int col)>? matches = null
    ) : this(failedFiles, matches, false) { }

    public IncompleteIndexException(
        IReadOnlyDictionary<string, IndexFileFailure> failedFiles,
        List<(string file, string sheet, int row, int col)>? matches,
        bool slowScan
    )
        : base(BuildMessage(failedFiles, slowScan))
    {
        Matches = matches ?? [];
    }

    public List<(string file, string sheet, int row, int col)> Matches { get; }

    private static string BuildMessage(IReadOnlyDictionary<string, IndexFileFailure> failures, bool slowScan)
    {
        var details = failures
            .OrderBy(pair => pair.Key, StringComparer.OrdinalIgnoreCase)
            .Take(5)
            .Select(pair => $"• {pair.Key}：{pair.Value.ErrorType} — {pair.Value.Message}");
        if (slowScan)
            return $"搜索未完成：{failures.Count} 个文件读取失败。\n"
                + "现有匹配可能遗漏，空结果不代表没有匹配。\n"
                + string.Join("\n", details)
                + (failures.Count > 5 ? $"\n另有 {failures.Count - 5} 个失败文件未逐项显示。" : "")
                + "\n请修复或解锁失败文件后重新搜索。";
        return $"搜索索引不完整：{failures.Count} 个文件读取失败。\n"
            + "现有匹配可能过期或遗漏，空结果不代表没有匹配；不会因此自动全盘扫描。\n"
            + string.Join("\n", details)
            + (failures.Count > 5 ? $"\n另有 {failures.Count - 5} 个失败文件未逐项显示。" : "")
            + "\n请修复/解锁失败文件后重建索引；当前结果不能用于自动生成或写回。";
    }
}
