namespace NumDesTools.ExcelIndex;

public enum IndexQueryStatus
{
    Unavailable,
    Complete,
    Incomplete,
}

public enum IndexSearchMode
{
    Exact,
    Prefix,
    Contains,
}

/// <summary>
/// 命中与失败状态来自同一索引快照。Incomplete 的 Matches 可含上次完整扫描的过期记录；
/// 消费端应展示 FailedFiles，不应把它当作无匹配或立即反复触发全盘扫描。
/// </summary>
public sealed record IndexQueryResult(
    IndexQueryStatus Status,
    List<(string file, string sheet, int row, int col)> Matches,
    IReadOnlyDictionary<string, IndexFileFailure> FailedFiles
);
