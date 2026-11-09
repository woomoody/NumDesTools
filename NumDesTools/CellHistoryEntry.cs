namespace NumDesTools;

internal sealed record CellHistoryEntry(
    string Sha,
    string Date,
    string Author,
    string Msg,
    string OldVal,
    string NewVal
)
{
    public string NewBranch { get; init; } = "";
    public string OldBranch { get; init; } = "";
}
