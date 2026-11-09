namespace NumDesTools.AutoInsert;

/// <summary>Per-task audit counters; row visits include the first matching row.</summary>
internal sealed class NumChangesPerformanceMetrics
{
    public int PackageOpens { get; internal set; }
    public int RowScans { get; internal set; }
    public long KeyCellsVisited { get; internal set; }
    public int Saves { get; internal set; }
}
