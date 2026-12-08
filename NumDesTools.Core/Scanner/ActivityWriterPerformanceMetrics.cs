using OfficeOpenXml;

namespace NumDesTools.Scanner;

/// <summary>Per-invocation audit counters; no process-lifetime workbook cache.</summary>
internal sealed class ActivityWriterPerformanceMetrics
{
    public int PackageOpens { get; internal set; }
    public int FieldScans { get; internal set; }
    public int IdScans { get; internal set; }
    public long IdCellsVisited { get; internal set; }
    public int Saves { get; internal set; }
}

/// <summary>The Windows host supplies its canonical LargeTableSave policy.</summary>
internal static class ActivityWriterPerformancePersistence
{
    internal static Action<ExcelPackage> Save { get; set; } = package => package.Save();
}
