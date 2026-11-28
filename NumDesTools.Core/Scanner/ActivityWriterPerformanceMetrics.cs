using OfficeOpenXml;
using Microsoft.Win32.SafeHandles;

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
    // Kept only so the old ReplaceFile-specific tests still compile; TxF never calls it.
    internal static Action<string, string>? TestReplace;
    // Controlled fault and interruption seams; unset outside isolated tests.
    internal static string? TestTxFailure;
    internal static bool TestPartialWriteDiffers;
    internal static bool TestTransactionIdentityUnavailable;

    // The CLI installs its conditional-format and style-repair policy for the staged file.
    internal static Func<ExcelPackage, Stream, Action?> WriteStage { get; set; } = (package, stage) =>
    {
        package.SaveAs(stage);
        return null;
    };

    internal static void Publish(ExcelPackage package, string target, string expectedHash,
        (uint Volume, uint High, uint Low) expectedIdentity, SafeFileHandle baselinePin,
        Action ensureUnchanged, Action afterStage, Action afterCheck, Action<string> output) =>
        ActivityWriterTransactionalFile.Publish(package, target, expectedHash, expectedIdentity,
            baselinePin, ensureUnchanged, afterStage, afterCheck, output);
}
