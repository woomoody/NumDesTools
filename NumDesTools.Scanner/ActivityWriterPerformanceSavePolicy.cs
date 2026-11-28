using System.Runtime.CompilerServices;
using OfficeOpenXml;

namespace NumDesTools.Scanner;

/// <summary>CLI adapter: reuse the plugin's canonical policy without a modal Excel/UI notice.</summary>
internal static class ActivityWriterPerformanceSavePolicy
{
    [ModuleInitializer]
    internal static void Install()
    {
        ActivityWriterPerformancePersistence.Save = Save;
        ActivityWriterPerformancePersistence.WriteStage = WriteStage;
    }

    private static Action? WriteStage(ExcelPackage package, Stream stage)
    {
        var originalName = package.File.Name;
        var removed = LargeTableSave.StripConditionalFormats(package, onlySheets: null);
        package.SaveAs(stage);
        NumDesTools.Xlsx.EpplusStyleRepair.FixDanglingNamedStyles(stage);
        var notice = LargeTableSave.Notice(new Dictionary<string, int> { [originalName] = removed });
        return notice == null ? null : () => Console.WriteLine(notice);
    }

    private static void Save(ExcelPackage package)
    {
        // Reuse only the established size/sheet cleanup scope. Keep one immediate save per success,
        // including the previous no-retry exception behavior; never combine required saves.
        var removed = LargeTableSave.StripConditionalFormats(package, onlySheets: null);
        package.Save();
        NumDesTools.Xlsx.EpplusStyleRepair.FixDanglingNamedStyles(package.File.FullName);
        if (
            LargeTableSave.Notice(new Dictionary<string, int> { [package.File.Name] = removed }) is
            { } notice
        )
            Console.WriteLine(notice);
    }
}
