using System.Reflection;
using System.Runtime.CompilerServices;
using NumDesTools.Scanner;
using OfficeOpenXml;

namespace NumDesTools.Tests;

public sealed class ActivityWriterPerformanceSaveTests
{
    [Fact]
    public void ScannerModule_ConnectsPublicWriter_ToExistingLargeTablePolicy()
    {
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        var root = Path.Combine(
            Path.GetTempPath(),
            nameof(ActivityWriterPerformanceSaveTests),
            Guid.NewGuid().ToString("N")
        );
        Directory.CreateDirectory(root);
        var path = Path.Combine(root, "large.xlsx");
        try
        {
            using (var p = new ExcelPackage())
            {
                var ws = p.Workbook.Worksheets.Add("Sheet1");
                ws.Cells[1, 1].Value = "#活动";
                ws.Cells[2, 2].Value = "id";
                ws.Cells[2, 3].Value = "text";
                var random = new Random(42);
                var bytes = new byte[64];
                for (int r = 5; r < 25_005; r++)
                {
                    random.NextBytes(bytes);
                    ws.Cells[r, 2].Value = r - 4;
                    ws.Cells[r, 3].Value = Convert.ToBase64String(bytes);
                }
                ws.Cells["B5:B100"].ConditionalFormatting.AddDuplicateValues();
                p.Workbook.Worksheets.Add("#notes")
                    .Cells["A1:A5"]
                    .ConditionalFormatting.AddDuplicateValues();
                p.SaveAs(new FileInfo(path));
            }
            Assert.True(LargeTableSave.IsLarge(path));
            var scanner = Assembly.Load("NumDesTools.Scanner");
            RuntimeHelpers.RunModuleConstructor(scanner.ManifestModule.ModuleHandle);
            ActivityWriter.Run(
                new WritePlan
                {
                    Operations =
                    [
                        new()
                        {
                            ExcelFile = path,
                            RefId = "1",
                            NewId = "99999",
                            Overrides = new() { ["id"] = 99999L },
                        },
                    ],
                }
            );
            using var disk = new ExcelPackage(new FileInfo(path));
            Assert.Equal(0, disk.Workbook.Worksheets[0].ConditionalFormatting.Count);
            Assert.Equal(1, disk.Workbook.Worksheets["#notes"].ConditionalFormatting.Count);
            Assert.Equal(99999d, disk.Workbook.Worksheets[0].Cells[25_005, 2].Value);
        }
        finally
        {
            Directory.Delete(root, true);
        }
    }
}
