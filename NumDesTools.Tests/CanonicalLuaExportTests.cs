using OfficeOpenXml;
using NumDesTools.ExcelToLua;

namespace NumDesTools.Tests;

public class CanonicalLuaExportTests
{
    [Fact]
    public void ExportSingleToLua_InvalidLua_KeepsExistingOutput()
    {
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        var root = Path.Combine(Path.GetTempPath(), "ndt_invalid_export_" + Guid.NewGuid().ToString("N"));
        var input = Path.Combine(root, "Broken.xlsx");
        var outputDir = Path.Combine(root, "Lua");
        var output = Path.Combine(outputDir, "Broken.lua.txt");
        Directory.CreateDirectory(outputDir);
        try
        {
            using (var package = new ExcelPackage())
            {
                var sheet = package.Workbook.Worksheets.Add("Broken");
                sheet.Cells[1, 2].Value = "broken";
                sheet.Cells[2, 2].Value = "id";
                sheet.Cells[2, 3].Value = "invalid-name";
                sheet.Cells[3, 2].Value = "int";
                sheet.Cells[3, 3].Value = "string";
                sheet.Cells[4, 2].Value = "id";
                sheet.Cells[4, 3].Value = "bad";
                sheet.Cells[5, 2].Value = 1;
                sheet.Cells[5, 3].Value = "value";
                package.SaveAs(new FileInfo(input));
            }

            File.WriteAllText(output, "known good content");
            Assert.Throws<InvalidOperationException>(() => ExcelExporter.ExportSingleToLua(input, outputDir));
            Assert.Equal("known good content", File.ReadAllText(output));
        }
        finally
        {
            if (Directory.Exists(root))
                Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public void ExportSingleToLua_UsesCanonicalExcelToLuaPipeline()
    {
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools.Tests");
        var root = Path.Combine(Path.GetTempPath(), "ndt_canonical_export_" + Guid.NewGuid().ToString("N"));
        var input = Path.Combine(root, "TestTable.xlsx");
        var outputDir = Path.Combine(root, "Lua");
        Directory.CreateDirectory(root);
        try
        {
            using (var package = new ExcelPackage())
            {
                var sheet = package.Workbook.Worksheets.Add("TestTable");
                sheet.Cells[1, 2].Value = "测试表";
                sheet.Cells[2, 2].Value = "id";
                sheet.Cells[2, 3].Value = "name";
                sheet.Cells[3, 2].Value = "int";
                sheet.Cells[3, 3].Value = "string";
                sheet.Cells[4, 2].Value = "id";
                sheet.Cells[4, 3].Value = "名称";
                sheet.Cells[5, 2].Value = 1001;
                sheet.Cells[5, 3].Value = "Alice";
                package.SaveAs(new FileInfo(input));
            }

            var output = ExcelExporter.ExportSingleToLua(input, outputDir);

            Assert.Equal(Path.Combine(outputDir, "TestTable.lua.txt"), output);
            var lua = File.ReadAllText(output);
            Assert.Contains("---@class Excel.TestTable @测试表", lua);
            Assert.Contains("---@field id number @id", lua);
            Assert.Contains("[1001]", lua);
            Assert.Contains("name = \"Alice\"", lua);
        }
        finally
        {
            if (Directory.Exists(root))
                Directory.Delete(root, recursive: true);
        }
    }
}
