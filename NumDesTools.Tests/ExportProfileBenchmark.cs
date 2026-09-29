using System.Diagnostics;
using System.IO.Compression;
using System.Reflection;
using System.Xml;
using NumDesTools.ExcelToLua;
using Xunit.Abstractions;

namespace NumDesTools.Tests;

/// 导表各阶段耗时剖析，改读取层前后对比用。依赖本机真实大表。
[Trait("Category", "LocalData")]
[Collection(nameof(ExcelReaderGlobalState))]
public sealed class ExportProfileBenchmark(ITestOutputHelper output)
{
    [Theory]
    [InlineData("Item")]
    [InlineData("Type")]
    [InlineData("Icon")]
    [InlineData("Drop")]
    public void ProfileExportStages(string table)
    {
        var path = $@"C:\M1Work\Public\Excels\Tables\{table}.xlsx";
        if (!File.Exists(path))
            return;

        var sw = Stopwatch.StartNew();
        ExcelReader.UseFastReader = false;
        ExcelReader.Read(path, 1, 1, singleSheetMode: true, isLog: false);
        var tNpoi = sw.ElapsedMilliseconds;

        sw.Restart();
        ExcelReader.UseFastReader = true;
        var data = ExcelReader.Read(path, 1, 1, singleSheetMode: true, isLog: false).First();
        var tFast = sw.ElapsedMilliseconds;

        sw.Restart();
        var lua = LuaCodeGenerator.ToLuaTable(data, $"Tables.{table}", null!, false);
        var tGen = sw.ElapsedMilliseconds;

        sw.Restart();
        typeof(ExcelExporter)
            .GetMethod("ValidateLua", BindingFlags.NonPublic | BindingFlags.Static)!
            .Invoke(null, [$"Tables.{table}", lua, null]);
        var tValidate = sw.ElapsedMilliseconds;

        // 下限参照：只解压 + 只让 XmlReader 走一遍 sheet1，不做任何取值
        sw.Restart();
        using (var zip = ZipFile.OpenRead(path))
        using (var s = zip.GetEntry("xl/worksheets/sheet1.xml")!.Open())
        {
            var buf = new byte[1 << 16];
            while (s.Read(buf, 0, buf.Length) > 0) { }
        }
        var tInflate = sw.ElapsedMilliseconds;

        sw.Restart();
        using (var zip = ZipFile.OpenRead(path))
        using (var s = zip.GetEntry("xl/worksheets/sheet1.xml")!.Open())
        using (var x = XmlReader.Create(s))
            while (x.Read()) { }
        var tXmlScan = sw.ElapsedMilliseconds;

        output.WriteLine(
            $"{table}: rows={data.rows.Count} npoi={tNpoi}ms fast={tFast}ms (inflate={tInflate}ms xmlScan={tXmlScan}ms) gen={tGen}ms luaParse={tValidate}ms"
        );
    }
}
