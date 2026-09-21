
using OfficeOpenXml;
using MiniExcelLibs;
using NumDesTools.ConflictResolver;
using Xunit;

namespace NumDesTools.Tests;

public sealed class IconDifferDiag
{
    [Fact]
    public void Diag_TheirsFullRow_ContainsRemarkColumn()
    {
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        var tmp = @"C:\Users\cent\AppData\Local\Temp\icon-replay";
        var diff = ExcelConflictDiffer.Diff(
            Path.Combine(tmp, "ours.xlsx"),
            Path.Combine(tmp, "theirs.xlsx"),
            Path.Combine(tmp, "base.xlsx"));

        var row = diff.Sheets
            .SelectMany(s => s.Rows)
            .First(r => r.RowKey == "136010004");

        Assert.Equal(RowDiffType.OnlyTheirs, row.DiffType);
        Assert.NotNull(row.TheirsFullRow);

        // 事故现场: '#备注' 列的值是否在模型里
        var hasRemark = row.TheirsFullRow!.TryGetValue("#备注", out var remark);
        Console.WriteLine($"hasRemark={hasRemark} value={remark}");

        // 所有列打印
        foreach (var kv in row.TheirsFullRow!)
            Console.WriteLine($"  [{kv.Key}] = {kv.Value}");

        Assert.True(hasRemark && !string.IsNullOrEmpty(remark?.ToString()),
            "#备注 列在 TheirsFullRow 中丢失");
    }
}
