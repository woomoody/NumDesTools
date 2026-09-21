
using MiniExcelLibs;
using Xunit;

namespace NumDesTools.Tests;

public sealed class IconMiniExcelDiag
{

    [Fact]
    public void Diag_MiniExcelReadsTheirs()
    {
        var theirs = @"C:\Users\cent\AppData\Local\Temp\icon-replay\theirs.xlsx";
        Assert.True(File.Exists(theirs));
        var rows = MiniExcel.Query(theirs, sheetName: "Sheet1", useHeaderRow: false)
            .Cast<IDictionary<string, object>>().ToList();
        // 找 136010004 行
        foreach (var row in rows)
        {
            if (row.TryGetValue("B", out var b) && b?.ToString() == "136010004")
            {
                row.TryGetValue("C", out var c);
                row.TryGetValue("D", out var d);
                Console.WriteLine($"B={b} C={c} D={d}");
                Assert.False(string.IsNullOrEmpty(c?.ToString()), "C(name) 被 MiniExcel 读丢了!");
                return;
            }
        }
        Assert.Fail("136010004 行没读到");
    }
}
