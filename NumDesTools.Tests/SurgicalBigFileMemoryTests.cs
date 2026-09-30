using System.Diagnostics;
using NumDesTools.Xlsx;
using OfficeOpenXml;
using Xunit.Abstractions;

namespace NumDesTools.Tests;

/// 22MB Item.xlsx（sheet 解压 245MB）上手术式写回：之前整串拼接在 Excel 进程里 OOM，
/// 流式后峰值内存应远低于 sheet 解压大小，且 EPPlus 读回数据正确。
// 量的是进程级内存，别的测试并行跑会被算进来，所以单独串行
[Trait("Category", "LocalData")]
[Collection(nameof(SurgicalBigFileMemoryTests))]
public sealed class SurgicalBigFileMemoryTests(ITestOutputHelper output)
{
    [Fact]
    public void BigItem_WriteBack_LowMemory_AndCorrect()
    {
        var src = @"C:\Users\cent\.claude\jobs\73f27bde\tmp\Item_big.xlsx";
        if (!File.Exists(src))
            return;
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools.Tests");
        var path = Path.Combine(Path.GetTempPath(), $"item_big_{Guid.NewGuid():N}.xlsx");
        File.Copy(src, path);
        try
        {
            var probe = SheetProbe.Read(path, "Sheet1", [2, 3], 2, 2);
            var writes = new List<CellWrite>
            {
                new(10, 3, "改过的第10行"),
                new(probe.EndRow / 2, 4, "中间"),
            };
            for (var i = 1; i <= 50; i++)
                writes.Add(new CellWrite(probe.EndRow + i, 2, (9_200_000_000L + i).ToString()));

            GC.Collect(2, GCCollectionMode.Forced, true, true);
            var before = Process.GetCurrentProcess().PrivateMemorySize64;
            long peak = before;
            using var cts = new CancellationTokenSource();
            var sampler = Task.Run(async () =>
            {
                while (!cts.IsCancellationRequested)
                {
                    peak = Math.Max(peak, Process.GetCurrentProcess().PrivateMemorySize64);
                    await Task.Delay(20);
                }
            });
            var sw = Stopwatch.StartNew();
            SurgicalXlsxWriter.Write(
                path,
                new Dictionary<string, IReadOnlyList<CellWrite>> { ["Sheet1"] = writes },
                removeConditionalFormats: true
            );
            var ms = sw.ElapsedMilliseconds;
            cts.Cancel();
            sampler.Wait();
            var growthMb = (peak - before) / 1024 / 1024;
            output.WriteLine(
                $"write={ms}ms peakGrowth={growthMb}MB size={new FileInfo(path).Length / 1024}KB"
            );

            using var p = new ExcelPackage(new FileInfo(path));
            var ws = p.Workbook.Worksheets["Sheet1"];
            Assert.Equal("改过的第10行", ws.Cells[10, 3].Text);
            Assert.Equal("中间", ws.Cells[probe.EndRow / 2, 4].Text);
            Assert.Equal((9_200_000_050L).ToString(), ws.Cells[probe.EndRow + 50, 2].Text);
            Assert.Equal(probe.EndRow + 50, ws.Dimension.End.Row);
            Assert.True(growthMb < 600, $"峰值内存增长 {growthMb}MB 过高");
        }
        finally
        {
            File.Delete(path);
        }
    }
}

[CollectionDefinition(nameof(SurgicalBigFileMemoryTests), DisableParallelization = true)]
public sealed class SurgicalBigFileMemoryCollection;
