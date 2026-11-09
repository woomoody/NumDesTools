using System.Diagnostics;
using System.Windows.Documents;
using NumDesTools;
using NumDesTools.UI;
using Xunit.Abstractions;

public sealed class CellHistoryRenderingBenchmarkTests(ITestOutputHelper output)
{
    [Fact]
    public void SmallAppendBenchmark_MatchesFullRebuildText_WithoutWindowOrGit()
    {
        CellHistoryRenderingTests.OnSta(() =>
        {
            var entries = Enumerable.Range(0, 50).Select(CellHistoryRenderingTests.Entry).ToArray();
            var snapshots = Enumerable
                .Range(1, entries.Length)
                .Select(n => entries.Take(n).ToArray())
                .ToArray();
            var oldMs = new List<double>();
            var newMs = new List<double>();
            var oldBytes = new List<long>();
            var newBytes = new List<long>();
            for (var run = 0; run < 6; run++)
            {
                var oldBlocks = 0;
                CellHistoryDocument? old = null;
                var before = GC.GetAllocatedBytesForCurrentThread();
                var sw = Stopwatch.StartNew();
                foreach (var snapshot in snapshots)
                {
                    old = new CellHistoryDocument();
                    old.SetEntries(snapshot);
                    oldBlocks += old.Document.Blocks.Count;
                }
                sw.Stop();
                var oldAllocated = GC.GetAllocatedBytesForCurrentThread() - before;
                var elapsed = sw.Elapsed.TotalMilliseconds;
                before = GC.GetAllocatedBytesForCurrentThread();
                sw.Restart();
                var current = new CellHistoryDocument();
                foreach (var snapshot in snapshots)
                    current.SetEntries(snapshot);
                sw.Stop();
                var newAllocated = GC.GetAllocatedBytesForCurrentThread() - before;
                Assert.Equal(Text(old!.Document), Text(current.Document));
                Assert.Equal(3825, oldBlocks);
                Assert.Equal(150, current.Document.Blocks.Count);
                old.Clear();
                current.Clear();
                if (run == 0)
                    continue;
                oldMs.Add(elapsed);
                newMs.Add(sw.Elapsed.TotalMilliseconds);
                oldBytes.Add(oldAllocated);
                newBytes.Add(newAllocated);
            }
            output.WriteLine(
                System.Text.Json.JsonSerializer.Serialize(
                    new
                    {
                        Scope = "50 cumulative history render updates; headless WPF FlowDocument only; no Git query/window/layout",
                        OldParagraphsCreated = 3825,
                        NewParagraphsCreated = 150,
                        OldMilliseconds = oldMs,
                        NewMilliseconds = newMs,
                        OldAllocatedBytes = oldBytes,
                        NewAllocatedBytes = newBytes,
                    }
                )
            );
        });
    }

    private static string Text(FlowDocument document) =>
        new TextRange(document.ContentStart, document.ContentEnd).Text;
}
