using System.Collections.Concurrent;
using System.Diagnostics;
using NumDesTools.ExcelIndex;
using Xunit.Abstractions;

namespace NumDesTools.Tests;

/// <summary>
/// 快速扫描必须与 MiniExcel 逐格一致：同一文件两边产出的 (sheet, 值, 行, 列) 集合完全相同，
/// 否则全局搜索结果会变。跑遍 M1Work 全部配置表。
/// </summary>
[Trait("Category", "LocalData")]
public sealed class FastIndexScanParityTests(ITestOutputHelper output)
{
    private const string Root = @"C:\M1Work\Public\Excels";

    private static List<(string, string, string, int, int, string)> Run(
        Action<string, ConcurrentBag<(string, string, string, int, int, string)>> scan,
        string file
    )
    {
        var bag = new ConcurrentBag<(string, string, string, int, int, string)>();
        scan(file, bag);
        return bag.OrderBy(x => x.Item2, StringComparer.Ordinal)
            .ThenBy(x => x.Item4)
            .ThenBy(x => x.Item5)
            .ThenBy(x => x.Item3, StringComparer.Ordinal)
            .ToList();
    }

    // 几张结构各异的代表表：大表、带 $ 多 sheet、本地化、共享字符串多的
    [Fact]
    public void SampleFiles_MatchMiniExcel() =>
        Compare(
            new[]
            {
                "Tables/Item.xlsx",
                "Tables/Type.xlsx",
                "Tables/$帮助.xlsx",
                "Localizations/Localizations.xlsx",
                "Tables/Drop.xlsx",
            }
                .Select(r => Path.Combine(Root, r))
                .Where(File.Exists)
                .ToArray()
        );

    // 全量 498 个文件约 10 分钟，单独跑：dotnet test --filter AllConfigFiles_MatchMiniExcel
    [Fact]
    [Trait("Speed", "Slow")]
    public void AllConfigFiles_MatchMiniExcel()
    {
        if (Directory.Exists(Root))
            Compare(new SelfExcelFileCollector(Root).GetAllExcelFilesPath());
    }

    private void Compare(string[] files)
    {
        if (files.Length == 0)
            return;
        var builder = new ExcelIndexBuilder(Root);
        var fast = typeof(ExcelIndexBuilder).GetMethod(
            "ScanFile",
            System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Instance
        )!;

        var mismatches = new ConcurrentBag<string>();
        long fastMs = 0,
            slowMs = 0;
        var cells = 0L;
        Parallel.ForEach(
            files,
            new ParallelOptions { MaxDegreeOfParallelism = 8 },
            f =>
            {
                var sw = Stopwatch.StartNew();
                var a = Run((p, b) => fast.Invoke(builder, [p, b]), f);
                Interlocked.Add(ref fastMs, sw.ElapsedMilliseconds);
                sw.Restart();
                var e = Run(builder.ScanFileMiniExcel, f);
                Interlocked.Add(ref slowMs, sw.ElapsedMilliseconds);
                Interlocked.Add(ref cells, e.Count);
                if (a.SequenceEqual(e))
                    return;
                var i = a.Zip(e).TakeWhile(p => p.First == p.Second).Count();
                mismatches.Add(
                    $"{Path.GetFileName(f)}: fast={a.Count} mini={e.Count} 首个差异 "
                        + $"fast={(i < a.Count ? a[i].ToString() : "<无>")} mini={(i < e.Count ? e[i].ToString() : "<无>")}"
                );
            }
        );
        output.WriteLine(
            $"files={files.Length} cells={cells} fast累计={fastMs}ms miniexcel累计={slowMs}ms"
        );
        foreach (var m in mismatches.Take(30))
            output.WriteLine(m);
        Assert.Empty(mismatches);
    }
}
