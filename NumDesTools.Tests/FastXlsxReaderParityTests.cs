using System.Diagnostics;
using System.Reflection;
using System.Text;
using NumDesTools.ExcelToLua;
using Xunit.Abstractions;

namespace NumDesTools.Tests;

/// 导表读取切到流式解析的准入门槛：对真实全量表，新旧两套读取器产出的 SheetData
/// （所有 sheet 的字段定义 + 每个单元格值）必须完全一致。任何一格不同都不能切。
[Trait("Category", "LocalData")]
[Collection(nameof(ExcelReaderGlobalState))]
public sealed class FastXlsxReaderParityTests(ITestOutputHelper output)
{
    private const string ExcelsRoot = @"C:\M1Work\Public\Excels";

    [Fact]
    public void AllExportableExcels_FastReaderMatchesNpoi()
    {
        if (!Directory.Exists(ExcelsRoot))
            return;

        var files = FullExportScanner.ScanAllExcels(ExcelsRoot);
        var mismatches = new List<string>();
        var fallbacks = new List<string>();
        var fast = 0;
        long npoiMs = 0,
            fastMs = 0;
        var sw = new Stopwatch();

        foreach (var file in files)
        {
            // 两种调用形态都要对齐：多 sheet 模式（isAll）和单表模式
            foreach (var single in new[] { false, true })
            {
                string? expected = null,
                    actual = null,
                    expectedError = null,
                    actualError = null;

                ExcelReader.UseFastReader = false;
                sw.Restart();
                try
                {
                    expected = Dump(ExcelReader.Read(file, 1, 1, single, isLog: false));
                }
                catch (Exception e)
                {
                    expectedError = e.GetType().Name + ": " + e.Message;
                }
                npoiMs += sw.ElapsedMilliseconds;

                // 直接调流式路径，不经过回退，确保比的真是新读取器的输出
                sw.Restart();
                try
                {
                    actual = Dump(
                        (List<SheetData>)ReadFast.Invoke(null, [file, 1, 1, single, false, false])!
                    );
                    fast++;
                }
                catch (TargetInvocationException e)
                    when (e.InnerException is FastXlsxUnsupportedException u)
                {
                    fallbacks.Add($"{Path.GetFileName(file)}: {u.Message}");
                    actual = expected;
                    actualError = expectedError;
                }
                catch (TargetInvocationException e)
                {
                    var inner = e.InnerException!;
                    actualError = inner.GetType().Name + ": " + inner.Message;
                    fast++;
                }
                fastMs += sw.ElapsedMilliseconds;

                if (expectedError != actualError)
                    mismatches.Add(
                        $"{file} single={single} 异常不同: npoi=[{expectedError}] fast=[{actualError}]"
                    );
                else if (expected != actual)
                    mismatches.Add(
                        $"{file} single={single} 首个差异: {FirstDiff(expected!, actual!)}"
                    );
            }
        }
        ExcelReader.UseFastReader = true;

        output.WriteLine(
            $"files={files.Count} fastReads={fast} fallback={fallbacks.Count} npoi={npoiMs}ms fast={fastMs}ms"
        );
        foreach (var f in fallbacks.Distinct().Take(20))
            output.WriteLine("fallback " + f);
        foreach (var m in mismatches.Take(30))
            output.WriteLine(m);
        Assert.Empty(mismatches);
    }

    private static readonly MethodInfo ReadFast = typeof(ExcelReader).GetMethod(
        "ReadFast",
        BindingFlags.NonPublic | BindingFlags.Static
    )!;

    private static string Dump(List<SheetData> sheets)
    {
        var sb = new StringBuilder();
        foreach (var s in sheets)
        {
            sb.Append("#S|")
                .Append(s.name)
                .Append('|')
                .Append(s.desc)
                .Append('|')
                .Append(s.hadDefaultValue)
                .Append('\n');
            foreach (var f in s.fields)
                sb.Append("#F|")
                    .Append(f.col)
                    .Append('|')
                    .Append(f.type)
                    .Append('|')
                    .Append(f.name)
                    .Append('|')
                    .Append(f.desc)
                    .Append('|')
                    .Append(f.activeDefaultValue)
                    .Append('|')
                    .Append(f.defaultValue)
                    .Append('\n');
            foreach (var r in s.rows)
            {
                foreach (var c in r.cells)
                    sb.Append(c.row)
                        .Append(',')
                        .Append(c.col)
                        .Append('=')
                        .Append(c.value)
                        .Append('\u0001');
                sb.Append('\n');
            }
        }
        return sb.ToString();
    }

    private static string FirstDiff(string a, string b)
    {
        var i = 0;
        while (i < a.Length && i < b.Length && a[i] == b[i])
            i++;
        string Around(string s) =>
            s.Substring(Math.Max(0, i - 60), Math.Min(120, s.Length - Math.Max(0, i - 60)));
        return $"@{i} npoi=[{Around(a)}] fast=[{Around(b)}]";
    }
}

[CollectionDefinition(nameof(ExcelReaderGlobalState), DisableParallelization = true)]
public sealed class ExcelReaderGlobalState;
