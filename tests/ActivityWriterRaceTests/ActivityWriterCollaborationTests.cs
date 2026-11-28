using System.Diagnostics;
using System.Reflection;
using Newtonsoft.Json;
using NumDesTools.Scanner;
using OfficeOpenXml;
using Xunit;

namespace NumDesTools.Tests;

// Serializes TestBoundary and Console.Out with the other real-dispatch fixtures.
[Collection("ActivityWriterRace")]
public sealed class ActivityWriterCollaborationTests : IDisposable
{
    private readonly string _root = Path.Combine(Path.GetTempPath(), "activity-collaboration-" + Guid.NewGuid().ToString("N"));
    private readonly string _book;
    private readonly string _plan;

    public ActivityWriterCollaborationTests()
    {
        Directory.CreateDirectory(_root);
        _book = Path.Combine(_root, "book.xlsx");
        _plan = Path.Combine(_root, "plan.json");
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        using var package = new ExcelPackage();
        var sheet = package.Workbook.Worksheets.Add("table");
        sheet.Cells[1, 1].Value = "#";
        sheet.Cells[2, 2].Value = "id";
        sheet.Cells[2, 3].Value = "value";
        sheet.Cells[5, 2].Value = "seed";
        sheet.Cells[5, 3].Value = "original";
        package.SaveAs(new FileInfo(_book));
    }

    [Theory]
    [InlineData(FileShare.None)]
    [InlineData(FileShare.Read)]
    public async Task Dispatch_WriterHandle_ReturnsFailureAndPreservesBytes(FileShare sharing)
    {
        Plan(Op("seed", "new"));
        var before = File.ReadAllBytes(_book);
        (int exit, string log) result;
        using (new FileStream(_book, FileMode.Open, FileAccess.ReadWrite, sharing))
            result = await Dispatch();
        Assert.Equal(1, result.exit);
        Assert.Contains("[FAIL]", result.log);
        Assert.DoesNotContain("[OK]", result.log);
        Assert.Contains("成功 0，失败 1", result.log);
        if (sharing == FileShare.Read)
        {
            Assert.Contains("事务文件", result.log);
            Assert.Contains("Win32", result.log);
        }
        Assert.Equal(before, File.ReadAllBytes(_book));
        using (var disk = new ExcelPackage(new FileInfo(_book)))
        {
            Assert.Equal("original", disk.Workbook.Worksheets[0].Cells[5, 3].Value);
            Assert.Equal(5, disk.Workbook.Worksheets[0].Dimension.End.Row);
        }
        var (retry, retryLog) = await Dispatch();
        Assert.Equal(0, retry); Assert.Contains("[OK]", retryLog);
        using var committed = new ExcelPackage(new FileInfo(_book));
        Assert.Equal("new", committed.Workbook.Worksheets[0].Cells[6, 2].Value);
    }

    [Fact]
    public async Task Dispatch_OtherProcessNormallySavesAfterRead_RejectsAndPreservesSavedBytes()
    {
        Plan(Op("seed", "new"));
        byte[]? external = null;
        int saves = 0;
        ActivityWriter.TestBoundary = (point, path) =>
        {
            if (point != "AfterPackageOpen") return;
            var info = new ProcessStartInfo("dotnet")
            {
                UseShellExecute = false, CreateNoWindow = true, WorkingDirectory = _root,
                RedirectStandardOutput = true, RedirectStandardError = true,
            };
            info.ArgumentList.Add(typeof(ActivityWriterCollaborationTests).Assembly.Location);
            info.ArgumentList.Add("save-external");
            info.ArgumentList.Add(path);
            using var child = Process.Start(info)!;
            Assert.True(child.WaitForExit(20000), "external EPPlus save timed out");
            var diagnostic = child.StandardOutput.ReadToEnd() + child.StandardError.ReadToEnd();
            Assert.True(child.ExitCode == 0, diagnostic);
            Assert.Contains("EXTERNAL_SAVE_OK", diagnostic);
            external = File.ReadAllBytes(path);
            saves++;
        };
        var (exit, log) = await Dispatch();
        Assert.Equal(1, saves);
        Assert.Equal(1, exit);
        Assert.Contains("[FAIL]", log);
        Assert.Contains("文件在写入期间发生变化", log);
        Assert.Contains("成功 0，失败 1", log);
        Assert.NotNull(external);
        Assert.Equal(external, File.ReadAllBytes(_book));
        using var disk = new ExcelPackage(new FileInfo(_book));
        Assert.Equal("saved-by-other-process", disk.Workbook.Worksheets[0].Cells[5, 3].Value);
        Assert.Equal(5, disk.Workbook.Worksheets[0].Dimension.End.Row);
    }

    [Fact]
    public async Task Dispatch_WriteThenDuplicateSkip_ReturnsZeroAndLeavesCommittedBytes()
    {
        Plan(Op("seed", "one"));
        var original = File.ReadAllBytes(_book);
        var (exit, log) = await Dispatch();
        Assert.Equal(0, exit);
        Assert.Contains("[OK]", log);
        Assert.Contains("成功 1，失败 0", log);
        var committed = File.ReadAllBytes(_book);
        Assert.False(original.SequenceEqual(committed));
        using (var disk = new ExcelPackage(new FileInfo(_book)))
        {
            Assert.Equal("one", disk.Workbook.Worksheets[0].Cells[6, 2].Value);
            Assert.Equal("original", disk.Workbook.Worksheets[0].Cells[6, 3].Value);
        }
        Plan(Op("absent", "one"));
        (exit, log) = await Dispatch();
        Assert.Equal(0, exit);
        Assert.Contains("[SKIP]", log);
        Assert.Contains("成功 1，失败 0", log);
        Assert.Equal(committed, File.ReadAllBytes(_book));
    }

    [Fact]
    public async Task Dispatch_SuccessFailureThenSkip_ReturnsOneAndRetainsOnlyFirstCommit()
    {
        var bad = Op("one", "two");
        bad.Overrides["missing"] = "error";
        Plan(Op("seed", "one"), bad, Op("absent", "one"));
        byte[]? afterFirst = null;
        var opens = 0;
        ActivityWriter.TestBoundary = (point, path) =>
        {
            if (point == "AfterPackageOpen" && ++opens == 2)
                afterFirst = File.ReadAllBytes(path);
        };
        var (exit, log) = await Dispatch();
        Assert.Equal(1, exit);
        Assert.Contains("[OK]", log);
        Assert.Contains("[FAIL]", log);
        Assert.Contains("[SKIP]", log);
        Assert.Contains("成功 2，失败 1", log);
        Assert.NotNull(afterFirst);
        Assert.Equal(afterFirst, File.ReadAllBytes(_book));
        using var disk = new ExcelPackage(new FileInfo(_book));
        var sheet = disk.Workbook.Worksheets[0];
        Assert.Equal(6, sheet.Dimension.End.Row);
        Assert.Equal("seed", sheet.Cells[5, 2].Value);
        Assert.Equal("one", sheet.Cells[6, 2].Value);
        Assert.Equal("original", sheet.Cells[6, 3].Value);
    }

    private WriteOperation Op(string from, string id) => new()
    {
        ExcelFile = _book, RefId = from, NewId = id,
        Overrides = new() { ["id"] = id },
    };

    private void Plan(params WriteOperation[] operations) =>
        File.WriteAllText(_plan, JsonConvert.SerializeObject(new WritePlan { Operations = [.. operations] }));

    private async Task<(int exit, string log)> Dispatch()
    {
        var program = typeof(GitUserAuth).Assembly.GetType("NumDesTools.Scanner.Program")!;
        var method = program.GetMethod("Dispatch", BindingFlags.NonPublic | BindingFlags.Static)!;
        var old = Console.Out;
        using var output = new StringWriter();
        try
        {
            Console.SetOut(output);
            var exit = await (Task<int>)method.Invoke(null, [new[] { "--write-activity", _plan, "--non-interactive" }, false, (Func<bool, bool>)(_ => true)])!;
            return (exit, output.ToString());
        }
        finally { Console.SetOut(old); }
    }

    public void Dispose()
    {
        ActivityWriter.TestBoundary = null;
        Directory.Delete(_root, true);
    }
}
