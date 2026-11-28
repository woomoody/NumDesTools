using System.Reflection;
using Newtonsoft.Json;
using OfficeOpenXml;
using NumDesTools.Scanner;
using Xunit;

namespace NumDesTools.Tests;

public sealed class ActivityWriterDispatchTests : IDisposable
{
    private readonly string _root = Path.Combine(Path.GetTempPath(), nameof(ActivityWriterDispatchTests), Guid.NewGuid().ToString("N"));
    public ActivityWriterDispatchTests() => Directory.CreateDirectory(_root);

    private static async Task<int> Dispatch(string path, Func<bool, bool> authorize)
    {
        var program = typeof(GitUserAuth).Assembly.GetType("NumDesTools.Scanner.Program")!;
        var method = program.GetMethod("Dispatch", BindingFlags.NonPublic | BindingFlags.Static)!;
        return await (Task<int>)method.Invoke(null, [new[] { "--write-activity", path, "--non-interactive" }, false, authorize])!;
    }

    [Theory]
    [InlineData("missing")]
    [InlineData("null")]
    [InlineData("operation")]
    public async Task FailureAtActualDispatch_ReturnsNonzero(string kind)
    {
        var path = Path.Combine(_root, "plan.json");
        if (kind == "null") File.WriteAllText(path, "null");
        if (kind == "operation")
            File.WriteAllText(path, JsonConvert.SerializeObject(new WritePlan
            {
                Operations = [new() { ExcelFile = Path.Combine(_root, "absent.xlsx"), RefId = "1", NewId = "2" }],
            }));
        var authorized = 0;
        var result = await Dispatch(path, interactive => { Assert.False(interactive); authorized++; return true; });
        Assert.Equal(1, authorized);
        Assert.NotEqual(0, result);
        Assert.False(File.Exists(Path.Combine(_root, "absent.xlsx")));
    }

    [Fact]
    public async Task PartialSuccessAndAuthorization_UseSameDispatchAndPersistOnlyAAndC()
    {
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        var book = Path.Combine(_root, "fixture.xlsx");
        using (var package = new ExcelPackage())
        {
            var sheet = package.Workbook.Worksheets.Add("first");
            sheet.Cells[1, 1].Value = "#";
            sheet.Cells[2, 2].Value = "id";
            sheet.Cells[2, 3].Value = "value";
            sheet.Cells[5, 2].Value = "seed";
            sheet.Cells[5, 3].Value = "initial";
            package.SaveAs(new FileInfo(book));
        }
        WriteOperation Op(string from, string id) => new()
        {
            ExcelFile = book, RefId = from, NewId = id,
            Overrides = new() { ["id"] = id, ["value"] = id },
        };
        var bad = Op("A", "B");
        bad.Overrides["unknown"] = "reject";
        var plan = Path.Combine(_root, "plan.json");
        var final = Op("A", "C");
        final.Overrides.Remove("value"); // prove C copied A, not the seed row
        File.WriteAllText(plan, JsonConvert.SerializeObject(new WritePlan { Operations = [Op("seed", "A"), bad, final] }));
        var original = File.ReadAllBytes(book);
        Assert.Equal(3, await Dispatch(plan, _ => false));
        Assert.Equal(original, File.ReadAllBytes(book));
        Assert.Equal(1, await Dispatch(plan, _ => true));
        using var disk = new ExcelPackage(new FileInfo(book));
        var ws = disk.Workbook.Worksheets[0];
        Assert.Equal(7, ws.Dimension.End.Row);
        Assert.Equal(new[] { "seed", "A", "C" }, Enumerable.Range(5, 3).Select(r => Assert.IsType<string>(ws.Cells[r, 2].Value)));
        Assert.Equal("A", Assert.IsType<string>(ws.Cells[6, 3].Value));
        Assert.Equal("A", Assert.IsType<string>(ws.Cells[7, 3].Value));
    }

    [Fact]
    public async Task MalformedAndLockedPlan_FailWithoutTargetChanges()
    {
        var path = Path.Combine(_root, "plan.json");
        File.WriteAllText(path, "{invalid");
        var original = File.ReadAllBytes(path);
        Assert.Equal(1, await Dispatch(path, _ => true));
        Assert.Equal(original, File.ReadAllBytes(path));
        using (new FileStream(path, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
            Assert.Equal(1, await Dispatch(path, _ => true));
        Assert.Equal(original, File.ReadAllBytes(path));
    }

    [Fact]
    public async Task SuccessfulWriteThenExistingIdSkip_ReturnsZeroAndSkipDoesNotModifyWorkbook()
    {
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        var path = Path.Combine(_root, "fixture.xlsx");
        using (var p = new ExcelPackage())
        {
            var ws = p.Workbook.Worksheets.Add("first");
            ws.Cells[1, 1].Value = "#";
            ws.Cells[2, 2].Value = "id";
            ws.Cells[5, 2].Value = "seed";
            p.SaveAs(new FileInfo(path));
        }
        var plan = Path.Combine(_root, "plan.json");
        File.WriteAllText(plan, JsonConvert.SerializeObject(new WritePlan
        {
            Operations = [new() { ExcelFile = path, RefId = "seed", NewId = "new", Overrides = new() { ["id"] = "new" } }],
        }));
        Assert.Equal(0, await Dispatch(plan, _ => true));
        using (var persisted = new ExcelPackage(new FileInfo(path)))
            Assert.Equal("new", Assert.IsType<string>(persisted.Workbook.Worksheets[0].Cells[6, 2].Value));
        var before = File.ReadAllBytes(path);
        File.WriteAllText(plan, JsonConvert.SerializeObject(new WritePlan
        {
            Operations = [new() { ExcelFile = path, RefId = "nonexistent", NewId = "new" }],
        }));
        Assert.Equal(0, await Dispatch(plan, _ => true));
        Assert.Equal(before, File.ReadAllBytes(path));
    }

    public void Dispose() => Directory.Delete(_root, true);
}
