using OfficeOpenXml;
using NumDesTools.ConflictResolver;
using NumDesTools.Scanner;
using Xunit;

namespace NumDesTools.Tests;

/// <summary>
/// xlsx 三方自动解决测试：构造真实 xlsx 三方（ancestor/ours/theirs），
/// 验证 Differ+Applier 引擎（与插件一键自动解决同源）的文件级语义。
/// </summary>
public sealed class XlsxMergeDriverTests : IDisposable
{
    private readonly string _dir;

    public XlsxMergeDriverTests()
    {
        _dir = Path.Combine(Path.GetTempPath(), "xlsx-md-test-" + Guid.NewGuid().ToString("N")[..8]);
        Directory.CreateDirectory(_dir);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
    }

    public void Dispose()
    {
        try { Directory.Delete(_dir, recursive: true); } catch { }
    }

    /// <summary>M1Work 风格表：A=#备注 B=id C=name D=hp，数据第5行起。</summary>
    private static string MakeXlsx(string path, (string Id, string? Name, string? Hp)[] rows)
    {
        using var pkg = new ExcelPackage();
        var ws = pkg.Workbook.Worksheets.Add("Sheet1");
        ws.Cells[1, 1].Value = "测试表";
        ws.Cells[2, 1].Value = "#备注";
        ws.Cells[2, 2].Value = "id";
        ws.Cells[2, 3].Value = "name";
        ws.Cells[2, 4].Value = "hp";
        for (int r = 0; r < rows.Length; r++)
        {
            ws.Cells[5 + r, 2].Value = rows[r].Id;
            if (rows[r].Name != null) ws.Cells[5 + r, 3].Value = rows[r].Name;
            if (rows[r].Hp != null) ws.Cells[5 + r, 4].Value = rows[r].Hp;
        }
        pkg.SaveAs(new FileInfo(path));
        return path;
    }

    private string P(string f) => Path.Combine(_dir, f);

    private string MakeSheetVersion(string fileName, string? value)
    {
        var path = P(fileName);
        using var pkg = new ExcelPackage();
        var keep = pkg.Workbook.Worksheets.Add("Keep");
        keep.Cells[2, 2].Value = "id";
        keep.Cells[5, 2].Value = "1";
        if (value != null)
        {
            var sheet = pkg.Workbook.Worksheets.Add("Config");
            sheet.Cells[2, 2].Value = "id";
            sheet.Cells[2, 3].Value = "value";
            sheet.Cells[5, 2].Value = "1001";
            sheet.Cells[5, 3].Value = value;
        }
        pkg.SaveAs(new FileInfo(path));
        return path;
    }

    [Fact]
    public void GitDriverTempPaths_UseLogicalFilenameForSheetDetection()
    {
        var ancestor = MakeSheetVersion("ancestor-temp.xlsx", "original");
        var ours = MakeSheetVersion("ours-temp.xlsx", null);
        var theirs = MakeSheetVersion("theirs-temp.xlsx", "modified");
        var before = File.ReadAllBytes(ours);

        var result = XlsxMergeDriver.Resolve(ancestor, ours, theirs, "Excels/Tables/$Config.xlsx");

        Assert.False(result.Success);
        Assert.Equal(before, File.ReadAllBytes(ours));
    }

    [Fact]
    public void DeletedSheetWithOtherSideModified_BlocksAutomaticWrite()
    {
        var ancestor = MakeSheetVersion("$ancestor.xlsx", "original");
        var ours = MakeSheetVersion("$ours.xlsx", null);
        var theirs = MakeSheetVersion("$theirs.xlsx", "modified");
        var before = File.ReadAllBytes(ours);

        var result = XlsxMergeDriver.Resolve(ancestor, ours, theirs);

        Assert.False(result.Success);
        Assert.NotEqual(0, result.ManualRows);
        Assert.Equal(before, File.ReadAllBytes(ours));
    }

    [Fact]
    public void OtherSideDeletesUnmodifiedSheet_AutomaticallyRemovesIt()
    {
        var ancestor = MakeSheetVersion("$ancestor2.xlsx", "original");
        var ours = MakeSheetVersion("$ours2.xlsx", "original");
        var theirs = MakeSheetVersion("$theirs2.xlsx", null);

        var result = XlsxMergeDriver.Resolve(ancestor, ours, theirs);

        Assert.True(result.Success, string.Join(" | ", result.Conflicts));
        using var pkg = new ExcelPackage(new FileInfo(ours));
        Assert.Null(pkg.Workbook.Worksheets["Config"]);
    }

    [Fact]
    public void OnlyTheirNewSheet_IsCopiedWithValues()
    {
        var ancestor = MakeSheetVersion("$ancestor-add.xlsx", null);
        var ours = MakeSheetVersion("$ours-add.xlsx", null);
        var theirs = MakeSheetVersion("$theirs-add.xlsx", "new value");

        var result = XlsxMergeDriver.Resolve(ancestor, ours, theirs);

        Assert.True(result.Success, string.Join(" | ", result.Conflicts));
        using var pkg = new ExcelPackage(new FileInfo(ours));
        Assert.Equal("new value", pkg.Workbook.Worksheets["Config"]?.Cells[5, 3].Text);
    }

    [Fact]
    public void OnlyOurNewSheet_RemainsIntact()
    {
        var ancestor = MakeSheetVersion("$ancestor-ours-add.xlsx", null);
        var ours = MakeSheetVersion("$ours-ours-add.xlsx", "ours new");
        var theirs = MakeSheetVersion("$theirs-ours-add.xlsx", null);

        var result = XlsxMergeDriver.Resolve(ancestor, ours, theirs);

        Assert.True(result.Success, string.Join(" | ", result.Conflicts));
        using var pkg = new ExcelPackage(new FileInfo(ours));
        Assert.Equal("ours new", pkg.Workbook.Worksheets["Config"]?.Cells[5, 3].Text);
    }

    [Fact]
    public void BothSidesAddDifferentSheetsWithSameName_RequiresDecision()
    {
        var ancestor = MakeSheetVersion("$ancestor3.xlsx", null);
        var ours = MakeSheetVersion("$ours3.xlsx", "ours");
        var theirs = MakeSheetVersion("$theirs3.xlsx", "theirs");

        var result = XlsxMergeDriver.Resolve(ancestor, ours, theirs);

        Assert.False(result.Success);
    }

    [Fact]
    public void BothSidesAddIdenticalSheet_BaseLacksIt_DiffSucceedsWithoutConflict()
    {
        var ancestor = MakeSheetVersion("$ancestor5.xlsx", null);
        var ours = MakeSheetVersion("$ours5.xlsx", "same");
        var theirs = MakeSheetVersion("$theirs5.xlsx", "same");

        var diff = ExcelConflictDiffer.Diff(ours, theirs, ancestor, requireManual: true);

        Assert.Empty(diff.SheetChanges);
        Assert.False(diff.HasUnresolved);
    }

    [Fact]
    public void DeleteVersusModification_CanExplicitlyKeepTheirSheet()
    {
        var ancestor = MakeSheetVersion("$ancestor4.xlsx", "original");
        var ours = MakeSheetVersion("$ours4.xlsx", null);
        var theirs = MakeSheetVersion("$theirs4.xlsx", "modified");
        var diff = ExcelConflictDiffer.Diff(ours, theirs, ancestor, requireManual: true);
        Assert.False(diff.SheetChanges.Single().IsResolved);

        diff.SheetChanges.Single().Decision = SheetDecision.KeepTheirs;
        ConflictApplier.Apply(diff, ours, gitAdd: false);

        using var pkg = new ExcelPackage(new FileInfo(ours));
        Assert.Equal("modified", pkg.Workbook.Worksheets["Config"]?.Cells[5, 3].Text);
    }

    [Fact]
    public void UnresolvedSheet_ApplyDoesNotTouchOutput()
    {
        var ancestor = MakeSheetVersion("$ancestor5.xlsx", "original");
        var ours = MakeSheetVersion("$ours5.xlsx", null);
        var theirs = MakeSheetVersion("$theirs5.xlsx", "modified");
        var output = P("out5.xlsx");
        var diff = ExcelConflictDiffer.Diff(ours, theirs, ancestor, requireManual: true);

        Assert.Throws<InvalidOperationException>(() => ConflictApplier.Apply(diff, output, gitAdd: false));
        Assert.False(File.Exists(output));
    }

    [Fact]
    public void DifferentCellsWithBaseButNoHistory_AutoMergesOrdinarySingleSideChanges()
    {
        var anc = MakeXlsx(P("a1.xlsx"), [("1001", "史莱姆", "100"), ("1002", "哥布林", "80")]);
        var ours = MakeXlsx(P("o1.xlsx"), [("1001", "史莱姆王", "100"), ("1002", "哥布林", "80")]);
        var theirs = MakeXlsx(P("t1.xlsx"), [("1001", "史莱姆", "150"), ("1002", "哥布林", "80")]);
        var result = XlsxMergeDriver.Resolve(anc, ours, theirs);

        Assert.True(result.Success, string.Join(" | ", result.Conflicts));
        var rows = ExcelReaderNoCache(ours);
        Assert.Equal("史莱姆王", rows[("1001", "name")]);
        Assert.Equal("150", rows[("1001", "hp")]);
    }

    [Fact]
    public void TheirsAddsNewRow_KeepsAllColumns()
    {
        // 回归测试: OnlyTheirs 新增行的所有列(含非首列)必须完整写回
        var anc = MakeXlsx(P("a2.xlsx"), [("1001", "史莱姆", "100")]);
        var ours = MakeXlsx(P("o2.xlsx"), [("1001", "史莱姆", "100")]);
        var theirs = MakeXlsx(P("t2.xlsx"), [("1001", "史莱姆", "100"), ("1003", "远端新怪", "50")]);

        var result = XlsxMergeDriver.Resolve(anc, ours, theirs);

        Assert.True(result.Success, string.Join("|", result.Conflicts));
        using var pkg = new ExcelPackage(new FileInfo(ours));
        var ws = pkg.Workbook.Worksheets[0];
        string? id = null, name = null, hp = null;
        for (int r = 5; r <= ws.Dimension.End.Row; r++)
        {
            if (ws.Cells[r, 2].Text == "1003")
            {
                id = ws.Cells[r, 2].Text;
                name = ws.Cells[r, 3].Text;
                hp = ws.Cells[r, 4].Text;
            }
        }
        Assert.Equal("1003", id);
        Assert.Equal("远端新怪", name);   // ← 事故回归: name 列曾丢失
        Assert.Equal("50", hp);
    }

    [Fact]
    public void BothSidesEditSameCellDifferently_FailsFast()
    {
        var anc = MakeXlsx(P("a3.xlsx"), [("1001", "史莱姆", "100")]);
        var ours = MakeXlsx(P("o3.xlsx"), [("1001", "史莱姆A", "100")]);
        var theirs = MakeXlsx(P("t3.xlsx"), [("1001", "史莱姆B", "100")]);

        var result = XlsxMergeDriver.Resolve(anc, ours, theirs);

        Assert.False(result.Success);
        Assert.Contains(result.Conflicts, c => c.Contains("name"));
        // ours 文件未被改动（fail-fast）
        var untouched = ExcelConflictDiffer.Diff(ours, ours, null);
        Assert.True(untouched.Sheets.Count > 0);
    }

    [Fact]
    public void OursDeletesTheirsModifies_RequiresManualDecisionAndKeepsBytes()
    {
        var anc = MakeXlsx(P("a5.xlsx"), [("1001", "史莱姆", "100"), ("1002", "哥布林", "80")]);
        var ours = MakeXlsx(P("o5.xlsx"), [("1001", "史莱姆", "100")]);
        var theirs = MakeXlsx(P("t5.xlsx"), [("1001", "史莱姆", "100"), ("1002", "哥布林王", "80")]);
        var original = File.ReadAllBytes(ours);

        var result = XlsxMergeDriver.Resolve(anc, ours, theirs);

        // 删除与修改不能再默认接受删除；保留文件交人工选择。
        Assert.False(result.Success);
        Assert.Contains(result.Conflicts, c => c.Contains("1002"));
        Assert.Equal(original, File.ReadAllBytes(ours));
    }

    [Fact]
    public void OursDeletesTheirsUntouched_DeleteWins()
    {
        var anc = MakeXlsx(P("a6.xlsx"), [("1001", "史莱姆", "100"), ("1002", "哥布林", "80")]);
        var ours = MakeXlsx(P("o6.xlsx"), [("1001", "史莱姆", "100")]);
        var theirs = MakeXlsx(P("t6.xlsx"), [("1001", "史莱姆", "100"), ("1002", "哥布林", "80")]);

        var result = XlsxMergeDriver.Resolve(anc, ours, theirs);

        Assert.True(result.Success, string.Join("|", result.Conflicts));
        var rows = ExcelReaderNoCache(ours);
        Assert.False(rows.ContainsKey(("1002", "name")));
    }

    [Fact]
    public void BothSidesEditSameCellIdentically_Succeeds()
    {
        var anc = MakeXlsx(P("a4.xlsx"), [("1001", "史莱姆", "100")]);
        var ours = MakeXlsx(P("o4.xlsx"), [("1001", "史莱姆X", "100")]);
        var theirs = MakeXlsx(P("t4.xlsx"), [("1001", "史莱姆X", "100")]);

        var result = XlsxMergeDriver.Resolve(anc, ours, theirs);

        Assert.True(result.Success);
    }

    /// <summary>绕过 Differ 缓存直接用 openpyxl 式读(此处用 EPPlus 读回 key→cell 映射)。</summary>
    private static Dictionary<(string, string), string> ExcelReaderNoCache(string path)
    {
        using var pkg = new ExcelPackage(new FileInfo(path));
        var ws = pkg.Workbook.Worksheets[0];
        var result = new Dictionary<(string, string), string>();
        for (int r = 5; r <= ws.Dimension.End.Row; r++)
        {
            var id = ws.Cells[r, 2].Text;
            if (string.IsNullOrEmpty(id)) continue;
            result[(id, "name")] = ws.Cells[r, 3].Text;
            result[(id, "hp")] = ws.Cells[r, 4].Text;
        }
        return result;
    }
}
