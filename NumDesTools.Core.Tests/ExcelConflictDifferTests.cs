using NumDesTools.ConflictResolver;
using OfficeOpenXml;

namespace NumDesTools.Tests;

/// <summary>
/// 通过公共接口 ExcelConflictDiffer.Diff 测试 Diff 行为。
/// 测试不关心内部用 EPPlus 还是 MiniExcel 读取——只验证输出正确性。
/// </summary>
public class ExcelConflictDifferTests : IDisposable
{
    static ExcelConflictDifferTests()
    {
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools.Tests");
    }

    private readonly List<string> _tmpFiles = [];

    // ── helpers ──────────────────────────────────────────────────────────────

    /// 创建标准 4-header config xlsx：row2=列名, row3=类型, row4=标签, row5+=数据
    private string MakeXlsx(params (string id, string name, string? extra)[] rows)
    {
        var path = Path.GetTempFileName() + ".xlsx";
        _tmpFiles.Add(path);

        using var pkg = new ExcelPackage();
        var ws = pkg.Workbook.Worksheets.Add("Sheet1");

        ws.Cells[2, 1].Value = "#注";
        ws.Cells[2, 2].Value = "id";
        ws.Cells[2, 3].Value = "name";
        ws.Cells[2, 4].Value = "extra";

        ws.Cells[3, 2].Value = "int";
        ws.Cells[3, 3].Value = "string";
        ws.Cells[3, 4].Value = "string";

        ws.Cells[4, 2].Value = "编号";
        ws.Cells[4, 3].Value = "名称";
        ws.Cells[4, 4].Value = "备注";

        int r = 5;
        foreach (var (id, name, extra) in rows)
        {
            ws.Cells[r, 2].Value = id;
            ws.Cells[r, 3].Value = name;
            if (extra != null)
                ws.Cells[r, 4].Value = extra;
            r++;
        }

        pkg.SaveAs(new FileInfo(path));
        return path;
    }

    private string MakeXlsx(params (string id, string name)[] rows) =>
        MakeXlsx(rows.Select(r => (r.id, r.name, (string?)null)).ToArray());

    // ── Tracer bullet ─────────────────────────────────────────────────────────

    [Fact]
    public void Diff_IdenticalFiles_NoConflicts()
    {
        var ours = MakeXlsx(("1001", "活动A"), ("1002", "活动B"));
        var theirs = MakeXlsx(("1001", "活动A"), ("1002", "活动B"));

        var diff = ExcelConflictDiffer.Diff(ours, theirs);

        Assert.Equal(0, diff.TotalConflictRows);
    }

    [Fact]
    public void Diff_WhenOtherFileCannotReadSelectedSheet_ThrowsWithFileAndSheetContext()
    {
        var ours = MakeXlsx(("1001", "A"));
        var theirs = MakeXlsx(("1001", "B"));
        using (var package = new ExcelPackage(new FileInfo(theirs)))
        {
            package.Workbook.Worksheets["Sheet1"].Name = "OtherSheet";
            package.Save();
        }

        var aggregate = Assert.Throws<AggregateException>(() => ExcelConflictDiffer.Diff(ours, theirs));
        var exception = Assert.IsType<InvalidDataException>(Assert.Single(aggregate.Flatten().InnerExceptions));

        Assert.Contains(theirs, exception.Message);
        Assert.Contains("Sheet1", exception.Message);
        Assert.IsType<InvalidOperationException>(exception.InnerException);
    }

    [Fact]
    public void Diff_DuplicateKeys_AreReportedAsUnsafe()
    {
        var ours = MakeXlsx(("1001", "A"), ("1001", "A重复"));
        var theirs = MakeXlsx(("1001", "A"));

        var diff = ExcelConflictDiffer.Diff(ours, theirs);
        var sheet = diff.Sheets.Single();

        Assert.True(sheet.HasUnsafeKeyConflicts);
        Assert.Contains("1001", sheet.DuplicateKeys);
    }



    [Fact]
    public void Diff_ModifiedCell_DetectsChange()
    {
        var ours = MakeXlsx(("1001", "旧名称"));
        var theirs = MakeXlsx(("1001", "新名称"));

        var diff = ExcelConflictDiffer.Diff(ours, theirs);
        var sheet = diff.Sheets.Single();
        var row = sheet.Rows.Single(r => r.DiffType == RowDiffType.Modified);

        Assert.Equal("1001", row.RowKey);
        Assert.Single(row.Cells);
        Assert.Equal("name", row.Cells[0].ColName);
        Assert.Equal("旧名称", row.Cells[0].OursValue?.ToString());
        Assert.Equal("新名称", row.Cells[0].TheirsValue?.ToString());
    }

    [Fact]
    public void Diff_UnchangedRows_AreMarkedSame()
    {
        var ours = MakeXlsx(("1001", "活动A"), ("1002", "活动B"));
        var theirs = MakeXlsx(("1001", "活动A"), ("1002", "活动B_改"));

        var diff = ExcelConflictDiffer.Diff(ours, theirs);
        var sheet = diff.Sheets.Single();

        Assert.Contains(sheet.Rows, r => r.RowKey == "1001" && r.DiffType == RowDiffType.Same);
        Assert.Contains(sheet.Rows, r => r.RowKey == "1002" && r.DiffType == RowDiffType.Modified);
    }

    // ── OnlyOurs / OnlyTheirs ─────────────────────────────────────────────────

    [Fact]
    public void Diff_OnlyOursRow_DetectsAddedByOurs()
    {
        var ours = MakeXlsx(("1001", "A"), ("9999", "仅我有"));
        var theirs = MakeXlsx(("1001", "A"));

        var diff = ExcelConflictDiffer.Diff(ours, theirs);
        var sheet = diff.Sheets.Single();
        var row = sheet.Rows.Single(r => r.DiffType == RowDiffType.OnlyOurs);

        Assert.Equal("9999", row.RowKey);
    }

    [Fact]
    public void Diff_OnlyTheirsRow_DetectsAddedByTheirs()
    {
        var ours = MakeXlsx(("1001", "A"));
        var theirs = MakeXlsx(("1001", "A"), ("8888", "仅对方有"));

        var diff = ExcelConflictDiffer.Diff(ours, theirs);
        var sheet = diff.Sheets.Single();
        var row = sheet.Rows.Single(r => r.DiffType == RowDiffType.OnlyTheirs);

        Assert.Equal("8888", row.RowKey);
    }

    // ── 三方预选 ──────────────────────────────────────────────────────────────

    [Theory]
    [InlineData("A 改了", "原值", ConflictChoice.Ours)]
    [InlineData("原值", "B 改了", ConflictChoice.Theirs)]
    public void Diff_WithBase_OrdinaryOneSidedChange_AutoSelectsChangedSide(
        string oursValue, string theirsValue, ConflictChoice expected)
    {
        var basePath = MakeXlsx(("1001", "原值"));
        var ours = MakeXlsx(("1001", oursValue));
        var theirs = MakeXlsx(("1001", theirsValue));

        var diff = ExcelConflictDiffer.Diff(ours, theirs, basePath, requireManual: true);
        var cell = diff.Sheets.Single().Rows.Single(r => r.DiffType == RowDiffType.Modified).Cells.Single();

        Assert.True(cell.IsExplicit);
        Assert.False(cell.IsRevertSuspect);
        Assert.Equal(expected, cell.Choice);
        Assert.False(diff.HasUnresolved);
    }

    [Fact]
    public void Diff_WithBase_OrdinaryOneSidedChange_AutoSelectsInBatchMode()
    {
        var basePath = MakeXlsx(("1001", "原值"));
        var ours = MakeXlsx(("1001", "A 改了"));
        var theirs = MakeXlsx(("1001", "原值"));

        var diff = ExcelConflictDiffer.Diff(ours, theirs, basePath, requireManual: false);
        Assert.True(diff.Sheets.Single().Rows.Single(r => r.DiffType == RowDiffType.Modified).Cells.Single().IsExplicit);
        Assert.False(diff.HasUnresolved);
    }

    [Fact]
    public void Diff_ItemBuildConsumeData_WithoutHistory_IsOrdinarySingleSideChange()
    {
        var basePath = MakeXlsx(("7641014775", "[2,10]"));
        var ours = MakeXlsx(("7641014775", "[2,20]"));
        var theirs = MakeXlsx(("7641014775", "[2,10]"));
        foreach (var path in new[] { basePath, ours, theirs })
        {
            using var pkg = new ExcelPackage(new FileInfo(path));
            pkg.Workbook.Worksheets["Sheet1"].Cells[2, 3].Value = "consumeData";
            pkg.Save();
        }

        var diff = ExcelConflictDiffer.Diff(ours, theirs, basePath,
            logicalFileName: "ItemBuild.xlsx");
        var cell = diff.Sheets.Single().Rows.Single(r => r.DiffType == RowDiffType.Modified).Cells.Single();

        Assert.Equal(ConflictChoice.Ours, cell.Choice);
        Assert.False(cell.IsRevertSuspect);
        Assert.True(cell.IsExplicit);
        Assert.False(diff.HasUnresolved);
    }

    [Fact]
    public void Diff_TheirsReturnedToBaseDuringBranch_RequiresExplicitChoice()
    {
        var basePath = MakeXlsx(("7641014775", "[2,10]"));
        var ours = MakeXlsx(("7641014775", "[2,20]"));
        var theirs = MakeXlsx(("7641014775", "[2,10]"));
        var probes = new List<(string sheet, string row, string col, string value)>();

        var diff = ExcelConflictDiffer.Diff(ours, theirs, basePath,
            theirsHistoryProbe: (sheet, row, col, value) =>
            {
                probes.Add((sheet, row, col, value));
                return true;
            });
        var cell = diff.Sheets.Single().Rows.Single(r => r.DiffType == RowDiffType.Modified).Cells.Single();

        Assert.Equal(("Sheet1", "7641014775", "name", "[2,10]"), Assert.Single(probes));
        Assert.True(cell.IsRevertSuspect);
        Assert.False(cell.IsExplicit);
        Assert.Equal(ConflictChoice.Ours, cell.Choice);
        Assert.True(diff.HasUnresolved);
    }

    [Fact]
    public void Diff_OurReturnToBase_DoesNotProbeOurHistory()
    {
        var basePath = MakeXlsx(("1001", "原值"));
        var ours = MakeXlsx(("1001", "原值"));
        var theirs = MakeXlsx(("1001", "他方修改"));
        var called = false;
        var diff = ExcelConflictDiffer.Diff(ours, theirs, basePath,
            theirsHistoryProbe: (_, _, _, _) => { called = true; return true; });
        var cell = diff.Sheets.Single().Rows.Single(r => r.DiffType == RowDiffType.Modified).Cells.Single();
        Assert.False(called);
        Assert.True(cell.IsExplicit);
        Assert.False(cell.IsRevertSuspect);
        Assert.Equal(ConflictChoice.Theirs, cell.Choice);
    }

    [Fact]
    public void Diff_WithBase_BothChangedNotPreselected()
    {
        // base = "原值"，ours = "A 改了"，theirs = "B 也改了" → 不预选（人工选）
        var basePath = MakeXlsx(("1001", "原值"));
        var ours = MakeXlsx(("1001", "A 改了"));
        var theirs = MakeXlsx(("1001", "B 也改了"));

        var diff = ExcelConflictDiffer.Diff(ours, theirs, basePath);
        var sheet = diff.Sheets.Single();
        var row = sheet.Rows.Single(r => r.DiffType == RowDiffType.Modified);
        var cell = row.Cells.Single();

        Assert.False(cell.IsExplicit, "双方都改了不应自动预选");
    }

    // ── RowOrigin 三方推断 ────────────────────────────────────────────────────

    [Fact]
    public void Diff_WithBase_OnlyOursNotInBase_IsAddedByOurs()
    {
        var basePath = MakeXlsx(("1001", "A"));
        var ours = MakeXlsx(("1001", "A"), ("2000", "A新增"));
        var theirs = MakeXlsx(("1001", "A"));

        var diff = ExcelConflictDiffer.Diff(ours, theirs, basePath);
        var row = diff.Sheets.Single().Rows.Single(r => r.RowKey == "2000");

        Assert.Equal(RowOrigin.AddedByOurs, row.Origin);
        Assert.Equal(ConflictChoice.Ours, row.RowChoice); // 默认保留
    }

    [Fact]
    public void Diff_WithBase_OnlyOursInBase_IsDeletedByTheirs()
    {
        var basePath = MakeXlsx(("1001", "A"), ("3000", "B 删了"));
        var ours = MakeXlsx(("1001", "A"), ("3000", "B 删了"));
        var theirs = MakeXlsx(("1001", "A")); // B 被 theirs 删了

        var diff = ExcelConflictDiffer.Diff(ours, theirs, basePath);
        var row = diff.Sheets.Single().Rows.Single(r => r.RowKey == "3000");

        Assert.Equal(RowOrigin.DeletedByTheirs, row.Origin);
        Assert.Equal(ConflictChoice.Theirs, row.RowChoice); // 默认接受删除
    }

    // ── type/label 行合并 ────────────────────────────────────────────────────

    [Fact]
    public void Diff_TheirsNewColumn_TypeRowContainsTheirsType()
    {
        // OURS 没有 extra 列，THEIRS 有 extra 列（string 类型）
        var ours = MakeXlsx(("1001", "A")); // 只有 id + name
        var theirs = MakeXlsx(("1001", "A", "extra值")); // 多了 extra 列

        var diff = ExcelConflictDiffer.Diff(ours, theirs);
        var sheet = diff.Sheets.Single();

        // TypeRow 应包含 THEIRS 新列的类型，以便 Apply 阶段 EnsureNewColsMeta 能填入
        Assert.True(
            sheet.TypeRow.ContainsKey("extra"),
            "THEIRS 新增列的 type 应在 TypeRow 中"
        );
        Assert.Equal("string", sheet.TypeRow["extra"]);
    }

    public void Dispose()
    {
        foreach (var f in _tmpFiles)
            try { File.Delete(f); } catch { }
    }
}
