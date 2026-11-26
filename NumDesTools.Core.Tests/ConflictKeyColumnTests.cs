using NumDesTools.ConflictResolver;
using OfficeOpenXml;

namespace NumDesTools.Tests;

public sealed class ConflictKeyColumnTests : IDisposable
{
    private readonly string _root = Path.Combine(
        Path.GetTempPath(),
        "ConflictKeyColumn-" + Guid.NewGuid().ToString("N")
    );

    public ConflictKeyColumnTests()
    {
        Directory.CreateDirectory(_root);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools.Tests");
    }

    [Fact]
    public void GetStructuralConflicts_DoesNotTreatRepeatedCommentAsPrimaryKey()
    {
        var path = Workbook("ours.xlsx", "原值", PublicHelperRows());

        var conflicts = ExcelConflictDiffer.GetStructuralConflicts(path);

        Assert.DoesNotContain(conflicts, conflict => conflict.Contains("Helper"));
    }

    [Fact]
    public void GetStructuralConflicts_StillRejectsDuplicateIdInColumnA()
    {
        var path = Workbook(
            "duplicate-id.xlsx",
            "原值",
            ("1001", "美金购买钻石", "物料A"),
            ("1001", "其他备注", "物料B")
        );

        var conflicts = ExcelConflictDiffer.GetStructuralConflicts(path);

        Assert.Contains(
            conflicts,
            conflict => conflict.Contains("Helper") && conflict.Contains("1001")
        );
    }

    [Fact]
    public void Diff_UsesIdColumnWhenColumnBIsARepeatedComment()
    {
        var basePath = IdColumnAWorkbook("base.xlsx", "旧值", "旧值");
        var ours = IdColumnAWorkbook("ours.xlsx", "旧值", "旧值");
        var theirs = IdColumnAWorkbook("theirs.xlsx", "旧值", "新值");

        var diff = ExcelConflictDiffer.Diff(ours, theirs, basePath, requireManual: true);

        Assert.False(diff.HasUnsafeKeyConflicts);
        var changedRow = diff
            .Sheets.Single()
            .Rows.Single(row => row.DiffType == RowDiffType.Modified);
        Assert.Equal("1002", changedRow.RowKey);
        Assert.Equal("新值", changedRow.Cells.Single().TheirsValue?.ToString());
    }

    [Fact]
    public void Apply_ResolvesPublicWorkbookWhenHelperRemarksRepeat()
    {
        var helperRows = PublicHelperRows();
        var basePath = Workbook("base.xlsx", "原值", helperRows);
        var ours = Workbook("ours.xlsx", "原值", helperRows);
        var theirs = Workbook("theirs.xlsx", "对方修改", helperRows);
        var diff = ExcelConflictDiffer.Diff(
            ours,
            theirs,
            basePath,
            requireManual: true,
            logicalFileName: "RechargeAptoide.xlsx"
        );
        var output = Path.Combine(_root, "resolved.xlsx");

        Assert.False(diff.HasUnsafeKeyConflicts);
        Assert.False(diff.HasUnresolved);
        ConflictApplier.Apply(diff, output, gitAdd: false);

        using var result = new ExcelPackage(new FileInfo(output));
        Assert.Equal("对方修改", result.Workbook.Worksheets["Sheet1"]!.Cells[5, 3].Text);
        Assert.Equal("美金购买钻石", result.Workbook.Worksheets["Helper"]!.Cells[5, 2].Text);
        Assert.Equal("美金购买钻石", result.Workbook.Worksheets["Helper"]!.Cells[6, 2].Text);
    }

    [Fact]
    public void IsSemanticNoOp_DistinguishesRowsByIdWhenRemarksRepeat()
    {
        var basePath = Workbook(
            "base.xlsx",
            "主表不变",
            ("1001", "共享备注", "原始值A"),
            ("1002", "共享备注", "原始值B")
        );
        var source = Workbook(
            "source.xlsx",
            "主表不变",
            ("1001", "共享备注", "source 的变更"),
            ("1002", "共享备注", "原始值B")
        );
        var target = Workbook(
            "target.xlsx",
            "主表不变",
            ("1001", "共享备注", "原始值A"),
            ("1002", "共享备注", "target 的不同变更")
        );

        Assert.False(ExcelConflictDiffer.IsSemanticNoOp(basePath, source, target));
    }

    private string Workbook(
        string fileName,
        string mainValue,
        params (string id, string remark, string materialName)[] helperRows
    )
    {
        var path = Path.Combine(_root, fileName);
        using var package = new ExcelPackage();
        var main = package.Workbook.Worksheets.Add("Sheet1");
        main.Cells[2, 1].Value = "#注";
        main.Cells[2, 2].Value = "id";
        main.Cells[2, 3].Value = "name";
        main.Cells[3, 2].Value = "int";
        main.Cells[3, 3].Value = "string";
        main.Cells[4, 2].Value = "编号";
        main.Cells[4, 3].Value = "名称";
        main.Cells[5, 2].Value = "1001";
        main.Cells[5, 3].Value = mainValue;

        var helper = package.Workbook.Worksheets.Add("Helper");
        helper.Cells[2, 1].Value = "id";
        helper.Cells[2, 2].Value = "#备注";
        helper.Cells[2, 3].Value = "#运营物料表名称";
        helper.Cells[3, 1].Value = "int";
        helper.Cells[3, 2].Value = "string";
        helper.Cells[3, 3].Value = "string";
        helper.Cells[4, 1].Value = "编号";
        helper.Cells[4, 2].Value = "备注";
        helper.Cells[4, 3].Value = "运营物料表名称";
        for (var index = 0; index < helperRows.Length; index++)
        {
            var row = index + 5;
            helper.Cells[row, 1].Value = helperRows[index].id;
            helper.Cells[row, 2].Value = helperRows[index].remark;
            helper.Cells[row, 3].Value = helperRows[index].materialName;
        }

        package.SaveAs(new FileInfo(path));
        return path;
    }

    private string IdColumnAWorkbook(string fileName, string firstValue, string secondValue)
    {
        var path = Path.Combine(_root, fileName);
        using var package = new ExcelPackage();
        var sheet = package.Workbook.Worksheets.Add("Sheet1");
        sheet.Cells[2, 1].Value = "id";
        sheet.Cells[2, 2].Value = "#备注";
        sheet.Cells[2, 3].Value = "name";
        sheet.Cells[3, 1].Value = "int";
        sheet.Cells[3, 2].Value = "string";
        sheet.Cells[3, 3].Value = "string";
        sheet.Cells[4, 1].Value = "编号";
        sheet.Cells[4, 2].Value = "备注";
        sheet.Cells[4, 3].Value = "名称";
        sheet.Cells[5, 1].Value = "1001";
        sheet.Cells[5, 2].Value = "共享备注";
        sheet.Cells[5, 3].Value = firstValue;
        sheet.Cells[6, 1].Value = "1002";
        sheet.Cells[6, 2].Value = "共享备注";
        sheet.Cells[6, 3].Value = secondValue;
        package.SaveAs(new FileInfo(path));
        return path;
    }

    private static (string id, string remark, string materialName)[] PublicHelperRows() =>
        [
            ("1001", "美金购买钻石", "物料A"),
            ("1002", "美金购买钻石", "物料B"),
            ("1003", "体力礼包-330", "物料C"),
            ("1004", "体力礼包-330", "物料D"),
        ];

    public void Dispose()
    {
        if (Directory.Exists(_root))
            Directory.Delete(_root, recursive: true);
    }
}
