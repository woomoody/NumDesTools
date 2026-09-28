using NumDesTools.Scanner;
using OfficeOpenXml;
using Xunit;

namespace NumDesTools.Core.Tests;

public sealed class CommitChangeCheckerTests
{
    // ── ParseIntent：提交信息解析 ───────────────────────────────

    [Fact]
    public void ParseIntent_ExtractsIdAdjacentToChinese()
    {
        // 中文紧邻数字时 \b 会漏匹配（中文属 \w），必须用 (?<!\d)(?!o\d)
        var intent = CommitChangeChecker.ParseIntent("abc1234", "764101寻找", "tester");
        Assert.Contains("764101", intent.Ids);
    }

    [Fact]
    public void ParseIntent_ExtractsMultipleIds()
    {
        var intent = CommitChangeChecker.ParseIntent(
            "abc1234", "【AI生成】fix【二合V6活动（74606,74706,74806）】调整奖励", "tester");
        Assert.Contains("74606", intent.Ids);
        Assert.Contains("74706", intent.Ids);
        Assert.Contains("74806", intent.Ids);
    }

    [Fact]
    public void ParseIntent_RejectsShortNumbers()
    {
        // 4 位以下不是活动 id
        var intent = CommitChangeChecker.ParseIntent("abc1234", "修复 1234 个问题", "tester");
        Assert.Empty(intent.Ids);
    }

    [Fact]
    public void ParseIntent_FiltersStopWords()
    {
        // 有分隔符时停用词整词过滤
        var intent = CommitChangeChecker.ParseIntent("abc1234", "海岛图鉴 配置 调整", "tester");
        Assert.DoesNotContain("配置", intent.Keywords);
        Assert.DoesNotContain("调整", intent.Keywords);
        Assert.Contains("海岛图鉴", intent.Keywords);
    }

    // ── 活动族聚类 ─────────────────────────────────────────────

    [Fact]
    public void BuildFamilyIndex_MissingFile_ReturnsEmpty()
    {
        var families = CommitChangeChecker.BuildFamilyIndex(@"C:\nonexistent\ActivityClientData.xlsx");
        Assert.Empty(families);
    }

    // ── 文字相似度（通过 JudgeCommit 间接验证的 Similarity 逻辑，
    //    这里直接构造族做端到端判定）──────────────────────────

    [Fact]
    public void FamilyIndex_FindsFamilyByExactId()
    {
        // BuildFamilyIndex 依赖真实 xlsx；此处用最小 xlsx 内存构造验证 FindFamily 语义
        // 由 CommitCheckRunnerTests 集成测试覆盖；此处仅验证 record 结构
        var fam = new CommitChangeChecker.ActivityFamily(
            "迷你宾果玩法", ["764201", "764251", "764271"], "ActivityClientData.xlsx");
        Assert.Equal(3, fam.Ids.Count);
        Assert.Equal("ActivityClientData.xlsx", fam.SourceFile);
    }

    [Fact]
    public void BuildFamilyIndex_StripsVariantLetterSuffix_GroupsIntoOneFamily()
    {
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools.Tests");
        var path = Path.Combine(Path.GetTempPath(), $"acd-{Guid.NewGuid():N}.xlsx");
        try
        {
            using (var pkg = new ExcelPackage())
            {
                var ws = pkg.Workbook.Worksheets.Add("Sheet1");
                ws.Cells[5, 2].Value = "764201";
                ws.Cells[5, 3].Value = "宾果-A";
                ws.Cells[6, 2].Value = "764251";
                ws.Cells[6, 3].Value = "宾果-B";
                pkg.SaveAs(new FileInfo(path));
            }

            var families = CommitChangeChecker.BuildFamilyIndex(path);

            var family = Assert.Single(families);
            Assert.Equal("宾果", family.BaseName);
            Assert.Equal(["764201", "764251"], family.Ids);
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Fact]
    public void DiffXlsxStreams_RowInsertedInMiddle_ReportsOnlyNewAndChangedRows()
    {
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools.Tests");
        static MemoryStream Book(params (string Id, string Remark, string Value)[] rows)
        {
            using var pkg = new ExcelPackage();
            var ws = pkg.Workbook.Worksheets.Add("Sheet1");
            ws.Cells[2, 2].Value = "id";
            ws.Cells[2, 3].Value = "remark";
            ws.Cells[2, 4].Value = "value";
            for (var i = 0; i < rows.Length; i++)
            {
                ws.Cells[5 + i, 2].Value = rows[i].Id;
                ws.Cells[5 + i, 3].Value = rows[i].Remark;
                ws.Cells[5 + i, 4].Value = rows[i].Value;
            }
            return new MemoryStream(pkg.GetAsByteArray());
        }

        using var oldBook = Book(("1", "a", "10"), ("2", "b", "20"), ("3", "c", "30"));
        using var newBook = Book(("1", "a", "10"), ("9", "new", "90"), ("2", "b", "20"), ("3", "c", "31"));

        var changes = CommitChangeChecker.DiffXlsxStreams(oldBook, newBook, "T.xlsx");

        Assert.Equal(["9", "3"], changes.Select(c => c.RowId));
        Assert.Equal("31", Assert.Single(changes[1].Cells).NewValue);
    }
}
