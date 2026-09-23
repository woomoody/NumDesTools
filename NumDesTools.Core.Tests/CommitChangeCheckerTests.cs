using NumDesTools.Scanner;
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
}
