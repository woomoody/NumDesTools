using System.Drawing;
using System.Reflection;
using NumDesTools.AutoInsert;
using OfficeOpenXml;
using Xunit;

[assembly: CollectionBehavior(DisableTestParallelization = true)]

public class CopyDataSafetyTests
{
    static Dictionary<string, List<Tuple<object[,]>>> Groups(string name, params object[][,] values) =>
        new() { [name] = values.Select(v => Tuple.Create(v)).ToList() };
    static object[,] Pair(string a, string b) => new object[,] { { a }, { b } };
    static void Field(string name, object value) => typeof(ExcelDataAutoInsertMultiNew)
        .GetField(name, BindingFlags.NonPublic | BindingFlags.Static)!.SetValue(null, value);

    static (string dir, string path, string name) Prepare(bool secondGroup, string[] existing, string rule, bool formal = false)
    {
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        string dir = Path.Combine(Environment.GetEnvironmentVariable("TMPDIR")!, "auto-new-" + Guid.NewGuid());
        if (formal) dir = Path.Combine(dir, "Public", "Excels", "Tables");
        Directory.CreateDirectory(dir);
        string name = "Sample.xlsx", path = Path.Combine(dir, name);
        using (var p = new ExcelPackage())
        {
            var s = p.Workbook.Worksheets.Add("Sheet1");
            s.Cells[1, 1].Value = "说明";
            s.Cells[2, 2].Value = "id"; s.Cells[2, 3].Value = "value";
            s.Cells[3, 2].Value = "int"; s.Cells[3, 3].Value = "string";
            s.Cells[4, 2].Value = "编号"; s.Cells[4, 3].Value = "描述";
            int row = 5;
            foreach (var key in new[] { "100", "101", "102", "103" }.Concat(existing))
            { s.Cells[row, 2].Value = key; s.Cells[row++, 3].Value = "content-" + key; }
            p.SaveAs(new FileInfo(path));
        }
        Field("_excelPath", dir);
        Field("_modelId", Groups(name, secondGroup ? new[] { Pair("100", "101"), Pair("102", "103") } : new[] { Pair("100", "101") }));
        Field("_modelIdNew", Groups(name, secondGroup ? new[] { Pair("200", "201"), Pair("202", "203") } : new[] { Pair("200", "201") }));
        object[,] fix = { { "id" }, { rule } };
        Field("_fixKey", Groups(name, secondGroup ? new[] { fix, fix } : new[] { fix }));
        Field("_specialReplaceValue", Groups(name, secondGroup ? new[] { Pair("", ""), Pair("", "") } : new[] { Pair("", "") }));
        Field("_commentValue", new Dictionary<string, List<Tuple<object[,]>>>());
        Field("_replaceValues", "x-(?!)"); Field("_addValue", 1); Field("_cellColor", Color.Yellow);
        return (dir, path, name);
    }

    [Fact]
    public void InvalidRuleMustFailAndPreserveOriginalBytes()
    {
        var f = Prepare(false, Array.Empty<string>(), "1001");
        byte[] before = File.ReadAllBytes(f.path);
        List<(string, string, string)>? errors = null;
        var error = Record.Exception(() => errors = ExcelDataAutoInsertMultiNew.CopyData(f.name));
        Assert.Equal(before, File.ReadAllBytes(f.path));
        Assert.Null(error); // A bad rule should return a diagnostic, not throw or publish.
        Assert.Contains(errors!, e => e.Item2.Contains("字段方法写错"));
    }

    [Fact]
    public void LaterMissingOldGroupMustFailAndPreserveOriginalBytes()
    {
        var f = Prepare(true, new[] { "200", "201" }, "1#2");
        byte[] before = File.ReadAllBytes(f.path);
        var errors = ExcelDataAutoInsertMultiNew.CopyData(f.name);
        Assert.Equal(before, File.ReadAllBytes(f.path));
        Assert.Contains(errors, e => e.Item2.Contains("实际模板"));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void CompleteOrAbsentOldRangeCopiesAndPersists(bool oldPresent)
    {
        var f = Prepare(false, oldPresent ? new[] { "200", "201" } : Array.Empty<string>(), "1#2");
        var errors = ExcelDataAutoInsertMultiNew.CopyData(f.name);
        Assert.DoesNotContain(errors, e => e.Item2 != "");
        using var p = new ExcelPackage(new FileInfo(f.path));
        var s = p.Workbook.Worksheets["Sheet1"];
        var rows = Enumerable.Range(5, s.Dimension.End.Row - 4)
            .Select(r => (Key: s.Cells[r, 2].Value?.ToString(), Value: s.Cells[r, 3].Value?.ToString())).ToList();
        Assert.Contains(("110", "content-100"), rows);
        Assert.Contains(("111", "content-101"), rows);
        Assert.DoesNotContain(rows, r => r.Key is "200" or "201");
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AllOldGroupsAbsentOrCompleteRemainSupported(bool present)
    {
        var f = Prepare(true, present ? new[] { "200", "201", "202", "203" } : Array.Empty<string>(), "1#2");
        var errors = ExcelDataAutoInsertMultiNew.CopyData(f.name);
        Assert.DoesNotContain(errors, e => e.Item2 != "");
        using var p = new ExcelPackage(new FileInfo(f.path));
        var s = p.Workbook.Worksheets["Sheet1"];
        var rows = Enumerable.Range(5, s.Dimension.End.Row - 4)
            .Select(r => (Key: s.Cells[r, 2].Value?.ToString(), Value: s.Cells[r, 3].Value?.ToString())).ToList();
        Assert.Contains(("110", "content-100"), rows);
        Assert.Contains(("111", "content-101"), rows);
        Assert.Contains(("112", "content-102"), rows);
        Assert.Contains(("113", "content-103"), rows);
        Assert.DoesNotContain(rows, r => r.Key is "200" or "201" or "202" or "203");
    }

    [Fact]
    public void FormulaEligiblePathWithoutFormulasStillWrites()
    {
        var f = Prepare(false, Array.Empty<string>(), "1#2", formal: true);
        Assert.True(NumDesTools.PubMetToExcel.ShouldCheckFormula(f.path, "Sheet1"));
        var errors = ExcelDataAutoInsertMultiNew.CopyData(f.name);
        Assert.DoesNotContain(errors, e => e.Item2 != "");
        using var p = new ExcelPackage(new FileInfo(f.path));
        var s = p.Workbook.Worksheets["Sheet1"];
        var keys = Enumerable.Range(5, s.Dimension.End.Row - 4).Select(r => s.Cells[r, 2].Value?.ToString());
        Assert.Contains("110", keys);
        Assert.Contains("111", keys);
    }

    [Fact]
    public void MissingSourceEndpointReportsFailureWithoutBreakingCaller()
    {
        var f = Prepare(false, Array.Empty<string>(), "1#2");
        Field("_modelId", Groups(f.name, new object[,] { { null! }, { "101" } }));
        var before = File.ReadAllBytes(f.path);
        List<(string, string, string)>? errors = null;
        var thrown = Record.Exception(() => errors = ExcelDataAutoInsertMultiNew.CopyData(f.name));
        Assert.Equal(before, File.ReadAllBytes(f.path));
        Assert.Null(thrown);
        Assert.Contains(errors!, e => e.Item2.Contains("初始模板"));
    }

    [Fact]
    public void UnknownRuleFieldMustFailWithoutSaving()
    {
        var f = Prepare(false, Array.Empty<string>(), "1#2");
        Field("_fixKey", Groups(f.name, new object[,] { { "id", "missingField" }, { "1#2", "***x" } }));
        var before = File.ReadAllBytes(f.path);
        var errors = ExcelDataAutoInsertMultiNew.CopyData(f.name);
        Assert.Equal(before, File.ReadAllBytes(f.path));
        Assert.Contains(errors, e => e.Item2.Contains("missingField"));
    }

    [Fact]
    public void MalformedRuleOnBlankSourceMustNotBeSilentlyAccepted()
    {
        var f = Prepare(false, Array.Empty<string>(), "1#2");
        using (var p = new ExcelPackage(new FileInfo(f.path)))
        {
            p.Workbook.Worksheets["Sheet1"].Cells[5, 3].Value = null;
            p.Workbook.Worksheets["Sheet1"].Cells[6, 3].Value = null;
            p.Save();
        }
        Field("_fixKey", Groups(f.name, new object[,] { { "id", "value" }, { "1#2", "bogus" } }));
        var before = File.ReadAllBytes(f.path);
        var errors = ExcelDataAutoInsertMultiNew.CopyData(f.name);
        Assert.Equal(before, File.ReadAllBytes(f.path));
        Assert.Contains(errors, e => e.Item2.Contains("value"));
    }

    [Fact]
    public void InvalidRegexRuleReturnsLocationAndPreservesFile()
    {
        var f = Prepare(false, Array.Empty<string>(), "1#2");
        Field("_replaceValues", "x-([");
        var before = File.ReadAllBytes(f.path);
        List<(string, string, string)>? errors = null;
        var thrown = Record.Exception(() => errors = ExcelDataAutoInsertMultiNew.CopyData(f.name));
        Assert.Equal(before, File.ReadAllBytes(f.path));
        Assert.Null(thrown);
        Assert.Contains(errors!, e => e.Item2.Contains("value") && e.Item2.Contains("100"));
    }

    [Fact]
    public void MalformedRuleReturnsLocationAndPreservesFile()
    {
        var f = Prepare(false, Array.Empty<string>(), "bogus");
        var before = File.ReadAllBytes(f.path);
        List<(string, string, string)>? errors = null;
        var thrown = Record.Exception(() => errors = ExcelDataAutoInsertMultiNew.CopyData(f.name));
        Assert.Equal(before, File.ReadAllBytes(f.path));
        Assert.Null(thrown);
        Assert.Contains(errors!, e => e.Item2.Contains("100") && e.Item2.Contains("id"));
    }

    [Fact]
    public void InvalidLaterGroupPreservesAllEarlierChangesOnDisk()
    {
        var f = Prepare(true, new[] { "200", "201", "202", "203" }, "1#2");
        Field("_fixKey", Groups(f.name, new object[,] { { "id" }, { "1#2" } }, new object[,] { { "id" }, { "1001" } }));
        var before = File.ReadAllBytes(f.path);
        var errors = ExcelDataAutoInsertMultiNew.CopyData(f.name);
        Assert.Equal(before, File.ReadAllBytes(f.path));
        Assert.Contains(errors, e => e.Item2.Contains("字段方法写错"));
    }

    [Fact]
    public void PreviousFileCommitSurvivesNextFileFailure()
    {
        var first = Prepare(false, Array.Empty<string>(), "1#2");
        var success = ExcelDataAutoInsertMultiNew.CopyData(first.name);
        Assert.DoesNotContain(success, e => e.Item2 != "");
        var committed = File.ReadAllBytes(first.path);
        var second = Prepare(false, Array.Empty<string>(), "1001");
        var errors = ExcelDataAutoInsertMultiNew.CopyData(second.name);
        Assert.Contains(errors, e => e.Item2.Contains("字段方法写错"));
        Assert.Equal(committed, File.ReadAllBytes(first.path));
        using var p = new ExcelPackage(new FileInfo(first.path));
        var s = p.Workbook.Worksheets["Sheet1"];
        Assert.Equal("110", s.Cells[7, 2].Value?.ToString());
        Assert.Equal("content-100", s.Cells[7, 3].Value?.ToString());
    }

    [Fact]
    public void DuplicateSourceEndpointCannotChooseAnArbitraryTemplateRow()
    {
        var f = Prepare(false, new[] { "100" }, "1#2");
        var before = File.ReadAllBytes(f.path);
        var errors = ExcelDataAutoInsertMultiNew.CopyData(f.name);
        Assert.Equal(before, File.ReadAllBytes(f.path));
        Assert.Contains(errors, e => e.Item2.Contains("重复"));
    }

    [Fact]
    public void OldEndpointInHeaderMustNotDeleteHeaders()
    {
        var f = Prepare(false, Array.Empty<string>(), "1#2");
        Field("_modelIdNew", Groups(f.name, Pair("id", "100")));
        var before = File.ReadAllBytes(f.path);
        var errors = ExcelDataAutoInsertMultiNew.CopyData(f.name);
        Assert.Equal(before, File.ReadAllBytes(f.path));
        Assert.Contains(errors, e => !string.IsNullOrEmpty(e.Item2));
    }

    [Fact]
    public void DuplicateInteriorOldKeyRefusesToDeleteAndPreservesBytes()
    {
        var f = Prepare(false, new[] { "200", "205", "201", "205" }, "1#2");
        var before = File.ReadAllBytes(f.path);
        var errors = ExcelDataAutoInsertMultiNew.CopyData(f.name);
        Assert.Equal(before, File.ReadAllBytes(f.path));
        Assert.Contains(errors, e => e.Item2.Contains("重复"));
    }

    [Fact]
    public void DuplicateOldEndpointRefusesToDeleteAndPreservesBytes()
    {
        var f = Prepare(false, new[] { "200", "201", "200" }, "1#2");
        var before = File.ReadAllBytes(f.path);
        var errors = ExcelDataAutoInsertMultiNew.CopyData(f.name);
        Assert.Equal(before, File.ReadAllBytes(f.path));
        Assert.Contains(errors, e => e.Item2.Contains("重复"));
    }

    [Fact]
    public void ExistingGeneratedKeyWithAbsentOldEndpointsMustNotAppendDuplicate()
    {
        var f = Prepare(false, new[] { "110" }, "1#2");
        var before = File.ReadAllBytes(f.path);
        var errors = ExcelDataAutoInsertMultiNew.CopyData(f.name);
        Assert.Equal(before, File.ReadAllBytes(f.path));
        Assert.Contains(errors, e => e.Item2.Contains("重复"));
    }

    [Fact]
    public void RoundedPersistedIdMustNotCollideWithExistingKey()
    {
        var f = Prepare(false, new[] { "9007199254740992" }, "***9007199254740993");
        Field("_modelId", Groups(f.name, Pair("100", "100")));
        Field("_modelIdNew", Groups(f.name, Pair("200", "200")));
        var before = File.ReadAllBytes(f.path);
        var errors = ExcelDataAutoInsertMultiNew.CopyData(f.name);
        Assert.Equal(before, File.ReadAllBytes(f.path));
        Assert.Contains(errors, e => e.Item2.Contains("重复"));
    }

    [Fact]
    public void DuplicateGeneratedKeysMustNotBePublished()
    {
        var f = Prepare(false, Array.Empty<string>(), "***999");
        var before = File.ReadAllBytes(f.path);
        var errors = ExcelDataAutoInsertMultiNew.CopyData(f.name);
        Assert.Equal(before, File.ReadAllBytes(f.path));
        Assert.Contains(errors, e => e.Item2.Contains("重复"));
    }

    [Fact]
    public void SameTemplateCanRunTwiceWhenOldRangeMatchesGeneratedIds()
    {
        var f = Prepare(false, Array.Empty<string>(), "1#2");
        Field("_modelIdNew", Groups(f.name, Pair("110", "111")));
        Assert.DoesNotContain(ExcelDataAutoInsertMultiNew.CopyData(f.name), e => e.Item2 != "");
        Assert.DoesNotContain(ExcelDataAutoInsertMultiNew.CopyData(f.name), e => e.Item2 != "");
        using var p = new ExcelPackage(new FileInfo(f.path));
        var s = p.Workbook.Worksheets["Sheet1"];
        var rows = Enumerable.Range(5, s.Dimension.End.Row - 4)
            .Select(r => (Key: s.Cells[r, 2].Value?.ToString(), Value: s.Cells[r, 3].Value?.ToString())).ToList();
        (string? Key, string? Value)[] expected = { ("100", "content-100"), ("101", "content-101"), ("110", "content-100"), ("111", "content-101"), ("102", "content-102"), ("103", "content-103") };
        Assert.Equal(expected, rows);
    }

    [Fact]
    public void ExclusiveLockReturnsFileErrorAndNextFileStillCommits()
    {
        var first = Prepare(false, Array.Empty<string>(), "1#2");
        Assert.DoesNotContain(ExcelDataAutoInsertMultiNew.CopyData(first.name), e => e.Item2 != "");
        var firstCommitted = File.ReadAllBytes(first.path);
        var blocked = Prepare(false, Array.Empty<string>(), "1#2");
        var before = File.ReadAllBytes(blocked.path);
        List<(string, string, string)>? errors = null;
        Exception? thrown;
        using (var held = new FileStream(blocked.path, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
            thrown = Record.Exception(() => errors = ExcelDataAutoInsertMultiNew.CopyData(blocked.name));
        Assert.Equal(before, File.ReadAllBytes(blocked.path));
        Assert.Null(thrown);
        Assert.NotNull(errors);
        Assert.Contains(errors!, e => !string.IsNullOrEmpty(e.Item2));
        var next = Prepare(false, Array.Empty<string>(), "1#2");
        var nextErrors = ExcelDataAutoInsertMultiNew.CopyData(next.name);
        Assert.DoesNotContain(nextErrors, e => e.Item2 != "");
        Assert.Equal(firstCommitted, File.ReadAllBytes(first.path));
        using var p = new ExcelPackage(new FileInfo(next.path));
        Assert.Equal("110", p.Workbook.Worksheets["Sheet1"].Cells[7, 2].Value?.ToString());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void LargeFileAtomicSavePreservesCleanupAndNotificationSemantics(bool locked)
    {
        var f = Prepare(false, Array.Empty<string>(), "1#2");
        using (var p = new ExcelPackage(new FileInfo(f.path)))
        {
            var s = p.Workbook.Worksheets["Sheet1"];
            s.ConditionalFormatting.AddExpression(s.Cells["C5:C8"]).Formula = "TRUE";
            var pad = p.Workbook.Worksheets.Add("#pad");
            pad.ConditionalFormatting.AddExpression(pad.Cells["A1:A2"]).Formula = "TRUE";
            for (int row = 1; row <= 140; row++)
                pad.Cells[row, 1].Value = Convert.ToBase64String(System.Security.Cryptography.RandomNumberGenerator.GetBytes(11000));
            p.Save();
        }
        Assert.True(new FileInfo(f.path).Length >= 1_200_000);
        var before = File.ReadAllBytes(f.path);
        var type = typeof(ExcelDataAutoInsertMultiNew).Assembly.GetType("NumDesTools.LargeTableSave")!;
        var batch = (IDisposable)type.GetMethod("BeginBatch", BindingFlags.NonPublic | BindingFlags.Static)!.Invoke(null, new object[] { "test" })!;
        var pending = (Dictionary<string, int>)type.GetField("_batchRemoved", BindingFlags.NonPublic | BindingFlags.Static)!.GetValue(null)!;
        try
        {
            List<(string, string, string)> errors;
            if (locked)
            {
                using var held = new FileStream(f.path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
                errors = ExcelDataAutoInsertMultiNew.CopyData(f.name);
            }
            else errors = ExcelDataAutoInsertMultiNew.CopyData(f.name);
            if (locked)
            {
                Assert.Contains(errors, e => e.Item2.Contains("保存失败"));
                Assert.Empty(pending);
                Assert.Equal(before, File.ReadAllBytes(f.path));
            }
            else
            {
                Assert.DoesNotContain(errors, e => e.Item2 != "");
                Assert.Equal(1, pending[f.name]);
                using var p = new ExcelPackage(new FileInfo(f.path));
                Assert.Empty(p.Workbook.Worksheets["Sheet1"].ConditionalFormatting);
                Assert.Single(p.Workbook.Worksheets["#pad"].ConditionalFormatting);
                Assert.Equal("110", p.Workbook.Worksheets["Sheet1"].Cells[7, 2].Value?.ToString());
            }
        }
        finally
        {
            // Inspect the actual batch ledger, then suppress its modal presenter in this no-UI test.
            pending.Clear();
            batch.Dispose();
        }
    }

    [Fact]
    public void LockedSaveInvokesFriendlyFailurePresenter()
    {
        var f = Prepare(false, Array.Empty<string>(), "1#2");
        var presenter = typeof(ExcelDataAutoInsertMultiNew).GetField("_saveFailurePresenter", BindingFlags.NonPublic | BindingFlags.Static);
        var previous = presenter?.GetValue(null);
        var messages = new List<string>();
        presenter?.SetValue(null, (Action<string, string>)((message, caption) => messages.Add(message)));
        try
        {
            using var held = new FileStream(f.path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
            var errors = ExcelDataAutoInsertMultiNew.CopyData(f.name);
            Assert.Contains(errors, e => e.Item2.Contains("保存失败"));
            Assert.Contains(messages, m => m.Contains("占用"));
        }
        finally
        {
            presenter?.SetValue(null, previous);
        }
    }

    [Fact]
    public void LockedTargetReportsSaveFailureAndPreservesOriginalBytes()
    {
        var f = Prepare(false, Array.Empty<string>(), "1#2");
        var before = File.ReadAllBytes(f.path);
        List<(string, string, string)> errors;
        using (var held = new FileStream(f.path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            errors = ExcelDataAutoInsertMultiNew.CopyData(f.name);
        Assert.Equal(before, File.ReadAllBytes(f.path));
        Assert.Contains(errors, e => e.Item2.Contains("保存失败"));
    }

    [Fact]
    public void OneMissingOldEndpointMustFailAndPreserveOriginalBytes()
    {
        var f = Prepare(false, new[] { "200" }, "1#2");
        var before = File.ReadAllBytes(f.path);
        var errors = ExcelDataAutoInsertMultiNew.CopyData(f.name);
        Assert.Equal(before, File.ReadAllBytes(f.path));
        Assert.Contains(errors, e => e.Item2.Contains("实际模板"));
    }
}
