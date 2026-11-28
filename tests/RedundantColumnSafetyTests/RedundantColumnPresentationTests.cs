using System.Reflection;
using System.Runtime.CompilerServices;
using NumDesTools;
using OfficeOpenXml;
using Xunit;

public class RedundantColumnPresentationTests
{
    [Theory]
    [InlineData("mixed")]
    [InlineData("failed")]
    [InlineData("unchanged")]
    public void ActualResultHandlerDisplaysBatchOutcomesWithoutWindows(string scenario)
    {
        var dir = Path.Combine(Environment.GetEnvironmentVariable("TMPDIR")!, "redundant-present-" + Guid.NewGuid().ToString("N"), "Excels");
        Directory.CreateDirectory(dir);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        string Make(string name, string kind)
        {
            var path = Path.Combine(dir, name + ".xlsx");
            using var p = new ExcelPackage();
            var ws = p.Workbook.Worksheets.Add("Data");
            ws.Cells[2, 1].Value = "#";
            ws.Cells[2, 2].Value = "id";
            if (kind == "good") ws.Column(2).Hidden = true;
            if (kind == "unsafe") { ws.Cells[2, 3].Value = " "; ws.Cells[5, 3].Value = "payload"; }
            p.SaveAs(new FileInfo(path));
            return path;
        }
        var root = scenario == "failed" ? Make("unsafe", "unsafe") : Make("clean", "clean");
        string? good = null, unsafePath = null;
        if (scenario == "mixed") { good = Make("good", "good"); unsafePath = Make("unsafe", "unsafe"); }
        var result = PubMetToExcelFunc.CheckColFromExcelMulti(root, false);
        var instance = (NumDesAddIn)RuntimeHelpers.GetUninitializedObject(typeof(NumDesAddIn));
        var messages = new List<(string text, string title)>();
        var shown = new List<(string, string, int, string)>();
        var status = new List<string>();
        var flags = BindingFlags.Instance | BindingFlags.NonPublic;
        typeof(NumDesAddIn).GetProperty("RedundantColumnMessageOverride", flags)!.SetValue(instance, (Action<string, string>)((text, title) => messages.Add((text, title))));
        typeof(NumDesAddIn).GetProperty("RedundantColumnChangesOverride", flags)!.SetValue(instance, (Action<List<(string, string, int, string)>>)(rows => shown.AddRange(rows)));
        typeof(NumDesAddIn).GetProperty("RedundantColumnStatusOverride", flags)!.SetValue(instance, (Action<string>)(text => status.Add(text)));
        typeof(NumDesAddIn).GetMethod("ShowRedundantColumnResults", flags)!.Invoke(instance, new object[] { result });
        var text = Assert.Single(status);
        if (scenario == "mixed")
        {
            var msg = Assert.Single(messages);
            Assert.Contains(unsafePath!, msg.text);
            Assert.Contains("Data", msg.text);
            Assert.Contains("C2", msg.text);
            Assert.Equal("清理冗余列失败", msg.title);
            Assert.Contains(shown, row => row.Item1 == good && row.Item4 == "B");
            Assert.DoesNotContain(shown, row => row.Item1 == unsafePath);
            Assert.Contains("失败 1", text);
            Assert.Contains("未变 1", text);
        }
        else if (scenario == "failed")
        {
            Assert.Single(messages);
            Assert.Empty(shown);
            Assert.Contains("失败", text);
            Assert.DoesNotContain("完成", text);
        }
        else
        {
            Assert.Single(messages);
            Assert.Empty(shown);
            Assert.Contains("没有需要处理", text);
        }
    }
}
