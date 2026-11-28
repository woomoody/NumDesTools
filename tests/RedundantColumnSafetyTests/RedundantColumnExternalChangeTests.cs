using System.Diagnostics;
using System.Reflection;
using NumDesTools;
using OfficeOpenXml;
using Xunit;

public class RedundantColumnExternalChangeTests
{
    [Fact]
    public void OtherProcessChangesOpenWorkbookBeforeVersionCheckAndBatchRefusesOverwrite()
    {
        var baseDir = Path.Combine(Environment.GetEnvironmentVariable("TMPDIR")!, "redundant-external-" + Guid.NewGuid().ToString("N"));
        var dir = Path.Combine(baseDir, "Excels");
        Directory.CreateDirectory(dir);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        string Make(string path, string marker, bool hidden)
        {
            using var p = new ExcelPackage();
            var ws = p.Workbook.Worksheets.Add("Data");
            ws.Cells[2, 1].Value = "#";
            ws.Cells[2, 2].Value = "id";
            ws.Cells[3, 2].Value = marker;
            ws.Column(2).Hidden = hidden;
            p.SaveAs(new FileInfo(path));
            return path;
        }
        var target = Make(Path.Combine(dir, "target.xlsx"), "old", true);
        var replacement = Make(Path.Combine(baseDir, "replacement.xlsx"), "external", true);
        var replacementBytes = File.ReadAllBytes(replacement);
        var cleanup = typeof(PubMetToExcelFunc).Assembly.GetType("NumDesTools.RedundantColumnCleanup")!;
        var field = cleanup.GetField("AfterOpenForTest", BindingFlags.Static | BindingFlags.NonPublic)!;
        int invoked = 0;
        field.SetValue(null, (Action<string>)(file =>
        {
            if (file != target) return;
            var start = new ProcessStartInfo("cmd.exe") { UseShellExecute = false, CreateNoWindow = true, RedirectStandardOutput = true, RedirectStandardError = true };
            start.ArgumentList.Add("/d");
            start.ArgumentList.Add("/c");
            start.ArgumentList.Add("copy");
            start.ArgumentList.Add("/y");
            start.ArgumentList.Add(replacement);
            start.ArgumentList.Add(target);
            using var process = Process.Start(start)!;
            Assert.True(process.WaitForExit(10000));
            Assert.Equal(0, process.ExitCode);
            invoked++;
        }));
        try
        {
            var result = PubMetToExcelFunc.CheckColFromExcelMulti(target, false);
            Assert.True(invoked == 1, string.Join(" | ", result.Failures.Select(f => f.Reason)));
            Assert.Empty(result.Changes);
            Assert.Equal(0, result.UnchangedFiles);
            var failure = Assert.Single(result.Failures);
            Assert.Equal(target, failure.File);
            Assert.Contains("版本校验失败", failure.Reason);
            Assert.Equal(replacementBytes, File.ReadAllBytes(target));
            using var saved = new ExcelPackage(new FileInfo(target));
            Assert.Equal("external", saved.Workbook.Worksheets["Data"].Cells[3, 2].Value);
            Assert.True(saved.Workbook.Worksheets["Data"].Column(2).Hidden);
        }
        finally { field.SetValue(null, null); }
    }
}
