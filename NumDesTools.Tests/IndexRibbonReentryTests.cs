using System.Collections.Concurrent;
using System.Reflection;
using System.Runtime.CompilerServices;
using NumDesTools.ExcelIndex;
using OfficeOpenXml;
using Excel = Microsoft.Office.Interop.Excel;

namespace NumDesTools.Tests;

[Collection("Index consumer singleton")]
public sealed class IndexRibbonReentryTests
{
    [Theory]
    [InlineData("ExcelSearchAll_Click", "old-value", "switch")]
    [InlineData("ExcelSearchAllMultiThread_Click", "old-value", "switch")]
    [InlineData("ExcelSearchID_Click", "old-value", "switch")]
    [InlineData("ExcelSearchAllSheetName_Click", "Data", "switch")]
    [InlineData("ExcelSearchAll_Click", "old-value", "roundtrip")]
    [InlineData("ExcelSearchAllMultiThread_Click", "old-value", "roundtrip")]
    [InlineData("ExcelSearchID_Click", "old-value", "roundtrip")]
    [InlineData("ExcelSearchAllSheetName_Click", "Data", "roundtrip")]
    [InlineData("ExcelSearchAll_Click", "old-value", "nested")]
    [InlineData("ExcelSearchAllSheetName_Click", "Data", "nested")]
    [InlineData("ExcelSearchAll_Click", "old-value", "same-project")]
    [InlineData("ExcelSearchAll_Click", "old-value", "choose-hit")]
    [InlineData("ExcelSearchAllMultiThread_Click", "missing", "choose-empty")]
    [InlineData("ExcelSearchID_Click", "old-value", "choose-error")]
    [InlineData("ExcelSearchAll_Click", "old-value", "choose-cancel")]
    [InlineData("ExcelSearchAll_Click", "old-value", "normal")]
    [InlineData("ExcelSearchAllSheetName_Click", "missing", "normal-empty")]
    public async Task Ribbon_ReentrantPresentationUsesCurrentSearchGeneration(string handler, string query, string scenario)
    {
        var home = Path.Combine(Path.GetTempPath(), "ribbon-reentry-" + Guid.NewGuid().ToString("N"));
        var rootA = Path.Combine(home, "a", "Excels");
        var rootB = Path.Combine(home, "b", "Excels");
        Directory.CreateDirectory(rootA);
        Directory.CreateDirectory(rootB);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        foreach (var (root, value) in new[] { (rootA, "old-value"), (rootB, "new-value") })
        {
            using var book = new ExcelPackage();
            book.Workbook.Worksheets.Add("Data").Cells[4, 2].Value = value;
            book.SaveAs(new FileInfo(Path.Combine(root, "data.xlsx")));
        }
        var manager = ExcelIndexManager.Instance;
        manager.Stop();
        var oldPathResolver = GetField(manager, "_indexPath");
        var workers = new ConcurrentQueue<Task>();
        var ticket = manager.BeginLifetime();
        SetField(manager, "_indexPath", (Func<string, string>)(root => Path.Combine(home, root == rootA ? "a.gz" : "b.gz")));
        SetField(manager, "_cts", new CancellationTokenSource());
        SetField(manager, "_excelsRoot", rootA);
        var index = new ExcelIndexBuilder(rootA).Build();
        index.BuildSortedKeys();
        SetField(manager, "_index", index);
        var failures = (Dictionary<string, IndexFileFailure>)GetField(manager, "_incrementalFailures")!;
        failures["controlled.xlsx"] = new(true, "IOException", "controlled", DateTime.UnixEpoch);
        manager.WorkerTasksForTest = workers;
        var addIn = (NumDesAddIn)RuntimeHelpers.GetUninitializedObject(typeof(NumDesAddIn));
        GC.SuppressFinalize(addIn);
        typeof(NumDesAddIn).GetField("_indexLifetime", BindingFlags.Instance | BindingFlags.NonPublic)!.SetValue(addIn, ticket);
        var first = Workbook(rootA);
        var current = first;
        var second = Workbook(rootB);
        var app = DispatchProxy.Create<Excel.Application, HostProxy>();
        ((HostProxy)(object)app).Call = (method, _) => method.Name == "get_ActiveWorkbook" ? current : throw new InvalidOperationException(method.Name);
        var previousApp = NumDesAddIn.App;
        var presented = new List<List<(string, string, int, int)>>();
        var reports = new List<string>();
        FileStream? locked = null;
        try
        {
            if (scenario.StartsWith("choose-", StringComparison.Ordinal))
            {
                failures.Clear();
                SetField(manager, "_index", null);
                SetField(manager, "_excelsRoot", null);
                if (scenario == "choose-error")
                    locked = new FileStream(Path.Combine(rootA, "data.xlsx"), FileMode.Open, FileAccess.ReadWrite, FileShare.None);
                IndexSearchPrompt.OverrideForTest = _ =>
                {
                    current = second;
                    typeof(NumDesAddIn).GetMethod("QueueOwnedIndexStart", BindingFlags.Instance | BindingFlags.NonPublic)!.Invoke(addIn, [second]);
                    Assert.True(SpinWait.SpinUntil(() => string.Equals(manager.ExcelsRoot, rootB, StringComparison.OrdinalIgnoreCase) && !workers.IsEmpty, TimeSpan.FromSeconds(10)));
                    return scenario != "choose-cancel";
                };
            }
            if (scenario.StartsWith("normal", StringComparison.Ordinal)) failures.Clear();
            NumDesAddIn.App = app;
            NumDesAddIn.SearchPresentForTest = items => presented.Add(items);
            NumDesAddIn.SearchReportForTest = message =>
            {
                reports.Add(message);
                if (scenario == "nested")
                {
                    failures.Clear();
                    typeof(NumDesAddIn).GetMethod(handler)!.Invoke(addIn, [null]);
                    return;
                }
                if (scenario == "same-project")
                {
                    typeof(NumDesAddIn).GetMethod("QueueOwnedIndexStart", BindingFlags.Instance | BindingFlags.NonPublic)!.Invoke(addIn, [first]);
                    return;
                }
                current = second;
                typeof(NumDesAddIn).GetMethod("QueueOwnedIndexStart", BindingFlags.Instance | BindingFlags.NonPublic)!.Invoke(addIn, [second]);
                Assert.True(SpinWait.SpinUntil(() => string.Equals(manager.ExcelsRoot, rootB, StringComparison.OrdinalIgnoreCase) && !workers.IsEmpty, TimeSpan.FromSeconds(10)));
                if (scenario == "roundtrip")
                {
                    current = first;
                    typeof(NumDesAddIn).GetMethod("QueueOwnedIndexStart", BindingFlags.Instance | BindingFlags.NonPublic)!.Invoke(addIn, [first]);
                    Assert.True(SpinWait.SpinUntil(() => string.Equals(manager.ExcelsRoot, rootA, StringComparison.OrdinalIgnoreCase) && workers.Count >= 2, TimeSpan.FromSeconds(10)));
                }
            };
            addIn.ExcelOnEditBoxTextChanged(null!, query);
            typeof(NumDesAddIn).GetMethod(handler)!.Invoke(addIn, [null]);
            if (scenario.StartsWith("choose-", StringComparison.Ordinal) || scenario.StartsWith("normal", StringComparison.Ordinal))
                Assert.Empty(reports);
            else Assert.Single(reports);
            if (scenario == "normal-empty") Assert.Empty(Assert.Single(presented));
            else if (scenario is "nested" or "same-project" or "normal")
            {
                var results = Assert.Single(presented);
                Assert.Single(results);
                Assert.StartsWith(rootA, results[0].Item1, StringComparison.OrdinalIgnoreCase);
            }
            else Assert.Empty(presented);
            if (scenario == "switch")
            {
                await workers.Last().WaitAsync(TimeSpan.FromSeconds(10));
                Assert.True(manager.Index?.MatchesRoot(rootB) == true);
                addIn.ExcelOnEditBoxTextChanged(null!, handler == "ExcelSearchAllSheetName_Click" ? "Data" : "new-value");
                typeof(NumDesAddIn).GetMethod(handler)!.Invoke(addIn, [null]);
                var newResults = Assert.Single(presented);
                Assert.Single(newResults);
                Assert.StartsWith(rootB, newResults[0].Item1, StringComparison.OrdinalIgnoreCase);
                Assert.Single(reports);
            }
        }
        finally
        {
            locked?.Dispose();
            IndexSearchPrompt.OverrideForTest = null;
            NumDesAddIn.SearchPresentForTest = null;
            NumDesAddIn.SearchReportForTest = null;
            NumDesAddIn.App = previousApp;
            manager.Stop();
            foreach (var worker in workers)
            {
                try { await worker.WaitAsync(TimeSpan.FromSeconds(10)); }
                catch (OperationCanceledException) when (worker.IsCanceled) { }
            }
            manager.WorkerTasksForTest = null;
            SetField(manager, "_indexPath", oldPathResolver);
            Directory.Delete(home, true);
        }
    }

    private static Excel.Workbook Workbook(string path)
    {
        var wb = DispatchProxy.Create<Excel.Workbook, HostProxy>();
        ((HostProxy)(object)wb).Call = (method, _) => method.Name == "get_Path" ? path : throw new InvalidOperationException(method.Name);
        return wb;
    }
    private static object? GetField(object target, string name) => target.GetType().GetField(name, BindingFlags.Instance | BindingFlags.NonPublic)!.GetValue(target);
    private static void SetField(object target, string name, object? value) => target.GetType().GetField(name, BindingFlags.Instance | BindingFlags.NonPublic)!.SetValue(target, value);
    public class HostProxy : DispatchProxy
    {
        internal Func<MethodInfo, object?[]?, object?> Call = null!;
        protected override object? Invoke(MethodInfo? method, object?[]? args) => Call(method!, args);
    }
}
