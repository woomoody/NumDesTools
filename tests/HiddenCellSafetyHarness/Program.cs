global using NumDesTools;
using System.Collections;
using NumDesTools.Com;

var tests = new (string, Action)[]
{
    ("borrowed dirty workbook is never saved or closed", Borrowed),
    ("open returning existing workbook through alias stays borrowed", BorrowedAlias),
    ("owned workbook is saved and closed and original state restored", Owned),
    ("save failure closes owned workbook and restores state", SaveFailure),
    ("open failure restores state and reports failure", OpenFailure),
    ("close failure restores state and reports failure", CloseFailure),
    ("each setup setter failure restores all four states", SetupFailures),
    ("each restore setter failure does not block other restorations", RestoreFailures),
    ("all original host state combinations survive successful processing", OriginalStateCombinations),
    ("save and close failures are both reported", MultipleFailures),
    ("ribbon never reopens original workbook or its directory", RibbonDoesNotReopen),
    ("failed operation propagates failure to caller", FailurePropagates),
    ("ribbon hidden-cell entries bypass unsafe outer state scope", RibbonBypassesOuterScope),
};
var failures = 0;
foreach (var (name, test) in tests)
{
    try { test(); Console.WriteLine("PASS " + name); }
    catch (Exception ex) { failures++; Console.WriteLine("FAIL " + name + ": " + ex.Message); }
}
return failures == 0 ? 0 : 1;

static FakeApp Reset()
{
    NumDesTools.Export.ErrorLogCtp.Messages.Clear();
    PluginLog.Messages.Clear();
    var app = new FakeApp();
    AppServices.App = app;
    return app;
}
static void Check(bool condition, string message) { if (!condition) throw new Exception(message); }
static void Run(params string[] files) { try { VstoExcel.FixHiddenCellVsto(files); } catch { } }
static bool ErrorReported() => NumDesTools.Export.ErrorLogCtp.Messages.Count > 0 || PluginLog.Messages.Count > 0;
static void Restored(FakeApp a) => Check(a.Visible && !a.ScreenUpdating && a.DisplayAlerts && !a.EnableEvents, "original host state not restored");
static void Borrowed()
{
    var a = Reset(); var b = new Workbook(@"C:\test\open.xlsx") { Dirty = true }; a.Workbooks.Items.Add(b);
    Run(b.FullName);
    Check(b.SaveCount == 0 && b.CloseCount == 0, $"user workbook saved {b.SaveCount} and closed {b.CloseCount} times");
    Check(b.Worksheets[0].Rows.Hidden == false && b.Worksheets[0].Columns.Hidden == false, "workbook not processed"); Restored(a);
}
static void BorrowedAlias()
{
    var a = Reset(); var b = new Workbook(@"C:\test\actual.xlsx") { Dirty = true }; a.Workbooks.Items.Add(b); a.Workbooks.ToOpen = b;
    Run(@"C:\alias\same.xlsx");
    Check(b.SaveCount == 0 && b.CloseCount == 0, "alias returned an existing workbook but it was saved or closed"); Restored(a);
}
static void Owned()
{
    var a = Reset(); var b = new Workbook(@"C:\test\owned.xlsx"); a.Workbooks.ToOpen = b; Run(b.FullName);
    Check(b.SaveCount == 1 && b.CloseCount == 1, "owned workbook not saved and closed"); Restored(a);
}
static void SaveFailure()
{
    var a = Reset(); var b = new Workbook(@"C:\test\save.xlsx") { FailSave = true }; a.Workbooks.ToOpen = b; Run(b.FullName);
    Check(b.CloseCount == 1, "owned workbook not closed after save failure"); Restored(a); Check(ErrorReported(), "failure not reported");
}
static void OpenFailure()
{
    var a = Reset(); a.Workbooks.FailOpen = true; Run(@"C:\test\open.xlsx"); Restored(a); Check(ErrorReported(), "failure not reported");
}
static void CloseFailure()
{
    var a = Reset(); var b = new Workbook(@"C:\test\close.xlsx") { FailClose = true }; a.Workbooks.ToOpen = b; Run(b.FullName);
    Restored(a); Check(ErrorReported(), "failure not reported");
}
static void SetupFailures()
{
    foreach (var property in FakeApp.Properties.Where(p => p != "Visible"))
    {
        var a = Reset(); a.FailOnSet = property; a.FailSetNumber = 1; Run(@"C:\test\test.xlsx");
        Restored(a); foreach (var p in FakeApp.Properties) Check(a.SetCounts.GetValueOrDefault(p) >= (p == property ? 2 : 1), property + ": restoration not attempted for " + p);
        Check(ErrorReported(), property + ": failure not reported");
    }
}
static void OriginalStateCombinations()
{
    for (int mask = 0; mask < 16; mask++)
    {
        var a = Reset(); bool v = (mask & 1) != 0, s = (mask & 2) != 0, d = (mask & 4) != 0, e = (mask & 8) != 0;
        a.Visible = v; a.ScreenUpdating = s; a.DisplayAlerts = d; a.EnableEvents = e; a.SetCounts.Clear();
        a.Workbooks.ToOpen = new Workbook(@"C:\test\test.xlsx"); VstoExcel.FixHiddenCellVsto([@"C:\test\test.xlsx"]);
        Check(a.Visible == v && a.ScreenUpdating == s && a.DisplayAlerts == d && a.EnableEvents == e, "state mismatch for mask " + mask);
        Check(a.SetCounts.GetValueOrDefault("Visible") == 1, "visible was modified during processing");
    }
}
static void MultipleFailures()
{
    var a = Reset(); var b = new Workbook(@"C:\test\bad.xlsx") { FailSave = true, FailClose = true }; a.Workbooks.ToOpen = b;
    Run(b.FullName); Restored(a);
    Check(PluginLog.Messages.Any(m => m.Contains("injected save")) && PluginLog.Messages.Any(m => m.Contains("injected close")), "one of the failures was not reported");
}
static void FailurePropagates()
{
    var a = Reset(); a.Workbooks.FailOpen = true; Exception? error = null;
    try { VstoExcel.FixHiddenCellVsto([@"C:\test\bad.xlsx"]); } catch (Exception ex) { error = ex; }
    Check(error != null, "failure swallowed; dispatcher can report success"); Restored(a);
}
static void RibbonBypassesOuterScope()
{
    var source = File.ReadAllText(Path.Combine(Environment.CurrentDirectory, "NumDesTools", "NumDesAddIn.cs")).Replace("\r\n", "\n");
    Check(source.Contains("control.Id is \"CheckHiddenCellVsto\" or \"CheckHiddenCellVstoAll\"", StringComparison.Ordinal), "both Ribbon IDs are not guarded");
    Check(source.Contains("if (!hiddenCellOperation)\n                excelState = new ExcelStateScope(App);", StringComparison.Ordinal), "unsafe outer scope not bypassed");
    Check(source.Contains("if (hiddenCellOperation)\n                        hiddenCellFailed = true;", StringComparison.Ordinal), "handler errors are not recorded");
    Check(source.Contains("hiddenCellFailed ? \"执行失败\" : \"执行完成\"", StringComparison.Ordinal), "failure status not selected");
}
static void RibbonDoesNotReopen()
{
    var source = File.ReadAllText(Path.Combine(Environment.CurrentDirectory, "NumDesTools", "NumDesAddIn.Buttons.cs"));
    var start = source.IndexOf("public void CheckHiddenCellVsto_Click", StringComparison.Ordinal);
    var end = source.IndexOf("public void AutoInsertIconFix_Click", start, StringComparison.Ordinal);
    Check(start >= 0 && end > start, "ribbon entry not found");
    var entries = source[start..end];
    Check(!entries.Contains("Workbooks.Open", StringComparison.Ordinal), "ribbon reopens workbook or directory after processing");
    Check(!entries.Contains("catch (COMException", StringComparison.Ordinal), "ribbon swallows COM failures before dispatcher status");
}
static void RestoreFailures()
{
    foreach (var property in FakeApp.Properties)
    {
        var a = Reset(); a.FailOnSet = property; a.FailSetNumber = property == "Visible" ? 1 : 2; a.Workbooks.ToOpen = new Workbook(@"C:\test\test.xlsx"); Run(@"C:\test\test.xlsx");
        foreach (var p in FakeApp.Properties) Check(a.SetCounts.GetValueOrDefault(p) >= (p == "Visible" ? 1 : 2), property + ": restoration not attempted for " + p);
        Check(ErrorReported(), property + ": restoration failure not reported");
    }
}

namespace NumDesTools
{
    public static class AppServices { public static FakeApp App { get; set; } = new(); }
    public static class PluginLog { public static List<string> Messages { get; } = new(); public static void Write(string text) => Messages.Add(text); }
    public class FakeApp
    {
        public static readonly string[] Properties = ["Visible", "ScreenUpdating", "DisplayAlerts", "EnableEvents"];
        public Dictionary<string, int> SetCounts { get; } = new(); public string? FailOnSet; public int FailSetNumber;
        private bool visible = true, screenUpdating = false, displayAlerts = true, enableEvents = false;
        public Workbooks Workbooks { get; } = new();
        private void Set(string p, ref bool field, bool value) { field = value; var n = SetCounts.GetValueOrDefault(p) + 1; SetCounts[p] = n; if (p == FailOnSet && n == FailSetNumber) throw new InvalidOperationException("injected " + p); }
        public bool Visible { get => visible; set => Set(nameof(Visible), ref visible, value); }
        public bool ScreenUpdating { get => screenUpdating; set => Set(nameof(ScreenUpdating), ref screenUpdating, value); }
        public bool DisplayAlerts { get => displayAlerts; set => Set(nameof(DisplayAlerts), ref displayAlerts, value); }
        public bool EnableEvents { get => enableEvents; set => Set(nameof(EnableEvents), ref enableEvents, value); }
    }
    public class Workbooks : IEnumerable<Workbook>
    {
        public List<Workbook> Items { get; } = new(); public Workbook? ToOpen; public bool FailOpen;
        public Workbook Open(string path) { if (FailOpen) throw new InvalidOperationException("injected open"); var existing = Items.FirstOrDefault(x => string.Equals(x.FullName, path, StringComparison.OrdinalIgnoreCase)); if (existing != null) return existing; var b = ToOpen ?? new Workbook(path); Items.Add(b); return b; }
        public IEnumerator<Workbook> GetEnumerator() => Items.GetEnumerator(); IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
    }
    public class Workbook(string fullName)
    {
        public string FullName { get; } = fullName; public bool Dirty, FailSave, FailClose; public int SaveCount, CloseCount;
        public List<Worksheet> Worksheets { get; } = [new()];
        public void Save() { SaveCount++; if (FailSave) throw new InvalidOperationException("injected save"); Dirty = false; }
        public void Close(bool saveChanges) { CloseCount++; if (FailClose) throw new InvalidOperationException("injected close"); }
    }
    public class Worksheet { public FakeRange Rows { get; } = new(); public FakeRange Columns { get; } = new(); }
    public class FakeRange { public bool Hidden { get; set; } = true; }
}
namespace NumDesTools.Export
{
    public static class ErrorLogCtp { public static List<string> Messages { get; } = new(); public static void DisposeCtp() { } public static void CreateCtpNormal(string s) => Messages.Add(s); }
}
