using System.Collections;
using System.Diagnostics;

public sealed class ExcelCommandAttribute : Attribute { public string ShortCut { get; set; } = ""; }
public sealed class Range : IEnumerable<Range>
{
    public List<Range> Cells { get; } = new();
    public FakeSheet Worksheet { get; set; } = new();
    public dynamic Text { get; set; } = "";
    public object? Formula { get; set; }
    public object HasFormula => Formula is not null;
    public object HasArray { get; set; } = false;
    public object HasSpill { get; set; } = false;
    public object MergeCells { get; set; } = false;
    public object NumberFormat { get; set; } = "@";
    public int Writes { get; private set; }
    public bool FailAfterWrite { get; set; }
    public bool FailFirstBefore { get; set; }
    public bool FailFirstAfter { get; set; }
    public bool FailRestore { get; set; }
    public Action? AfterFirstWrite { get; set; }
    public int Row { get; set; } = 1;
    public int Column { get; set; } = 1;
    public int? FakeCount { get; set; }
    public bool IsScalar { get; set; }
    public int Count => FakeCount ?? Cells.Count;
    public Range Rows => this;
    public Range Areas => new Range { FakeCount = 1 };
    public Range Columns => new Range { FakeCount = 1 };
    private object? _value;
    public void Seed(object? value) => _value = value;
    public object? Value2
    {
        get => _value;
        set
        {
            Writes++;
            if (Writes == 1 && FailFirstBefore) throw new InvalidOperationException("synthetic before-write failure");
            if (Writes > 1 && FailRestore) throw new InvalidOperationException("synthetic restore failure");
            if (value is object[,] a)
            {
                var i = 0;
                foreach (var cell in Cells) cell.Value2 = a[i++, 0];
            }
            else
            {
                // Model Excel's apostrophe-prefixed literal input and General coercion.
                var literal = !NumberFormat.Equals("@") && value is string s && s.StartsWith('\'');
                var assigned = literal ? ((string)value!)[1..] : value;
                Formula = !literal && assigned is string formula && formula.StartsWith('=') ? formula : null;
                _value = !literal && NumberFormat.Equals("General") && assigned is string text && double.TryParse(text, out var n) ? n : assigned;
                if (Writes == 1) AfterFirstWrite?.Invoke();
                if (FailAfterWrite || (Writes == 1 && FailFirstAfter)) throw new InvalidOperationException("synthetic COM failure after write");
            }
        }
    }
    public void ClearContents() => Value2 = null;
    public IEnumerator<Range> GetEnumerator() => (IsScalar ? new[] { this }.AsEnumerable() : Cells).GetEnumerator();
    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
}
public sealed class FakeSheet { public object Parent { get; } = new(); }
public sealed class FakeApp
{
    public Range Selection { get; set; } = null!;
    public object? StatusBar { get; set; }
    public object? WorkbookOverride { get; set; }
    public object? SheetOverride { get; set; }
    public object ActiveWorkbook => WorkbookOverride ?? Selection.Worksheet.Parent;
    public object ActiveSheet => SheetOverride ?? Selection.Worksheet;
}
#if SUPERFIND_REAL_UI
public static class HarnessMessageBox { public static string? Last; public static void Show(string text) { Last = text; Console.WriteLine("Message: " + text); } }
#else
public static class MessageBox { public static string? Last; public static void Show(string text) { Last = text; Console.WriteLine("Message: " + text); } }
#endif
public static class LogDisplay { public static void RecordLine(string text) => Console.WriteLine(text); }
#if !SUPERFIND_REAL_UI
public sealed class SuperFindAndReplaceWindow
{
    public static string Scenario { get; set; } = "";
    public static int OpenCount { get; private set; }
    public SuperFindAndReplaceWindow(List<dynamic> texts)
    {
        OpenCount++;
        UpdatedTexts = texts.Select(x => (string)x).ToList();
        if (Scenario == "edit") UpdatedTexts[1] = "modified";
        if (Scenario == "formula" || Scenario == "single-number") UpdatedTexts[0] = "3";
        if (Scenario is "single-stale" or "single-workbook" or "single-array" or "single-spill") UpdatedTexts[0] = "new";
        if (Scenario == "single-coerce") UpdatedTexts[0] = "123";
        if (Scenario == "single-empty") UpdatedTexts[0] = "";
        if (Scenario == "single-long") UpdatedTexts[0] = UpdatedTexts[0].Replace("abc", "xyz");
        if (Scenario is "single-text" or "single-formula" or "bulk-edit" or "bulk-two" or "single-writefail") UpdatedTexts[0] = "new";
        if (Scenario.StartsWith("tx-")) { UpdatedTexts[0] = "new"; UpdatedTexts[1] = "newer"; }
        if (Scenario is "tx-clear" or "tx-clear-fail") UpdatedTexts[0] = "";
        if (Scenario == "bulk-two") UpdatedTexts[1] = "newer";
        if (Scenario == "single-inject") UpdatedTexts[0] = "=1+1";
        if (Scenario == "newline") UpdatedTexts = new List<string> { "A", "changed" };
        // The actual editor permits moving a separator, leaving the same line count.
        if (Scenario == "moved") UpdatedTexts = new List<string> { "leftr", "ight" };
    }
    public List<string> UpdatedTexts { get; }
    public bool? ShowDialog()
    {
        if (Scenario == "single-stale") NumDesAddIn.App.Selection.Seed("external");
        if (Scenario == "single-workbook") NumDesAddIn.App.WorkbookOverride = new object();
        if (Scenario is "tx-cancel" or "moved") return false;
        return true;
    }
}
#endif
public partial class NumDesAddIn { public static FakeApp App = new(); }
#if !SUPERFIND_REAL_UI
public static class Program
{
    public static int Main(string[] args)
    {
        var scenario = args.Single();
        SuperFindAndReplaceWindow.Scenario = scenario;
        if (scenario.StartsWith("tx-"))
        {
            var range = new Range();
            var a = new Range { Text = "old", Row = 1, Worksheet = range.Worksheet, FailRestore = scenario == "tx-restorefail" };
            var b = new Range { Text = "second", Row = 2, Worksheet = range.Worksheet,
                FailFirstBefore = scenario is "tx-before" or "tx-clear-fail", FailFirstAfter = scenario is "tx-after" or "tx-restorefail",
                FailAfterWrite = scenario == "tx-restorethrows", NumberFormat = scenario == "tx-format" ? "General" : "@", MergeCells = scenario == "tx-merged" };
            var formula = new Range { Text = "2", Row = 3, Worksheet = range.Worksheet, Formula = "=1+1" };
            var number = new Range { Text = "date", Row = 4, Worksheet = range.Worksheet };
            a.Seed("old"); b.Seed("second"); formula.Seed(2.0); number.Seed(46023.0);
            if (scenario == "tx-stale") a.AfterFirstWrite = () => b.Seed("external");
            range.Cells.AddRange(new[] { a, b, formula, number });
            NumDesAddIn.App.Selection = range; NumDesAddIn.SuperFindAndReplace();
            var untouched = formula.Writes == 0 && Equals(formula.Formula, "=1+1") && Equals(formula.Value2, 2.0) && number.Writes == 0 && Equals(number.Value2, 46023.0);
            var msg = MessageBox.Last ?? "";
            bool ok = scenario switch
            {
                "tx-before" => Equals(a.Value2,"old") && Equals(b.Value2,"second") && a.Writes==2 && b.Writes==1 && msg.Contains("R1C1") && msg.Contains("R2C1") && msg.Contains("已恢复"),
                "tx-after" => Equals(a.Value2,"old") && Equals(b.Value2,"second") && a.Writes==2 && b.Writes==2 && msg.Contains("R1C1") && msg.Contains("R2C1") && msg.Contains("已恢复"),
                "tx-restorefail" => Equals(a.Value2,"new") && Equals(b.Value2,"second") && a.Writes==2 && b.Writes==2 && msg.Contains("R1C1 未恢复") && msg.Contains("可能残留") && msg.Contains("R2C1 已恢复"),
                "tx-restorethrows" => Equals(a.Value2,"old") && Equals(b.Value2,"second") && a.Writes==2 && b.Writes==2 && msg.Contains("R2C1 已恢复"),
                "tx-stale" => Equals(a.Value2,"old") && Equals(b.Value2,"external") && a.Writes==2 && b.Writes==0 && msg.Contains("R2C1") && msg.Contains("未覆盖"),
                "tx-cancel" => Equals(a.Value2,"old") && Equals(b.Value2,"second") && a.Writes==0 && b.Writes==0 && MessageBox.Last is null,
                "tx-format" => Equals(a.Value2,"new") && Equals(b.Value2,"newer") && a.Writes==1 && b.Writes==1 && Equals(b.NumberFormat,"General") && MessageBox.Last is null,
                "tx-clear" => a.Value2 is null && Equals(b.Value2,"newer") && a.Writes==1 && b.Writes==1 && MessageBox.Last is null,
                "tx-clear-fail" => Equals(a.Value2,"old") && Equals(b.Value2,"second") && a.Writes==2 && b.Writes==1 && msg.Contains("已恢复"),
                "tx-merged" => Equals(a.Value2,"old") && Equals(b.Value2,"second") && a.Writes==0 && b.Writes==0 && msg.Contains("合并"),
                _ => false,
            };
            ok &= untouched;
            Console.WriteLine($"{scenario}: a={a.Value2}/{a.Writes} b={b.Value2}/{b.Writes} formula={formula.Value2}/{formula.Writes} number={number.Value2}/{number.Writes} msg={msg}: {(ok ? "PASS" : "FAIL")}");
            return ok ? 0 : 1;
        }
        if (scenario == "single-writefail")
        {
            var cell = new Range { Text = "old", IsScalar = true, FakeCount = 1, FailAfterWrite = true };
            cell.Seed("old"); NumDesAddIn.App.Selection = cell;
            NumDesAddIn.SuperFindAndReplace();
            var ok = cell.Writes == 2 && Equals(cell.Value2, "old") && (MessageBox.Last?.Contains("已恢复") ?? false);
            Console.WriteLine($"single-writefail: writes={cell.Writes}, value={cell.Value2}, warning={MessageBox.Last}: {(ok ? "PASS" : "FAIL")}");
            return ok ? 0 : 1;
        }
        if (scenario is "bulk-edit" or "bulk-two")
        {
            var bulkRange = new Range();
            var text = new Range { Text = "old", Worksheet = bulkRange.Worksheet };
            var formula = new Range { Text = scenario == "bulk-two" ? "second" : "2", Formula = scenario == "bulk-two" ? null : "=1+1", Worksheet = bulkRange.Worksheet };
            var date = new Range { Text = "2026-01-01", Worksheet = bulkRange.Worksheet };
            text.Seed("old"); formula.Seed(scenario == "bulk-two" ? "second" : 2.0); date.Seed(46023.0);
            bulkRange.Cells.AddRange(new[] { text, formula, date });
            NumDesAddIn.App.Selection = bulkRange;
            NumDesAddIn.SuperFindAndReplace();
            var ok = text.Writes == 1 && Equals(text.Value2, "new") && date.Writes == 0 && Equals(date.Value2, 46023.0) &&
                (scenario == "bulk-two" ? formula.Writes == 1 && Equals(formula.Value2, "newer") : formula.Writes == 0 && Equals(formula.Formula, "=1+1"));
            Console.WriteLine($"{scenario}: text writes={text.Writes}, second writes={formula.Writes}, date writes={date.Writes}: {(ok ? "PASS" : "FAIL")}");
            return ok ? 0 : 1;
        }
        if (scenario is "single-text" or "single-unchanged" or "single-formula" or "single-long" or "single-empty")
        {
            var cell = new Range { Text = scenario == "single-long" ? "abc..." : "old", IsScalar = true, FakeCount = 1, Formula = scenario == "single-formula" ? "=X()" : null };
            cell.Seed(scenario == "single-long" ? "abcdefghij" : "old");
            NumDesAddIn.App.Selection = cell;
            NumDesAddIn.SuperFindAndReplace();
            var ok = scenario switch
            {
                "single-text" => cell.Writes == 1 && Equals(cell.Value2, "new") && cell.Formula is null,
                "single-long" => cell.Writes == 1 && Equals(cell.Value2, "xyzdefghij"),
                "single-empty" => cell.Writes == 1 && cell.Value2 is null && cell.Formula is null,
                _ => cell.Writes == 0 && Equals(cell.Value2, "old"),
            };
            Console.WriteLine($"{scenario}: writes={cell.Writes}, value={cell.Value2}: {(ok ? "PASS" : "FAIL")}");
            return ok ? 0 : 1;
        }
        if (scenario is "single-stale" or "single-workbook" or "single-array" or "single-spill" or "single-coerce" or "single-inject")
        {
            var cell = new Range { Text = "old", IsScalar = true, FakeCount = 1, HasArray = scenario == "single-array", HasSpill = scenario == "single-spill", NumberFormat = scenario == "single-coerce" ? "General" : "@" };
            cell.Seed("old");
            NumDesAddIn.App.Selection = cell;
            NumDesAddIn.SuperFindAndReplace();
            var ok = scenario == "single-coerce"
                ? cell.Writes == 1 && Equals(cell.Value2, "123") && Equals(cell.NumberFormat, "General") && cell.Formula is null
                : cell.Writes == 0 && Equals(cell.Value2, scenario == "single-stale" ? "external" : "old");
            Console.WriteLine($"{scenario}: writes={cell.Writes}, value={cell.Value2}: {(ok ? "PASS" : "FAIL")}");
            return ok ? 0 : 1;
        }
        if (scenario == "single-number")
        {
            var number = new Range { Text = "2", IsScalar = true, FakeCount = 1 };
            number.Seed(2.0);
            NumDesAddIn.App.Selection = number;
            NumDesAddIn.SuperFindAndReplace();
            var ok = number.Writes == 0 && Equals(number.Value2, 2.0);
            Console.WriteLine($"{scenario}: writes={number.Writes}, value={number.Value2}: {(ok ? "PASS" : "FAIL")}");
            return ok ? 0 : 1;
        }
        var first = scenario switch
        {
            "newline" => new Range { Text = "A\nB" },
            "moved" => new Range { Text = "left" },
            _ => new Range { Text = "2", Formula = "=1+1" },
        };
        first.Seed(scenario == "newline" ? "A\nB" : scenario == "moved" ? "left" : 2.0);
        var second = new Range { Text = scenario == "moved" ? "right" : "2026-01-01" };
        second.Seed(scenario == "moved" ? "right" : 46023.0);
        var selection = new Range();
        selection.Cells.Add(first); selection.Cells.Add(second);
        NumDesAddIn.App.Selection = selection;
        NumDesAddIn.SuperFindAndReplace();
        // Embedded newlines are rejected before the dialog; other selections may open,
        // but none of these edits may write a formula or number or move a boundary.
        var correct = SuperFindAndReplaceWindow.OpenCount == (scenario == "newline" ? 0 : 1) && selection.Writes == 0 && first.Writes == 0 &&
            (scenario is "newline" or "moved" || Equals(first.Formula, "=1+1")) && second.Writes == 0;
        Console.WriteLine($"{scenario}: range writes={selection.Writes}, first writes={first.Writes}, second writes={second.Writes}, formula={first.Formula ?? "<none>"}: {(correct ? "PASS" : "FAIL")}");
        return correct ? 0 : 1;
    }
}
#endif
