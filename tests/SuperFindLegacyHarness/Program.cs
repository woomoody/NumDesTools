using System.Collections;

public sealed class ExcelCommandAttribute : Attribute { public string ShortCut { get; set; } = ""; }
public sealed class FakeSheet { public object Parent { get; } = new(); }
public sealed class Range : IEnumerable<Range>
{
    public List<Range> Cells { get; } = new();
    public FakeSheet Worksheet { get; set; } = new();
    public dynamic Text { get; set; } = "";
    public object? Formula { get; set; }
    public object HasFormula => Formula is not null;
    public object HasArray => false;
    public object HasSpill => false;
    public object MergeCells => false;
    public object NumberFormat { get; set; } = "General";
    public int Row { get; set; } = 1;
    public int Column { get; set; } = 1;
    public int Count => IsCounter ? Counter : Cells.Count;
    public bool IsCounter { get; set; }
    public int Counter { get; set; }
    public int ColumnCount { get; set; } = 1;
    public Range Rows => new() { IsCounter = true, Counter = Cells.Count / ColumnCount };
    public Range Columns => new() { IsCounter = true, Counter = ColumnCount };
    public Range Areas => new() { IsCounter = true, Counter = 1 };
    public int Writes { get; private set; }
    private object? value;
    public void Seed(object? data) => value = data;
    public object? Value2
    {
        get => value;
        set
        {
            Writes++;
            if (value is object[,] matrix)
            {
                for (var row = 0; row < matrix.GetLength(0); row++)
                    for (var col = 0; col < matrix.GetLength(1); col++)
                        Cells[row * ColumnCount + col].Value2 = matrix[row, col];
            }
            else { this.value = value; Formula = null; }
        }
    }
    public void ClearContents() => Value2 = null;
    public IEnumerator<Range> GetEnumerator() => Cells.GetEnumerator();
    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
}
public sealed class FakeApp
{
    public Range Selection { get; set; } = null!;
    public object ActiveWorkbook => Selection.Worksheet.Parent;
    public object ActiveSheet => Selection.Worksheet;
    public object? StatusBar { get; set; }
}
public static class MessageBox { public static string? Last; public static void Show(string message) => Last = message; }
public static class LogDisplay { public static void RecordLine(string message) { } }
public sealed class SuperFindAndReplaceWindow
{
    public static Func<List<string>, List<string>> Edit = x => x;
    public List<string> UpdatedTexts { get; }
    public SuperFindAndReplaceWindow(List<dynamic> texts) => UpdatedTexts = Edit(texts.Select(x => (string)x).ToList());
    public bool? ShowDialog() => true;
}
public partial class NumDesAddIn { public static FakeApp App = new(); }
public static class Program
{
    static Range MakeRange(params (string text, string format)[] values)
    {
        var selection = new Range();
        for (int i = 0; i < values.Length; i++)
        {
            var cell = new Range { Text = values[i].text, NumberFormat = values[i].format, Worksheet = selection.Worksheet, Row = i + 1 };
            cell.Seed(values[i].text);
            selection.Cells.Add(cell);
        }
        return selection;
    }
    static bool Run(string scenario)
    {
        MessageBox.Last = null;
        Range selection;
        if (scenario == "general")
        {
            selection = MakeRange(("hello world", "General"));
            SuperFindAndReplaceWindow.Edit = texts => texts.Select(x => x.Replace("world", "excel")).ToList();
        }
        else if (scenario == "bulk")
        {
            selection = MakeRange(("red apple", "General"), ("red berry", "General"), ("other", "General"));
            SuperFindAndReplaceWindow.Edit = texts => texts.Select(x => x.Replace("red", "blue")).ToList();
        }
        else if (scenario == "empty")
        {
            selection = MakeRange(("erase", "@"));
            SuperFindAndReplaceWindow.Edit = texts => texts.Select(x => x.Replace("erase", "")).ToList();
        }
        else throw new ArgumentException(scenario);
        NumDesAddIn.App.Selection = selection;
        NumDesAddIn.SuperFindAndReplace();
        var expected = scenario switch { "general" => new[] { "hello excel" }, "bulk" => new[] { "blue apple", "blue berry", "other" }, _ => new[] { "" } };
        bool ok = selection.Writes == 1 && selection.Cells.Select((c, i) => c.Writes == 1 && Equals(c.Value2, expected[i])).All(x => x) && MessageBox.Last is null;
        Console.WriteLine($"{scenario}: {(ok ? "PASS" : "FAIL")}; range writes={selection.Writes}; values=[{string.Join(", ", selection.Cells.Select(c => c.Value2 is null ? "<null>" : "'" + c.Value2 + "'"))}]; message={MessageBox.Last ?? "<none>"}");
        return ok;
    }
    public static int Main(string[] args)
    {
        var scenarios = args.Length == 0 ? new[] { "general", "bulk", "empty" } : args;
        int failures = 0;
        foreach (string scenario in scenarios) if (!Run(scenario)) failures++;
        Console.WriteLine($"{scenarios.Length - failures}/{scenarios.Length} passed");
        return failures == 0 ? 0 : 1;
    }
}
