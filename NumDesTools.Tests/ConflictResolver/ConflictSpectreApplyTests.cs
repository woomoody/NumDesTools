using System.Collections;
using System.Reflection;
using NumDesTools.ConflictResolver;
using OfficeOpenXml;

namespace NumDesTools.Tests;

public sealed class ConflictSpectreApplyTests : IDisposable
{
    private readonly string root = Path.Combine(Path.GetTempPath(), "spectre-conflict-" + Guid.NewGuid().ToString("N"));
    private static readonly Type Tui = Assembly.Load("NumDesTools.Scanner").GetType("NumDesTools.Scanner.ConflictTui", true)!;
    private static readonly MethodInfo Flatten = Tui.GetMethod("FlattenUnresolved", BindingFlags.Static | BindingFlags.NonPublic)!;
    private static readonly MethodInfo Handle = Tui.GetMethod("HandleAllConflictKey", BindingFlags.Static | BindingFlags.NonPublic)!;

    public ConflictSpectreApplyTests()
    {
        Directory.CreateDirectory(root);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools.Tests");
    }

    [Theory]
    [InlineData(true, false)]
    [InlineData(true, true)]
    [InlineData(false, false)]
    [InlineData(false, true)]
    public void Keys_choose_either_side_then_apply_reopens_exact_result(bool oursDeletes, bool chooseTheirs)
    {
        var (diff, ours) = Fixture(oursDeletes);
        var entries = Entries(diff);
        Assert.Equal(2, entries.Count);
        var original = File.ReadAllBytes(ours);
        var row = 0; var col = 0;
        Assert.Null(Key(entries, ref row, ref col, ConsoleKey.Enter));
        Assert.Throws<InvalidOperationException>(() => ConflictApplier.Apply(diff, ours, false));
        Assert.Equal(original, File.ReadAllBytes(ours));
        // Navigate to delete/modify row regardless of differ ordering.
        while (EntryRowKey(entries[row]!) != "1") Key(entries, ref row, ref col, ConsoleKey.DownArrow);
        if (chooseTheirs) Key(entries, ref row, ref col, ConsoleKey.RightArrow);
        Key(entries, ref row, ref col, ConsoleKey.S, 's');
        var selectedRow = diff.Sheets.SelectMany(s => s.Rows).Single(r => r.RowKey == "1");
        Assert.Equal(chooseTheirs ? ConflictChoice.Theirs : ConflictChoice.Ours, selectedRow.RowChoice);
        // Choose ours on the independent modified cell.
        while (EntryRowKey(entries[row]!) != "2") Key(entries, ref row, ref col, ConsoleKey.DownArrow);
        if (col != 0) Key(entries, ref row, ref col, ConsoleKey.LeftArrow);
        Key(entries, ref row, ref col, ConsoleKey.S, 's');
        Assert.Equal(true, Key(entries, ref row, ref col, ConsoleKey.Enter));
        Assert.False(diff.HasUnresolved);
        ConflictApplier.Apply(diff, ours, false);
        using var result = new ExcelPackage(new FileInfo(ours));
        var sheet = result.Workbook.Worksheets["Sheet1"]!;
        var rows = Enumerable.Range(5, sheet.Dimension.End.Row - 4).ToDictionary(r => sheet.Cells[r, 2].Text, r => sheet.Cells[r, 3].Text);
        var retained = oursDeletes == chooseTheirs;
        Assert.Equal(retained, rows.ContainsKey("1"));
        if (retained) Assert.Equal("changed", rows["1"]);
        Assert.Equal("ours-cell", rows["2"]);
        Assert.Equal("keep", rows["3"]);
    }

    [Theory]
    [InlineData('O', false)]
    [InlineData('T', true)]
    public void Batch_keys_cover_rows_and_cells(char batch, bool theirs)
    {
        var (diff, ours) = Fixture(false);
        var entries = Entries(diff);
        int row = 0, col = 0;
        Key(entries, ref row, ref col, theirs ? ConsoleKey.T : ConsoleKey.O, batch);
        Assert.Equal(true, Key(entries, ref row, ref col, ConsoleKey.Enter));
        ConflictApplier.Apply(diff, ours, false);
        using var result = new ExcelPackage(new FileInfo(ours));
        var sheet = result.Workbook.Worksheets["Sheet1"]!;
        var rows = Enumerable.Range(5, sheet.Dimension.End.Row - 4).ToDictionary(r => sheet.Cells[r, 2].Text, r => sheet.Cells[r, 3].Text);
        Assert.Equal(!theirs, rows.ContainsKey("1"));
        Assert.Equal(theirs ? "theirs-cell" : "ours-cell", rows["2"]);
        Assert.Equal("keep", rows["3"]);
    }

    [Fact]
    public void Cancel_and_unresolved_enter_do_not_write()
    {
        var (diff, ours) = Fixture(false);
        var before = File.ReadAllBytes(ours);
        var entries = Entries(diff); int row = 0, col = 0;
        Key(entries, ref row, ref col, ConsoleKey.S, 's');
        Assert.Null(Key(entries, ref row, ref col, ConsoleKey.Enter));
        Assert.Equal(false, Key(entries, ref row, ref col, ConsoleKey.Q, 'q'));
        Assert.Throws<InvalidOperationException>(() => ConflictApplier.Apply(diff, ours, false));
        Assert.Equal(before, File.ReadAllBytes(ours));
    }

    private (FileDiff Diff, string Ours) Fixture(bool oursDeletes)
    {
        var ancestor = Workbook("base.xlsx", "base", "base-cell");
        var ours = Workbook("ours.xlsx", oursDeletes ? null : "changed", "ours-cell");
        var theirs = Workbook("theirs.xlsx", oursDeletes ? "changed" : null, "theirs-cell");
        return (ExcelConflictDiffer.Diff(ours, theirs, ancestor, true), ours);
    }

    private string Workbook(string name, string? first, string second)
    {
        var path = Path.Combine(root, name);
        using var package = new ExcelPackage();
        var s = package.Workbook.Worksheets.Add("Sheet1");
        s.Cells[2, 1].Value = "#comment"; s.Cells[2, 2].Value = "id"; s.Cells[2, 3].Value = "value";
        var row = 5;
        foreach (var (id, value) in new[] { ("1", first), ("2", second), ("3", "keep") })
        {
            if (value == null) continue;
            s.Cells[row, 2].Value = id; s.Cells[row++, 3].Value = value;
        }
        package.SaveAs(new FileInfo(path));
        return path;
    }

    private static IList Entries(FileDiff diff) => (IList)Flatten.Invoke(null, new object[] { diff.Sheets.SelectMany(s => s.Rows).Where(r => !r.IsResolved).ToList() })!;
    private static string EntryRowKey(object entry) => (string)entry.GetType().GetProperty("RowKey")!.GetValue(entry)!;
    private static bool? Key(IList entries, ref int row, ref int col, ConsoleKey key, char ch = '\0')
    {
        object?[] args = { entries, row, col, new ConsoleKeyInfo(ch, key, false, false, false) };
        var result = (bool?)Handle.Invoke(null, args);
        row = (int)args[1]!; col = (int)args[2]!;
        return result;
    }
    public void Dispose() => Directory.Delete(root, true);
}
