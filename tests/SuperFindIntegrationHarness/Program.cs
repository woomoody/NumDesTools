using System.Reflection;
using System.Windows;
using ICSharpCode.AvalonEdit;

namespace NumDesTools.UI
{
    internal static class MahAppsHelper
    {
        public static void EnsureInitialized() { }
        public static void SetExcelOwner(Window window) { }
    }
}

// Replaces only ShowDialog/Excel owner. It drives the real production window handlers.
public sealed class SuperFindAndReplaceWindow
{
    public static string Scenario = "";
    private readonly NumDesTools.UI.SuperFindAndReplaceWindow _actual;
    public SuperFindAndReplaceWindow(List<dynamic> texts) => _actual = new(texts);
    public List<string> UpdatedTexts => _actual.UpdatedTexts;
    public bool? ShowDialog()
    {
        var flags = BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic;
        var editor = (TextEditor)typeof(NumDesTools.UI.SuperFindAndReplaceWindow).GetField("TextEditor", flags)!.GetValue(_actual)!;
        if (Scenario == "replace")
        {
            editor.Select(0, 3);
            var box = (System.Windows.Controls.TextBox)typeof(NumDesTools.UI.SuperFindAndReplaceWindow).GetField("ReplaceTextBox", flags)!.GetValue(_actual)!;
            box.Text = "bar";
            typeof(NumDesTools.UI.SuperFindAndReplaceWindow).GetMethod("ReplaceAll_Click", flags)!.Invoke(_actual, new object?[] { _actual, new RoutedEventArgs() });
        }
        else if (Scenario == "moved")
        {
            editor.Document.Remove(4, 1);
            editor.Document.Insert(5, "\n");
        }
        else return false;
        try { typeof(NumDesTools.UI.SuperFindAndReplaceWindow).GetMethod("Confirm_Click", flags)!.Invoke(_actual, new object?[] { _actual, new RoutedEventArgs() }); }
        catch (TargetInvocationException e) when (e.InnerException is InvalidOperationException) { }
        return _actual.UpdatedTexts != null;
    }
}
internal static class IntegrationProgram
{
    [STAThread]
    private static int Main(string[] args)
    {
        _ = new Application { ShutdownMode = ShutdownMode.OnExplicitShutdown };
        var scenario = args.Single(); SuperFindAndReplaceWindow.Scenario = scenario;
        var selection = new Range();
        var a = new Range { Text = scenario == "moved" ? "left" : "foo", Row = 1, Worksheet = selection.Worksheet };
        var b = new Range { Text = scenario == "moved" ? "right" : "foo", Row = 2, Worksheet = selection.Worksheet };
        a.Seed((string)a.Text); b.Seed((string)b.Text); selection.Cells.AddRange(new[] { a, b });
        NumDesAddIn.App.Selection = selection; NumDesAddIn.SuperFindAndReplace();
        bool ok = scenario == "replace"
            ? Equals(a.Value2,"bar") && Equals(b.Value2,"bar") && a.Writes == 1 && b.Writes == 1
            : a.Writes == 0 && b.Writes == 0;
        Console.WriteLine($"{scenario}: a={a.Value2}/{a.Writes} b={b.Value2}/{b.Writes} {(ok ? "PASS" : "FAIL")}");
        return ok ? 0 : 1;
    }
}
