using System.Reflection;
using System.Windows;
using ICSharpCode.AvalonEdit;
using NumDesTools.UI;

namespace NumDesTools.UI
{
    internal static class MahAppsHelper
    {
        public static void EnsureInitialized() { }
        public static void SetExcelOwner(Window window) { }
    }
}
internal static class Program
{
    [STAThread]
    private static int Main(string[] args)
    {
        _ = new Application { ShutdownMode = ShutdownMode.OnExplicitShutdown };
        var scenario = args.FirstOrDefault() ?? "moved";
        var window = new SuperFindAndReplaceWindow(scenario == "replace" ? new List<dynamic> { "foo", "foo" } : scenario == "multiple-boundaries" ? new List<dynamic> { "left", "", "right" } : new List<dynamic> { "left", "right" });
        var field = typeof(SuperFindAndReplaceWindow).GetField("TextEditor", BindingFlags.Instance | BindingFlags.NonPublic | BindingFlags.Public);
        if (field?.GetValue(window) is not TextEditor editor)
        {
            Console.WriteLine("FAIL: no testable editing boundary");
            return 1;
        }
        if (scenario == "replace")
        {
            editor.Select(0, 3);
            var replaceBox = (System.Windows.Controls.TextBox)typeof(SuperFindAndReplaceWindow)
                .GetField("ReplaceTextBox", BindingFlags.Instance | BindingFlags.NonPublic | BindingFlags.Public)!.GetValue(window)!;
            replaceBox.Text = "bar";
            typeof(SuperFindAndReplaceWindow).GetMethod("ReplaceAll_Click", BindingFlags.Instance | BindingFlags.NonPublic)!
                .Invoke(window, new object?[] { window, new RoutedEventArgs() });
        }
        else if (scenario == "undo-boundary" || scenario == "redo-boundary" || scenario == "redo-undo-boundary")
        {
            editor.Document.Insert(0, "edited ");
            editor.Document.Remove("edited left".Length, 1);
            editor.Undo();
            if (editor.Text != "edited left\nright")
                throw new Exception("Undo did not restore the separator while retaining the text edit");
            if (scenario != "undo-boundary") editor.Redo();
            if (scenario == "redo-undo-boundary") editor.Undo();
        }
        else if (scenario == "multi-unsafe-undo")
        {
            editor.Document.Remove(4, 1); editor.Document.Insert(2, "\n");
            editor.Undo(); // The earlier deletion is still in effect.
        }
        else if (scenario == "text-after-unsafe")
        {
            editor.Document.Remove(4, 1); editor.Document.Insert(0, "!");
            editor.Undo(); editor.Undo();
        }
        else if (scenario == "recreated")
        {
            editor.Document.Remove(4, 1);
            editor.Document.Insert(4, "\n");
            if (editor.Text != "left\nright") throw new Exception("Text not restored");
        }
        else if (scenario == "partial-undo" || scenario == "move-undo" || scenario == "unsafe-branch")
        {
            editor.Document.Remove(4, 1);
            editor.Document.Insert(5, "\n");
            editor.Undo();
            if (scenario == "move-undo") editor.Undo();
            if (scenario == "unsafe-branch") editor.Document.Insert(0, "new ");
        }
        else if (scenario == "grouped-undo" || scenario == "grouped-redo")
        {
            editor.Document.Insert(0, "!");
            editor.Document.BeginUpdate();
            try { editor.Document.Remove(5, 1); editor.Document.Insert(6, "\n"); }
            finally { editor.Document.EndUpdate(); }
            editor.Undo();
            if (editor.Text != "!left\nright") throw new Exception("Grouped undo failed");
            if (scenario == "grouped-redo") editor.Redo();
        }
        else if (scenario == "multiple-boundaries")
        {
            editor.Document.Insert(0, "!"); editor.Document.Remove(5, 1); editor.Undo();
        }
        else if (scenario == "branch")
        {
            editor.Document.Remove(4, 1); editor.Undo(); editor.Document.Insert(0, "new ");
            if (editor.Document.UndoStack.CanRedo) throw new Exception("Redo not discarded");
        }
        else if (scenario == "insert-cr" || scenario == "insert-undo")
        {
            editor.Document.Insert(2, scenario == "insert-cr" ? "\r" : "\r\n");
            if (scenario == "insert-undo") editor.Undo();
        }
        else
        {
            // Exact edit trajectory: remove the separator, then insert it one character later.
            editor.Document.Remove(4, 1);
            editor.Document.Insert(5, "\n");
            if (editor.Text != "leftr\night") throw new Exception("Separator did not move");
            if (scenario == "reset")
            {
                typeof(SuperFindAndReplaceWindow).GetMethod("Reset_Click", BindingFlags.Instance | BindingFlags.NonPublic)!
                    .Invoke(window, new object?[] { window, new RoutedEventArgs() });
                if (editor.Document.UndoStack.CanUndo) throw new Exception("Reset did not clear undo history");
            }
        }
        try
        {
            typeof(SuperFindAndReplaceWindow).GetMethod("Confirm_Click", BindingFlags.Instance | BindingFlags.NonPublic)!
                .Invoke(window, new object?[] { window, new RoutedEventArgs() });
        }
        catch (TargetInvocationException ex) when (ex.InnerException is InvalidOperationException && window.UpdatedTexts != null) { }
        var values = window.UpdatedTexts;
        Console.WriteLine("Confirmed actual UI values: " + string.Join(" | ", values ?? new()));
        var safe = scenario == "replace"
            ? values != null && values.SequenceEqual(new[] { "bar", "bar" })
            : scenario == "undo-boundary" || scenario == "redo-undo-boundary" ? values != null && values.SequenceEqual(new[] { "edited left", "right" })
            : scenario == "branch" ? values != null && values.SequenceEqual(new[] { "new left", "right" })
            : scenario == "grouped-undo" ? values != null && values.SequenceEqual(new[] { "!left", "right" })
            : scenario == "multiple-boundaries" ? values != null && values.SequenceEqual(new[] { "!left", "", "right" })
            : scenario == "reset" || scenario == "move-undo" || scenario == "insert-undo" || scenario == "text-after-unsafe" ? values != null && values.SequenceEqual(new[] { "left", "right" })
            : values == null;
        Console.WriteLine(scenario + (safe ? ": PASS" : ": FAIL"));
        return safe ? 0 : 1;
    }
}
