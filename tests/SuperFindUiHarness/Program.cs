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
        var window = new SuperFindAndReplaceWindow(scenario == "replace" ? new List<dynamic> { "foo", "foo" } : new List<dynamic> { "left", "right" });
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
        else
        {
            // Exact edit trajectory: remove the separator, then insert it one character later.
            editor.Document.Remove(4, 1);
            editor.Document.Insert(5, "\n");
            if (scenario == "reset")
                typeof(SuperFindAndReplaceWindow).GetMethod("Reset_Click", BindingFlags.Instance | BindingFlags.NonPublic)!
                    .Invoke(window, new object?[] { window, new RoutedEventArgs() });
        }
        try
        {
            typeof(SuperFindAndReplaceWindow).GetMethod("Confirm_Click", BindingFlags.Instance | BindingFlags.NonPublic)!
                .Invoke(window, new object?[] { window, new RoutedEventArgs() });
        }
        catch (TargetInvocationException ex) when (ex.InnerException is InvalidOperationException) { }
        var values = window.UpdatedTexts;
        Console.WriteLine("Confirmed actual UI values: " + string.Join(" | ", values ?? new()));
        var safe = scenario == "replace"
            ? values != null && values.SequenceEqual(new[] { "bar", "bar" })
            : scenario == "reset" ? values != null && values.SequenceEqual(new[] { "left", "right" })
            : values == null || values.SequenceEqual(new[] { "left", "right" });
        Console.WriteLine(safe ? "PASS" : "FAIL: moved separator changed cell mapping");
        return safe ? 0 : 1;
    }
}
