namespace NumDesTools;

public partial class NumDesAddIn
{
    internal static bool TrySearchForDisplay(
        Func<List<(string, string, int, int)>> search,
        out List<(string, string, int, int)> matches,
        Action<string>? report = null
    )
    {
        report ??= message => System.Windows.MessageBox.Show(message, "搜索提示");
        try
        {
            matches = search();
            return true;
        }
        catch (ExcelIndex.IncompleteIndexException error)
        {
            PluginLog.Write(error.Message);
            report(error.Message);
            matches = error.Matches;
            // Empty partial results must not reach the caller's normal "no match" message.
            return matches.Count > 0;
        }
        catch (InvalidOperationException error)
        {
            PluginLog.Write(error.Message);
            report(error.Message);
            matches = [];
            return false;
        }
    }
}
