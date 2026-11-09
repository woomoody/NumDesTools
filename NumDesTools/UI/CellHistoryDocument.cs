using System.Windows;
using System.Windows.Documents;
using FontFamily = System.Windows.Media.FontFamily;

namespace NumDesTools.UI;

internal sealed class CellHistoryDocument
{
    private readonly List<CellHistoryEntry> _entries = [];
    internal FlowDocument Document { get; } = CreateDocument();

    private static FlowDocument CreateDocument()
    {
        var doc = new FlowDocument
        {
            FontFamily = new FontFamily("微软雅黑"),
            FontSize = 12,
            PagePadding = new Thickness(0),
        };
        doc.SetResourceReference(TextElement.ForegroundProperty, "TextFillColorPrimaryBrush");
        return doc;
    }

    internal void SetEntries(IReadOnlyList<CellHistoryEntry> entries)
    {
        if (entries.Count < _entries.Count)
            Clear();
        for (var i = 0; i < _entries.Count; i++)
            if (_entries[i] != entries[i])
            {
                Clear();
                break;
            }
        for (int i = _entries.Count; i < entries.Count; i++)
        {
            var entry = entries[i];
            _entries.Add(entry);
            var sha = entry.Sha.Length >= 8 ? entry.Sha[..8] : entry.Sha;

            var header = new Paragraph { Margin = new Thickness(0, i == 0 ? 0 : 6, 0, 0) };
            AddRun(header, $"[{i + 1}] {entry.Date}  {entry.Author}", "HistoryTextBrush");
            if (!string.IsNullOrEmpty(sha))
                AddRun(header, $"  {sha}", "HistoryTextBrush");
            if (!string.IsNullOrEmpty(entry.NewBranch))
                AddRun(header, $"  [新:{entry.NewBranch}]", "TextFillColorSecondaryBrush");
            Document.Blocks.Add(header);

            var message = new Paragraph { Margin = new Thickness(0) };
            AddRun(message, $"    {Shorten(entry.Msg, 40)}", "TextFillColorPrimaryBrush");
            Document.Blocks.Add(message);

            var values = new Paragraph { Margin = new Thickness(0) };
            AddRun(values, "    旧值: ", "OursTextBrush");
            AddRun(values, Shorten(entry.OldVal, 60), "OursTextBrush");
            if (!string.IsNullOrEmpty(entry.OldBranch))
                AddRun(values, $" [旧:{entry.OldBranch}]", "TextFillColorSecondaryBrush");
            AddRun(values, "  →  ", "TextFillColorSecondaryBrush");
            AddRun(values, "新值: ", "TheirsTextBrush");
            AddRun(values, Shorten(entry.NewVal, 60), "TheirsTextBrush");
            Document.Blocks.Add(values);
        }
    }

    internal void Clear()
    {
        Document.Blocks.Clear();
        _entries.Clear();
    }

    private static void AddRun(Paragraph paragraph, string text, string resourceKey)
    {
        var run = new Run(text);
        run.SetResourceReference(TextElement.ForegroundProperty, resourceKey);
        paragraph.Inlines.Add(run);
    }

    private static string Shorten(string value, int maxLength) =>
        value.Length > maxLength ? value[..maxLength] + "…" : value;
}
