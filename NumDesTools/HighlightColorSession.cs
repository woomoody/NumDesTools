namespace NumDesTools;

internal readonly record struct HighlightCell(int Row, int Column);

internal readonly record struct HighlightSpan(int Row, int FirstColumn, int LastColumn);

internal readonly record struct HighlightFill(bool None, int Color);

// Host-independent color lifetime; every refresh captures current formatting.
internal sealed class HighlightColorSession(
    Func<HighlightCell, HighlightFill> read,
    Action<IReadOnlyList<HighlightSpan>, HighlightFill> write
)
{
    private readonly Dictionary<HighlightCell, HighlightFill> _original = [];
    private HighlightFill _applied;

    internal bool HasPendingRestoration => _original.Count != 0;

    // Only the owner may abandon a destroyed worksheet or a final add-in shutdown.
    internal void Discard() => _original.Clear();

    internal void Refresh(IEnumerable<HighlightCell> cells, HighlightFill color)
    {
        Clear();
        if (HasPendingRestoration)
            return; // Never replace an unrestored original with the temporary highlight.
        _applied = color;
        foreach (var cell in cells.Distinct())
            _original[cell] = read(cell);
        WriteCells(_original.Keys, color);
    }

    internal void Clear()
    {
        var unchanged = new List<KeyValuePair<HighlightCell, HighlightFill>>();
        foreach (var entry in _original.ToArray())
        {
            try
            {
                if (read(entry.Key) != _applied || entry.Value == _applied)
                    _original.Remove(entry.Key); // Restored already, or explicitly reformatted.
                else
                    unchanged.Add(entry);
            }
            catch
            { /* A temporary read refusal is not proof that the owner was destroyed. */
            }
        }
        foreach (var group in unchanged.GroupBy(p => p.Value))
        {
            try
            {
                WriteCells(group.Select(p => p.Key), group.Key);
            }
            catch
            { /* Retain originals when a surface reports a temporary write refusal. */
            }
            // Batch writers can partially succeed or swallow a fallback refusal. Retire
            // only confirmed restorations; the owner holds at most one viewport snapshot.
            foreach (var entry in group)
            {
                try
                {
                    if (read(entry.Key) != _applied)
                        _original.Remove(entry.Key);
                }
                catch
                { /* Retry while the owning worksheet is still open. */
                }
            }
        }
    }

    private void WriteCells(IEnumerable<HighlightCell> cells, HighlightFill color)
    {
        var spans = new List<HighlightSpan>();
        foreach (var cell in cells.OrderBy(c => c.Row).ThenBy(c => c.Column))
        {
            if (
                spans.Count > 0
                && spans[^1].Row == cell.Row
                && spans[^1].LastColumn + 1 == cell.Column
            )
                spans[^1] = spans[^1] with { LastColumn = cell.Column };
            else
                spans.Add(new(cell.Row, cell.Column, cell.Column));
        }
        if (spans.Count > 0)
            write(spans, color);
    }
}
