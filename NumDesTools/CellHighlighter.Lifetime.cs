namespace NumDesTools;

internal static partial class CellHighlighter
{
    internal static void ReleaseSnapshot()
    {
        _session?.Discard();
        _session = null;
        _surface = null;
    }
}
