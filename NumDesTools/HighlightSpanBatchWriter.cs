namespace NumDesTools;

internal static class HighlightSpanBatchWriter
{
    internal static void Write<T>(
        IReadOnlyList<HighlightSpan> spans,
        HighlightFill color,
        Func<HighlightSpan, T> resolve,
        Func<T, T, T> union,
        System.Action<T, HighlightFill> setFill
    )
        where T : class
    {
        const int maxAreas = 32;
        for (var start = 0; start < spans.Count; start += maxAreas)
        {
            var end = Math.Min(start + maxAreas, spans.Count);
            try
            {
                T? batch = null;
                for (var i = start; i < end; i++)
                {
                    var range = resolve(spans[i]);
                    batch = batch is null ? range : union(batch, range);
                }
                setFill(batch!, color);
            }
            catch
            {
                for (var i = start; i < end; i++)
                    try
                    {
                        setFill(resolve(spans[i]), color);
                    }
                    catch
                    { /* a closed cell must not prevent other originals restoring */
                    }
            }
        }
    }
}
