namespace NumDesTools;

/// <summary>
/// One export task's lazy ID indexes. Reuse across AnalyzeWildcard/CollectRow calls, then
/// release the context with the task. Source ID lists must remain unchanged during that task.
/// No static cache, numeric normalization, or copy of the source strings is retained.
/// </summary>
internal sealed class LteCollectRowContext
{
    private readonly Dictionary<List<string>, Dictionary<string, int>> _indexes = new(
        ReferenceEqualityComparer.Instance
    );

    public LteCollectRowContext() { }

    internal int IndexBuildCount => _indexes.Count;

    internal int FindFirst(List<string> ids, string id)
    {
        // Missing columns use a fresh empty fallback list in CollectRow; never retain it.
        if (ids.Count == 0)
            return -1;
        if (!_indexes.TryGetValue(ids, out var index))
        {
            index = new Dictionary<string, int>(ids.Count, StringComparer.Ordinal);
            for (var row = 0; row < ids.Count; row++)
            {
                if (ids[row] is { } key)
                    index.TryAdd(key, row); // Preserve FindIndex's first duplicate, including "".
            }
            _indexes.Add(ids, index);
        }
        return index.GetValueOrDefault(id, -1);
    }
}
