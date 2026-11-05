namespace NumDesTools.Threading;

/// <summary>
/// Serializes acceptance of late results per logical target. Generations are never reused after
/// completion, so an earlier request cannot become current again after a newer one finishes.
/// </summary>
public sealed class LatestRequestGate<TKey>
    where TKey : notnull
{
    private readonly object _sync = new();
    private readonly Dictionary<TKey, long> _current;
    private long _generation;

    public LatestRequestGate(IEqualityComparer<TKey>? comparer = null) =>
        _current = new Dictionary<TKey, long>(comparer);

    public long Begin(TKey key)
    {
        lock (_sync)
        {
            var version = checked(++_generation);
            _current[key] = version;
            return version;
        }
    }

    public bool IsCurrent(TKey key, long version)
    {
        lock (_sync)
            return _current.TryGetValue(key, out var current) && current == version;
    }

    public bool TryApply(TKey key, long version, Action apply)
    {
        ArgumentNullException.ThrowIfNull(apply);
        lock (_sync)
        {
            if (!_current.TryGetValue(key, out var current) || current != version)
                return false;
            apply();
            return true;
        }
    }

    public bool Complete(TKey key, long version)
    {
        lock (_sync)
        {
            if (!_current.TryGetValue(key, out var current) || current != version)
                return false;
            return _current.Remove(key);
        }
    }

    public void CancelAll()
    {
        lock (_sync)
            _current.Clear();
    }
}
