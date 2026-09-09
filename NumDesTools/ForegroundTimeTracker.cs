namespace NumDesTools;

internal sealed class ForegroundTimeTracker
{
    private TimeSpan _continuousForeground;

    internal bool Advance(bool isForeground, TimeSpan elapsed, TimeSpan threshold)
    {
        if (!isForeground)
        {
            _continuousForeground = TimeSpan.Zero;
            return false;
        }

        if (elapsed > TimeSpan.Zero)
            _continuousForeground += elapsed;
        return _continuousForeground >= threshold;
    }

    internal void Reset() => _continuousForeground = TimeSpan.Zero;
}
