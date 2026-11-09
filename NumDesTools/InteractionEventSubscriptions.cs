namespace NumDesTools;

// Excel/STA owned; retain only the events whose detach has not succeeded.
internal sealed class InteractionEventSubscriptions(
    params (System.Action Add, System.Action Remove)[] events
)
{
    private readonly bool[] _attached = new bool[events.Length];
    private readonly bool[] _uncertain = new bool[events.Length];
    private readonly bool[] _inFlight = new bool[events.Length];
    private bool _attaching;
    private bool _retired;

    internal IReadOnlyList<Exception> DetachFailures { get; private set; } = Array.Empty<Exception>();
    internal bool HasPendingCleanup => _attached.Any(value => value) || _inFlight.Any(value => value);

    // false never authorizes the caller to publish an active lifetime. A Stop
    // during Add retires THIS attempt; a reentrant Attach cannot revive it.
    internal bool Attach()
    {
        if (_attaching || _inFlight.Any(value => value) || _uncertain.Any(value => value))
            return false;
        _attaching = true;
        _retired = false;
        try
        {
            for (var i = 0; i < events.Length && !_retired; i++)
            {
                if (_attached[i])
                    continue;
                _inFlight[i] = true;
                try
                {
                    events[i].Add();
                    _attached[i] = true;
                }
                catch
                {
                    // COM add accessors may register before throwing. Do not
                    // forget or re-add this slot until removal is confirmed.
                    _attached[i] = true;
                    _uncertain[i] = true;
                    throw;
                }
                finally
                {
                    _inFlight[i] = false;
                }
            }
            if (_retired)
                TryDetach(); // Add has returned: finish the deferred removal.
            return !_retired;
        }
        catch
        {
            if (_retired)
                TryDetach();
            throw; // Cleanup refusal must never replace the original Add error.
        }
        finally
        {
            _attaching = false;
        }
    }

    internal bool TryDetach()
    {
        _retired = true;
        var complete = true;
        List<Exception>? failures = null;
        for (var i = 0; i < events.Length; i++)
        {
            if (_inFlight[i])
            {
                complete = false; // Keep the ledger AND its application owner.
                continue;
            }
            if (!_attached[i])
                continue;
            _inFlight[i] = true;
            try
            {
                events[i].Remove();
                _attached[i] = false;
                _uncertain[i] = false;
            }
            catch (Exception ex)
            {
                complete = false;
                (failures ??= []).Add(ex);
                System.Diagnostics.Trace.WriteLine(ex);
            }
            finally
            {
                _inFlight[i] = false;
            }
        }
        DetachFailures = failures ?? (IReadOnlyList<Exception>)Array.Empty<Exception>();
        return complete;
    }
}
