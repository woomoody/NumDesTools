using System;
using System.Threading;
using System.Threading.Tasks;

namespace NumDesTools;

/// <summary>
/// A one-shot, cancellable owner callback. Waiting never touches UI/COM; all owner
/// and visibility checks run inside the supplied macro queue, immediately before mutation.
/// Cancellation drops captured pane/content/application delegates even if that queue never drains.
/// </summary>
internal sealed class NumDesCtpDeferredAction
{
    private readonly object _gate = new();
    private readonly CancellationTokenSource _delayCancellation = new();
    private readonly System.Action<Exception> _report;
    private Func<bool>? _isCurrent;
    private Func<bool>? _isClosed;
    private System.Action? _action;
    private bool _cancelled;
    private bool _delayFinished;

    internal NumDesCtpDeferredAction(
        Func<bool> isCurrent,
        Func<bool> isClosed,
        System.Action action,
        System.Action<Exception> report
    )
    {
        _isCurrent = isCurrent;
        _isClosed = isClosed;
        _action = action;
        _report = report;
    }

    internal void Cancel()
    {
        lock (_gate)
        {
            _cancelled = true;
            _isCurrent = null;
            _isClosed = null;
            _action = null;
            if (!_delayFinished)
                _delayCancellation.Cancel();
        }
    }

    internal async Task QueueAfterAsync(Func<Task> delay, System.Action<System.Action> enqueue)
    {
        try
        {
            CancellationToken token;
            lock (_gate)
            {
                if (_action == null)
                    return;
                token = _delayCancellation.Token;
            }
            await delay().WaitAsync(token).ConfigureAwait(false);
            lock (_gate)
                if (_action == null)
                    return;
            enqueue(Run);
        }
        catch (OperationCanceledException) when (Volatile.Read(ref _cancelled))
        {
            // Retirement is a cancellation, not a successful close or an access failure.
        }
        catch (Exception ex)
        {
            Cancel();
            _report(ex);
        }
        finally
        {
            lock (_gate)
            {
                _delayFinished = true;
                _delayCancellation.Dispose();
            }
        }
    }

    private void Run()
    {
        Func<bool>? isCurrent;
        Func<bool>? isClosed;
        System.Action? action;
        lock (_gate)
        {
            isCurrent = _isCurrent;
            isClosed = _isClosed;
            action = _action;
            _isCurrent = null;
            _isClosed = null;
            _action = null;
        }
        if (action == null)
            return;
        try
        {
            // Visibility/owner access may itself re-enter the host and retire this pane.
            if (isCurrent!() && isClosed!() && isCurrent())
                lock (_gate)
                    if (!_cancelled)
                        action();
        }
        catch (Exception ex)
        {
            _report(ex);
        }
    }
}
