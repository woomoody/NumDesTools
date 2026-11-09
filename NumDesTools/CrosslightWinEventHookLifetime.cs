using System;
using System.Runtime.InteropServices;
using System.Threading.Tasks;

namespace NumDesTools;

internal interface ICrosslightStaOwner
{
    bool TryPost(System.Action action);

    // TRUE confirms owned UI cleanup and native OS-thread termination, never a queued marker.
    Task<bool> ExitAsync();

    // Evidence only: must not close a live owner or alter native registration.
    // FALSE means no proof; pending may wait only for an independently ending owner's native signal.
    Task<bool> ConfirmTerminatedAsync() => Task.FromResult(false);
}

internal delegate void CrosslightWinEventCallback(
    IntPtr hook,
    uint eventType,
    IntPtr hwnd,
    int idObject,
    int idChild,
    uint eventThread,
    uint eventTime
);

internal sealed record CrosslightHookStatus(
    string Phase,
    IntPtr Handle,
    int OwnerManagedThreadId,
    uint OwnerNativeThreadId,
    bool CallbackRooted,
    string? Failure
);

// One registration, one owner. Failed retirement retains the handle, callback and owner for retry.
internal sealed class CrosslightWinEventHookLifetime(
    ICrosslightStaOwner owner,
    Func<CrosslightWinEventCallback, IntPtr> install,
    Func<IntPtr, bool> unhook,
    System.Action<uint, IntPtr, int, int, uint, uint, IntPtr> onEvent,
    System.Action<string>? log = null,
    Func<uint>? nativeThreadId = null
)
{
    private readonly object _gate = new();
    private IntPtr _handle;
    private CrosslightWinEventCallback? _callback;
    private GCHandle _callbackRoot;
    private volatile bool _stopping;
    private bool _started;
    private bool _retired;
    private TaskCompletionSource<bool>? _stopAttempt;
    private int _ownerManaged;
    private uint _ownerNative;
    private string _phase = "new";
    private string? _failure;
    internal CrosslightHookStatus Status
    {
        get
        {
            lock (_gate)
                return new(
                    _phase,
                    _handle,
                    _ownerManaged,
                    _ownerNative,
                    _callbackRoot.IsAllocated,
                    _failure
                );
        }
    }

    internal void Start()
    {
        lock (_gate)
        {
            if (_started || _stopping)
                return;
            _started = true;
            Phase("install-queued");
        }
        try
        {
            if (!owner.TryPost(InstallOnOwner))
                lock (_gate)
                    Phase("install-dispatch-failed", "Owner refused posting.");
        }
        catch (Exception ex)
        {
            lock (_gate)
                Phase("install-dispatch-failed", ex.Message);
        }
    }

    private void InstallOnOwner()
    {
        try
        {
            CrosslightWinEventCallback callback;
            lock (_gate)
            {
                if (_stopping)
                    return;
                _ownerManaged = Environment.CurrentManagedThreadId;
                _ownerNative = nativeThreadId?.Invoke() ?? 0;
                callback = _callback = (h, e, w, o, c, t, ms) =>
                {
                    lock (_gate)
                    {
                        if (_stopping || h == IntPtr.Zero || h != _handle)
                            return;
                    }
                    // Never call a consumer while owning hook state: it may acquire WorkGate,
                    // whose Stop path must be able to acquire _gate without a lock inversion.
                    // The consumer's activation guard remains the execution/cancellation barrier.
                    try
                    {
                        onEvent(e, w, o, c, t, ms, h);
                    }
                    catch (Exception ex)
                    {
                        WriteLog($"callback-exception {ex.GetType().Name}: {ex.Message}");
                    }
                };
                _callbackRoot = GCHandle.Alloc(callback);
            }
            // Never hold the state lock across native work: Excel Stop only revokes and posts to this owner.
            var handle = install(callback);
            lock (_gate)
            {
                _handle = handle;
                if (handle != IntPtr.Zero)
                    Phase(_stopping ? "installed-retiring" : "installed");
                else
                {
                    ReleaseCallback();
                    Phase("install-failed", "SetWinEventHook returned zero.");
                }
            }
        }
        catch (Exception ex)
        {
            lock (_gate)
            {
                ReleaseCallback();
                Phase("install-failed", $"{ex.GetType().Name}: {ex.Message}");
            }
        }
    }

    internal Task<bool> StopAsync()
    {
        _stopping = true; // revoke even when the following owner dispatch fails
        TaskCompletionSource<bool> attempt;
        lock (_gate)
        {
            if (_stopAttempt is not null && (!_stopAttempt.Task.IsCompleted || _retired))
                return _stopAttempt.Task;
            attempt = _stopAttempt = new(TaskCreationOptions.RunContinuationsAsynchronously);
            Phase("stop-queued");
        }
        try
        {
            if (!owner.TryPost(() => _ = RemoveOnOwnerAsync(attempt)))
                _ = ConfirmTerminatedAfterPostFailureAsync(attempt, "Owner refused posting.");
        }
        catch (Exception ex)
        {
            _ = ConfirmTerminatedAfterPostFailureAsync(
                attempt,
                $"{ex.GetType().Name}: {ex.Message}"
            );
        }
        return attempt.Task;
    }

    private async Task RemoveOnOwnerAsync(TaskCompletionSource<bool> attempt)
    {
        try
        {
            IntPtr handle;
            lock (_gate)
                handle = _handle;
            if (handle != IntPtr.Zero)
            {
                var callerNative = nativeThreadId?.Invoke() ?? 0;
                if (
                    Environment.CurrentManagedThreadId != _ownerManaged
                    || callerNative != _ownerNative
                )
                {
                    Fail(attempt, "owner-mismatch-retained", $"caller-native={callerNative}");
                    return;
                }
                // This P/Invoke is serialized by the owner queue, not by a lock held against the Excel STA.
                var removed = unhook(handle);
                WriteLog(
                    $"UnhookWinEvent result={removed} owner-native={_ownerNative} caller-native={callerNative} handle={handle}"
                );
                if (!removed)
                {
                    Fail(attempt, "native-retained", "UnhookWinEvent returned false.");
                    return;
                }
                lock (_gate)
                    _handle = IntPtr.Zero;
            }
            // A dispatcher marker does not prove native notifications drained. Root until native thread exit.
            lock (_gate)
                Phase("owner-exit-pending");
            if (!await owner.ExitAsync().ConfigureAwait(false))
            {
                Fail(attempt, "owner-exit-retained", "Owner exit was not confirmed.");
                return;
            }
            CompleteRetirement(attempt);
        }
        catch (Exception ex)
        {
            Fail(attempt, "failure-retained", $"{ex.GetType().Name}: {ex.Message}");
        }
    }

    private async Task ConfirmTerminatedAfterPostFailureAsync(
        TaskCompletionSource<bool> attempt,
        string failure
    )
    {
        try
        {
            // Cancelled startup can drain/terminate before Stop gets to TryPost. Windows
            // removes that thread's hooks on termination; no cross-thread Unhook is legal.
            // General dispatch failure alone is NOT permission to exit an unhooked/live owner.
            if (await owner.ConfirmTerminatedAsync().ConfigureAwait(false))
                CompleteRetirement(attempt);
            else
                Fail(attempt, "dispatch-retained", failure);
        }
        catch (Exception ex)
        {
            Fail(
                attempt,
                "dispatch-retained",
                $"{failure} termination-proof={ex.GetType().Name}: {ex.Message}"
            );
        }
    }

    private void CompleteRetirement(TaskCompletionSource<bool> attempt)
    {
        lock (_gate)
        {
            _handle = IntPtr.Zero;
            ReleaseCallback();
            _retired = true;
            Phase("retired");
            attempt.TrySetResult(true);
        }
    }

    private void Fail(TaskCompletionSource<bool> attempt, string phase, string failure)
    {
        lock (_gate)
        {
            Phase(phase, failure);
            attempt.TrySetResult(false);
        }
    }

    private void ReleaseCallback()
    {
        if (_callbackRoot.IsAllocated)
            _callbackRoot.Free();
        _callback = null;
    }

    private void Phase(string phase, string? failure = null)
    {
        _phase = phase;
        _failure = failure;
        WriteLog(
            $"phase={phase} owner-managed={_ownerManaged} owner-native={_ownerNative} handle={_handle} callback-rooted={_callbackRoot.IsAllocated} failure={failure}"
        );
    }

    private void WriteLog(string message)
    {
        try
        {
            log?.Invoke("[crosslight-lifetime] " + message);
        }
        catch
        { /* Diagnostics cannot change ownership. */
        }
    }
}
