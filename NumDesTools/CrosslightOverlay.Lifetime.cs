using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;

namespace NumDesTools;

internal sealed partial class CrosslightOverlay : ICrosslightStaOwner
{
    internal static Func<CrosslightOverlay> Create = () => new CrosslightOverlay();
    internal static CrosslightOverlay? Existing => Volatile.Read(ref _instance);
    private readonly Queue<System.Action> _startupWork = new();
    private readonly TaskCompletionSource<bool> _staExited = new(
        TaskCreationOptions.RunContinuationsAsynchronously
    );
    private CrosslightStaTermination? _termination;
    private volatile bool _controlledExited;
    private bool _pumpReturning;
    private TaskCompletionSource<bool>? _exitAttempt;
    private readonly ICrosslightStaOwner? _controlledOwner;
    private readonly Func<CrosslightWinEventCallback, IntPtr>? _controlledInstall;
    private readonly Func<IntPtr, bool>? _controlledUnhook;
    private CrosslightWinEventHookLifetime? _hook;
    private volatile bool _disposeRequested;
    private int _generation;
    private uint _nativeOwnerThread;

    [DllImport("kernel32.dll")]
    private static extern uint GetCurrentThreadId();

    // Controlled no-window owner for source-linked lifetime tests; no Excel/native hook is constructed.
    internal CrosslightOverlay(
        ICrosslightStaOwner owner,
        Func<CrosslightWinEventCallback, IntPtr> install,
        Func<IntPtr, bool> unhook
    )
    {
        _controlledOwner = owner;
        _controlledInstall = install;
        _controlledUnhook = unhook;
    }

    internal string LifetimeStatus =>
        $"generation={_generation} retiring={_disposeRequested} sta-exited={(_controlledOwner is null ? _termination?.ThreadEnded == true : _controlledExited)} pump-returned={_termination?.PumpHasReturned} owner-native={_nativeOwnerThread} hook={_hook?.Status}";

    internal void Bind(
        int generation,
        Func<CrosslightWinEventCallback, IntPtr> install,
        Func<IntPtr, bool> unhook,
        System.Action<uint, IntPtr, int, int, uint, uint, IntPtr> callback
    )
    {
        _generation = generation;
        _hook = new(
            this,
            _controlledInstall ?? install,
            _controlledUnhook ?? unhook,
            callback,
            message => PluginLog.Write($"{message} generation={generation}"),
            _controlledOwner is null ? GetCurrentThreadId : null
        );
        TryPost(() =>
        {
            if (_bandForm is { } form)
                form.Generation = generation;
        });
        _hook.Start();
    }

    private void StartStaOwner()
    {
        lock (_staLock)
        {
            if (_staThread is not null || _disposeRequested || _controlledOwner is not null)
                return;
            _staThread = new Thread(RunStaOwner)
            {
                IsBackground = true,
                Name = "CrosslightOverlay-STA",
            };
            _staThread.SetApartmentState(ApartmentState.STA);
            if (ExecutionContext.IsFlowSuppressed())
                _staThread.Start();
            else
            {
                using (ExecutionContext.SuppressFlow())
                    _staThread.Start();
            }
        }
    }

    private void RunStaOwner()
    {
        var cleanExit = false;
        try
        {
            _nativeOwnerThread = GetCurrentThreadId();
            _termination = new(_staExited, PluginLog.Write);
            _termination.TrackCurrentThread();
            PluginLog.Write($"[crosslight-lifetime] sta-started owner-native={_nativeOwnerThread}");
            if (!_disposeRequested)
            {
                var form = new RowColBandForm();
                lock (_staLock)
                {
                    _bandForm = form;
                    while (_startupWork.Count > 0)
                        form.BeginInvoke(_startupWork.Dequeue());
                }
                System.Windows.Forms.Application.Run();
            }
            else
            {
                // Disable won the startup race: drain only retirement work, without creating a form.
                while (true)
                {
                    System.Action pending;
                    lock (_staLock)
                    {
                        if (_startupWork.Count == 0)
                        {
                            _pumpReturning = true;
                            break;
                        }
                        pending = _startupWork.Dequeue();
                    }
                    pending();
                }
            }
            cleanExit = true;
        }
        catch (Exception ex)
        {
            PluginLog.Write(
                $"[crosslight-lifetime] sta-failed owner-native={_nativeOwnerThread} {ex}"
            );
        }
        finally
        {
            try
            {
                _bandForm?.Dispose();
            }
            catch (Exception ex)
            {
                cleanExit = false;
                PluginLog.Write($"[crosslight-lifetime] form-dispose-failed {ex}");
            }
            _bandForm = null;
            lock (_staLock)
                _pumpReturning = true;
            _termination?.PumpReturned(cleanExit);
        }
    }

    public bool TryPost(System.Action action)
    {
        System.Action guarded = () =>
        {
            try
            {
                action();
            }
            catch (Exception ex)
            {
                PluginLog.Write($"[crosslight-lifetime] owner-action-failed {ex}");
            }
        };
        if (_controlledOwner is not null)
            return _controlledOwner.TryPost(guarded);
        lock (_staLock)
        {
            if (_staExited.Task.IsCompleted || _pumpReturning)
                return false;
            try
            {
                if (_bandForm is { IsDisposed: false } form)
                    form.BeginInvoke(guarded);
                else
                    _startupWork.Enqueue(guarded);
                return true;
            }
            catch (Exception ex)
            {
                PluginLog.Write($"[crosslight-lifetime] owner-post-failed {ex}");
                return false;
            }
        }
    }

    internal void PostDisplay(System.Action display)
    {
        var generation = _generation;
        if (_disposeRequested)
            return;
        TryPost(() =>
            CrosslightController.RunCurrent(
                generation,
                () =>
                {
                    if (!_disposeRequested)
                        display();
                }
            )
        );
    }

    public void ClearCross() => TryPost(() => _bandForm?.HideBands());

    public void BeginInvokeOnSta(System.Action action) => TryPost(action);

    public async Task<bool> ConfirmTerminatedAsync()
    {
        if (_controlledOwner is not null)
        {
            var complete = await _controlledOwner.ConfirmTerminatedAsync().ConfigureAwait(false);
            if (complete)
            {
                _controlledExited = true;
                _staExited.TrySetResult(true);
            }
            return complete;
        }
        Task<bool> evidence;
        lock (_staLock)
        {
            // A returning cancelled-startup queue may already reject all new posts.
            // Merely returning the pump is not proof: await the registered OS-thread wait.
            if (!_pumpReturning && !_staExited.Task.IsCompleted)
                return false;
            evidence = _staExited.Task;
        }
        return await evidence.ConfigureAwait(false);
    }

    public Task<bool> ExitAsync()
    {
        TaskCompletionSource<bool> attempt;
        lock (_staLock)
        {
            if (_staExited.Task.IsCompleted)
                return _staExited.Task;
            if (_exitAttempt is not null && !_exitAttempt.Task.IsCompleted)
                return _exitAttempt.Task;
            attempt = _exitAttempt = new(TaskCreationOptions.RunContinuationsAsynchronously);
        }
        try
        {
            if (!TryPost(() => _ = CloseOwnerOnStaAsync(attempt)))
            {
                lock (_staLock)
                {
                    if (_pumpReturning)
                        _ = ConfirmOwnerExitAsync(_staExited.Task, attempt);
                    else
                        attempt.TrySetResult(false);
                }
            }
        }
        catch (Exception ex)
        {
            PluginLog.Write($"[crosslight-lifetime] owner-exit-post-failed {ex}");
            attempt.TrySetResult(false);
        }
        return attempt.Task;
    }

    private async Task CloseOwnerOnStaAsync(TaskCompletionSource<bool> attempt)
    {
        try
        {
            if (_controlledOwner is not null)
            {
                await ConfirmOwnerExitAsync(_controlledOwner.ExitAsync(), attempt)
                    .ConfigureAwait(false);
                return;
            }
            // A cancelled startup has no Form/WinForms context to close; its bounded queue simply drains.
            if (_bandForm is { } form)
            {
                form.Close();
                System.Windows.Forms.Application.ExitThread();
            }
            await ConfirmOwnerExitAsync(_staExited.Task, attempt).ConfigureAwait(false);
        }
        catch (Exception ex)
        {
            PluginLog.Write($"[crosslight-lifetime] owner-exit-failed {ex}");
            attempt.TrySetResult(false); // preserve the owner/callback and permit an explicit retry
        }
    }

    private async Task ConfirmOwnerExitAsync(Task<bool> exited, TaskCompletionSource<bool> attempt)
    {
        var complete = await exited.ConfigureAwait(false);
        if (complete && _controlledOwner is not null)
        {
            _controlledExited = true;
            _staExited.TrySetResult(true);
        }
        attempt.TrySetResult(complete);
    }

    internal async Task<bool> RetireAsync()
    {
        _disposeRequested = true;
        CrosslightController.InvalidateOwner(_generation);
        ClearCross();
        var complete = _hook is not null
            ? await _hook.StopAsync().ConfigureAwait(false)
            : await ExitAsync().ConfigureAwait(false);
        if (complete)
        {
            lock (_instanceLock)
                if (ReferenceEquals(_instance, this))
                    _instance = null;
        }
        PluginLog.Write(
            $"[crosslight-lifetime] overlay-retirement complete={complete} {LifetimeStatus}"
        );
        return complete;
    }

    public void Dispose() => _ = RetireAsync();

    internal static Task<bool> DisposeInstanceAsync() =>
        Existing?.RetireAsync() ?? Task.FromResult(true);

    public static void DisposeInstance() => _ = DisposeInstanceAsync();

    private sealed partial class RowColBandForm
    {
        internal int Generation;

        private void OnFocusCheck(object? sender, EventArgs e) =>
            CrosslightController.RunCurrent(Generation, () => CheckFocus(sender, e));
    }
}
