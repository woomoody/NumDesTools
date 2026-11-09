using System;
using System.ComponentModel;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using Microsoft.Win32.SafeHandles;

namespace NumDesTools;

// Observe the owned OS thread object once, without joining/polling it from Excel or its message loop.
internal sealed class CrosslightStaTermination(
    TaskCompletionSource<bool> completion,
    System.Action<string>? log = null
)
{
    private ThreadSignal? _signal;
    private RegisteredWaitHandle? _registration;
    private volatile bool _clean;
    private volatile bool _pumpReturned;
    private volatile bool _threadEnded;
    private uint _nativeThread;
    internal bool ThreadEnded => _threadEnded;
    internal bool PumpHasReturned => _pumpReturned;

    [DllImport("kernel32.dll")]
    private static extern uint GetCurrentThreadId();

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern SafeWaitHandle OpenThread(
        uint desiredAccess,
        bool inherit,
        uint threadId
    );

    internal void TrackCurrentThread()
    {
        _nativeThread = GetCurrentThreadId();
        var handle = OpenThread(
            0x00100000 /* SYNCHRONIZE only */
            ,
            false,
            _nativeThread
        );
        if (handle.IsInvalid)
        {
            var error = Marshal.GetLastPInvokeError();
            handle.Dispose();
            completion.TrySetResult(false);
            throw new Win32Exception(error, "Cannot observe the owned crosslight STA termination.");
        }
        _signal = new ThreadSignal(handle);
        try
        {
            _registration = ThreadPool.UnsafeRegisterWaitForSingleObject(
                _signal,
                (_, _) =>
                {
                    _threadEnded = true;
                    try
                    {
                        WriteLog(
                            $"[crosslight-lifetime] sta-thread-ended owner-native={_nativeThread} pump-returned={_pumpReturned} clean={_clean}"
                        );
                    }
                    finally
                    {
                        _registration?.Unregister(null);
                        _signal.Dispose();
                        completion.TrySetResult(_pumpReturned && _clean);
                    }
                },
                null,
                Timeout.Infinite,
                true
            );
        }
        catch
        {
            _signal.Dispose();
            completion.TrySetResult(false);
            throw;
        }
    }

    internal void PumpReturned(bool clean)
    {
        _clean = clean;
        _pumpReturned = true;
        WriteLog(
            $"[crosslight-lifetime] sta-pump-exited owner-native={_nativeThread} clean={clean}"
        );
        // Only the OS thread signal may complete TRUE. A finally block is still running on that thread.
    }

    private void WriteLog(string message)
    {
        try
        {
            log?.Invoke(message);
        }
        catch
        { /* Never throw from a native wait callback or owner finally. */
        }
    }

    private sealed class ThreadSignal : WaitHandle
    {
        internal ThreadSignal(SafeWaitHandle handle) => SafeWaitHandle = handle;
    }
}
