using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Threading;
using ExcelDna.Integration;

namespace NumDesTools;

internal sealed class BreakReminderController : IDisposable
{
    private const string EligibleGitUser = "cent";
    private const string DevBlackholeExePath =
        @"C:\Pro\ExcelToolsAlbum\ExcelDna-Pro\NumDesTools\tools\lazyblackhole-cpp\build\blackhole.exe";

    private string? _blackholeExePath;

    private readonly AppConfig _config;
    private readonly ForegroundTimeTracker _foregroundTracker = new();
    private readonly object _gate = new();
    private System.Threading.Timer? _timer;
    private DateTime _lastTickUtc;
    private Process? _blackholeProcess;
    private Process? _configProcess;
    private BreakReminderWindow? _window;
    private IntPtr _blackholeJob = IntPtr.Zero;
    private System.Windows.Threading.DispatcherTimer? _promptTimer;
    private int _promptRemainingSeconds;
    private DateTime _triggeredAtUtc;
    private bool _triggered;
    private bool _blackholeRunning;
    private DateTime _blackholeStartedAtUtc;
    private static readonly TimeSpan BlackholeMinDuration = TimeSpan.FromMinutes(5);
    private static readonly TimeSpan ActiveInputIdleThreshold = TimeSpan.FromSeconds(30);
    private readonly BlackholeSessionGuard _sessionGuard = new(
        BlackholeMinDuration,
        ActiveInputIdleThreshold
    );
    private bool _disposed;

    internal BreakReminderController(AppConfig config)
    {
        _config = config;
    }

    internal void Start()
    {
        if (!IsEligibleGitUser())
            return;

        var threshold = _config.BreakReminder.Threshold;
        _lastTickUtc = DateTime.UtcNow;
        _timer = new System.Threading.Timer(Tick, null, 1000, 1000);
        PluginLog.Write(
            $"[BreakReminder] enabled for git user '{EligibleGitUser}', threshold={threshold}"
        );
    }

    internal void ShowControl()
    {
        if (!IsEligibleGitUser() || _disposed)
        {
            PluginLog.Write(
                $"[BreakReminder] ShowControl skipped: eligible={IsEligibleGitUserSafe()}, disposed={_disposed}"
            );
            return;
        }

        RunOnWpfDispatcher(() =>
        {
            if (_window == null)
            {
                _window = new BreakReminderWindow(
                    _config.BreakReminder.Threshold,
                    _triggered,
                    new System.Action(EnterBlackhole),
                    new System.Action(CloseBlackhole),
                    new System.Action(ConfigureBlackhole)
                );
                _window.Closed += (_, _) => OnPromptWindowClosed();
                _window.Show();
            }

            BringWindowToFront(_window);
        });
    }

    private void Tick(object? state)
    {
        if (_disposed)
            return;

        var idle = GetSystemIdleTime();

        // 黑洞开着：满强制休息期（5 分钟）后，检测到键鼠输入 = 休息完毕，自动关；
        // 期满但人一直没回来（空闲长）就一直开着；强制期内怎么动都不关
        bool returned;
        lock (_gate)
        {
            var held =
                _blackholeRunning && _blackholeStartedAtUtc != default
                    ? DateTime.UtcNow - _blackholeStartedAtUtc
                    : TimeSpan.Zero;
            returned = _blackholeRunning && _sessionGuard.ShouldClose(held, idle);
        }
        if (returned)
        {
            PluginLog.Write("[BreakReminder] user returned after being away; auto close");
            RunOnWpfDispatcher(() => _window?.Close());
            return;
        }

        // 真实黑洞 overlay 在展（含 .local/bin 托盘黑洞的孤儿渲染进程）：
        // 冻结 45min 计数、不弹面板（不推进也不重置 _lastTickUtc，overlay 消失后下轮按 1s 钳制续算）
        if (BlackholeOverlayGate.IsOverlayPresent())
            return;

        // 提示窗口打开期间暂停计时；窗口关闭后才重新累计/触发下一轮
        if (_window != null)
            return;

        var now = DateTime.UtcNow;
        var elapsed = now - _lastTickUtc;
        _lastTickUtc = now;
        if (elapsed < TimeSpan.Zero || elapsed > TimeSpan.FromSeconds(5))
            elapsed = TimeSpan.FromSeconds(1);

        lock (_gate)
        {
            if (_triggered)
            {
                // 看门狗：已触发但窗口迟迟没弹出来 → 复位重试，避免永久卡死
                if (_window == null && (DateTime.UtcNow - _triggeredAtUtc).TotalSeconds > 15)
                {
                    _triggered = false;
                    _foregroundTracker.Reset();
                    PluginLog.Write(
                        "[BreakReminder] watchdog: triggered but window never shown; reset"
                    );
                }
                return;
            }

            var reached = _foregroundTracker.Advance(
                elapsed,
                _config.BreakReminder.Threshold
            );
            if (!reached)
                return;

            _triggered = true;
            _triggeredAtUtc = DateTime.UtcNow;
        }

        PluginLog.Write("[BreakReminder] threshold reached; queueing prompt");
        try
        {
            ExcelAsyncUtil.QueueAsMacro(TriggerBreakReminder);
        }
        catch (Exception ex)
        {
            PluginLog.Write($"[BreakReminder] queue trigger failed: {ex}");
            lock (_gate)
            {
                _triggered = false;
            }
        }
    }

    private void TriggerBreakReminder()
    {
        PluginLog.Write("[BreakReminder] macro dispatched; showing prompt window");
        ShowControl();
        RunOnWpfDispatcher(() =>
        {
            if (_window == null)
            {
                PluginLog.Write(
                    "[BreakReminder] prompt window missing after ShowControl; requeueing"
                );
                lock (_gate)
                {
                    _triggered = false;
                }
                return;
            }

            _window.SetTriggered(false);
            _promptRemainingSeconds = 30;
            _window.SetCountdown(_promptRemainingSeconds);
            _promptTimer?.Stop();
            _promptTimer = new System.Windows.Threading.DispatcherTimer
            {
                Interval = TimeSpan.FromSeconds(1),
            };
            _promptTimer.Tick += (_, _) =>
            {
                _promptRemainingSeconds--;
                _window?.SetCountdown(_promptRemainingSeconds);
                if (_promptRemainingSeconds <= 0)
                    EnterBlackhole();
            };
            _promptTimer.Start();
        });
    }

    private void EnterBlackhole()
    {
        _promptTimer?.Stop();
        _promptTimer = null;
        _promptRemainingSeconds = 0;
        lock (_gate)
        {
            _triggered = true;
        }
        _window?.SetTriggered(true);
        StartBlackhole();
    }

    private void AttachBlackholeToJob()
    {
        if (_blackholeProcess == null)
            return;
        _blackholeJob = CreateJobObject(IntPtr.Zero, null);
        if (_blackholeJob == IntPtr.Zero)
            return;
        var info = new JobObjectExtendedLimitInformation
        {
            BasicLimitInformation = new JobObjectBasicLimitInformation
            {
                LimitFlags = JobObjectLimitKillOnJobClose,
            },
        };
        if (
            !SetInformationJobObject(
                _blackholeJob,
                JobObjectExtendedLimitInformationClass,
                ref info,
                Marshal.SizeOf<JobObjectExtendedLimitInformation>()
            ) || !AssignProcessToJobObject(_blackholeJob, _blackholeProcess.Handle)
        )
        {
            CloseHandle(_blackholeJob);
            _blackholeJob = IntPtr.Zero;
        }
    }

    // 黑洞 exe 解析顺序：
    // ① 开发机：从 XLL 目录向上找仓库的 tools\lazyblackhole-cpp\build\blackhole.exe（调试版，配置存 tools）
    // ② 分发机：我的文档 Documents\NumDesTools\Blackhole\blackhole.exe（正式版，配置存同目录）
    // ③ 兜底：开发机固定路径
    private string? ResolveBlackholeExePath()
    {
        if (_blackholeExePath != null)
            return _blackholeExePath;

        foreach (var candidate in EnumerateBlackholeCandidates())
        {
            if (File.Exists(candidate))
            {
                _blackholeExePath = candidate;
                PluginLog.Write($"[BreakReminder] blackhole exe resolved: {candidate}");
                return candidate;
            }
        }

        PluginLog.Write(
            "[BreakReminder] blackhole exe not found (tools / Documents / dev path all missing)"
        );
        return null;
    }

    private static IEnumerable<string> EnumerateBlackholeCandidates()
    {
        var dir = SafeXllDirectory();
        for (var i = 0; i < 8 && dir != null; i++)
        {
            yield return Path.Combine(dir, "tools", "lazyblackhole-cpp", "build", "blackhole.exe");
            dir = Path.GetDirectoryName(dir);
        }

        yield return Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments),
            "NumDesTools",
            "Blackhole",
            "blackhole.exe"
        );

        yield return DevBlackholeExePath;
    }

    private static string? SafeXllDirectory()
    {
        try
        {
            return Path.GetDirectoryName(ExcelDnaUtil.XllPath);
        }
        catch
        {
            return null;
        }
    }

    private void StartBlackhole()
    {
        var exePath = ResolveBlackholeExePath();
        if (_disposed || exePath == null)
        {
            PluginLog.Write("[BreakReminder] blackhole start aborted: exe not found");
            return;
        }

        if (_blackholeProcess is { HasExited: false })
            return;

        try
        {
            _blackholeProcess?.Dispose();
            _blackholeProcess = Process.Start(
                new ProcessStartInfo
                {
                    FileName = exePath,
                    Arguments = "--break",
                    WorkingDirectory = Path.GetDirectoryName(exePath)!,
                    UseShellExecute = false,
                    CreateNoWindow = true,
                    WindowStyle = ProcessWindowStyle.Hidden,
                }
            );
            AttachBlackholeToJob();
            PluginLog.Write($"[BreakReminder] blackhole started pid={_blackholeProcess?.Id}");
            lock (_gate)
            {
                _blackholeRunning = _blackholeProcess is { HasExited: false };
                _blackholeStartedAtUtc = _blackholeRunning ? DateTime.UtcNow : default;
            }

            // 延迟校验存活：C++ 黑洞先抢 Local\BlakholeRendererPrimary 再干活，抢不到毫秒级退出；
            // 启动瞬间查 HasExited 必赢竞态 → 今天 4 次"以为在展、实则即死"全部静默（plugin.log 14:51/15:42）
            var started = _blackholeProcess;
            if (started != null)
            {
                _ = Task.Run(async () =>
                {
                    try
                    {
                        await Task.Delay(500).ConfigureAwait(false);
                        if (!started.HasExited)
                            return;
                        PluginLog.Write(
                            "[BreakReminder] blackhole exited immediately after start (renderer mutex likely held by another overlay); no overlay shown"
                        );
                        lock (_gate)
                        {
                            if (ReferenceEquals(_blackholeProcess, started))
                            {
                                _blackholeRunning = false;
                                _blackholeStartedAtUtc = default;
                            }
                        }
                    }
                    catch (Exception ex)
                    {
                        PluginLog.Write($"[BreakReminder] blackhole liveness check failed: {ex.Message}");
                    }
                });
            }

            if (_window != null)
            {
                BringWindowToFront(_window);
                var reminderWindow = _window;
                _ = reminderWindow.Dispatcher.BeginInvoke(
                    DispatcherPriority.ApplicationIdle,
                    new System.Action(() => BringWindowToFront(reminderWindow))
                );
            }
        }
        catch (Exception ex)
        {
            PluginLog.Write($"[BreakReminder] blackhole start failed: {ex}");
        }
    }

    // 提示窗口关闭（用户点 X 或窗口被关闭）时：停黑洞、清倒计时、重置计时并开始下一轮
    private void OnPromptWindowClosed()
    {
        _window = null;
        if (_disposed)
            return;

        StopBlackholeAndResetTimer();
        PluginLog.Write("[BreakReminder] prompt window closed; blackhole stopped, timer restarted");
    }

    private void StopBlackholeAndResetTimer()
    {
        StopProcess(_blackholeProcess, "blackhole");
        CloseBlackholeJob();
        _promptTimer?.Stop();
        _promptTimer = null;
        _promptRemainingSeconds = 0;
        _blackholeProcess = null;
        _blackholeRunning = false;
        lock (_gate)
        {
            _triggered = false;
            _foregroundTracker.Reset();
            _lastTickUtc = DateTime.UtcNow;
        }
    }

    private void CloseBlackhole()
    {
        RunOnWpfDispatcher(CloseBlackholeCore);
    }

    private void CloseBlackholeCore()
    {
        StopBlackholeAndResetTimer();
        RunOnWpfDispatcher(() => _window?.SetTriggered(false));
        PluginLog.Write("[BreakReminder] blackhole closed; timer reset");
    }

    private void CloseBlackholeJob()
    {
        if (_blackholeJob == IntPtr.Zero)
            return;
        CloseHandle(_blackholeJob);
        _blackholeJob = IntPtr.Zero;
    }

    private void ConfigureBlackhole()
    {
        StopProcess(_blackholeProcess, "blackhole for config");
        CloseBlackholeJob();
        _blackholeProcess = null;

        var exePath = ResolveBlackholeExePath();
        if (exePath == null)
        {
            PluginLog.Write("[BreakReminder] config aborted: blackhole exe not found");
            return;
        }

        try
        {
            _configProcess = Process.Start(
                new ProcessStartInfo
                {
                    FileName = exePath,
                    Arguments = "--config",
                    WorkingDirectory = Path.GetDirectoryName(exePath)!,
                    UseShellExecute = false,
                    CreateNoWindow = true,
                }
            );
            if (_configProcess == null)
                return;

            var process = _configProcess;
            _ = Task.Run(() =>
            {
                try
                {
                    process.WaitForExit();
                    process.Dispose();
                }
                finally
                {
                    _configProcess = null;
                }

                if (!_disposed && _triggered)
                    RunOnWpfDispatcher(StartBlackhole);
            });
        }
        catch (Exception ex)
        {
            PluginLog.Write($"[BreakReminder] config start failed: {ex}");
        }
    }

    private bool IsEligibleGitUser()
    {
        try
        {
            var gitUserName = SvnGitTools.GetGitUserInfo().Name;
            return BreakReminderEligibility.IsEligibleGitUser(gitUserName);
        }
        catch (Exception ex)
        {
            PluginLog.Write($"[BreakReminder] git user lookup failed: {ex.Message}");
            return false;
        }
    }

    private bool IsEligibleGitUserSafe()
    {
        try
        {
            return BreakReminderEligibility.IsEligibleGitUser(SvnGitTools.GetGitUserInfo().Name);
        }
        catch
        {
            return false;
        }
    }

    // 全系统最后一次键鼠输入距今多久（不限 Excel）
    private static TimeSpan GetSystemIdleTime()
    {
        var info = new LastInputInfo { Size = (uint)Marshal.SizeOf<LastInputInfo>() };
        if (!GetLastInputInfo(ref info))
            return TimeSpan.Zero;
        return TimeSpan.FromMilliseconds(unchecked((uint)Environment.TickCount - info.Time));
    }

    private static void RunOnWpfDispatcher(System.Action action)
    {
        try
        {
            NumDesTools.UI.MahAppsHelper.EnsureInitialized();
            var dispatcher = System.Windows.Application.Current?.Dispatcher;
            if (dispatcher == null)
            {
                PluginLog.Write("[BreakReminder] WPF dispatcher unavailable");
                return;
            }
            if (dispatcher.CheckAccess())
                action();
            else
                dispatcher.Invoke(action);
        }
        catch (Exception ex)
        {
            PluginLog.Write($"[BreakReminder] WPF window dispatch failed: {ex}");
        }
    }

    private const uint SwpNomove = 0x0002;
    private const uint SwpNosize = 0x0001;
    private const uint SwpShowwindow = 0x0040;
    private static readonly IntPtr HwndTopmost = new(-1);
    private const int SwShow = 5;

    private static void BringWindowToFront(System.Windows.Window window)
    {
        window.ShowInTaskbar = false;
        window.Topmost = true;
        if (!window.IsVisible)
            window.Show();
        window.Activate();
        window.Focus();
        var hwnd = new System.Windows.Interop.WindowInteropHelper(window).Handle;
        if (hwnd != IntPtr.Zero)
        {
            SetWindowPos(hwnd, HwndTopmost, 0, 0, 0, 0, SwpNomove | SwpNosize | SwpShowwindow);
            ShowWindow(hwnd, SwShow);
            SetForegroundWindow(hwnd);
            SetWindowPos(hwnd, HwndTopmost, 0, 0, 0, 0, SwpNomove | SwpNosize | SwpShowwindow);
        }
        window.Topmost = true;
    }

    private static void StopProcess(Process? process, string label)
    {
        if (process == null)
            return;
        try
        {
            if (!process.HasExited)
            {
                process.CloseMainWindow();
                if (!process.WaitForExit(2000))
                    process.Kill(entireProcessTree: true);
            }
        }
        catch (Exception ex)
        {
            PluginLog.Write($"[BreakReminder] stop {label} failed: {ex.Message}");
        }
        finally
        {
            process.Dispose();
        }
    }

    public void Dispose()
    {
        if (_disposed)
            return;
        _disposed = true;
        _timer?.Dispose();
        _timer = null;
        _promptTimer?.Stop();
        _promptRemainingSeconds = 0;
        _promptTimer = null;
        StopProcess(_configProcess, "config");
        StopProcess(_blackholeProcess, "blackhole");
        CloseBlackholeJob();
        _configProcess = null;
        _blackholeProcess = null;
        RunOnWpfDispatcher(() => _window?.Close());
    }

    private const int JobObjectExtendedLimitInformationClass = 9;
    private const uint JobObjectLimitKillOnJobClose = 0x00002000;

    [StructLayout(LayoutKind.Sequential)]
    private struct JobObjectBasicLimitInformation
    {
        public long PerProcessUserTimeLimit;
        public long PerJobUserTimeLimit;
        public uint LimitFlags;
        public UIntPtr MinimumWorkingSetSize;
        public UIntPtr MaximumWorkingSetSize;
        public uint ActiveProcessLimit;
        public UIntPtr Affinity;
        public uint PriorityClass;
        public uint SchedulingClass;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct IoCounters
    {
        public ulong ReadOperationCount,
            WriteOperationCount,
            OtherOperationCount;
        public ulong ReadTransferCount,
            WriteTransferCount,
            OtherTransferCount;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct JobObjectExtendedLimitInformation
    {
        public JobObjectBasicLimitInformation BasicLimitInformation;
        public IoCounters IoInfo;
        public UIntPtr ProcessMemoryLimit,
            JobMemoryLimit,
            PeakProcessMemoryUsed,
            PeakJobMemoryUsed;
    }

    [DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
    private static extern IntPtr CreateJobObject(IntPtr attributes, string? name);

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern bool SetInformationJobObject(
        IntPtr job,
        int infoClass,
        ref JobObjectExtendedLimitInformation info,
        int length
    );

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern bool AssignProcessToJobObject(IntPtr job, IntPtr process);

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern bool CloseHandle(IntPtr handle);

    [StructLayout(LayoutKind.Sequential)]
    private struct LastInputInfo
    {
        public uint Size;
        public uint Time;
    }

    [DllImport("user32.dll")]
    private static extern bool GetLastInputInfo(ref LastInputInfo info);

    [DllImport("user32.dll")]
    private static extern bool SetWindowPos(
        IntPtr hWnd,
        IntPtr hWndInsertAfter,
        int x,
        int y,
        int cx,
        int cy,
        uint flags
    );

    [DllImport("user32.dll")]
    private static extern bool SetForegroundWindow(IntPtr hWnd);

    [DllImport("user32.dll")]
    private static extern bool ShowWindow(IntPtr hWnd, int command);
}
