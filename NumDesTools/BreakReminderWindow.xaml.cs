using System.Windows.Interop;

namespace NumDesTools;

public partial class BreakReminderWindow : System.Windows.Window
{
    private readonly System.Action _enterBlackhole;
    private readonly System.Action _closeBlackhole;
    private readonly System.Action _configureBlackhole;

    internal BreakReminderWindow(
        TimeSpan threshold,
        bool triggered,
        System.Action enterBlackhole,
        System.Action closeBlackhole,
        System.Action configureBlackhole
    )
    {
        InitializeComponent();
        _enterBlackhole = enterBlackhole;
        _closeBlackhole = closeBlackhole;
        _configureBlackhole = configureBlackhole;
        ReminderText.Text = $"看表时间超过 {FormatThreshold(threshold)}，请休息一下";
        EnterButton.Visibility = triggered
            ? System.Windows.Visibility.Collapsed
            : System.Windows.Visibility.Visible;
        SetTriggered(triggered);
        SourceInitialized += (_, _) => SetExcludedFromCapture();
    }

    private static string FormatThreshold(TimeSpan threshold) =>
        threshold.TotalSeconds < 60
            ? $"{threshold.TotalSeconds:0.###} 秒"
            : $"{threshold.TotalSeconds:0.###} 秒";

    internal void SetCountdown(int remainingSeconds)
    {
        CountdownText.Text = remainingSeconds > 0
            ? $"{remainingSeconds}s 后进入黑洞（倒计时）"
            : "即将进入黑洞";
    }

    internal void SetTriggered(bool triggered)
    {
        CountdownText.Text = triggered ? "黑洞已启动" : "";
        EnterButton.Visibility = triggered
            ? System.Windows.Visibility.Collapsed
            : System.Windows.Visibility.Visible;
        StatusText.Text = triggered
            ? "黑洞状态：运行中"
            : "黑洞状态：已关闭，计时已重新开始";
    }

    private void EnterBlackhole_Click(object sender, System.Windows.RoutedEventArgs e) =>
        _enterBlackhole();

    private void CloseBlackhole_Click(object sender, System.Windows.RoutedEventArgs e) =>
        _closeBlackhole();

    private void ConfigureBlackhole_Click(object sender, System.Windows.RoutedEventArgs e) =>
        _configureBlackhole();

    private void SetExcludedFromCapture()
    {
        var hwnd = new WindowInteropHelper(this).Handle;
        if (hwnd != IntPtr.Zero)
            SetWindowDisplayAffinity(hwnd, WDA_EXCLUDEFROMCAPTURE);
    }

    private const uint WDA_EXCLUDEFROMCAPTURE = 0x11;

    [System.Runtime.InteropServices.DllImport("user32.dll")]
    private static extern bool SetWindowDisplayAffinity(IntPtr hWnd, uint affinity);
}
