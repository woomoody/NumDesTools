namespace NumDesTools;

public partial class NumDesAddIn
{
    private static void OpenUsageMonitor()
    {
        var launcher = System.IO.Path.Combine(
            System.Environment.GetFolderPath(System.Environment.SpecialFolder.UserProfile),
            ".local", "bin", "lazyusage.cmd"
        );
        if (!System.IO.File.Exists(launcher))
        {
            System.Windows.Forms.MessageBox.Show("请先安装 tools/lazyusage。", "AI负载监控");
            return;
        }
        using var process = System.Diagnostics.Process.Start(
            new System.Diagnostics.ProcessStartInfo(launcher, "--tui") { UseShellExecute = true }
        );
    }
}
