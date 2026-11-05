using System.Windows;
using System.Windows.Forms.Integration;
using NumDesTools.UI;

namespace NumDesTools;

public partial class NumDesCTP
{
    private static void ReleaseWpfContent(SelfControl host, DependencyObject? preserve = null)
    {
        // Keep the content here until Disposed: ElementHost may already have cleared Child.
        var content = host.Tag as DependencyObject;
        host.Tag = null;
        if (content == null || ReferenceEquals(content, preserve))
            return;
        try
        {
            TaskPaneContentLifetime.Destroy(content);
        }
        catch (Exception ex)
        {
            PluginLog.Write($"[CTP] content cleanup failed: {ex}");
        }
    }

    private static void DisposeWpfHost(SelfControl host, DependencyObject? preserve = null)
    {
        ReleaseWpfContent(host, preserve);
        if (host.IsDisposed)
            return;
        try
        {
            foreach (Control control in host.Controls)
                if (control is ElementHost elementHost)
                    elementHost.Child = null;
        }
        finally
        {
            host.Dispose();
        }
    }

    private static void OnWpfHostDisposed(string name, SelfControl host)
    {
        ReleaseWpfContent(host);
        if (_wpfHosts.TryGetValue(name, out var current) && ReferenceEquals(current, host))
        {
            _wpfHosts.Remove(name);
            ctpsWPF.Remove(name);
        }
    }
}
