namespace NumDesTools;

public partial class NumDesAddIn
{
    // Excel-DNA AutoClose is explicit add-in removal, not ordinary Excel exit.
    // Keep the borrowed Application available to the remaining host callbacks.
    public override void OnBeginShutdown(ref System.Array custom)
    {
        _unloading = true;
        InvalidatePaneCallbacks();
        try
        {
            ShutdownCleanup.Run(
                ("host optional controllers", StopOptionalInteractionControllers),
                ("host Excel index", StopOwnedIndex),
                ("host task panes", NumDesCTP.Shutdown),
                ("host IntelliSense", RetireIntelliSenseRoot),
                ("host menus", StopOwnedMenus),
                ("host events", DetachMainHostEvents),
                ("host shortcuts", DetachMainHostShortcuts)
            );
            ScheduleFinalUninstall();
            PluginLog.Write(
                "[lifecycle] host synchronous cleanup completed; native retirement is reported separately"
            );
        }
        catch (Exception ex)
        {
            PluginLog.Write($"[lifecycle] host shutdown cleanup incomplete: {ex}");
        }
        finally
        {
            base.OnBeginShutdown(ref custom);
        }
    }
}
