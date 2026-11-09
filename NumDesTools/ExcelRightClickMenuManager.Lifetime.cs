using Microsoft.Office.Core;
using CommandBar = Microsoft.Office.Core.CommandBar;

namespace NumDesTools;

public partial class ExcelRightClickMenuManager
{
    private bool _disposed;
    private readonly List<Exception> _cleanupFailures = new();
    internal bool HasPendingCleanup => _liveButtons.Count != 0;
    internal IReadOnlyList<Exception> CleanupFailures => _cleanupFailures;

    private sealed class OwnedMenuButton(CommandBar owner)
    {
        internal readonly CommandBar Owner = owner;
        internal _CommandBarButtonEvents_ClickEventHandler? Handler;
        internal bool Deleted;
    }

    private void RetireOwnedMenuButtons()
    {
        _cleanupFailures.Clear();
        foreach (var (button, state) in _liveButtons.ToArray())
        {
            if (state.Handler != null)
            {
                try
                {
                    button.Click -= state.Handler;
                    state.Handler = null;
                }
                catch (Exception ex)
                {
                    _cleanupFailures.Add(ex);
                    PluginLog.Write($"[menu-lifecycle] detach click failed: {ex.Message}");
                }
            }
            if (!state.Deleted)
            {
                try
                {
                    button.Delete();
                    state.Deleted = true;
                }
                catch (Exception ex)
                {
                    // A stale RCW can refuse Delete after Excel has already removed it.
                    // Only a complete enumeration of its original owner can acknowledge
                    // absence; neither an HRESULT nor a matching Tag proves ownership.
                    if (TryConfirmOwnedButtonAbsent(button, state.Owner))
                        state.Deleted = true;
                    else
                    {
                        _cleanupFailures.Add(ex);
                        PluginLog.Write(
                            $"[menu-lifecycle] delete owned button failed: {ex.Message}"
                        );
                    }
                }
            }
            if (state.Handler == null && state.Deleted)
                _liveButtons.Remove(button);
        }
    }

    private static bool TryConfirmOwnedButtonAbsent(CommandBarButton button, CommandBar owner)
    {
        try
        {
            var controls = owner.Controls;
            if (controls == null)
                return false;
            var expectedCount = controls.Count;
            var enumeratedCount = 0;
            foreach (var item in controls)
            {
                enumeratedCount++;
                if (item is not CommandBarControl && item is not CommandBarButton)
                    return false;
                if (ReferenceEquals(item, button))
                    return false;
                var ownedIsCom = Marshal.IsComObject(button);
                var itemIsCom = Marshal.IsComObject(item);
                if (ownedIsCom != itemIsCom)
                    return false;
                if (!ownedIsCom)
                    continue; // Managed boundary doubles have exact reference identity.

                IntPtr ownedIdentity = IntPtr.Zero;
                IntPtr itemIdentity = IntPtr.Zero;
                try
                {
                    ownedIdentity = Marshal.GetIUnknownForObject(button);
                    itemIdentity = Marshal.GetIUnknownForObject(item);
                    if (ownedIdentity == itemIdentity)
                        return false;
                }
                finally
                {
                    // Balance only these temporary identity AddRefs, never release an RCW.
                    if (itemIdentity != IntPtr.Zero)
                        Marshal.Release(itemIdentity);
                    if (ownedIdentity != IntPtr.Zero)
                        Marshal.Release(ownedIdentity);
                }
            }
            return enumeratedCount == expectedCount && controls.Count == expectedCount;
        }
        catch (Exception)
        {
            // Unknown is still pending. Retain the original Delete exception for retry.
            return false;
        }
    }
}
