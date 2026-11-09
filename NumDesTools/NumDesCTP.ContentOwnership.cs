using System;
using System.Collections.Generic;
using System.Windows.Forms.Integration;

namespace NumDesTools;

public partial class NumDesCTP
{
    private static readonly Dictionary<
        SelfControl,
        (ElementHost Element, System.Windows.Controls.UserControl Content)
    > _contentRollbacks = new();

    private static bool TryAdoptWpfContent(
        SelfControl host,
        ElementHost elementHost,
        System.Windows.Controls.UserControl content,
        Func<bool> isCurrent,
        ref bool contentAdopted
    )
    {
        using var mutation = _contentReservations.Reserve(host);
        ReleaseWpfContent(host);
        if (!isCurrent() || host.IsDisposed)
            return false;
        // Destroying the old content can synchronously give this content to another pane.
        if (content != null && IsBorrowedContent(content))
            throw new InvalidOperationException("CTP content already belongs to another host.");
        using var reservation = _contentReservations.Reserve(content);
        try
        {
            elementHost.Child = content;
        }
        catch (Exception primary)
        {
            try
            {
                RollbackContentAdoption(host, elementHost, content, ref contentAdopted);
            }
            catch (Exception rollback)
            {
                throw new AggregateException(
                    "CTP adoption and rollback failed.",
                    primary,
                    rollback
                );
            }
            throw;
        }
        if (!isCurrent() || host.IsDisposed || !ReferenceEquals(elementHost.Child, content))
        {
            RollbackContentAdoption(host, elementHost, content, ref contentAdopted);
            return false;
        }
        // Only a successfully attached, still-current adoption is published as owned content.
        host.Tag = content;
        contentAdopted = true;
        return true;
    }

    private static void RollbackContentAdoption(
        SelfControl host,
        ElementHost element,
        System.Windows.Controls.UserControl content,
        ref bool contentAdopted
    )
    {
        try
        {
            if (ReferenceEquals(element.Child, content))
                element.Child = null;
        }
        catch
        {
            // A failed detach is still an owned resource, not a committed host.Tag.
            _contentRollbacks[host] = (element, content);
            contentAdopted = true;
            throw;
        }
    }

    private static void RetryContentRollback(SelfControl host)
    {
        if (!_contentRollbacks.TryGetValue(host, out var pending))
            return;
        if (ReferenceEquals(pending.Element.Child, pending.Content))
            pending.Element.Child = null;
        _contentRollbacks.Remove(host);
        try
        {
            DestroyUnadoptedContent(pending.Content);
        }
        catch (Exception ex)
        {
            // Preserve the existing final-content-destruction logging policy.
            PluginLog.Write($"[CTP] content cleanup failed: {ex}");
        }
    }
}
