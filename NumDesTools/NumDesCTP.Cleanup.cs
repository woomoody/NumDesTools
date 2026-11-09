using System;
using System.Collections.Generic;
using System.Linq;

namespace NumDesTools;

/// <summary>Retains the exact kind/name and each unfinished cleanup phase, never a new owner.</summary>
internal sealed class NumDesCtpCleanupOwner<TPane, THost>(
    bool wpf,
    string name,
    TPane? pane,
    THost? host
)
    where TPane : class
    where THost : class
{
    internal bool Wpf { get; } = wpf;
    internal string Name { get; } = name;
    internal TPane? Pane { get; private set; } = pane;
    internal THost? Host { get; private set; } = host;
    internal bool IsComplete => Pane == null && Host == null;
    private bool _attempting;

    internal void Attempt(System.Action<TPane> deletePane, System.Action<THost> disposeHost)
    {
        if (_attempting)
            throw new InvalidOperationException(
                "CTP cleanup for this owner is already in progress."
            );
        _attempting = true;
        var failures = new List<Exception>();
        try
        {
            if (Pane != null)
                try
                {
                    deletePane(Pane);
                    Pane = null;
                }
                catch (Exception ex)
                {
                    failures.Add(ex);
                }
            if (Host != null)
                try
                {
                    disposeHost(Host);
                    Host = null;
                }
                catch (Exception ex)
                {
                    failures.Add(ex);
                }
        }
        finally
        {
            _attempting = false;
        }
        if (failures.Count != 0)
            throw new AggregateException(
                "CTP owner cleanup is incomplete; retry retained.",
                failures
            );
    }
}

public partial class NumDesCTP
{
    private static readonly List<
        NumDesCtpCleanupOwner<CustomTaskPane, SelfControl>
    > _pendingCleanup = new();

    private static void ThrowIfCleanupPending(bool wpf, string name)
    {
        if (_pendingCleanup.Any(owner => owner.Wpf == wpf && owner.Name == name))
            throw new InvalidOperationException(
                "CTP native/host cleanup is pending for this kind/name; retry DeleteCTP first."
            );
    }

    private static void DisposeCandidate(
        CustomTaskPane pane,
        SelfControl host,
        bool wpf,
        string name
    )
    {
        if (pane == null && host == null)
            return;
        var owner = new NumDesCtpCleanupOwner<CustomTaskPane, SelfControl>(wpf, name, pane, host);
        _pendingCleanup.Add(owner);
        RetryCleanup(owner);
    }

    private static void RetryCleanup(NumDesCtpCleanupOwner<CustomTaskPane, SelfControl> owner)
    {
        try
        {
            owner.Attempt(
                pane => pane.Delete(),
                host =>
                {
                    if (owner.Wpf)
                        DisposeWpfHost(host);
                    else
                        host.Dispose();
                }
            );
        }
        catch (Exception ex)
        {
            PluginLog.Write($"[CTP] owned cleanup failed (retained for retry): {ex}");
            throw;
        }
        finally
        {
            if (owner.IsComplete)
                _pendingCleanup.Remove(owner);
        }
    }
}
