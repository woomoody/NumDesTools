using System.Reflection;
using System.Threading;

namespace NumDesTools;

/// <summary>
/// ExcelDna.IntelliSense 1.9.0 leaves its disposed helper in a static field.
/// Its Workbook provider retains XML-source delegates capturing Workbook RCWs,
/// so stopping while a workbook is open can keep Excel alive after Quit.
/// Keep the public stop protocol (including cooperative server handoff), then
/// release only the inactive server's reviewed root. Never release COM objects
/// or clear a server that did not stop. The dependency-shape test pins this shim.
/// </summary>
internal static class IntelliSenseServerLifetime
{
    internal static bool Uninstall() =>
        Uninstall(IntelliSenseServer.Uninstall, typeof(IntelliSenseServer));

    internal static bool Uninstall(System.Action stop, Type serverType)
    {
        stop();
        const BindingFlags flags = BindingFlags.Static | BindingFlags.NonPublic;
        var active = serverType.GetField("_isActive", flags);
        var helper = serverType.GetField("_helper", flags);
        if (active?.FieldType != typeof(bool) || helper == null)
        {
            PluginLog.Write(
                "[lifecycle] IntelliSense root shape changed; not clearing unknown state"
            );
            return false;
        }
        if ((bool)active.GetValue(null)!)
            return false;
        if (helper.GetValue(null) == null)
            return false;
        helper.SetValue(null, null);
        PluginLog.Write("[lifecycle] released stopped IntelliSense helper root");
        return true;
    }

    internal static void CompleteUninstall(bool rootsReleased, System.Action releaseBorrowed) =>
        CompleteUninstall(
            rootsReleased,
            releaseBorrowed,
            QueueCollection,
            static () => GC.Collect(GC.MaxGeneration, GCCollectionMode.Forced, true, false)
        );

    internal static void QueueCollection(System.Action collect) =>
        ThreadPool.UnsafeQueueUserWorkItem(static work => work(), collect, false);

    internal static void CompleteUninstall(
        bool rootsReleased,
        System.Action releaseBorrowed,
        System.Action<System.Action> queue,
        System.Action collect
    )
    {
        releaseBorrowed();
        // One collection after teardown, on a worker, so Excel's STA remains free
        // to process COM finalizer releases. Never wait for finalizers on that STA,
        // loop, touch COM here, or run a collection when no helper root was retired.
        if (rootsReleased)
            queue(collect);
    }
}
