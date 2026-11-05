using System.Windows;

namespace NumDesTools.UI;

internal static class TaskPaneContentLifetime
{
    /// <summary>Final destruction only. Hiding or detaching for reparenting is not disposal.</summary>
    internal static void Destroy(DependencyObject root)
    {
        var seen = new System.Collections.Generic.HashSet<DependencyObject>();
        Visit(root);
        return;

        void Visit(DependencyObject node)
        {
            if (!seen.Add(node))
                return;
            var children = new System.Collections.Generic.List<DependencyObject>();
            foreach (var child in LogicalTreeHelper.GetChildren(node))
                if (child is DependencyObject dependency)
                    children.Add(dependency);
            if (node is System.Windows.Media.Visual)
                for (
                    var i = 0;
                    i < System.Windows.Media.VisualTreeHelper.GetChildrenCount(node);
                    i++
                )
                    children.Add(System.Windows.Media.VisualTreeHelper.GetChild(node, i));
            foreach (var child in children)
                Visit(child);
            if (node is System.Windows.Controls.UserControl control)
                ThemeRefreshHelper.Release(control);
            if (node is System.IDisposable disposable)
                try
                {
                    disposable.Dispose();
                }
                catch (System.Exception ex)
                {
                    PluginLog.Write($"[CTP] {node.GetType().Name} cleanup failed: {ex}");
                }
        }
    }
}
