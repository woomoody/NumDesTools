using System.Reflection;
using Excel = Microsoft.Office.Interop.Excel;

namespace NumDesTools.Tests;

public sealed class InteractionHighlightComTests
{
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ClearAll_RestoresOriginalScreenUpdating(bool initial)
    {
        var state = initial;
        var changes = new List<bool>();
        var app = Proxy<Excel.Application>(
            (method, args) =>
            {
                if (method.Name == "get_ScreenUpdating")
                    return state;
                if (method.Name == "set_ScreenUpdating")
                {
                    state = (bool)args![0]!;
                    changes.Add(state);
                    return null;
                }
                throw new InvalidOperationException(method.Name);
            }
        );
        var property = typeof(AppServices).GetProperty(nameof(AppServices.App))!;
        var previous = property.GetValue(null);
        property.SetValue(null, app);
        try
        {
            CellHighlighter.ClearAll();
            Assert.Equal(initial, state);
            Assert.Equal(new[] { false, initial }, changes);
        }
        finally
        {
            property.SetValue(null, previous);
        }
    }

    [Fact]
    public void ViewportOutsideUsedRange_ReturnsEmptyInsteadOfScanningWholeSheet()
    {
        var used = Proxy<Excel.Range>((_, _) => throw new InvalidOperationException());
        var visible = Proxy<Excel.Range>((_, _) => throw new InvalidOperationException());
        var pane = Proxy<Excel.Pane>(
            (method, _) =>
                method.Name == "get_VisibleRange"
                    ? visible
                    : throw new InvalidOperationException(method.Name)
        );
        var panes = Proxy<Excel.Panes>((method, _) => method.Name == "get_Count" ? 1 : pane);
        var window = Proxy<Excel.Window>((_, _) => panes);
        var sheet = Proxy<Excel.Worksheet>((_, _) => used);
        var intersects = 0;
        var app = Proxy<Excel.Application>(
            (method, args) =>
            {
                if (method.Name == "get_ActiveWindow")
                    return window;
                if (method.Name == "Intersect")
                {
                    Assert.Same(used, args![0]);
                    Assert.Same(visible, args[1]);
                    intersects++;
                    return null;
                }
                throw new InvalidOperationException(method.Name);
            }
        );
        var property = typeof(AppServices).GetProperty(nameof(AppServices.App))!;
        var previous = property.GetValue(null);
        property.SetValue(null, app);
        try
        {
            Assert.Null(ViewportHelper.GetViewportRange(sheet));
            Assert.Equal(1, intersects);
        }
        finally
        {
            property.SetValue(null, previous);
        }
    }

    private static T Proxy<T>(Func<MethodInfo, object?[]?, object?> call)
        where T : class
    {
        var value = DispatchProxy.Create<T, ExcelProxy>();
        ((ExcelProxy)(object)value).Call = call;
        return value;
    }

    public class ExcelProxy : DispatchProxy
    {
        internal Func<MethodInfo, object?[]?, object?> Call = null!;

        protected override object? Invoke(MethodInfo? targetMethod, object?[]? args) =>
            Call(targetMethod!, args);
    }
}
