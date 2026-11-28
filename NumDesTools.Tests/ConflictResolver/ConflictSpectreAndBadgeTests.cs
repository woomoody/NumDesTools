using System.Collections;
using System.Reflection;
using System.Windows;
using NumDesTools.ConflictResolver;
using NumDesTools.UI;

namespace NumDesTools.Tests;

public class ConflictSpectreAndBadgeTests
{
    [Fact]
    public void Spectre_list_includes_unresolved_delete_modify_rows_alongside_cells()
    {
        var ours = new RowConflict { RowKey = "ours", DiffType = RowDiffType.OnlyOurs, RequireExplicitRowChoice = true };
        var theirs = new RowConflict { RowKey = "theirs", DiffType = RowDiffType.OnlyTheirs, RequireExplicitRowChoice = true };
        var modified = new RowConflict { RowKey = "cell", DiffType = RowDiffType.Modified };
        modified.Cells.Add(new CellConflict { ColName = "value", OursValue = "a", TheirsValue = "b" });
        var automatic = new RowConflict { RowKey = "automatic", DiffType = RowDiffType.OnlyOurs, DefaultRowChoice = ConflictChoice.Ours };
        var type = Assembly.Load("NumDesTools.Scanner").GetType("NumDesTools.Scanner.ConflictTui", true)!;
        var flatten = type.GetMethod("FlattenUnresolved", BindingFlags.NonPublic | BindingFlags.Static)!;
        var entries = (IList)flatten.Invoke(null, new object[] { new List<RowConflict> { ours, theirs, modified, automatic } })!;
        Assert.Equal(3, entries.Count);
        var oursEntry = entries[0]!;
        var theirsEntry = entries[1]!;
        string Display(object entry, string name) => (string)entry.GetType().GetProperty(name)!.GetValue(entry)!;
        Assert.Equal("保留我方行", Display(oursEntry, "OursDisplay"));
        Assert.Equal("对方删除", Display(oursEntry, "TheirsDisplay"));
        Assert.Equal("我方删除", Display(theirsEntry, "OursDisplay"));
        Assert.Equal("保留对方行", Display(theirsEntry, "TheirsDisplay"));
    }

    [Fact]
    public void Row_control_refreshes_badge_after_real_model_selection()
    {
        Exception? failure = null;
        var thread = new Thread(() =>
        {
            try
            {
                _ = new Application { ShutdownMode = ShutdownMode.OnExplicitShutdown };
                var row = new RowConflict { RowKey = "1", DiffType = RowDiffType.OnlyOurs, Origin = RowOrigin.DeletedByTheirs, RequireExplicitRowChoice = true };
                var control = new ConflictRowItem { DataContext = row };
                var badge = (System.Windows.Controls.TextBlock)control.FindName("DiffTypeBadge");
                Assert.Contains("需选边", badge.Text);
                row.RowChoice = ConflictChoice.Ours;
                Assert.Contains("保留", badge.Text);
                row.RowChoice = ConflictChoice.Theirs;
                Assert.Contains("删除", badge.Text);
            }
            catch (Exception ex) { failure = ex; }
        });
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        thread.Join();
        if (failure != null) System.Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(failure).Throw();
    }
}
