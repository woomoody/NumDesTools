using NumDesTools.ConflictResolver;

namespace NumDesTools.Tests;

public class ConflictRowBadgeTests
{
    [Theory]
    [InlineData(RowDiffType.OnlyOurs, RowOrigin.DeletedByTheirs, ConflictChoice.Ours, "保留")]
    [InlineData(RowDiffType.OnlyOurs, RowOrigin.DeletedByTheirs, ConflictChoice.Theirs, "删除")]
    [InlineData(RowDiffType.OnlyTheirs, RowOrigin.DeletedByOurs, ConflictChoice.Theirs, "保留")]
    [InlineData(RowDiffType.OnlyTheirs, RowOrigin.DeletedByOurs, ConflictChoice.Ours, "删除")]
    [InlineData(RowDiffType.OnlyOurs, RowOrigin.AddedByOurs, ConflictChoice.Theirs, "删除")]
    [InlineData(RowDiffType.OnlyTheirs, RowOrigin.AddedByTheirs, ConflictChoice.Ours, "删除")]
    public void Badge_tracks_selected_result(RowDiffType type, RowOrigin origin, ConflictChoice choice, string result)
    {
        var row = new RowConflict { DiffType = type, Origin = origin, RequireExplicitRowChoice = true };
        Assert.Contains("需选边", row.DiffTypeBadge);
        var notified = false;
        row.PropertyChanged += (_, e) => notified |= e.PropertyName == nameof(RowConflict.DiffTypeBadge);
        row.RowChoice = choice;
        Assert.True(notified);
        Assert.Contains(result, row.DiffTypeBadge);
    }
}
