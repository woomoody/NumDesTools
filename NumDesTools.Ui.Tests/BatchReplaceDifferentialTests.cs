using NumDesTools.Core.Editing;

public class BatchReplaceDifferentialTests
{
    [Fact]
    public void RandomSparsePlans_MatchLegacyValues_WithoutTouchingUnchangedFormulas()
    {
        var random = new Random(64021);
        object?[] choices = [null, "", "a", "Aa", "ab.*", "keep", 120d, true];
        (string From, string To)[] rules = [("a", "ab"), ("a", "x"), (".*", "!"), ("2", "3")];
        for (var iteration = 0; iteration < 300; iteration++)
        {
            var rows = random.Next(1, 15);
            var cols = random.Next(1, 15);
            var original = new object?[rows, cols];
            var formulas = new object?[rows, cols];
            for (var r = 0; r < rows; r++)
            for (var c = 0; c < cols; c++)
            {
                original[r, c] = choices[random.Next(choices.Length)];
                formulas[r, c] = random.Next(2) == 0 ? "=ORIGINAL()" : original[r, c];
            }
            var areas = Enumerable
                .Range(0, random.Next(1, 8))
                .Select(_ => new BatchReplaceRectangle(
                    random.Next(1, rows + 1),
                    random.Next(1, cols + 1),
                    random.Next(1, rows + 1),
                    random.Next(1, cols + 1)
                ))
                .ToArray();
            var blocks = BatchReplaceScope.Create(areas, new(1, 1, rows, cols), blockCells: 11);
            var writes = new Dictionary<(int, int), string>();
            foreach (var b in blocks)
            {
                var values = new object?[b.Rows, b.Columns];
                var snapshotFormulas = new object?[b.Rows, b.Columns];
                for (var r = 0; r < b.Rows; r++)
                for (var c = 0; c < b.Columns; c++)
                {
                    values[r, c] = original[b.Row - 1 + r, b.Column - 1 + c];
                    snapshotFormulas[r, c] = formulas[b.Row - 1 + r, b.Column - 1 + c];
                }
                foreach (
                    var run in BatchReplacePlanner.Plan(new(b, values, snapshotFormulas), rules)
                )
                    for (var c = 0; c < run.Values.Length; c++)
                        Assert.True(
                            writes.TryAdd((run.Row - 1, run.Column - 1 + c), run.Values[c]),
                            "duplicate write"
                        );
            }
            for (var r = 0; r < rows; r++)
            for (var c = 0; c < cols; c++)
            {
                var selected = areas.Any(a =>
                    r + 1 >= a.Row
                    && r + 1 < a.Row + a.Rows
                    && c + 1 >= a.Column
                    && c + 1 < a.Column + a.Columns
                );
                var old = original[r, c]?.ToString();
                var next = old;
                if (selected && !string.IsNullOrEmpty(next))
                    foreach (var (from, to) in rules)
                        next = next.Replace(from, to);
                if (next == old)
                    Assert.False(writes.ContainsKey((r, c))); // including formula-backed cells
                else
                    Assert.Equal(next, writes[(r, c)]);
            }
        }
    }
}
