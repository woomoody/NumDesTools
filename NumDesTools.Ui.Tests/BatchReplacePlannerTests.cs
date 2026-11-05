using NumDesTools.Core.Editing;

public class BatchReplacePlannerTests
{
    [Fact]
    public void ExcelOneBasedArrays_AndScalarCells_AreAccepted()
    {
        var values = Array.CreateInstance(typeof(object), [1, 2], [1, 1]);
        values.SetValue("a", 1, 1);
        values.SetValue("b", 1, 2);
        var plan = BatchReplacePlanner.Plan(new(new(5, 9, 1, 2), values, values), [("a", "x")]);
        Assert.Equal("x", Assert.Single(plan).Values[0]);
        var scalar = BatchReplacePlanner.Plan(new(new(8, 2, 1, 1), 123d, "=123"), [("2", "0")]);
        Assert.Equal("103", Assert.Single(scalar).Values[0]);
        Assert.Equal("=123", scalar[0].OriginalFormulas[0]);
    }

    [Fact]
    public void EmptyRules_AreIgnored_DuplicatesStayOrdered_AndMatchingIsLiteralCaseSensitive()
    {
        var block = new BatchReplaceCellBlock(
            new(1, 1, 1, 1),
            new object[,]
            {
                { "Aa.*" },
            },
            new object[,]
            {
                { "Aa.*" },
            }
        );
        Assert.Empty(BatchReplacePlanner.Plan(block, []));
        Assert.Empty(BatchReplacePlanner.Plan(block, [("", "x")]));
        var result = BatchReplacePlanner.Plan(
            block,
            [("", "ignored"), ("a", "aa"), ("a", "b"), (".*", "!")]
        );
        Assert.Equal("Abb!", Assert.Single(result).Values[0]);
        Assert.Empty(BatchReplacePlanner.Plan(block, [("a", "b"), ("b", "a")]));
    }

    [Fact]
    public void CancelledPlan_NeverReturnsPartialWrites()
    {
        using var cts = new CancellationTokenSource();
        var value = new CancelOnString(cts);
        var block = new BatchReplaceCellBlock(
            new(1, 1, 1, 2),
            new object[,]
            {
                { "a", value },
            },
            new object[,]
            {
                { "a", "a" },
            }
        );
        Assert.Throws<OperationCanceledException>(() =>
            BatchReplacePlanner.Plan(block, [("a", "b")], cts.Token)
        );
        Assert.Throws<OperationCanceledException>(() =>
            BatchReplacePlanner.Plan(block, [], cts.Token)
        );
    }

    private sealed class CancelOnString(CancellationTokenSource cts)
    {
        public override string ToString()
        {
            cts.Cancel();
            return "a";
        }
    }

    [Fact]
    public void ChangedRuns_DoNotBridgeUnchangedFormulaOrEmptyCells()
    {
        var block = new BatchReplaceCellBlock(
            new(4, 7, 1, 6),
            new object?[,]
            {
                { "a", "aa", "keep", "a", null, "a" },
            },
            new object?[,]
            {
                { "a", "aa", "=FORMULA()", "=CHANGED()", null, "a" },
            }
        );
        var plan = BatchReplacePlanner.Plan(block, [("a", "X")]);
        Assert.Equal(3, plan.Count);
        Assert.Equal((4, 7), (plan[0].Row, plan[0].Column));
        Assert.Equal(new[] { "X", "XX" }, plan[0].Values);
        Assert.Equal((4, 10), (plan[1].Row, plan[1].Column));
        Assert.Single(plan[1].Values);
        Assert.Equal("=CHANGED()", plan[1].OriginalFormulas[0]);
        Assert.Equal((4, 12), (plan[2].Row, plan[2].Column));
        Assert.DoesNotContain(plan, run => run.Column <= 9 && run.Column + run.Values.Length > 9);
    }
}
