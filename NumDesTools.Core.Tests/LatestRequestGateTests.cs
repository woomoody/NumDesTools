using NumDesTools.Threading;

namespace NumDesTools.Tests;

public sealed class LatestRequestGateTests
{
    [Fact]
    public void NewerRequestFinishesFirst_OlderRequestCannotOverwriteIt()
    {
        var gate = new LatestRequestGate<string>();
        var old = gate.Begin("workbook/sheet/template");
        var current = gate.Begin("workbook/sheet/template");
        var result = "initial";

        Assert.True(gate.TryApply("workbook/sheet/template", current, () => result = "new"));
        gate.Complete("workbook/sheet/template", current);

        Assert.False(gate.TryApply("workbook/sheet/template", old, () => result = "old"));
        Assert.Equal("new", result);
    }

    [Fact]
    public void ObsoleteCompletion_DoesNotCancelNewRequest()
    {
        var gate = new LatestRequestGate<string>();
        var old = gate.Begin("same");
        var current = gate.Begin("same");

        Assert.False(gate.Complete("same", old));
        Assert.True(gate.IsCurrent("same", current));
    }

    [Fact]
    public void DifferentTargets_DoNotCancelEachOther()
    {
        var gate = new LatestRequestGate<string>();
        var first = gate.Begin("first");
        var second = gate.Begin("second");

        Assert.True(gate.IsCurrent("first", first));
        Assert.True(gate.IsCurrent("second", second));
    }

    [Fact]
    public void CompletedTargetReused_DoesNotReuseOldVersion()
    {
        var gate = new LatestRequestGate<string>();
        var old = gate.Begin("target");
        Assert.True(gate.Complete("target", old));
        var current = gate.Begin("target");

        Assert.NotEqual(old, current);
        Assert.False(gate.IsCurrent("target", old));
        Assert.True(gate.IsCurrent("target", current));
    }

    [Fact]
    public void CancelAll_InvalidatesQueuedWrites()
    {
        var gate = new LatestRequestGate<string>();
        var version = gate.Begin("target");
        gate.CancelAll();

        Assert.False(gate.TryApply("target", version, () => throw new Exception("Must not write")));
    }

    [Fact]
    public void WriteFailure_IsNotSwallowedAndCanBeCompleted()
    {
        var gate = new LatestRequestGate<string>();
        var version = gate.Begin("target");

        Assert.Throws<IOException>(() =>
            gate.TryApply("target", version, () => throw new IOException("fixture"))
        );
        Assert.True(gate.Complete("target", version));
        Assert.False(gate.IsCurrent("target", version));
    }
}
