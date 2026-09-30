using NumDesTools.ExcelIndex;

namespace NumDesTools.Tests;

[Collection(nameof(HeavyWorkTests))]
public class HeavyWorkTests
{
    [Fact]
    public void Busy_OnlyWhileScopeOpen_NestedScopesCount()
    {
        Assert.False(HeavyWork.IsBusy);
        using (HeavyWork.Begin())
        {
            using (HeavyWork.Begin())
                Assert.True(HeavyWork.IsBusy);
            Assert.True(HeavyWork.IsBusy);
        }
        Assert.False(HeavyWork.IsBusy);
    }

    [Fact]
    public void Token_CancelledWhenHeavyWorkStarts()
    {
        var token = HeavyWork.Token;
        Assert.False(token.IsCancellationRequested);
        using (HeavyWork.Begin())
            Assert.True(token.IsCancellationRequested);
        Assert.False(HeavyWork.Token.IsCancellationRequested);
    }

    [Fact]
    public void DoubleDispose_DoesNotUnderflow()
    {
        var scope = HeavyWork.Begin();
        scope.Dispose();
        scope.Dispose();
        using (HeavyWork.Begin())
            Assert.True(HeavyWork.IsBusy);
        Assert.False(HeavyWork.IsBusy);
    }
}

[CollectionDefinition(nameof(HeavyWorkTests), DisableParallelization = true)]
public sealed class HeavyWorkCollection;
