using System.Reflection;

namespace NumDesTools.Tests;

public sealed class ShutdownCleanupTests
{
    [Fact]
    public void Run_EarlierFailureStillAttemptsEveryFollowingStageAndPreservesTheError()
    {
        var events = new List<string>();
        var failure = new InvalidOperationException("stop refused");
        (string Name, Action Cleanup)[] stages =
        [
            ("stop", () => { events.Add("stop"); throw failure; }),
            ("menus", () => events.Add("menus")),
            ("events", () => events.Add("events")),
            ("shortcuts", () => events.Add("shortcuts")),
            ("references", () => events.Add("references")),
        ];
        var thrown = Assert.Throws<TargetInvocationException>(() => Run().Invoke(null, [stages]));
        Assert.Equal(["stop", "menus", "events", "shortcuts", "references"], events);
        var aggregate = Assert.IsType<AggregateException>(thrown.InnerException);
        Assert.Same(failure, Assert.Single(aggregate.InnerExceptions));
        Assert.Contains("stop", aggregate.Message, StringComparison.Ordinal);
    }

    private static MethodInfo Run()
    {
        // The narrow source-linked harness has the real helper in its own assembly;
        // canonical integration must resolve it from the referenced product assembly.
        var type = typeof(NumDesAddIn).Assembly.GetType("NumDesTools.ShutdownCleanup")
            ?? typeof(ShutdownCleanupTests).Assembly.GetType("NumDesTools.ShutdownCleanup");
        Assert.NotNull(type);
        var method = type.GetMethod("Run", BindingFlags.Static | BindingFlags.NonPublic);
        Assert.NotNull(method);
        return method;
    }
}
