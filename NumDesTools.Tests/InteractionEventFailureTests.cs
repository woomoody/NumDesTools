using System.Reflection;

namespace NumDesTools.Tests;

public sealed class InteractionEventFailureTests
{
    [Fact]
    public void StopInsideAdd_CannotCompleteUntilAddReturns_ThenRetiresWithoutAddingLaterEvents()
    {
        var listeners = new List<int>();
        Ledger? state = null;
        bool? stopped = null;
        var laterAdds = 0;
        state = new Ledger([
            (() => { stopped = state!.Detach(); listeners.Add(0); }, () => listeners.Remove(0)),
            (() => { laterAdds++; listeners.Add(1); }, () => listeners.Remove(1)),
        ]);

        var attached = state.Attach();

        Assert.Equal(false, stopped); // The original implementation falsely drops the owner here.
        Assert.Empty(listeners);
        Assert.Equal(0, laterAdds);
        Assert.Equal(false, attached);
        Assert.True(state.Detach());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ThrowingAdd_RetainsUncertainOwnershipAndOriginalErrorUntilCleanup(bool stopDuringAdd)
    {
        var listeners = new List<int>();
        var addFailure = new InvalidOperationException("add registered then failed");
        var removeFailure = new InvalidOperationException("remove refused");
        var refuseRemove = true;
        var additions = 0;
        Ledger? state = null;
        state = new Ledger([
            (() =>
            {
                additions++;
                if (stopDuringAdd) Assert.False(state!.Detach());
                listeners.Add(0);
                if (additions == 1) throw addFailure;
            }, () =>
            {
                if (refuseRemove) throw removeFailure;
                listeners.Remove(0);
            }),
        ]);

        var thrown = Assert.Throws<TargetInvocationException>(() => state.Attach());
        Assert.Same(addFailure, thrown.InnerException);
        Assert.False(state.Detach());
        Assert.Same(removeFailure, Assert.Single(state.Failures));
        Assert.Equal(false, state.Attach()); // Unknown is NOT permission to re-add.
        Assert.Equal(1, additions);
        Assert.Single(listeners);
        refuseRemove = false;
        Assert.True(state.Detach());
        Assert.Empty(listeners);
        Assert.Empty(state.Failures);
    }

    [Fact]
    public void RemoveReentry_CannotCompleteOrReattachUntilOriginalRemoveReturns()
    {
        Ledger? state = null;
        var listeners = new List<int>();
        bool? nestedAttach = null;
        bool? nestedDetach = null;
        state = new Ledger([
            (() => listeners.Add(0), () =>
            {
                nestedDetach = state!.Detach();
                nestedAttach = state.Attach();
                listeners.Remove(0);
            }),
        ]);
        Assert.Equal(true, state.Attach());
        Assert.True(state.Detach());
        Assert.Equal(false, nestedDetach);
        Assert.Equal(false, nestedAttach);
        Assert.Empty(listeners);
        Assert.Equal(true, state.Attach());
        Assert.Single(listeners);
        Assert.True(state.Detach());
    }

    private sealed class Ledger
    {
        private readonly object _state;
        private readonly Type _type = typeof(InteractionEventFailureTests).Assembly.GetType("NumDesTools.InteractionEventSubscriptions")
            ?? typeof(NumDesAddIn).Assembly.GetType("NumDesTools.InteractionEventSubscriptions")!;
        private const BindingFlags Flags = BindingFlags.Instance | BindingFlags.NonPublic;
        internal Ledger((System.Action Add, System.Action Remove)[] events) =>
            _state = Activator.CreateInstance(_type, [events])!;
        internal bool? Attach() => (bool?)_type.GetMethod("Attach", Flags)!.Invoke(_state, null);
        internal bool Detach() => (bool)_type.GetMethod("TryDetach", Flags)!.Invoke(_state, null)!;
        internal IReadOnlyList<Exception> Failures =>
            (IReadOnlyList<Exception>)_type.GetProperty("DetachFailures", Flags)!.GetValue(_state)!;
    }

    [Fact]
    public void TryDetach_RetainsOriginalErrorsAndOnlyRetriesTheRefusedListener()
    {
        var type = typeof(InteractionEventFailureTests).Assembly.GetType("NumDesTools.InteractionEventSubscriptions")
            ?? typeof(NumDesAddIn).Assembly.GetType("NumDesTools.InteractionEventSubscriptions");
        Assert.NotNull(type);
        var failure = new InvalidOperationException("temporary unsubscribe refusal");
        var refused = true;
        var removals = new int[2];
        (System.Action Add, System.Action Remove)[] events =
        [
            (() => { }, () => { removals[0]++; if (refused) throw failure; }),
            (() => { }, () => removals[1]++),
        ];
        var state = Activator.CreateInstance(type, [events]);
        Assert.NotNull(state);
        var flags = BindingFlags.Instance | BindingFlags.NonPublic;
        type.GetMethod("Attach", flags)!.Invoke(state, null);
        var detach = type.GetMethod("TryDetach", flags)!;
        Assert.False((bool)detach.Invoke(state, null)!);
        var errors = type.GetProperty("DetachFailures", flags);
        Assert.NotNull(errors);
        Assert.Same(failure, Assert.Single((IEnumerable<Exception>)errors.GetValue(state)!));
        Assert.Equal([1, 1], removals);
        refused = false;
        Assert.True((bool)detach.Invoke(state, null)!);
        Assert.Equal([2, 1], removals);
        Assert.Empty((IEnumerable<Exception>)errors.GetValue(state)!);
    }
}
