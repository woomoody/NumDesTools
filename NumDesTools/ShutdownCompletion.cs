using System.Threading;
using System.Threading.Tasks;

namespace NumDesTools;

/// <summary>Finalize only after acknowledged native retirement; never wait on the host STA.</summary>
internal static class ShutdownCompletion
{
    internal static Task<bool> AfterRetirement(Task<bool> retirement, System.Action completed)
    {
        if (ExecutionContext.IsFlowSuppressed())
            return CompleteAsync(retirement, completed);
        using (ExecutionContext.SuppressFlow())
            return CompleteAsync(retirement, completed);
    }

    internal static void CompleteRetiredRoot(
        System.Runtime.CompilerServices.StrongBox<int> pending,
        System.Action collect
    )
    {
        if (Interlocked.Exchange(ref pending.Value, 0) == 0)
            return;
        try
        {
            collect();
        }
        catch
        {
            Interlocked.Exchange(ref pending.Value, 1);
            throw;
        }
    }

    private static async Task<bool> CompleteAsync(Task<bool> retirement, System.Action completed)
    {
        if (!await retirement.ConfigureAwait(false))
            return false;
        completed();
        return true;
    }
}
