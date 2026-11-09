namespace NumDesTools;

/// <summary>Attempt independent STA cleanup stages before reporting their original failures.</summary>
internal static class ShutdownCleanup
{
    internal static void Run(params (string Name, System.Action Cleanup)[] stages)
    {
        List<Exception>? failures = null;
        List<string>? names = null;
        foreach (var (name, cleanup) in stages)
        {
            try
            {
                cleanup();
            }
            catch (Exception ex)
            {
                (failures ??= []).Add(ex);
                (names ??= []).Add(name);
            }
        }
        if (failures != null)
            throw new AggregateException(
                $"NumDesTools cleanup failed: {string.Join(", ", names!)}",
                failures
            );
    }
}
