namespace NumDesTools;

internal static class BreakReminderEligibility
{
    internal static bool IsEligibleGitUser(string? gitUserName) =>
        string.Equals(gitUserName, "cent", StringComparison.Ordinal);
}
